import test from "node:test";
import assert from "node:assert/strict";

import {
  createStreamState,
  reduceFrame,
  reduceFrames,
  parseOutline,
} from "../bundle/outline.js";

// — Stream frame reduction (agent.session.run OpenAI-style SSE) ————

test("accumulates text from choices[0].delta.content", () => {
  const frames = [
    { event: "sse", choices: [{ delta: { content: '{"a":' } }] },
    { event: "sse", choices: [{ delta: { content: "1}" } }] },
  ];
  const state = reduceFrames(frames);
  assert.equal(state.text, '{"a":1}');
  assert.equal(state.error, null);
});

test("does not duplicate content across ordered chunks", () => {
  // Same chunk delivered twice (e.g. a replay) must not double-count here —
  // the SDK dedups by seq, so each frame reaches the reducer exactly once.
  const state = reduceFrames([
    { event: "sse", choices: [{ delta: { content: "hello " } }] },
    { event: "sse", choices: [{ delta: { content: "world" } }] },
  ]);
  assert.equal(state.text, "hello world");
  assert.equal((state.text.match(/hello/g) || []).length, 1);
});

test("detects task_complete with stop_reason and truncated", () => {
  const state = reduceFrames([
    { event: "sse", choices: [{ delta: { content: "hi" } }] },
    {
      event: "sse",
      choices: [
        { delta: { task_complete: { stop_reason: "maxTokens", truncated: true } } },
      ],
    },
  ]);
  assert.equal(state.complete, true);
  assert.equal(state.stopReason, "maxTokens");
  assert.equal(state.truncated, true);
  assert.equal(state.text, "hi");
});

test("handles content and task_complete in the same frame", () => {
  const state = reduceFrame(createStreamState(), {
    event: "sse",
    choices: [
      {
        delta: {
          content: "last bit",
          task_complete: { stop_reason: "endTurn", truncated: false },
        },
      },
    ],
  });
  assert.equal(state.text, "last bit");
  assert.equal(state.complete, true);
  assert.equal(state.stopReason, "endTurn");
});

test("captures publisher-level error frames", () => {
  const state = reduceFrames([
    { event: "sse", choices: [{ delta: { content: "partial" } }] },
    { event: "error", code: "provider_error", message: "boom" },
  ]);
  assert.deepEqual(state.error, { code: "provider_error", message: "boom" });
});

test("captures in-run sse error frames", () => {
  const state = reduceFrames([
    { event: "sse", error: "content filtered", error_type: "content_filter" },
  ]);
  assert.deepEqual(state.error, {
    code: "content_filter",
    message: "content filtered",
  });
});

test("captures run_meta max_output_tokens", () => {
  const state = reduceFrames([{ event: "run_meta", max_output_tokens: 65536 }]);
  assert.equal(state.maxOutputTokens, 65536);
});

test("flags task_cancelled", () => {
  const state = reduceFrames([
    { event: "sse", choices: [{ delta: { task_cancelled: true } }] },
  ]);
  assert.equal(state.cancelled, true);
});

test("ignores status, end, and non-object frames", () => {
  const state = reduceFrames([
    { event: "queued" },
    { event: "started" },
    { event: "keepalive" },
    { event: "end" },
    null,
    undefined,
    "nope",
  ]);
  assert.equal(state.text, "");
  assert.equal(state.complete, false);
  assert.equal(state.error, null);
});

test("accumulates multimodal array-of-parts content", () => {
  const state = reduceFrames([
    {
      event: "sse",
      choices: [
        {
          delta: {
            content: [
              { type: "text", text: '{"t":' },
              { type: "text", text: '"ok"}' },
            ],
          },
        },
      ],
    },
  ]);
  assert.equal(state.text, '{"t":"ok"}');
});

// — JSON parsing / validation ———————————————————————————————————

const VALID = {
  presentation_title: "Q1 Review",
  target_audience: "Executives",
  slides: [
    {
      title: "Overview",
      key_points: ["Goal", "Metric"],
      speaker_notes: "Welcome everyone.",
    },
  ],
};

test("parses a valid outline object", () => {
  const out = parseOutline(JSON.stringify(VALID));
  assert.equal(out.presentation_title, "Q1 Review");
  assert.equal(out.target_audience, "Executives");
  assert.equal(out.slides.length, 1);
  assert.equal(out.slides[0].title, "Overview");
  assert.deepEqual(out.slides[0].key_points, ["Goal", "Metric"]);
  assert.equal(out.slides[0].speaker_notes, "Welcome everyone.");
});

test("strips a markdown code fence", () => {
  const out = parseOutline("```json\n" + JSON.stringify(VALID) + "\n```");
  assert.equal(out.slides[0].title, "Overview");
});

test("tolerates leading/trailing prose", () => {
  const out = parseOutline("Here it is: " + JSON.stringify(VALID) + " thanks!");
  assert.equal(out.presentation_title, "Q1 Review");
});

test("normalizes missing optional fields", () => {
  const out = parseOutline(
    JSON.stringify({
      slides: [{ title: "T", key_points: ["a", "", "b"], speaker_notes: 42 }],
    })
  );
  assert.equal(out.presentation_title, "");
  assert.equal(out.target_audience, "");
  assert.deepEqual(out.slides[0].key_points, ["a", "b"]); // empties dropped
  assert.equal(out.slides[0].speaker_notes, "42"); // numbers coerced to text
});

test("throws on malformed JSON", () => {
  assert.throws(() => parseOutline('{ "slides": [broken }'), /malformed JSON/);
});

test("throws when no JSON object is present", () => {
  assert.throws(() => parseOutline("just some prose"), /did not contain a JSON object/);
});

test("throws when slides is empty", () => {
  assert.throws(
    () => parseOutline(JSON.stringify({ slides: [] })),
    /contains no slides/
  );
});

test("throws on a non-object payload", () => {
  // An array payload has no `{`…`}` to slice, so it is rejected before parse.
  assert.throws(() => parseOutline("[1,2,3]"), /did not contain a JSON object/);
});
