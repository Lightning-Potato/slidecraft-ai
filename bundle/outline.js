// Pure helpers for SlideCraft AI outline generation.
//
// Kept free of DOM and Anna SDK imports so the stream-reduction and JSON
// parsing logic can be unit-tested directly in Node.

// Initial accumulator for one `agent.session.run()` stream.
export function createStreamState() {
  return {
    text: "",
    error: null, // { code, message } when the run itself failed
    cancelled: false,
    complete: false, // `task_complete` delta observed
    stopReason: null, // task_complete.stop_reason (endTurn | maxTokens | …)
    truncated: false, // task_complete.truncated (⇔ stop_reason === "maxTokens")
    maxOutputTokens: null, // run_meta.max_output_tokens
  };
}

// Fold one frame into the accumulator, returning a new state.
//
// `agent.session.run()` yields OpenAI-style SSE frames over `rpc.stream`:
//   {event:"sse", choices:[{delta:{content:"…"}}]}        incremental text
//   {event:"sse", choices:[{delta:{task_complete:{…}}}]}  terminal marker
//   {event:"sse", choices:[{delta:{task_cancelled:…}}]}   cancelled
//   {event:"run_meta", max_output_tokens, …}              per-run metadata
//   {event:"error", code, message}                        publisher error
//   {event:"sse", error, error_type}                      in-run error
//   {event:"queued"|"started"|"keepalive"|"end"}          status / transport
export function reduceFrame(state, frame) {
  if (!frame || typeof frame !== "object") return state;

  if (frame.event === "error") {
    return {
      ...state,
      error: {
        code: frame.code ?? "error",
        message: frame.message ?? "The AI run failed.",
      },
    };
  }
  if (frame.event === "sse" && frame.error != null) {
    return {
      ...state,
      error: {
        code: frame.error_type ?? "error",
        message: String(frame.error),
      },
    };
  }
  if (frame.event === "run_meta") {
    return { ...state, maxOutputTokens: frame.max_output_tokens ?? null };
  }

  const delta = frame.choices?.[0]?.delta;
  if (!delta || typeof delta !== "object") return state;

  const chunk = contentText(delta.content);
  const hasComplete = "task_complete" in delta;
  const hasCancelled = "task_cancelled" in delta;
  if (!chunk && !hasComplete && !hasCancelled) return state;

  return {
    ...state,
    text: chunk ? state.text + chunk : state.text,
    complete: hasComplete ? true : state.complete,
    stopReason: hasComplete
      ? (delta.task_complete?.stop_reason ?? null)
      : state.stopReason,
    truncated: hasComplete ? !!delta.task_complete?.truncated : state.truncated,
    cancelled: hasCancelled ? true : state.cancelled,
  };
}

// Reduce a whole array of frames (used by tests and any batch replay).
export function reduceFrames(frames) {
  return (frames || []).reduce(reduceFrame, createStreamState());
}

// Extract text from an OpenAI-style `delta.content`, tolerating the string
// and (for multimodal providers) an array-of-parts shape.
function contentText(content) {
  if (typeof content === "string") return content;
  if (Array.isArray(content)) {
    return content
      .filter(
        (part) =>
          part &&
          typeof part === "object" &&
          part.type === "text" &&
          typeof part.text === "string"
      )
      .map((part) => part.text)
      .join("");
  }
  return "";
}

// Parses and validates the model's JSON output. Throws a human-readable
// Error on malformed responses rather than leaving the UI in a broken state.
export function parseOutline(raw) {
  let json = (raw ?? "").trim();

  // Tolerate a markdown code fence if the model wrapped the JSON in one.
  const fence = json.match(/```(?:json)?\s*([\s\S]*?)```/i);
  if (fence) json = fence[1].trim();

  const start = json.indexOf("{");
  const end = json.lastIndexOf("}");
  if (start === -1 || end === -1 || end <= start) {
    throw new Error("The AI response did not contain a JSON object.");
  }

  let data;
  try {
    data = JSON.parse(json.slice(start, end + 1));
  } catch (err) {
    throw new Error("The AI returned malformed JSON. Please try again.");
  }

  return normalizeOutline(data);
}

function normalizeOutline(data) {
  if (!data || typeof data !== "object") {
    throw new Error("The outline is not a valid object.");
  }

  const slides = Array.isArray(data.slides) ? data.slides : [];
  if (slides.length === 0) {
    throw new Error("The outline contains no slides.");
  }

  return {
    presentation_title: asText(data.presentation_title),
    target_audience: asText(data.target_audience),
    slides: slides.map((slide) => ({
      title: asText(slide.title),
      key_points: Array.isArray(slide.key_points)
        ? slide.key_points.map(asText).filter(Boolean)
        : [],
      speaker_notes: asText(slide.speaker_notes),
    })),
  };
}

function asText(value) {
  if (value == null) return "";
  return typeof value === "string" ? value.trim() : String(value);
}
