// SlideCraft AI — presentation outline generator.
//
// Connects to the Anna host and uses the agent session API to turn a topic
// and audience into a structured, editable slide outline. The model is asked
// for JSON; the response is validated before it is rendered for editing.
import { AnnaAppRuntime } from "/static/anna-apps/_sdk/latest/index.js";
import { createStreamState, reduceFrame, parseOutline } from "./outline.js";

// The model is asked to reply with a single JSON object and nothing else.
const SYSTEM_PROMPT = [
  "You are an expert presentation designer.",
  "You create clear, well-structured slide outlines.",
  "Respond with ONLY a single valid JSON object — no markdown fences, no commentary.",
].join(" ");

let anna = null;

// Currently rendered outline; edits are written back into this object.
let outline = null;

function $(id) {
  return document.getElementById(id);
}

async function main() {
  const form = $("outline-form");

  try {
    anna = await AnnaAppRuntime.connect();
    applyTheme(anna.theme);
    anna.onThemeChange(({ theme }) => applyTheme(theme));
    await anna.window.set_title({ title: "SlideCraft AI" });
  } catch (e) {
    setStatus(
      "Standalone preview — open this app through Anna to generate outlines.",
      "error"
    );
    disableForm();
    return;
  }

  form.addEventListener("submit", onGenerate);
}

function applyTheme(theme) {
  if (theme === "dark" || theme === "light") {
    document.documentElement.dataset.theme = theme;
  }
}

function disableForm() {
  const form = $("outline-form");
  $("generate-btn").disabled = true;
  for (const control of form.querySelectorAll("input, select")) {
    control.disabled = true;
  }
}

function setStatus(message, kind) {
  const status = $("status");
  status.textContent = message || "";
  status.className = "status" + (kind ? " status--" + kind : "");
  status.hidden = !message;
}

async function onGenerate(event) {
  event.preventDefault();

  const topic = $("topic").value.trim();
  const audience = $("audience").value.trim();
  if (!topic || !audience) {
    setStatus("Please provide both a topic and a target audience.", "error");
    return;
  }

  const slideCount = Number($("slide-count").value);
  const language = $("language").value;

  $("generate-btn").disabled = true;
  $("outline").hidden = true;
  setStatus("Generating outline…", "loading");

  try {
    const { text, truncated } = await generateOutline({ topic, audience, slideCount, language });
    let data;
    try {
      data = parseOutline(text);
    } catch (parseErr) {
      const extra = truncated
        ? " The response may have been cut off before it finished."
        : "";
      throw new Error(parseErr.message + extra);
    }
    outline = data;
    renderOutline(outline);
    setStatus(`Generated ${outline.slides.length} slides.`, "success");
  } catch (err) {
    console.error("[slidecraft] generation failed:", err);
    setStatus(err.message || "Something went wrong. Please try again.", "error");
  } finally {
    $("generate-btn").disabled = false;
  }
}

// Runs one agent turn and returns the assistant's accumulated text output.
//
// `agent.session.run()` streams OpenAI-style SSE frames (`choices[0].delta`),
// unlike `anna.llm.stream()`, whose frames use `model_token` / `complete`.
async function generateOutline({ topic, audience, slideCount, language }) {
  const content = [
    `Create a presentation outline with exactly ${slideCount} slides.`,
    "",
    `Topic: ${topic}`,
    `Target audience: ${audience}`,
    "",
    "Return a single JSON object with exactly this shape:",
    '{ "presentation_title": string, "target_audience": string,',
    '  "slides": [ { "title": string, "key_points": [string], "speaker_notes": string } ] }',
    "",
    `Write all content in ${language}.`,
  ].join("\n");

  const session = await anna.agent.session({ submode: "auto" });
  const stream = session.run({ content, systemPrompt: SYSTEM_PROMPT });

  let state = createStreamState();
  for await (const frame of stream) {
    state = reduceFrame(state, frame);
  }

  if (state.error) {
    const detail = state.error.code ? ` (${state.error.code})` : "";
    throw new Error(`The AI run failed: ${state.error.message}${detail}`);
  }
  if (state.cancelled) {
    throw new Error("The AI run was cancelled.");
  }
  if (!state.text.trim()) {
    throw new Error(
      state.complete
        ? "The AI finished without producing any content. Please try again."
        : "The AI returned an empty response. Please try again."
    );
  }
  if (state.truncated) {
    console.warn("[slidecraft] outline may be truncated (maxTokens)");
  }

  return { text: state.text, truncated: state.truncated };
}

// Renders the outline as editable controls bound back to the `outline` object.
function renderOutline(data) {
  const container = $("outline");
  container.replaceChildren();
  container.hidden = false;

  const head = document.createElement("div");
  head.className = "outline__head";

  const titleField = boundField("Presentation title", data.presentation_title, (v) => {
    data.presentation_title = v;
  });
  titleField.classList.add("outline__title-input");
  head.appendChild(titleField);

  head.appendChild(
    boundField("Target audience", data.target_audience, (v) => {
      data.target_audience = v;
    })
  );
  container.appendChild(head);

  const list = document.createElement("ol");
  list.className = "slides";
  data.slides.forEach((slide, index) => list.appendChild(renderSlide(slide, index)));
  container.appendChild(list);
}

// A text input whose value is kept in sync with the outline via `onInput`.
function boundField(placeholder, value, onInput, extraClass) {
  const input = document.createElement("input");
  input.type = "text";
  input.className = extraClass ? "field-input " + extraClass : "field-input";
  input.placeholder = placeholder;
  input.value = value;
  input.addEventListener("input", () => onInput(input.value));
  return input;
}

function renderSlide(slide, index) {
  const li = document.createElement("li");
  li.className = "slide";

  const titleRow = document.createElement("div");
  titleRow.className = "slide__title-row";

  const number = document.createElement("span");
  number.className = "slide__number";
  number.textContent = String(index + 1);
  titleRow.appendChild(number);

  titleRow.appendChild(
    boundField("Slide title", slide.title, (v) => {
      slide.title = v;
    }, "slide__title")
  );
  li.appendChild(titleRow);

  li.appendChild(label("Key points"));

  const points = document.createElement("ul");
  points.className = "slide__points";
  slide.key_points.forEach((point, pointIndex) => {
    const item = document.createElement("li");
    item.appendChild(
      boundField(`Key point ${pointIndex + 1}`, point, (v) => {
        slide.key_points[pointIndex] = v;
      })
    );

    const remove = document.createElement("button");
    remove.type = "button";
    remove.className = "slide__remove";
    remove.textContent = "✕";
    remove.title = "Remove key point";
    remove.addEventListener("click", () => {
      slide.key_points.splice(pointIndex, 1);
      renderOutline(outline);
    });
    item.appendChild(remove);
    points.appendChild(item);
  });
  li.appendChild(points);

  const addPoint = document.createElement("button");
  addPoint.type = "button";
  addPoint.className = "slide__add";
  addPoint.textContent = "+ Add key point";
  addPoint.addEventListener("click", () => {
    slide.key_points.push("");
    renderOutline(outline);
  });
  li.appendChild(addPoint);

  li.appendChild(label("Speaker notes"));

  const notes = document.createElement("textarea");
  notes.className = "slide__notes";
  notes.rows = 2;
  notes.placeholder = "Speaker notes";
  notes.value = slide.speaker_notes;
  notes.addEventListener("input", () => {
    slide.speaker_notes = notes.value;
  });
  li.appendChild(notes);

  return li;
}

function label(text) {
  const el = document.createElement("p");
  el.className = "slide__label";
  el.textContent = text;
  return el;
}

main();
