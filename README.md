# SlideCraft AI

An Anna App that turns a topic and target audience into a complete, editable
PowerPoint (`.pptx`) presentation. It drafts a structured slide outline, lets
you edit every title, key point, and speaker note, then builds a real
PowerPoint file using one of three distinct visual design systems.

## Product overview

SlideCraft AI is a self-contained Anna App: a schema-4 manifest, a static SPA
bundle, and a bundled Python Executa. The frontend asks the host agent session
to draft an outline as JSON, renders it as an editable form, and delegates deck
generation to a deterministic, local Executa — so exporting a deck costs no
additional AI tokens and never calls an external image or LLM service.

## Architecture

```
slidecraft-ai/
├── manifest.json                # schema-4 manifest: UI bundle + executa wiring
├── app.json                     # store metadata + bundled_executas map
├── bundle/                      # static SPA served in a sandboxed iframe
│   ├── index.html               #   loads anna-tool-ids.js (host-injected) + app.js
│   ├── app.js                   #   connects to Anna, runs the agent, invokes the executa
│   ├── outline.js               #   JSON parsing + SSE frame reduction for the outline stream
│   └── style.css
└── executas/
    └── slidecraft-ai/           # bundled stdio Executa (Python, JSON-RPC 2.0)
        ├── executa.json         #   production metadata + uv distribution
        ├── manifest.json        #   protocol manifest (describe response → manifest_cache)
        ├── pyproject.toml       #   package + console-script entry point
        ├── slidecraft_ai_plugin.py  #  initialize/describe/health/invoke stdio loop
        ├── deck_builder.py      #   deterministic PPTX builder (three design systems)
        └── tests/               #   unit tests for validation, rendering, protocol
```

### Request flow

1. `bundle/app.js` connects to the host via `AnnaAppRuntime.connect()` and runs
   one agent-session turn, asking the model for a JSON outline.
2. The streamed response is parsed (`outline.js`) and rendered as editable
   controls.
3. On export, the frontend calls the bundled Executa via
   `anna.tools.invoke({ tool_id, method: "build_deck", args })`.
4. The Executa validates the outline and builds a `.pptx` file with
   python-pptx, returning base64-encoded bytes for download.

The tool id is resolved at runtime from `window.__ANNA_TOOL_IDS__`, injected as
`bundle/anna-tool-ids.js` by the Anna CLI at publish time, so the frontend never
hard-codes a server-minted id.

## Features

- **AI-assisted outline**: one agent turn turns a topic + audience into a
  structured slide outline.
- **Editable outline**: titles, key points, and speaker notes are all editable
  before export.
- **Three visual design systems** — Business Professional, Modern Technology,
  and Academic Research — each with distinct cover, content, and conclusion
  compositions (not just recolors).
- **Deterministic deck building**: layout selection is a pure function of the
  outline; exporting never costs AI credits or calls an external service.
- **Chinese + English** content support (including CJK typefaces).
- **Speaker notes** on every slide.
- **Editable output**: every generated element is a native PowerPoint shape, so
  the downloaded deck stays fully editable.

## Technology stack

- **Frontend**: vanilla JavaScript ES modules + the host-served
  `@anna-ai/app-runtime` SDK (no build step, no external CDN).
- **Executa**: Python 3.10+, stdio JSON-RPC 2.0 (`describe` / `health` /
  `invoke`), packaged for production as a `uv`-distributed Python package.
- **Deck generation**: `python-pptx` (declared in `pyproject.toml`
  `dependencies`).

## Local development

```bash
# Install the CLI and Python toolchain once
npm i -g @anna-ai/cli
curl -LsSf https://astral.sh/uv/install.sh | sh

# Static checks
anna-app validate
anna-app validate --strict

# Local harness (bundle + executa, hot-reload)
anna-app dev --no-llm

# Executa standalone smoke tests
anna-app executa dev --describe
anna-app executa dev --invoke ping
```

## Testing

```bash
# Python unit tests (outline validation + PPTX rendering)
python -m unittest discover -s executas/slidecraft-ai/tests -v

# Frontend outline-parsing tests
node --test test/outline.test.mjs
```

## Publishing workflow

```bash
anna-app login --host https://staging.anna.partners   # once
anna-app account set-handle hujia                       # once

anna-app validate --strict

anna-app apps push                       # stage manifest + bundle + metadata,
                                         #   registers the bundled executa and
                                         #   writes bundle/anna-tool-ids.js
anna-app apps cut 0.1.0                  # snapshot an immutable version
anna-app apps submit-review              # DRAFT -> PENDING_REVIEW
anna-app apps release 0.1.0              # go live after approval
```

`anna-app apps publish` is shorthand for `push` + `cut`.

Before the first cut, publish the Executa package to an index so the bundled
`uv` distribution can be installed by a production Agent:

```bash
cd executas/slidecraft-ai
uv build && uv publish        # publishes `slidecraft-deck-builder`
```

## Known limitations

- The deck is verified structurally (shape, typeface, speaker notes) by unit
  tests, but there is no pixel renderer in CI; visual QA is manual.
- Layout selection uses deterministic heuristics, not an LLM — predictable, but
  not tailored to every possible outline.
- All-CJK presentation titles fall back to a generic filename slug for the
  download.
- The bundled Executa's `uv` distribution requires the `slidecraft-deck-builder`
  package to be published to an index before a production Agent can install it
  (see Publishing).
