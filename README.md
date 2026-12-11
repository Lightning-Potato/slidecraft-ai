# SlideCraft AI

An [Anna App](https://www.npmjs.com/package/@anna-ai/cli) for generating
presentation slide decks (`.pptx`). Users describe what they want, the app
turns it into slides, and they download the deck.

> **Status: scaffold.** The executa currently exposes a single `ping`
> method; slide generation is the next step.

## Architecture

```
slidecraft-ai/
├── manifest.json          # schema-4 app manifest (bundle + executa wiring)
├── app.json               # store listing metadata
├── bundle/                # frontend (static SPA served in a sandboxed iframe)
│   ├── index.html
│   └── app.js             # connects to Anna, calls the executa
└── executas/
    └── slidecraft-ai/     # server-side stdio plugin (Python, JSON-RPC 2.0)
        ├── pyproject.toml
        └── slidecraft_ai_plugin.py
```

## How it works

- `bundle/app.js` imports `AnnaAppRuntime` from the host-served SDK and calls
  `AnnaAppRuntime.connect()` to open the postMessage bridge to Anna.
- The frontend invokes the executa via
  `anna.tools.invoke({ tool_id, method, args })`.
- The host launches the executa as a subprocess; it speaks JSON-RPC 2.0 over
  stdin/stdout and answers `describe` / `health` / `invoke`.
- Tool methods return `{"success": true, "data": ...}` or
  `{"success": false, "error": "..."}`.

## Prerequisites

- [Anna App CLI](https://www.npmjs.com/package/@anna-ai/cli): `npm i -g @anna-ai/cli`
- [uv](https://docs.astral.sh/uv/) — the dev harness fetches the Python runtime via `uvx`
- Python 3.10+

## Development

```bash
anna-app validate            # static checks
anna-app validate --strict   # + agent allowed_tools vs ui.host_api.agent.tools
anna-app dev                 # local harness → http://127.0.0.1:5180/dev/<wid>?t=<dev-token>
```

Run the executa standalone:

```bash
uv run --project executas/slidecraft-ai tool-dev-slidecraft-ai
```

## Security

Never commit secrets — API keys, tokens, or credentials. Keep them in
environment variables or a git-ignored `.env` file. See `.gitignore`.
