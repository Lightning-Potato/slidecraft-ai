"""Stdio plugin for the slidecraft-ai Anna App.

Exposes the app's Executa tools over the newline-delimited JSON-RPC 2.0
protocol (``initialize`` / ``describe`` / ``health`` / ``invoke``). Deck
generation lives in ``deck_builder`` so it can be unit-tested independently
of the stdio loop.
"""

import json
import sys

from deck_builder import OutlineError, build_deck_response, validate_outline

# The describe manifest follows the current Executa protocol: a top-level
# ``display_name`` (the plugin no longer self-declares a ``name`` — its
# identity is the server-assigned tool_id), a required ``description``, and
# ``tools[].parameters`` as a list of parameter descriptors (not a JSON
# Schema object).
MANIFEST = {
    "display_name": "SlideCraft Deck Builder",
    "version": "0.1.1",
    "description": (
        "Builds editable PowerPoint (.pptx) decks from a structured outline. "
        "Deterministic layout selection — no external AI calls."
    ),
    "tools": [
        {
            "name": "ping",
            "description": "Smoke-test method.",
            "parameters": [],
        },
        {
            "name": "build_deck",
            "description": (
                "Build a PowerPoint (.pptx) deck from a presentation outline. "
                "Returns the file name, MIME type, and base64-encoded bytes."
            ),
            "parameters": [
                {
                    "name": "outline",
                    "type": "object",
                    "description": (
                        "The validated outline: {presentation_title, "
                        "target_audience, slides: [{title, key_points, "
                        "speaker_notes}]}."
                    ),
                    "required": True,
                },
                {
                    "name": "template",
                    "type": "string",
                    "description": "One of: business_minimal, technology, academic.",
                    "required": False,
                },
                {
                    "name": "language",
                    "type": "string",
                    "description": "English or Chinese (controls the conclusion slide).",
                    "required": False,
                },
            ],
        },
    ],
}


def _build_deck(args: dict) -> dict:
    outline_raw = args.get("outline")
    outline = validate_outline(outline_raw)
    template = str(args.get("template") or "business_minimal")
    language = str(args.get("language") or "English")
    data = build_deck_response(outline, template, language)
    return {"success": True, "data": data}


def invoke(method: str, args: dict) -> dict:
    # Tool methods MUST return the dispatcher contract envelope:
    #   {"success": True,  "data":  <payload-dict>}
    #   {"success": False, "error": "<reason>"}
    # Anything else surfaces to the iframe as `tool_failed`.
    if method == "ping":
        return {"success": True, "data": {"pong": True}}
    if method == "build_deck":
        try:
            return _build_deck(args or {})
        except OutlineError as e:
            return {"success": False, "error": str(e)}
        except Exception as e:  # noqa: BLE001 - never let a tool crash the loop
            return {"success": False, "error": f"deck build failed: {e}"}
    return {"success": False, "error": f"unknown method: {method}"}


def handle_request(req: dict) -> dict:
    """Dispatch one parsed JSON-RPC request to its response envelope."""
    rid = req.get("id")
    try:
        method = req.get("method")
        if method == "initialize":
            # v2 handshake. The plugin needs no reverse-RPC capability, so
            # `capabilities` is an empty map (nothing to negotiate).
            result = {
                "protocolVersion": "2.0",
                "server_info": {
                    "name": MANIFEST["display_name"],
                    "version": MANIFEST["version"],
                },
                "capabilities": {},
            }
        elif method == "describe":
            result = MANIFEST
        elif method == "health":
            result = {"status": "ready"}
        elif method == "invoke":
            params = req.get("params")
            if not isinstance(params, dict):
                raise ValueError("invoke `params` must be an object")
            result = invoke(params.get("tool") or "", params.get("arguments") or {})
        else:
            raise ValueError(f"unknown rpc: {method}")
        return {"jsonrpc": "2.0", "id": rid, "result": result}
    except Exception as e:  # noqa: BLE001
        return {
            "jsonrpc": "2.0",
            "id": rid,
            "error": {"code": -32601, "message": str(e)},
        }


def main() -> None:
    for line in sys.stdin:
        line = line.strip()
        if not line:
            continue
        try:
            req = json.loads(line)
        except json.JSONDecodeError as e:
            # A non-JSON line has no id to answer, so log and keep serving —
            # same behaviour as the official Node/Go scaffolds.
            sys.stderr.write(f"bad json: {e}\n")
            sys.stderr.flush()
            continue
        sys.stdout.write(json.dumps(handle_request(req)) + "\n")
        sys.stdout.flush()


if __name__ == "__main__":
    main()
