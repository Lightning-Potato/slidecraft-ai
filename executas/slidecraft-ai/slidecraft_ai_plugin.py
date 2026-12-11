"""Stdio plugin for the slidecraft-ai Anna App.

Exposes the app's Executa tools over the newline-delimited JSON-RPC 2.0
protocol (``describe`` / ``health`` / ``invoke``). Deck generation lives in
``deck_builder`` so it can be unit-tested independently of the stdio loop.
"""

import json
import sys

from deck_builder import OutlineError, build_deck_response, validate_outline

MANIFEST = {
    "name": "tool-dev-slidecraft-ai",
    "version": "0.1.0",
    "tools": [
        {
            "name": "ping",
            "description": "Smoke-test method.",
            "parameters": {
                "type": "object",
                "properties": {},
                "additionalProperties": False,
            },
        },
        {
            "name": "build_deck",
            "description": (
                "Build a PowerPoint (.pptx) deck from a presentation outline. "
                "Returns the file name, MIME type, and base64-encoded bytes."
            ),
            "parameters": {
                "type": "object",
                "properties": {
                    "outline": {
                        "type": "object",
                        "description": (
                            "The validated outline: {presentation_title, "
                            "target_audience, slides: [{title, key_points, "
                            "speaker_notes}]}."
                        ),
                    },
                    "template": {
                        "type": "string",
                        "description": "One of: business_minimal, technology, academic.",
                    },
                    "language": {
                        "type": "string",
                        "description": "English or Chinese (controls the conclusion slide).",
                    },
                },
                "required": ["outline"],
            },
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


def main() -> None:
    for line in sys.stdin:
        line = line.strip()
        if not line:
            continue
        req = json.loads(line)
        try:
            if req.get("method") == "describe":
                result = MANIFEST
            elif req.get("method") == "health":
                result = {"status": "ready"}
            elif req.get("method") == "invoke":
                result = invoke(req["params"]["tool"], req["params"].get("arguments", {}))
            else:
                raise ValueError(f"unknown rpc: {req.get('method')}")
            sys.stdout.write(json.dumps({"jsonrpc": "2.0", "id": req.get("id"), "result": result}) + "\n")
        except Exception as e:  # noqa: BLE001
            sys.stdout.write(
                json.dumps(
                    {
                        "jsonrpc": "2.0",
                        "id": req.get("id"),
                        "error": {"code": -32601, "message": str(e)},
                    }
                )
                + "\n"
            )
        sys.stdout.flush()


if __name__ == "__main__":
    main()
