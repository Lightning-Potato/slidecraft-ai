"""Protocol tests for the stdio Executa plugin.

Exercises the JSON-RPC 2.0 surface directly through ``handle_request`` and
the stdio loop: the v2 ``initialize`` handshake, the ``describe`` manifest
(including the parameter-descriptor format), ``health``, ``ping``,
``build_deck``, malformed input, and JSON-RPC error envelopes.

Run from anywhere with::

    python -m unittest discover -s executas/slidecraft-ai/tests -v
"""

import base64
import io
import json
import os
import sys
import unittest
from unittest import mock

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from slidecraft_ai_plugin import MANIFEST, handle_request, invoke  # noqa: E402


def req(method, params=None, rid=1):
    envelope = {"jsonrpc": "2.0", "id": rid, "method": method}
    if params is not None:
        envelope["params"] = params
    return envelope


def valid_outline():
    return {
        "presentation_title": "Q1 Review",
        "target_audience": "Executives",
        "slides": [
            {"title": "Overview", "key_points": ["Goal"], "speaker_notes": "Hi"}
        ],
    }


def run_loop(lines):
    stdout = io.StringIO()
    stderr = io.StringIO()
    stdin = io.StringIO("\n".join(lines) + "\n")
    with mock.patch("sys.stdin", stdin), mock.patch("sys.stdout", stdout), mock.patch(
        "sys.stderr", stderr
    ):
        import slidecraft_ai_plugin

        slidecraft_ai_plugin.main()
    return stdout.getvalue(), stderr.getvalue()


def parsed(stdout):
    return [json.loads(line) for line in stdout.strip().split("\n") if line]


class InitializeTests(unittest.TestCase):
    def test_initialize_handshake_v2(self):
        out = handle_request(req("initialize"))
        self.assertEqual(out["jsonrpc"], "2.0")
        self.assertEqual(out["id"], 1)
        result = out["result"]
        self.assertEqual(result["protocolVersion"], "2.0")
        self.assertEqual(result["server_info"]["name"], MANIFEST["display_name"])
        self.assertEqual(result["server_info"]["version"], MANIFEST["version"])
        self.assertIsInstance(result["capabilities"], dict)

    def test_initialize_has_no_unsupported_fields(self):
        result = handle_request(req("initialize"))["result"]
        self.assertEqual(set(result), {"protocolVersion", "server_info", "capabilities"})
        self.assertEqual(set(result["server_info"]), {"name", "version"})
        self.assertEqual(result["capabilities"], {})


class DescribeManifestTests(unittest.TestCase):
    def test_top_level_fields(self):
        self.assertEqual(MANIFEST["display_name"], "SlideCraft Deck Builder")
        self.assertEqual(MANIFEST["version"], "0.1.1")
        self.assertIn("description", MANIFEST)
        self.assertTrue(MANIFEST["description"].strip())
        # The deprecated top-level `name` is gone.
        self.assertNotIn("name", MANIFEST)

    def test_describe_returns_manifest(self):
        self.assertEqual(handle_request(req("describe"))["result"], MANIFEST)

    def test_tools_preserved(self):
        self.assertEqual([t["name"] for t in MANIFEST["tools"]], ["ping", "build_deck"])

    def test_parameters_are_descriptor_lists(self):
        for tool in MANIFEST["tools"]:
            self.assertIsInstance(tool["parameters"], list, tool["name"])

    def test_ping_has_no_parameters(self):
        ping = next(t for t in MANIFEST["tools"] if t["name"] == "ping")
        self.assertEqual(ping["parameters"], [])

    def test_build_deck_parameter_schema(self):
        deck = next(t for t in MANIFEST["tools"] if t["name"] == "build_deck")
        params = {p["name"]: p for p in deck["parameters"]}
        self.assertEqual(set(params), {"outline", "template", "language"})
        self.assertEqual(params["outline"]["type"], "object")
        self.assertTrue(params["outline"]["required"])
        self.assertFalse(params["template"]["required"])
        self.assertFalse(params["language"]["required"])
        for p in params.values():
            self.assertEqual(set(p), {"name", "type", "description", "required"})
            self.assertTrue(p["description"].strip())


class InvokeTests(unittest.TestCase):
    def test_ping(self):
        self.assertEqual(invoke("ping", {}), {"success": True, "data": {"pong": True}})

    def test_ping_via_rpc(self):
        out = handle_request(req("invoke", {"tool": "ping", "arguments": {}}))
        self.assertEqual(out["result"], {"success": True, "data": {"pong": True}})

    def test_build_deck_success(self):
        out = invoke(
            "build_deck",
            {"outline": valid_outline(), "template": "technology", "language": "English"},
        )
        self.assertTrue(out["success"])
        data = out["data"]
        self.assertIn("content_base64", data)
        self.assertGreater(data["slide_count"], 0)
        base64.b64decode(data["content_base64"])  # valid base64 payload

    def test_build_deck_invalid_outline(self):
        out = invoke("build_deck", {"outline": {"slides": []}})
        self.assertFalse(out["success"])
        self.assertIn("error", out)

    def test_unknown_tool(self):
        self.assertEqual(invoke("nope", {}), {"success": False, "error": "unknown method: nope"})


class ErrorEnvelopeTests(unittest.TestCase):
    def test_unknown_rpc_method(self):
        out = handle_request(req("bogus", rid=7))
        self.assertEqual(out["jsonrpc"], "2.0")
        self.assertEqual(out["id"], 7)
        self.assertNotIn("result", out)
        self.assertEqual(out["error"]["code"], -32601)
        self.assertIn("unknown rpc", out["error"]["message"])

    def test_error_envelope_shape(self):
        out = handle_request(req("bogus"))
        self.assertEqual(set(out), {"jsonrpc", "id", "error"})
        self.assertEqual(set(out["error"]), {"code", "message"})

    def test_invoke_with_non_object_params(self):
        out = handle_request(req("invoke", params=["not", "an", "object"], rid=9))
        self.assertEqual(out["id"], 9)
        self.assertIn("error", out)
        self.assertEqual(out["error"]["code"], -32601)


class StdioLoopTests(unittest.TestCase):
    def test_round_trip(self):
        out, _ = run_loop(
            [
                json.dumps(req("initialize")),
                json.dumps(req("describe")),
                json.dumps(req("invoke", {"tool": "ping", "arguments": {}})),
            ]
        )
        lines = parsed(out)
        self.assertEqual(len(lines), 3)
        self.assertEqual(lines[0]["result"]["protocolVersion"], "2.0")
        self.assertEqual(lines[1]["result"], MANIFEST)
        self.assertEqual(lines[2]["result"], {"success": True, "data": {"pong": True}})

    def test_malformed_line_is_skipped(self):
        out, err = run_loop(["not json {", json.dumps(req("health"))])
        self.assertIn("bad json", err)
        lines = parsed(out)
        self.assertEqual(len(lines), 1)
        self.assertEqual(lines[0]["result"], {"status": "ready"})

    def test_empty_lines_ignored(self):
        out, _ = run_loop(["", "   ", json.dumps(req("health"))])
        lines = parsed(out)
        self.assertEqual(len(lines), 1)
        self.assertEqual(lines[0]["result"], {"status": "ready"})


if __name__ == "__main__":
    unittest.main()
