"""Unit tests for the deterministic PPTX deck builder.

These tests never touch the Anna AI session API or any external LLM — they
exercise only ``deck_builder``, which builds decks from a supplied outline.

Run from anywhere with::

    python -m unittest discover -s executas/slidecraft-ai/tests -v
"""

import base64
import io
import os
import sys
import unittest
import zipfile

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from pptx import Presentation  # noqa: E402
from pptx.oxml.ns import qn  # noqa: E402

from deck_builder import (  # noqa: E402
    OutlineError,
    TEMPLATES,
    build_deck,
    build_deck_response,
    validate_outline,
)


def sample_outline(**overrides):
    outline = {
        "presentation_title": "Q1 Review",
        "target_audience": "Executive leadership",
        "slides": [
            {
                "title": "Overview",
                "key_points": ["Goal", "Metric"],
                "speaker_notes": "Welcome everyone.",
            },
            {
                "title": "Results",
                "key_points": ["Up 12%", "New users"],
                "speaker_notes": "",
            },
        ],
    }
    outline.update(overrides)
    return outline


def reopen(content):
    return Presentation(io.BytesIO(content))


class ValidateOutlineTests(unittest.TestCase):
    def test_normalizes_fields(self):
        out = validate_outline(
            {
                "presentation_title": "  Title  ",
                "target_audience": " A ",
                "slides": [
                    {"title": " S ", "key_points": ["a", "", "b"], "speaker_notes": 42}
                ],
            }
        )
        self.assertEqual(out["presentation_title"], "Title")
        self.assertEqual(out["target_audience"], "A")
        self.assertEqual(out["slides"][0]["key_points"], ["a", "b"])
        self.assertEqual(out["slides"][0]["speaker_notes"], "42")

    def test_rejects_non_object(self):
        with self.assertRaises(OutlineError):
            validate_outline(["not", "an", "object"])

    def test_rejects_missing_title(self):
        with self.assertRaises(OutlineError):
            validate_outline({"slides": [{"title": "T"}]})

    def test_rejects_empty_slides(self):
        with self.assertRaises(OutlineError):
            validate_outline({"presentation_title": "T", "slides": []})

    def test_rejects_slide_without_title(self):
        with self.assertRaises(OutlineError):
            validate_outline(
                {"presentation_title": "T", "slides": [{"key_points": ["x"]}]}
            )

    def test_rejects_too_many_slides(self):
        with self.assertRaises(OutlineError):
            validate_outline(
                {
                    "presentation_title": "T",
                    "slides": [{"title": "S"}] * 51,
                }
            )

    def test_accepts_missing_optional_slide_fields(self):
        out = validate_outline(
            {"presentation_title": "T", "slides": [{"title": "S"}]}
        )
        self.assertEqual(out["slides"][0]["key_points"], [])
        self.assertEqual(out["slides"][0]["speaker_notes"], "")


class BuildDeckTests(unittest.TestCase):
    def test_unknown_template_rejected(self):
        with self.assertRaises(OutlineError):
            build_deck(validate_outline(sample_outline()), template="nope")

    def test_all_three_templates_build(self):
        for template in TEMPLATES:
            content = build_deck(validate_outline(sample_outline()), template=template)
            self.assertIsInstance(content, bytes)
            self.assertGreater(len(content), 0)
            # Round-trips through python-pptx without error.
            prs = reopen(content)
            self.assertEqual(len(prs.slides), 4)  # cover + 2 content + conclusion

    def test_english_and_chinese_conclusions(self):
        outline = validate_outline(sample_outline())
        zh = build_deck(outline, language="Chinese")
        en = build_deck(outline, language="English")
        self.assertIn("谢谢", _all_text(zh))
        self.assertIn("Thank You", _all_text(en))

    def test_produces_valid_pptx_archive(self):
        content = build_deck(validate_outline(sample_outline()))
        with zipfile.ZipFile(io.BytesIO(content)) as zf:
            names = zf.namelist()
            self.assertIn("[Content_Types].xml", names)
            self.assertIn("ppt/presentation.xml", names)
            # The archive is not truncated / corrupt.
            self.assertIsNone(zf.testzip())

    def test_speaker_notes_written(self):
        outline = validate_outline(sample_outline())
        content = build_deck(outline)
        prs = reopen(content)
        notes = [
            slide.notes_slide.notes_text_frame.text
            for slide in prs.slides
            if slide.has_notes_slide
        ]
        self.assertIn("Welcome everyone.", notes)

    def test_cjk_typeface_applied(self):
        content = build_deck(validate_outline(sample_outline()))
        prs = reopen(content)
        runs = []
        for slide in prs.slides:
            for shape in slide.shapes:
                if not shape.has_text_frame:
                    continue
                for paragraph in shape.text_frame.paragraphs:
                    runs.extend(paragraph.runs)
        self.assertGreater(len(runs), 0)
        for run in runs:
            rPr = run._r.get_or_add_rPr()
            self.assertIsNotNone(
                rPr.find(qn("a:ea")),
                "every run must carry an East-Asian typeface",
            )

    def test_long_text_and_special_chars(self):
        long_title = "A" * 200
        long_point = "B" * 300 + " — & <em>quotes</em> “中文” 测试"
        outline = validate_outline(
            {
                "presentation_title": long_title,
                "target_audience": "C" * 100,
                "slides": [
                    {"title": "D" * 120, "key_points": [long_point] * 10},
                ],
            }
        )
        content = build_deck(outline)
        self.assertIsInstance(content, bytes)
        self.assertGreater(len(content), 0)
        reopen(content)  # must not raise

    def test_response_payload(self):
        outline = validate_outline(sample_outline())
        data = build_deck_response(outline, "technology", "English")
        self.assertEqual(data["slide_count"], 4)
        self.assertEqual(data["mime_type"], "application/vnd.openxmlformats-officedocument.presentationml.presentation")
        self.assertEqual(data["size_bytes"], len(base64.b64decode(data["content_base64"])))
        self.assertIn("pptx", data["filename"])
        # The base64 payload is a valid archive on its own.
        decoded = base64.b64decode(data["content_base64"])
        reopen(decoded)

    def test_filename_slug(self):
        data = build_deck_response(
            validate_outline(sample_outline(presentation_title="你好, World! / 测试")),
            "academic",
            "Chinese",
        )
        self.assertTrue(data["filename"].endswith(".pptx"))
        self.assertNotRegex(data["filename"], r"[^A-Za-z0-9.\-]")


def _all_text(content):
    prs = reopen(content)
    parts = []
    for slide in prs.slides:
        for shape in slide.shapes:
            if shape.has_text_frame:
                parts.append(shape.text_frame.text)
    return "\n".join(parts)


if __name__ == "__main__":
    unittest.main()
