"""Tests for deterministic layout selection and rendered visual structure.

Layout selection must be a pure function of slide content (no LLM), so these
tests assert both the classification rules and the concrete shapes each layout
produces in the generated .pptx. Because the three templates are now three
*design systems* (not colour themes), the visual-structure tests also verify
that the designs render genuinely different compositions from identical input.

Run from anywhere with::

    python -m unittest discover -s executas/slidecraft-ai/tests -v
"""

import io
import os
import sys
import unittest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from pptx import Presentation  # noqa: E402
from pptx.enum.shapes import MSO_SHAPE  # noqa: E402

from deck_builder import TEMPLATES, build_deck, choose_layout, validate_outline  # noqa: E402


def slide(title, *points, notes=""):
    return {"title": title, "key_points": list(points), "speaker_notes": notes}


class ChooseLayoutTests(unittest.TestCase):
    def test_no_points_defaults_to_bullets(self):
        self.assertEqual(choose_layout(slide("Title only")), "bullets")

    def test_single_point_is_callout(self):
        self.assertEqual(choose_layout(slide("Key message", "One statement")), "callout")

    def test_numbered_points_are_process(self):
        self.assertEqual(
            choose_layout(slide("Steps", "1. First", "2. Second", "3. Third")),
            "process",
        )

    def test_step_phrase_is_process(self):
        self.assertEqual(
            choose_layout(slide("Steps", "Step 1 go", "Step 2 do", "Step 3 done")),
            "process",
        )

    def test_chinese_steps_are_process(self):
        self.assertEqual(
            choose_layout(slide("步骤", "第一步：开始", "第二步：执行", "第三步：完成")),
            "process",
        )

    def test_comparison_by_title(self):
        self.assertEqual(
            choose_layout(slide("Option A vs Option B", "left side", "right side")),
            "comparison",
        )

    def test_comparison_by_split_points(self):
        self.assertEqual(
            choose_layout(slide("Two options", "Fast | simple", "Slow | powerful")),
            "comparison",
        )

    def test_five_points_are_two_column(self):
        points = [f"point {i}" for i in range(6)]
        self.assertEqual(choose_layout(slide("Lots", *points)), "two_column")

    def test_numbered_five_points_stay_process(self):
        points = [f"{i}. step" for i in range(1, 6)]
        self.assertEqual(choose_layout(slide("Steps", *points)), "process")

    def test_short_lead_is_takeaway(self):
        self.assertEqual(
            choose_layout(
                slide(
                    "Summary",
                    "Keep it simple",
                    "this is a longer supporting point that explains the detail",
                    "another longer supporting point as well for good measure",
                )
            ),
            "takeaway",
        )

    def test_plain_two_points_default_to_bullets(self):
        self.assertEqual(choose_layout(slide("Two", "alpha", "beta")), "bullets")


class VisualStructureTests(unittest.TestCase):
    def _build(self, points, template="business_minimal", title="T"):
        outline = validate_outline(
            {
                "presentation_title": "Deck",
                "target_audience": "Audience",
                "slides": [{"title": title, "key_points": points, "speaker_notes": "note"}],
            }
        )
        content = build_deck(outline, template=template)
        prs = Presentation(io.BytesIO(content))
        return prs, prs.slides[1]  # content slide sits between cover and conclusion

    def _cover(self, template="business_minimal"):
        outline = validate_outline(
            {
                "presentation_title": "Deck",
                "target_audience": "Audience",
                "slides": [{"title": "T", "key_points": ["a"], "speaker_notes": ""}],
            }
        )
        prs = Presentation(io.BytesIO(build_deck(outline, template=template)))
        return prs.slides[0]

    def _conclusion(self, template="business_minimal"):
        outline = validate_outline(
            {
                "presentation_title": "Deck",
                "target_audience": "Audience",
                "slides": [{"title": "T", "key_points": ["a"], "speaker_notes": ""}],
            }
        )
        prs = Presentation(io.BytesIO(build_deck(outline, template=template)))
        return prs.slides[-1]

    @staticmethod
    def _texts(slide):
        out = []
        for shape in slide.shapes:
            if shape.has_text_frame:
                out.append(shape.text_frame.text)
        return out

    @staticmethod
    def _shapes_of_type(slide, shape_type):
        # All autoshapes report `shape_type` as AUTO_SHAPE; the specific
        # preset (oval, rounded rect, …) lives on `auto_shape_type`, which
        # raises on non-autoshape shapes such as text boxes.
        result = []
        for s in slide.shapes:
            try:
                if s.auto_shape_type == shape_type:
                    result.append(s)
            except ValueError:
                pass
        return result

    def test_content_slide_has_design_specific_section_label(self):
        labels = {
            "business_minimal": "SECTION 01",
            "technology": "01",
            "academic": "1.",
        }
        for template, label in labels.items():
            _, content = self._build(["a", "b"], template=template)
            joined = "\n".join(self._texts(content))
            self.assertIn(label, joined, template)

    def test_content_slide_has_footer_and_page_number(self):
        for template in TEMPLATES:
            _, content = self._build(["a", "b"], template=template)
            joined = "\n".join(self._texts(content))
            self.assertIn("2 / 3", joined)  # page number
            self.assertIn("Deck", joined)  # footer title

    def test_process_layout_renders_per_design(self):
        points = ["1. A", "2. B", "3. C"]
        # Business: numbered cards in a grid.
        _, b = self._build(points, template="business_minimal")
        self.assertGreaterEqual(len(self._shapes_of_type(b, MSO_SHAPE.ROUNDED_RECTANGLE)), 3)
        # Technology: numbered flow nodes (ovals).
        _, t = self._build(points, template="technology")
        ovals = self._shapes_of_type(t, MSO_SHAPE.OVAL)
        self.assertGreaterEqual(len(ovals), 3)
        chip_text = "\n".join(s.text_frame.text for s in ovals)
        self.assertIn("1", chip_text)
        self.assertIn("2", chip_text)
        self.assertIn("3", chip_text)
        # Academic: formal numbered list, no nodes.
        _, a = self._build(points, template="academic")
        self.assertEqual(len(self._shapes_of_type(a, MSO_SHAPE.OVAL)), 0)
        joined = "\n".join(self._texts(a))
        self.assertIn("1.  A", joined)
        self.assertIn("2.  B", joined)

    def test_comparison_layout_renders_per_design(self):
        points = ["left | first", "right | second"]
        # Business: rounded panels plus a "VS" oval badge.
        _, b = self._build(points, template="business_minimal", title="Compare")
        self.assertGreaterEqual(len(self._shapes_of_type(b, MSO_SHAPE.ROUNDED_RECTANGLE)), 2)
        self.assertTrue(
            any("VS" in s.text_frame.text for s in self._shapes_of_type(b, MSO_SHAPE.OVAL))
        )
        # Technology: square panels (rectangles) plus a "VS" oval badge.
        _, t = self._build(points, template="technology", title="Compare")
        self.assertTrue(
            any("VS" in s.text_frame.text for s in self._shapes_of_type(t, MSO_SHAPE.OVAL))
        )
        # Academic: text columns only — no cards, no badge.
        _, a = self._build(points, template="academic", title="Compare")
        self.assertEqual(len(self._shapes_of_type(a, MSO_SHAPE.ROUNDED_RECTANGLE)), 0)
        self.assertEqual(len(self._shapes_of_type(a, MSO_SHAPE.OVAL)), 0)
        joined = "\n".join(self._texts(a))
        self.assertIn("left", joined)
        self.assertIn("right", joined)

    def test_callout_layout_renders_per_design(self):
        # Business: a rounded KPI card.
        _, b = self._build(["A single highlighted statement"])
        self.assertGreaterEqual(len(self._shapes_of_type(b, MSO_SHAPE.ROUNDED_RECTANGLE)), 1)
        self.assertIn("A single highlighted statement", "\n".join(self._texts(b)))
        # Technology: oversized statement over a geometric circle.
        _, t = self._build(["A single highlighted statement"], template="technology")
        self.assertGreaterEqual(len(self._shapes_of_type(t, MSO_SHAPE.OVAL)), 1)
        self.assertIn("A single highlighted statement", "\n".join(self._texts(t)))
        # Academic: statistic callouts carry a figure caption.
        _, a = self._build(["42% growth"], template="academic")
        self.assertIn("Figure 1. Key statistic.", "\n".join(self._texts(a)))

    def test_two_column_layout_splits_points(self):
        points = [f"item {i}" for i in range(6)]
        for template in TEMPLATES:
            _, content = self._build(points, template=template)
            texts = "\n".join(self._texts(content))
            for i in range(6):
                self.assertIn(f"item {i}", texts)

    def test_takeaway_layout_highlights_lead(self):
        points = [
            "Keep it simple",
            "long supporting point number one",
            "long supporting point number two",
        ]
        for template in TEMPLATES:
            _, content = self._build(points, template=template)
            self.assertIn("Keep it simple", "\n".join(self._texts(content)))

    def test_all_layouts_render_across_templates(self):
        scenarios = {
            "bullets": ["a", "b"],
            "callout": ["single"],
            "process": ["1. a", "2. b", "3. c"],
            "comparison": ["left | one", "right | two"],
            "two_column": [f"p{i}" for i in range(6)],
            "takeaway": ["Lead", "longer detail one", "longer detail two"],
        }
        for template in TEMPLATES:
            for points in scenarios.values():
                _, content = self._build(points, template=template)
                self.assertGreater(len(content.shapes), 0)

    # ── Design-system distinctness (identical input, different composition) ──

    def test_covers_are_structurally_distinct(self):
        b = self._cover("business_minimal")
        t = self._cover("technology")
        a = self._cover("academic")
        # Business cover: a KPI card (rounded rectangle), no oval.
        self.assertGreaterEqual(len(self._shapes_of_type(b, MSO_SHAPE.ROUNDED_RECTANGLE)), 1)
        self.assertEqual(len(self._shapes_of_type(b, MSO_SHAPE.OVAL)), 0)
        # Technology cover: geometric circle(s), no rounded card.
        self.assertGreaterEqual(len(self._shapes_of_type(t, MSO_SHAPE.OVAL)), 1)
        self.assertEqual(len(self._shapes_of_type(t, MSO_SHAPE.ROUNDED_RECTANGLE)), 0)
        # Academic cover: pure typography — neither shape.
        self.assertEqual(len(self._shapes_of_type(a, MSO_SHAPE.OVAL)), 0)
        self.assertEqual(len(self._shapes_of_type(a, MSO_SHAPE.ROUNDED_RECTANGLE)), 0)

    def test_content_compositions_are_structurally_distinct(self):
        b = self._build(["alpha", "beta"], template="business_minimal")[1]
        t = self._build(["alpha", "beta"], template="technology")[1]
        a = self._build(["alpha", "beta"], template="academic")[1]
        # Business: bullets become numbered cards.
        self.assertGreaterEqual(len(self._shapes_of_type(b, MSO_SHAPE.ROUNDED_RECTANGLE)), 2)
        self.assertEqual(len(self._shapes_of_type(b, MSO_SHAPE.OVAL)), 0)
        # Technology: geometric decoration (oval), no cards.
        self.assertGreaterEqual(len(self._shapes_of_type(t, MSO_SHAPE.OVAL)), 1)
        self.assertEqual(len(self._shapes_of_type(t, MSO_SHAPE.ROUNDED_RECTANGLE)), 0)
        # Academic: dense typography, no cards, no ovals.
        self.assertEqual(len(self._shapes_of_type(a, MSO_SHAPE.OVAL)), 0)
        self.assertEqual(len(self._shapes_of_type(a, MSO_SHAPE.ROUNDED_RECTANGLE)), 0)

    def test_conclusions_are_structurally_distinct(self):
        b = self._conclusion("business_minimal")
        t = self._conclusion("technology")
        a = self._conclusion("academic")
        self.assertGreaterEqual(len(self._shapes_of_type(b, MSO_SHAPE.ROUNDED_RECTANGLE)), 1)
        self.assertEqual(len(self._shapes_of_type(b, MSO_SHAPE.OVAL)), 0)
        self.assertGreaterEqual(len(self._shapes_of_type(t, MSO_SHAPE.OVAL)), 1)
        self.assertEqual(len(self._shapes_of_type(t, MSO_SHAPE.ROUNDED_RECTANGLE)), 0)
        self.assertEqual(len(self._shapes_of_type(a, MSO_SHAPE.OVAL)), 0)
        self.assertEqual(len(self._shapes_of_type(a, MSO_SHAPE.ROUNDED_RECTANGLE)), 0)


if __name__ == "__main__":
    unittest.main()
