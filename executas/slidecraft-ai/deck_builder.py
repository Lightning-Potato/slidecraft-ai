"""Deterministic PPTX deck builder for SlideCraft AI.

Builds a real, editable .pptx entirely in memory (no temp files) from a
validated outline, and returns the raw bytes. Kept separate from the stdio
plugin so the pure logic can be unit-tested without running the JSON-RPC loop.

Speaker notes: python-pptx supports them via ``slide.notes_slide`` (available
since 0.6.x), so each slide's ``speaker_notes`` is written to the deck's notes
pane.
"""

from __future__ import annotations

import base64
import re
from io import BytesIO
from typing import Any, Dict, List

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

PPTX_MIME = (
    "application/vnd.openxmlformats-officedocument.presentationml.presentation"
)

# 16:9 widescreen slide dimensions.
SLIDE_WIDTH = Inches(13.333)
SLIDE_HEIGHT = Inches(7.5)

# Sensible bounds so a malformed outline fails fast instead of building a
# broken deck.
MAX_SLIDES = 50
MAX_POINTS_PER_SLIDE = 12
MAX_TITLE_LEN = 300
MAX_POINT_LEN = 600
MAX_NOTES_LEN = 8000

# East-Asian typeface applied alongside the Latin one. A single name must
# work across the most common desktop systems; "Microsoft YaHei" is the
# standard on Windows and PowerPoint substitutes a system CJK font elsewhere.
EA_FONT = "Microsoft YaHei"

TEMPLATES: Dict[str, Dict[str, Any]] = {
    "business_minimal": {
        "name": "Business Minimal",
        "background": RGBColor(0xFF, 0xFF, 0xFF),
        "title_color": RGBColor(0x1F, 0x3A, 0x5F),
        "body_color": RGBColor(0x33, 0x3A, 0x42),
        "muted_color": RGBColor(0x6B, 0x75, 0x82),
        "accent_color": RGBColor(0x2E, 0x74, 0xB5),
        "accent_bar": True,
        "title_font": "Calibri",
        "body_font": "Calibri",
    },
    "technology": {
        "name": "Technology",
        "background": RGBColor(0x0E, 0x1A, 0x26),
        "title_color": RGBColor(0xE8, 0xF1, 0xF8),
        "body_color": RGBColor(0xC7, 0xD3, 0xDE),
        "muted_color": RGBColor(0x8A, 0x9B, 0xAD),
        "accent_color": RGBColor(0x2F, 0xC7, 0xF7),
        "accent_bar": True,
        "title_font": "Segoe UI",
        "body_font": "Segoe UI",
    },
    "academic": {
        "name": "Academic",
        "background": RGBColor(0xFF, 0xFF, 0xFF),
        "title_color": RGBColor(0x7A, 0x1F, 0x2B),
        "body_color": RGBColor(0x22, 0x22, 0x22),
        "muted_color": RGBColor(0x66, 0x66, 0x66),
        "accent_color": RGBColor(0x8C, 0x2B, 0x2B),
        "accent_bar": False,
        "title_font": "Georgia",
        "body_font": "Calibri",
    },
}


class OutlineError(ValueError):
    """Raised when an outline is missing or malformed."""


def _text(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, bool):
        return "true" if value else "false"
    if isinstance(value, str):
        return value.strip()
    return str(value)


def validate_outline(raw: Any) -> Dict[str, Any]:
    """Validate and normalize an outline, raising OutlineError on bad input."""
    if not isinstance(raw, dict):
        raise OutlineError("outline must be an object")

    title = _text(raw.get("presentation_title"))
    if not title:
        raise OutlineError("presentation_title must be a non-empty string")
    if len(title) > MAX_TITLE_LEN:
        raise OutlineError(f"presentation_title exceeds {MAX_TITLE_LEN} characters")

    audience = _text(raw.get("target_audience"))

    slides_raw = raw.get("slides")
    if not isinstance(slides_raw, list) or not slides_raw:
        raise OutlineError("slides must be a non-empty array")
    if len(slides_raw) > MAX_SLIDES:
        raise OutlineError(f"slides exceeds {MAX_SLIDES} entries")

    slides: List[Dict[str, Any]] = []
    for index, slide in enumerate(slides_raw):
        if not isinstance(slide, dict):
            raise OutlineError(f"slides[{index}] must be an object")
        slide_title = _text(slide.get("title"))
        if not slide_title:
            raise OutlineError(f"slides[{index}].title must be a non-empty string")
        if len(slide_title) > MAX_TITLE_LEN:
            raise OutlineError(f"slides[{index}].title exceeds {MAX_TITLE_LEN} characters")

        points = slide.get("key_points")
        if not isinstance(points, list):
            points = []
        points = [p for p in (_text(p) for p in points) if p]
        if len(points) > MAX_POINTS_PER_SLIDE:
            raise OutlineError(
                f"slides[{index}].key_points exceeds {MAX_POINTS_PER_SLIDE} entries"
            )
        for point in points:
            if len(point) > MAX_POINT_LEN:
                raise OutlineError(
                    f"slides[{index}].key_points contains an entry over "
                    f"{MAX_POINT_LEN} characters"
                )

        notes = _text(slide.get("speaker_notes"))
        if len(notes) > MAX_NOTES_LEN:
            raise OutlineError(
                f"slides[{index}].speaker_notes exceeds {MAX_NOTES_LEN} characters"
            )

        slides.append(
            {"title": slide_title, "key_points": points, "speaker_notes": notes}
        )

    return {
        "presentation_title": title,
        "target_audience": audience,
        "slides": slides,
    }


def build_deck(
    outline: Dict[str, Any], template: str = "business_minimal", language: str = "English"
) -> bytes:
    """Build a .pptx deck for a validated outline and return its bytes."""
    if template not in TEMPLATES:
        raise OutlineError(f"unknown template: {template}")
    cfg = TEMPLATES[template]

    prs = Presentation()
    prs.slide_width = SLIDE_WIDTH
    prs.slide_height = SLIDE_HEIGHT
    blank = prs.slide_layouts[6]  # "Blank" layout in the default template

    total_pages = len(outline["slides"]) + 2  # cover + content + conclusion
    _add_cover(prs, blank, outline, cfg)
    for index, slide_data in enumerate(outline["slides"]):
        _add_content(prs, blank, slide_data, index + 2, total_pages, cfg)
    _add_conclusion(prs, blank, outline, total_pages, cfg, language)

    buffer = BytesIO()
    prs.save(buffer)
    return buffer.getvalue()


def build_deck_response(
    outline: Dict[str, Any], template: str, language: str
) -> Dict[str, Any]:
    """Build a deck and return the executa-ready ``data`` payload."""
    content = build_deck(outline, template, language)
    return {
        "filename": _filename(outline["presentation_title"]),
        "mime_type": PPTX_MIME,
        "content_base64": base64.b64encode(content).decode("ascii"),
        "size_bytes": len(content),
        "slide_count": len(outline["slides"]) + 2,
    }


def _filename(title: str) -> str:
    slug = re.sub(r"[^A-Za-z0-9]+", "-", title).strip("-")
    slug = slug[:60].rstrip("-")
    return f"{slug or 'slidecraft-ai-presentation'}.pptx"


# ── Rendering helpers ────────────────────────────────────────────────


def _set_background(slide, cfg: Dict[str, Any]) -> None:
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = cfg["background"]


def _add_accent_bar(slide, cfg: Dict[str, Any]) -> None:
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(0.18), SLIDE_HEIGHT)
    bar.fill.solid()
    bar.fill.fore_color.rgb = cfg["accent_color"]
    bar.line.fill.background()
    bar.shadow.inherit = False


def _set_font(run, latin: str, size: float, bold: bool, color: RGBColor) -> None:
    font = run.font
    font.name = latin
    font.size = Pt(size)
    font.bold = bold
    font.color.rgb = color
    _set_ea_typeface(run)


def _set_ea_typeface(run) -> None:
    """Apply the CJK typeface to a run so Chinese text renders correctly.

    python-pptx only exposes the Latin typeface; the East-Asian typeface is an
    ``a:ea`` element that must be appended to the run properties. This is a
    well-known gap, addressed via the underlying lxml element, and degrades
    gracefully (Latin font still set) if the internals ever change.
    """
    try:
        rPr = run._r.get_or_add_rPr()
        for existing in rPr.findall(qn("a:ea")):
            rPr.remove(existing)
        ea = rPr.makeelement(qn("a:ea"), {"typeface": EA_FONT})
        latin = rPr.find(qn("a:latin"))
        if latin is not None:
            latin.addnext(ea)
        else:
            rPr.append(ea)
    except Exception:  # noqa: BLE001 - best-effort; the Latin font is already set
        pass


def _add_text(slide, left, top, width, height, text, latin, size, bold, color, align=None, anchor=None):
    box = slide.shapes.add_textbox(left, top, width, height)
    tf = box.text_frame
    tf.word_wrap = True
    if anchor is not None:
        tf.vertical_anchor = anchor
    paragraph = tf.paragraphs[0]
    if align is not None:
        paragraph.alignment = align
    run = paragraph.add_run()
    run.text = text
    _set_font(run, latin, size, bold, color)
    return tf


def _title_size(text: str) -> float:
    length = len(text)
    if length <= 24:
        return 40.0
    if length <= 40:
        return 34.0
    if length <= 60:
        return 30.0
    if length <= 80:
        return 26.0
    return 22.0


def _body_size(points: List[str]) -> float:
    longest = max((len(p) for p in points), default=0)
    count = len(points)
    if count <= 4 and longest <= 60:
        return 22.0
    if count <= 6 and longest <= 90:
        return 20.0
    if count <= 8 and longest <= 120:
        return 18.0
    return 16.0


def _add_page_number(slide, page: int, total: int, cfg: Dict[str, Any]) -> None:
    _add_text(
        slide,
        Inches(11.6),
        Inches(7.0),
        Inches(1.5),
        Inches(0.4),
        f"{page} / {total}",
        cfg["body_font"],
        10,
        False,
        cfg["muted_color"],
        align=PP_ALIGN.RIGHT,
    )


# ── Slide builders ───────────────────────────────────────────────────


def _add_cover(prs, blank, outline: Dict[str, Any], cfg: Dict[str, Any]) -> None:
    slide = prs.slides.add_slide(blank)
    _set_background(slide, cfg)
    if cfg["accent_bar"]:
        _add_accent_bar(slide, cfg)

    title = outline["presentation_title"]
    _add_text(
        slide,
        Inches(1.0),
        Inches(2.7),
        Inches(11.3),
        Inches(1.8),
        title,
        cfg["title_font"],
        _title_size(title),
        True,
        cfg["title_color"],
        align=PP_ALIGN.CENTER,
        anchor=MSO_ANCHOR.MIDDLE,
    )

    if outline["target_audience"]:
        _add_text(
            slide,
            Inches(1.0),
            Inches(4.6),
            Inches(11.3),
            Inches(0.8),
            outline["target_audience"],
            cfg["body_font"],
            18,
            False,
            cfg["muted_color"],
            align=PP_ALIGN.CENTER,
        )


def _add_content(
    prs, blank, slide_data: Dict[str, Any], page: int, total: int, cfg: Dict[str, Any]
) -> None:
    slide = prs.slides.add_slide(blank)
    _set_background(slide, cfg)
    if cfg["accent_bar"]:
        _add_accent_bar(slide, cfg)

    title = slide_data["title"]
    _add_text(
        slide,
        Inches(0.8),
        Inches(0.45),
        Inches(11.7),
        Inches(1.3),
        title,
        cfg["title_font"],
        _title_size(title),
        True,
        cfg["title_color"],
    )

    points = slide_data["key_points"]
    if points:
        box = slide.shapes.add_textbox(Inches(0.8), Inches(1.9), Inches(11.7), Inches(4.7))
        tf = box.text_frame
        tf.word_wrap = True
        size = _body_size(points)
        for i, point in enumerate(points):
            paragraph = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            paragraph.space_after = Pt(10)
            run = paragraph.add_run()
            run.text = "•  " + point
            _set_font(run, cfg["body_font"], size, False, cfg["body_color"])

    _add_page_number(slide, page, total, cfg)

    if slide_data["speaker_notes"]:
        slide.notes_slide.notes_text_frame.text = slide_data["speaker_notes"]


def _add_conclusion(
    prs,
    blank,
    outline: Dict[str, Any],
    page: int,
    cfg: Dict[str, Any],
    language: str,
) -> None:
    slide = prs.slides.add_slide(blank)
    _set_background(slide, cfg)
    if cfg["accent_bar"]:
        _add_accent_bar(slide, cfg)

    heading = "谢谢" if language == "Chinese" else "Thank You"
    _add_text(
        slide,
        Inches(1.0),
        Inches(2.9),
        Inches(11.3),
        Inches(1.2),
        heading,
        cfg["title_font"],
        40,
        True,
        cfg["title_color"],
        align=PP_ALIGN.CENTER,
        anchor=MSO_ANCHOR.MIDDLE,
    )

    _add_text(
        slide,
        Inches(1.0),
        Inches(4.3),
        Inches(11.3),
        Inches(0.8),
        outline["presentation_title"],
        cfg["body_font"],
        18,
        False,
        cfg["muted_color"],
        align=PP_ALIGN.CENTER,
    )

    _add_page_number(slide, page, page, cfg)
