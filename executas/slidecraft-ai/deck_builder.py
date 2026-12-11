"""Deterministic PPTX deck builder for SlideCraft AI.

Builds a real, editable .pptx entirely in memory (no temp files) from a
validated outline, and returns the raw bytes. Kept separate from the stdio
plugin so the pure logic can be unit-tested without running the JSON-RPC loop.

Three genuinely distinct design systems are implemented — not three colour
themes. Each design has its own cover, content-frame and conclusion
composition, plus its own rendering of the six deterministic layouts:

* ``business``   — corporate consulting: white, structured grid, KPI cards,
  header/footer bands.
* ``technology`` — dark, immersive, oversized type, asymmetric geometry,
  flow diagrams, large metrics.
* ``academic``   — minimalist, formal serif typography, dense data layout,
  figure captions.

Layout *selection* remains a pure function of slide content (``choose_layout``)
— no model is consulted. Every rendered element is a native PowerPoint shape
or text box, so the whole deck stays editable. Speaker notes are preserved via
``slide.notes_slide``.
"""

from __future__ import annotations

import base64
import re
from io import BytesIO
from typing import Any, Dict, List, Tuple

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
        "design": "business",
        "background": RGBColor(0xFF, 0xFF, 0xFF),
        "title_color": RGBColor(0x1F, 0x3A, 0x5F),
        "body_color": RGBColor(0x33, 0x3A, 0x42),
        "muted_color": RGBColor(0x6B, 0x75, 0x82),
        "accent_color": RGBColor(0x2E, 0x74, 0xB5),
        "accent_2": RGBColor(0x1F, 0x3A, 0x5F),
        "surface_color": RGBColor(0xEA, 0xF2, 0xFA),
        "border_color": RGBColor(0xD9, 0xDE, 0xE5),
        "on_accent": RGBColor(0xFF, 0xFF, 0xFF),
        "accent_bar": True,
        "title_font": "Calibri",
        "body_font": "Calibri",
    },
    "technology": {
        "name": "Technology",
        "design": "technology",
        "background": RGBColor(0x0E, 0x1A, 0x26),
        "title_color": RGBColor(0xE8, 0xF1, 0xF8),
        "body_color": RGBColor(0xC7, 0xD3, 0xDE),
        "muted_color": RGBColor(0x8A, 0x9B, 0xAD),
        "accent_color": RGBColor(0x2F, 0xC7, 0xF7),
        "accent_2": RGBColor(0x5A, 0xD8, 0xFF),
        "surface_color": RGBColor(0x16, 0x28, 0x3A),
        "border_color": RGBColor(0x2A, 0x3A, 0x4A),
        "on_accent": RGBColor(0x0B, 0x1A, 0x24),
        "accent_bar": False,
        "title_font": "Segoe UI",
        "body_font": "Segoe UI",
    },
    "academic": {
        "name": "Academic",
        "design": "academic",
        "background": RGBColor(0xFF, 0xFF, 0xFF),
        "title_color": RGBColor(0x7A, 0x1F, 0x2B),
        "body_color": RGBColor(0x22, 0x22, 0x22),
        "muted_color": RGBColor(0x66, 0x66, 0x66),
        "accent_color": RGBColor(0x8C, 0x2B, 0x2B),
        "accent_2": RGBColor(0x7A, 0x1F, 0x2B),
        "surface_color": RGBColor(0xF6, 0xF0, 0xEE),
        "border_color": RGBColor(0xDD, 0xD5, 0xD2),
        "on_accent": RGBColor(0xFF, 0xFF, 0xFF),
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


# ── Layout selection (deterministic — no LLM) ───────────────────────

_STEP_RE = re.compile(
    r"^\s*(?:(?:step\s*\d+)|(?:第\s*[一二三四五六七八九十\d]+\s*[步部分])|(?:\d{1,2}\s*[.)、:：]))",
    re.IGNORECASE,
)

_COMPARISON_TITLE_RE = re.compile(
    r"\bvs\.?\b|\bversus\b|\bcompare\b|\bcomparison\b|对比|比较|比較|PK|孰优孰劣",
    re.IGNORECASE,
)

_COMPARISON_SPLIT_RE = re.compile(r"\s*[|｜]\s*|\s+vs\.?\s+", re.IGNORECASE)

_QUOTE_PREFIXES = ('"', "“", "‘", "『", "「")

_STAT_RE = re.compile(r"\d+\s*%|\b\d{1,3}(?:,\d{3})+\b|\b\d+\.\d+[xX%]?\b|\b\d+\s*[万亿百万]")


def choose_layout(slide: Dict[str, Any]) -> str:
    """Pick a layout for a slide from its content structure.

    Order of precedence (first match wins):
      1. ``callout``     — a single standalone point (quote/stat/message)
      2. ``process``     — ≥3 points, majority of which start with a step marker
      3. ``comparison``  — exactly 2 points and a "vs"-style title or split points
      4. ``two_column``  — ≥5 points with no stronger signal
      5. ``takeaway``    — a short lead point followed by longer supporting points
      6. ``bullets``     — default
    """
    points = [p for p in slide.get("key_points", []) if str(p).strip()]
    title = _text(slide.get("title"))
    n = len(points)

    if n == 0:
        return "bullets"
    if n == 1:
        return "callout"
    if n >= 3 and _is_process(points):
        return "process"
    if n == 2 and (_is_comparison_title(title) or _is_comparison_points(points)):
        return "comparison"
    if n >= 5:
        return "two_column"
    if n >= 2 and _is_takeaway(points):
        return "takeaway"
    return "bullets"


def _is_process(points: List[str]) -> bool:
    matches = sum(1 for p in points if _STEP_RE.match(p))
    return matches >= (len(points) + 1) // 2  # majority


def _is_comparison_title(title: str) -> bool:
    return bool(_COMPARISON_TITLE_RE.search(title))


def _is_comparison_points(points: List[str]) -> bool:
    if len(points) != 2:
        return False
    return all(_COMPARISON_SPLIT_RE.search(p) for p in points)


def _is_takeaway(points: List[str]) -> bool:
    lead = points[0]
    if len(lead) > 60 or _STEP_RE.match(lead):
        return False
    return all(len(p) > len(lead) for p in points[1:])


def _step_parts(text: str, index: int) -> Tuple[int, str]:
    """Split a step point into (display number, step text)."""
    m = re.match(r"^\s*(\d{1,2})\s*[.)、:：]\s*(.*)$", text)
    if m:
        return int(m.group(1)), m.group(2).strip()
    m = re.match(r"^\s*(?:step)\s*(\d+)[\s:：.、-]*(.*)$", text, re.IGNORECASE)
    if m:
        return int(m.group(1)), m.group(2).strip()
    m = re.match(r"^\s*第\s*[一二三四五六七八九十\d]+\s*[步部分][\s:：.、-]*(.*)$", text)
    if m:
        return index + 1, m.group(1).strip()
    return index + 1, text.strip()


def _callout_kind(text: str) -> str:
    if text.lstrip()[:1] in _QUOTE_PREFIXES:
        return "quote"
    if _STAT_RE.search(text):
        return "stat"
    return "message"


def _split_comparison_point(point: str) -> Tuple[str, str]:
    m = _COMPARISON_SPLIT_RE.search(point)
    if m:
        return point[: m.start()].strip(), point[m.end():].strip()
    return point.strip(), ""


# ── Font-size heuristics (overflow mitigation) ──────────────────────


def _size_by_length(text: str, levels: List[Tuple[int, float]]) -> float:
    n = len(text)
    for limit, pt in levels:
        if n <= limit:
            return pt
    return levels[-1][1]


_BUSINESS_TITLE = [(18, 38.0), (32, 32.0), (48, 28.0), (72, 24.0), (120, 20.0), (10**9, 18.0)]
_TECH_TITLE = [(16, 46.0), (28, 40.0), (44, 34.0), (64, 30.0), (10**9, 26.0)]
_ACADEMIC_TITLE = [(24, 30.0), (44, 26.0), (72, 22.0), (10**9, 20.0)]
_BUSINESS_COVER_TITLE = [(20, 46.0), (36, 40.0), (60, 34.0), (90, 28.0), (10**9, 24.0)]
_TECH_COVER_TITLE = [(16, 60.0), (30, 52.0), (50, 44.0), (80, 36.0), (10**9, 30.0)]
_ACADEMIC_COVER_TITLE = [(24, 36.0), (44, 32.0), (72, 28.0), (10**9, 24.0)]


def _bullet_size(points: List[str], width_in: float) -> float:
    longest = max((len(p) for p in points), default=0)
    count = len(points)
    size = 20.0 if width_in >= 10.0 else 16.0
    if count > 5 or longest > 90:
        size -= 2.0
    if count > 8 or longest > 160:
        size -= 2.0
    if longest > 260:
        size -= 2.0
    return max(size, 12.0)


def _callout_size(text: str) -> float:
    return _size_by_length(text, [(30, 32.0), (60, 28.0), (100, 24.0), (160, 20.0), (10**9, 17.0)])


def _card_text_size(text: str) -> float:
    return _size_by_length(text, [(40, 18.0), (90, 16.0), (140, 14.0), (10**9, 13.0)])


# ── Deck assembly ───────────────────────────────────────────────────


def build_deck(
    outline: Dict[str, Any], template: str = "business_minimal", language: str = "English"
) -> bytes:
    """Build a .pptx deck for a validated outline and return its bytes."""
    if template not in TEMPLATES:
        raise OutlineError(f"unknown template: {template}")
    cfg = TEMPLATES[template]
    design = cfg["design"]

    prs = Presentation()
    prs.slide_width = SLIDE_WIDTH
    prs.slide_height = SLIDE_HEIGHT
    blank = prs.slide_layouts[6]  # "Blank" layout in the default template

    deck_title = outline["presentation_title"]
    total_pages = len(outline["slides"]) + 2  # cover + content + conclusion

    _add_cover(prs, blank, outline, cfg, language, design)
    for index, slide_data in enumerate(outline["slides"]):
        _add_content(
            prs, blank, slide_data, index + 2, total_pages, index + 1, deck_title, cfg, language, design
        )
    _add_conclusion(prs, blank, outline, total_pages, cfg, language, design)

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


def _truncate(text: str, n: int) -> str:
    text = text.strip()
    if len(text) <= n:
        return text
    return text[: n - 1].rstrip() + "…"


def _rect(left: float, top: float, width: float, height: float) -> Dict[str, float]:
    return {"left": left, "top": top, "width": width, "height": height}


# ── Rendering primitives ────────────────────────────────────────────


def _set_background(slide, cfg: Dict[str, Any]) -> None:
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = cfg["background"]


def _add_rect(
    slide,
    left,
    top,
    width,
    height,
    fill_color,
    line_color=None,
    rounded: bool = False,
    radius: float = 0.08,
):
    shape_type = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    shape = slide.shapes.add_shape(shape_type, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_color
    if line_color is None:
        shape.line.fill.background()
    else:
        shape.line.color.rgb = line_color
        shape.line.width = Pt(0.75)
    shape.shadow.inherit = False
    if rounded:
        try:
            shape.adjustments[0] = radius
        except Exception:  # noqa: BLE001 - best-effort corner rounding
            pass
    return shape


def _add_oval(slide, left, top, width, height, fill_color):
    shape = slide.shapes.add_shape(MSO_SHAPE.OVAL, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_color
    shape.line.fill.background()
    shape.shadow.inherit = False
    return shape


def _add_accent_bar(slide, cfg: Dict[str, Any]) -> None:
    _add_rect(slide, 0, 0, Inches(0.18), SLIDE_HEIGHT, cfg["accent_color"])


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


def _add_text(
    slide,
    left,
    top,
    width,
    height,
    text,
    latin,
    size,
    bold,
    color,
    align=None,
    anchor=None,
):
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


def _shape_text(shape, text, latin, size, bold, color, align=PP_ALIGN.CENTER):
    tf = shape.text_frame
    tf.word_wrap = False
    tf.margin_left = Pt(2)
    tf.margin_right = Pt(2)
    tf.margin_top = Pt(0)
    tf.margin_bottom = Pt(0)
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    paragraph = tf.paragraphs[0]
    paragraph.alignment = align
    run = paragraph.add_run()
    run.text = text
    _set_font(run, latin, size, bold, color)
    return tf


def _add_list(
    slide,
    points: List[str],
    rect: Dict[str, float],
    cfg: Dict[str, Any],
    *,
    marker: str = "•  ",
    marker_color=None,
    body_color=None,
    size=None,
    space_after: float = 8.0,
    numbered: bool = False,
    start: int = 1,
):
    if not points:
        return None
    box = slide.shapes.add_textbox(
        Inches(rect["left"]), Inches(rect["top"]), Inches(rect["width"]), Inches(rect["height"])
    )
    tf = box.text_frame
    tf.word_wrap = True
    if size is None:
        size = _bullet_size(points, rect["width"])
    marker_color = marker_color or cfg["accent_color"]
    body_color = body_color or cfg["body_color"]
    for i, point in enumerate(points):
        paragraph = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        paragraph.space_after = Pt(space_after)
        prefix = f"{start + i}.  " if numbered else marker
        r1 = paragraph.add_run()
        r1.text = prefix
        _set_font(r1, cfg["body_font"], size, False, marker_color)
        r2 = paragraph.add_run()
        r2.text = point
        _set_font(r2, cfg["body_font"], size, False, body_color)
    return tf


def _add_square_markers(
    slide, points: List[str], rect: Dict[str, float], cfg: Dict[str, Any]
) -> None:
    """Technology-style bullet list: accent square marker before each point."""
    if not points:
        return
    size = _bullet_size(points, rect["width"])
    spacing = max(0.5, size / 72.0 * 1.5 + 0.22)
    y = rect["top"]
    for point in points:
        _add_rect(
            slide,
            Inches(rect["left"]),
            Inches(y + 0.06),
            Inches(0.14),
            Inches(0.14),
            cfg["accent_color"],
        )
        _add_text(
            slide,
            Inches(rect["left"] + 0.34),
            Inches(y),
            Inches(rect["width"] - 0.34),
            Inches(spacing),
            point,
            cfg["body_font"],
            size,
            False,
            cfg["body_color"],
            anchor=MSO_ANCHOR.TOP,
        )
        y += spacing


# ── BUSINESS PROFESSIONAL ───────────────────────────────────────────


def _cover_business(prs, blank, outline, cfg, language) -> None:
    slide = prs.slides.add_slide(blank)
    _set_background(slide, cfg)
    _add_accent_bar(slide, cfg)
    # Full-width top strip (professional header).
    _add_rect(slide, 0, 0, SLIDE_WIDTH, Inches(0.07), cfg["accent_color"])

    audience = outline["target_audience"]
    if audience:
        _add_text(
            slide,
            Inches(1.1),
            Inches(0.45),
            Inches(8.0),
            Inches(0.35),
            audience.upper() if language != "Chinese" else audience,
            cfg["body_font"],
            13,
            True,
            cfg["accent_color"],
        )

    title = outline["presentation_title"]
    _add_text(
        slide,
        Inches(1.1),
        Inches(1.9),
        Inches(8.4),
        Inches(2.0),
        title,
        cfg["title_font"],
        _size_by_length(title, _BUSINESS_COVER_TITLE),
        True,
        cfg["title_color"],
        anchor=MSO_ANCHOR.TOP,
    )
    _add_rect(slide, Inches(1.1), Inches(4.0), Inches(2.2), Inches(0.06), cfg["accent_color"])

    # KPI card on the right.
    card_x, card_y, card_w, card_h = 10.1, 2.0, 2.5, 1.7
    _add_rect(
        slide,
        Inches(card_x),
        Inches(card_y),
        Inches(card_w),
        Inches(card_h),
        cfg["surface_color"],
        line_color=cfg["border_color"],
        rounded=True,
        radius=0.12,
    )
    _add_text(
        slide,
        Inches(card_x),
        Inches(card_y + 0.25),
        Inches(card_w),
        Inches(0.8),
        str(len(outline["slides"])),
        cfg["title_font"],
        40,
        True,
        cfg["accent_color"],
        align=PP_ALIGN.CENTER,
    )
    label = "页" if language == "Chinese" else "SLIDES"
    _add_text(
        slide,
        Inches(card_x),
        Inches(card_y + 1.15),
        Inches(card_w),
        Inches(0.35),
        label,
        cfg["body_font"],
        12,
        True,
        cfg["muted_color"],
        align=PP_ALIGN.CENTER,
    )

    _business_footer(slide, None, None, outline["presentation_title"], cfg)


def _business_header(slide, slide_data, ordinal, cfg, language) -> Dict[str, float]:
    _add_rect(slide, 0, 0, SLIDE_WIDTH, Inches(0.07), cfg["accent_color"])
    label = f"第 {ordinal} 部分" if language == "Chinese" else f"Section {ordinal:02d}"
    _add_text(
        slide,
        Inches(0.7),
        Inches(0.28),
        Inches(6.0),
        Inches(0.3),
        label.upper() if language != "Chinese" else label,
        cfg["body_font"],
        11,
        True,
        cfg["accent_color"],
    )
    _add_text(
        slide,
        Inches(0.7),
        Inches(0.6),
        Inches(11.93),
        Inches(0.8),
        slide_data["title"],
        cfg["title_font"],
        _size_by_length(slide_data["title"], _BUSINESS_TITLE),
        True,
        cfg["title_color"],
        anchor=MSO_ANCHOR.TOP,
    )
    _add_rect(slide, Inches(0.7), Inches(1.52), Inches(11.93), Inches(0.02), cfg["border_color"])
    return _rect(0.7, 1.75, 11.93, 4.8)


def _business_footer(slide, page, total, deck_title, cfg) -> None:
    _add_rect(
        slide,
        Inches(0.18),
        Inches(6.7),
        Inches(13.153),
        Inches(0.5),
        cfg["surface_color"],
    )
    _add_rect(slide, Inches(0.55), Inches(6.87), Inches(0.16), Inches(0.16), cfg["accent_color"])
    _add_text(
        slide,
        Inches(0.85),
        Inches(6.82),
        Inches(8.0),
        Inches(0.3),
        _truncate(deck_title, 44),
        cfg["body_font"],
        9,
        False,
        cfg["muted_color"],
    )
    if page is not None:
        _add_text(
            slide,
            Inches(11.0),
            Inches(6.82),
            Inches(1.73),
            Inches(0.3),
            f"{page} / {total}",
            cfg["body_font"],
            10,
            True,
            cfg["accent_color"],
            align=PP_ALIGN.RIGHT,
        )


def _business_card(slide, x, y, w, h, number, text, cfg) -> None:
    _add_rect(
        slide,
        Inches(x),
        Inches(y),
        Inches(w),
        Inches(h),
        cfg["surface_color"],
        line_color=cfg["border_color"],
        rounded=True,
        radius=0.12,
    )
    chip = _add_rect(
        slide,
        Inches(x + 0.22),
        Inches(y + h / 2.0 - 0.17),
        Inches(0.34),
        Inches(0.34),
        cfg["accent_color"],
    )
    _shape_text(chip, str(number), cfg["body_font"], 13, True, cfg["on_accent"])
    _add_text(
        slide,
        Inches(x + 0.72),
        Inches(y + 0.08),
        Inches(w - 0.92),
        Inches(h - 0.16),
        text,
        cfg["body_font"],
        _card_text_size(text),
        False,
        cfg["body_color"],
        anchor=MSO_ANCHOR.MIDDLE,
    )


def _business_card_stack(slide, points, x, top, width, height, start, cfg) -> None:
    n = len(points)
    if n == 0:
        return
    gap = 0.16
    card_h = min(1.0, (height - gap * (n - 1)) / n)
    y = top
    for i, point in enumerate(points):
        _business_card(slide, x, y, width, card_h, start + i, point, cfg)
        y += card_h + gap


def _business_bullets(slide, sd, cfg, rect) -> None:
    points = sd["key_points"]
    if not points:
        return
    _business_card_stack(slide, points, rect["left"], rect["top"], rect["width"], rect["height"], 1, cfg)


def _business_two_column(slide, sd, cfg, rect) -> None:
    points = sd["key_points"]
    mid = (len(points) + 1) // 2
    col_w = (rect["width"] - 0.3) / 2.0
    _business_card_stack(slide, points[:mid], rect["left"], rect["top"], col_w, rect["height"], 1, cfg)
    _business_card_stack(slide, points[mid:], rect["left"] + col_w + 0.3, rect["top"], col_w, rect["height"], mid + 1, cfg)


def _business_process(slide, sd, cfg, rect) -> None:
    points = sd["key_points"]
    n = len(points)
    gap = 0.22
    card_w = (rect["width"] - gap * (n - 1)) / n
    chip_y = rect["top"] + 0.14
    chip_d = 0.34
    if n > 1:
        _add_rect(
            slide,
            Inches(rect["left"] + chip_d / 2.0),
            Inches(chip_y + chip_d / 2.0 - 0.012),
            Inches(rect["width"] - chip_d),
            Inches(0.024),
            cfg["accent_color"],
        )
    for i, point in enumerate(points):
        number, text = _step_parts(point, i)
        x = rect["left"] + i * (card_w + gap)
        _add_rect(
            slide,
            Inches(x),
            Inches(rect["top"] + 0.48),
            Inches(card_w),
            Inches(rect["height"] - 0.48),
            cfg["surface_color"],
            line_color=cfg["border_color"],
            rounded=True,
            radius=0.1,
        )
        chip = _add_rect(
            slide,
            Inches(x + card_w / 2.0 - chip_d / 2.0),
            Inches(chip_y),
            Inches(chip_d),
            Inches(chip_d),
            cfg["accent_color"],
        )
        _shape_text(chip, str(number), cfg["body_font"], 13, True, cfg["on_accent"])
        _add_text(
            slide,
            Inches(x + 0.15),
            Inches(rect["top"] + 0.58),
            Inches(card_w - 0.3),
            Inches(rect["height"] - 0.72),
            text,
            cfg["body_font"],
            _card_text_size(text),
            False,
            cfg["body_color"],
            align=PP_ALIGN.CENTER,
            anchor=MSO_ANCHOR.TOP,
        )


def _business_comparison(slide, sd, cfg, rect) -> None:
    points = sd["key_points"]
    col_w = (rect["width"] - 1.0) / 2.0
    gap = 1.0
    for c, point in enumerate(points):
        heading, detail = _split_comparison_point(point)
        x = rect["left"] + c * (col_w + gap)
        _add_rect(
            slide,
            Inches(x),
            Inches(rect["top"]),
            Inches(col_w),
            Inches(rect["height"]),
            cfg["surface_color"],
            line_color=cfg["border_color"],
            rounded=True,
            radius=0.1,
        )
        _add_rect(slide, Inches(x), Inches(rect["top"]), Inches(0.12), Inches(rect["height"]), cfg["accent_color"])
        _add_text(
            slide,
            Inches(x + 0.35),
            Inches(rect["top"] + 0.3),
            Inches(col_w - 0.6),
            Inches(0.6),
            heading,
            cfg["title_font"],
            22,
            True,
            cfg["title_color"],
        )
        if detail:
            _add_text(
                slide,
                Inches(x + 0.35),
                Inches(rect["top"] + 1.1),
                Inches(col_w - 0.6),
                Inches(rect["height"] - 1.4),
                detail,
                cfg["body_font"],
                16,
                False,
                cfg["body_color"],
            )
    badge_d = 0.6
    badge = _add_oval(
        slide,
        Inches(rect["left"] + col_w + (gap - badge_d) / 2.0),
        Inches(rect["top"] + rect["height"] / 2.0 - badge_d / 2.0),
        Inches(badge_d),
        Inches(badge_d),
        cfg["accent_color"],
    )
    _shape_text(badge, "VS", cfg["body_font"], 14, True, cfg["on_accent"])


def _business_takeaway(slide, sd, cfg, rect) -> None:
    points = sd["key_points"]
    lead, rest = points[0], points[1:]
    band_h = 1.05
    _add_rect(
        slide,
        Inches(rect["left"]),
        Inches(rect["top"]),
        Inches(rect["width"]),
        Inches(band_h),
        cfg["surface_color"],
        line_color=cfg["accent_color"],
        rounded=True,
        radius=0.1,
    )
    _add_rect(slide, Inches(rect["left"]), Inches(rect["top"]), Inches(0.12), Inches(band_h), cfg["accent_color"])
    _add_text(
        slide,
        Inches(rect["left"] + 0.45),
        Inches(rect["top"] + 0.12),
        Inches(rect["width"] - 0.6),
        Inches(band_h - 0.24),
        lead,
        cfg["title_font"],
        _callout_size(lead),
        True,
        cfg["title_color"],
        anchor=MSO_ANCHOR.MIDDLE,
    )
    _add_list(
        slide,
        rest,
        _rect(rect["left"], rect["top"] + band_h + 0.35, rect["width"], rect["height"] - band_h - 0.35),
        cfg,
    )


def _business_callout(slide, sd, cfg, rect) -> None:
    point = sd["key_points"][0]
    _add_rect(
        slide,
        Inches(rect["left"] + 1.0),
        Inches(rect["top"] + 0.5),
        Inches(rect["width"] - 2.0),
        Inches(rect["height"] - 1.0),
        cfg["surface_color"],
        line_color=cfg["accent_color"],
        rounded=True,
        radius=0.1,
    )
    _add_rect(
        slide,
        Inches(rect["left"] + 1.0),
        Inches(rect["top"] + 0.5),
        Inches(0.12),
        Inches(rect["height"] - 1.0),
        cfg["accent_color"],
    )
    _add_text(
        slide,
        Inches(rect["left"] + 1.5),
        Inches(rect["top"] + 0.9),
        Inches(rect["width"] - 3.0),
        Inches(rect["height"] - 1.8),
        point,
        cfg["title_font"],
        _callout_size(point),
        True,
        cfg["accent_color"],
        align=PP_ALIGN.CENTER,
        anchor=MSO_ANCHOR.MIDDLE,
    )


_BUSINESS_LAYOUTS = {
    "bullets": _business_bullets,
    "two_column": _business_two_column,
    "process": _business_process,
    "comparison": _business_comparison,
    "takeaway": _business_takeaway,
    "callout": _business_callout,
}


def _content_business(slide, slide_data, page, total, ordinal, deck_title, cfg, language) -> None:
    rect = _business_header(slide, slide_data, ordinal, cfg, language)
    _BUSINESS_LAYOUTS[choose_layout(slide_data)](slide, slide_data, cfg, rect)
    _business_footer(slide, page, total, deck_title, cfg)


def _conclusion_business(prs, blank, outline, page, cfg, language) -> None:
    slide = prs.slides.add_slide(blank)
    _set_background(slide, cfg)
    _add_accent_bar(slide, cfg)
    _add_rect(slide, 0, 0, SLIDE_WIDTH, Inches(0.07), cfg["accent_color"])
    heading = "谢谢" if language == "Chinese" else "Thank You"
    card_w, card_h = 7.0, 2.2
    _add_rect(
        slide,
        Inches((13.333 - card_w) / 2.0),
        Inches(2.5),
        Inches(card_w),
        Inches(card_h),
        cfg["surface_color"],
        line_color=cfg["accent_color"],
        rounded=True,
        radius=0.14,
    )
    _add_text(
        slide,
        Inches((13.333 - card_w) / 2.0),
        Inches(2.6),
        Inches(card_w),
        Inches(1.0),
        heading,
        cfg["title_font"],
        40,
        True,
        cfg["title_color"],
        align=PP_ALIGN.CENTER,
    )
    _add_text(
        slide,
        Inches((13.333 - card_w) / 2.0),
        Inches(3.7),
        Inches(card_w),
        Inches(0.6),
        outline["presentation_title"],
        cfg["body_font"],
        15,
        False,
        cfg["muted_color"],
        align=PP_ALIGN.CENTER,
    )
    _business_footer(slide, page, page, outline["presentation_title"], cfg)


# ── MODERN TECHNOLOGY ───────────────────────────────────────────────


def _cover_technology(prs, blank, outline, cfg, language) -> None:
    slide = prs.slides.add_slide(blank)
    _set_background(slide, cfg)
    # Decorative geometric circle (top-right, partially off-canvas).
    _add_oval(slide, Inches(10.4), Inches(-1.2), Inches(3.6), Inches(3.6), cfg["surface_color"])
    _add_rect(slide, Inches(0.9), Inches(0.7), Inches(0.5), Inches(0.5), cfg["accent_color"])

    audience = outline["target_audience"]
    if audience:
        _add_text(
            slide,
            Inches(0.95),
            Inches(1.5),
            Inches(9.0),
            Inches(0.35),
            audience.upper() if language != "Chinese" else audience,
            cfg["body_font"],
            13,
            True,
            cfg["accent_color"],
        )

    title = outline["presentation_title"]
    _add_text(
        slide,
        Inches(0.9),
        Inches(2.0),
        Inches(10.5),
        Inches(2.2),
        title,
        cfg["title_font"],
        _size_by_length(title, _TECH_COVER_TITLE),
        True,
        cfg["title_color"],
        anchor=MSO_ANCHOR.TOP,
    )
    _add_rect(slide, Inches(0.95), Inches(4.4), Inches(1.4), Inches(0.06), cfg["accent_color"])

    # Large highlighted metric (slide count) bottom-left.
    _add_text(
        slide,
        Inches(0.9),
        Inches(5.4),
        Inches(3.0),
        Inches(1.2),
        f"{len(outline['slides']):02d}",
        cfg["title_font"],
        54,
        True,
        cfg["accent_color"],
    )
    _add_text(
        slide,
        Inches(0.95),
        Inches(6.55),
        Inches(3.0),
        Inches(0.35),
        "页" if language == "Chinese" else "SLIDES",
        cfg["body_font"],
        11,
        True,
        cfg["muted_color"],
    )
    _technology_footer(slide, None, None, outline["presentation_title"], cfg)


def _technology_header(slide, slide_data, ordinal, cfg, language) -> Dict[str, float]:
    _add_oval(slide, Inches(11.6), Inches(-1.0), Inches(2.6), Inches(2.6), cfg["surface_color"])
    _add_text(
        slide,
        Inches(0.55),
        Inches(0.42),
        Inches(2.0),
        Inches(0.8),
        f"{ordinal:02d}",
        cfg["title_font"],
        40,
        True,
        cfg["accent_color"],
    )
    _add_rect(slide, Inches(0.58), Inches(1.35), Inches(0.9), Inches(0.06), cfg["accent_color"])
    _add_text(
        slide,
        Inches(0.55),
        Inches(1.55),
        Inches(11.4),
        Inches(1.1),
        slide_data["title"],
        cfg["title_font"],
        _size_by_length(slide_data["title"], _TECH_TITLE),
        True,
        cfg["title_color"],
        anchor=MSO_ANCHOR.TOP,
    )
    _add_rect(slide, Inches(0.5), Inches(2.9), Inches(0.03), Inches(3.6), cfg["accent_color"])
    return _rect(0.95, 2.95, 11.6, 3.5)


def _technology_footer(slide, page, total, deck_title, cfg) -> None:
    _add_text(
        slide,
        Inches(0.95),
        Inches(7.12),
        Inches(8.0),
        Inches(0.28),
        _truncate(deck_title, 40),
        cfg["body_font"],
        8,
        False,
        cfg["muted_color"],
    )
    _add_rect(slide, Inches(12.45), Inches(7.08), Inches(0.18), Inches(0.18), cfg["accent_color"])
    if page is not None:
        _add_text(
            slide,
            Inches(11.3),
            Inches(7.05),
            Inches(1.1),
            Inches(0.3),
            f"{page} / {total}",
            cfg["body_font"],
            10,
            True,
            cfg["accent_color"],
            align=PP_ALIGN.RIGHT,
        )


def _technology_bullets(slide, sd, cfg, rect) -> None:
    _add_square_markers(slide, sd["key_points"], rect, cfg)


def _technology_two_column(slide, sd, cfg, rect) -> None:
    points = sd["key_points"]
    mid = (len(points) + 1) // 2
    col_w = (rect["width"] - 0.4) / 2.0
    _add_rect(
        slide,
        Inches(rect["left"] + col_w + 0.2 - 0.015),
        Inches(rect["top"]),
        Inches(0.03),
        Inches(rect["height"]),
        cfg["border_color"],
    )
    _add_square_markers(slide, points[:mid], _rect(rect["left"], rect["top"], col_w, rect["height"]), cfg)
    _add_square_markers(
        slide, points[mid:], _rect(rect["left"] + col_w + 0.4, rect["top"], col_w, rect["height"]), cfg
    )


def _technology_process(slide, sd, cfg, rect) -> None:
    points = sd["key_points"]
    n = len(points)
    node_d = 0.5
    top = rect["top"] + 0.15
    gap = 0.5
    total_w = n * node_d + (n - 1) * gap
    x0 = rect["left"] + (rect["width"] - total_w) / 2.0
    if n > 1:
        _add_rect(
            slide,
            Inches(x0 + node_d / 2.0),
            Inches(top + node_d / 2.0 - 0.015),
            Inches(total_w - node_d),
            Inches(0.03),
            cfg["accent_color"],
        )
    for i, point in enumerate(points):
        number, text = _step_parts(point, i)
        x = x0 + i * (node_d + gap)
        node = _add_oval(
            slide,
            Inches(x),
            Inches(top),
            Inches(node_d),
            Inches(node_d),
            cfg["accent_color"],
        )
        _shape_text(node, str(number), cfg["body_font"], 15, True, cfg["on_accent"])
        _add_text(
            slide,
            Inches(x - 0.25),
            Inches(top + node_d + 0.15),
            Inches(node_d + 0.5),
            Inches(rect["height"] - node_d - 0.3),
            text,
            cfg["body_font"],
            _card_text_size(text),
            False,
            cfg["body_color"],
            align=PP_ALIGN.CENTER,
            anchor=MSO_ANCHOR.TOP,
        )


def _technology_comparison(slide, sd, cfg, rect) -> None:
    points = sd["key_points"]
    col_w = (rect["width"] - 1.2) / 2.0
    gap = 1.2
    offsets = (0.0, 0.4)  # asymmetric: right panel sits lower
    for c, point in enumerate(points):
        heading, detail = _split_comparison_point(point)
        x = rect["left"] + c * (col_w + gap)
        top = rect["top"] + offsets[c]
        _add_rect(
            slide,
            Inches(x),
            Inches(top),
            Inches(col_w),
            Inches(rect["height"] - offsets[c]),
            cfg["surface_color"],
            line_color=cfg["accent_color"],
        )
        _add_text(
            slide,
            Inches(x + 0.3),
            Inches(top + 0.25),
            Inches(col_w - 0.6),
            Inches(0.6),
            heading,
            cfg["title_font"],
            22,
            True,
            cfg["accent_color"],
        )
        if detail:
            _add_text(
                slide,
                Inches(x + 0.3),
                Inches(top + 1.0),
                Inches(col_w - 0.6),
                Inches(rect["height"] - offsets[c] - 1.2),
                detail,
                cfg["body_font"],
                15,
                False,
                cfg["body_color"],
            )
    badge_d = 0.66
    badge = _add_oval(
        slide,
        Inches(rect["left"] + col_w + (gap - badge_d) / 2.0),
        Inches(rect["top"] + rect["height"] / 2.0 - badge_d / 2.0),
        Inches(badge_d),
        Inches(badge_d),
        cfg["accent_color"],
    )
    _shape_text(badge, "VS", cfg["body_font"], 14, True, cfg["on_accent"])


def _technology_takeaway(slide, sd, cfg, rect) -> None:
    points = sd["key_points"]
    lead, rest = points[0], points[1:]
    _add_oval(slide, Inches(rect["left"] - 0.7), Inches(rect["top"] + rect["height"] - 2.2), Inches(2.0), Inches(2.0), cfg["surface_color"])
    _add_text(
        slide,
        Inches(rect["left"]),
        Inches(rect["top"]),
        Inches(rect["width"]),
        Inches(1.2),
        lead,
        cfg["title_font"],
        _callout_size(lead) + 4.0,
        True,
        cfg["accent_color"],
        anchor=MSO_ANCHOR.TOP,
    )
    _add_rect(slide, Inches(rect["left"]), Inches(rect["top"] + 1.35), Inches(1.2), Inches(0.05), cfg["accent_color"])
    _add_square_markers(
        slide, rest, _rect(rect["left"], rect["top"] + 1.6, rect["width"], rect["height"] - 1.6), cfg
    )


def _technology_callout(slide, sd, cfg, rect) -> None:
    point = sd["key_points"][0]
    _add_oval(slide, Inches(rect["left"] + rect["width"] / 2.0 - 1.4), Inches(rect["top"] + rect["height"] / 2.0 - 1.4), Inches(2.8), Inches(2.8), cfg["surface_color"])
    _add_text(
        slide,
        Inches(rect["left"] + 0.5),
        Inches(rect["top"] + rect["height"] / 2.0 - 0.9),
        Inches(rect["width"] - 1.0),
        Inches(1.8),
        point,
        cfg["title_font"],
        _callout_size(point) + 8.0,
        True,
        cfg["accent_color"],
        align=PP_ALIGN.CENTER,
        anchor=MSO_ANCHOR.MIDDLE,
    )


_TECH_LAYOUTS = {
    "bullets": _technology_bullets,
    "two_column": _technology_two_column,
    "process": _technology_process,
    "comparison": _technology_comparison,
    "takeaway": _technology_takeaway,
    "callout": _technology_callout,
}


def _content_technology(slide, slide_data, page, total, ordinal, deck_title, cfg, language) -> None:
    rect = _technology_header(slide, slide_data, ordinal, cfg, language)
    _TECH_LAYOUTS[choose_layout(slide_data)](slide, slide_data, cfg, rect)
    _technology_footer(slide, page, total, deck_title, cfg)


def _conclusion_technology(prs, blank, outline, page, cfg, language) -> None:
    slide = prs.slides.add_slide(blank)
    _set_background(slide, cfg)
    _add_oval(slide, Inches(10.0), Inches(-1.6), Inches(4.4), Inches(4.4), cfg["surface_color"])
    _add_rect(slide, Inches(0.9), Inches(0.8), Inches(0.5), Inches(0.5), cfg["accent_color"])
    heading = "谢谢" if language == "Chinese" else "Thank You"
    _add_text(
        slide,
        Inches(0.9),
        Inches(2.5),
        Inches(11.0),
        Inches(1.6),
        heading.upper() if language != "Chinese" else heading,
        cfg["title_font"],
        60,
        True,
        cfg["title_color"],
        anchor=MSO_ANCHOR.TOP,
    )
    _add_rect(slide, Inches(0.95), Inches(4.25), Inches(2.0), Inches(0.06), cfg["accent_color"])
    _add_text(
        slide,
        Inches(0.95),
        Inches(4.55),
        Inches(10.0),
        Inches(0.6),
        outline["presentation_title"],
        cfg["body_font"],
        16,
        False,
        cfg["muted_color"],
    )
    _technology_footer(slide, page, page, outline["presentation_title"], cfg)


# ── ACADEMIC RESEARCH ───────────────────────────────────────────────


def _cover_academic(prs, blank, outline, cfg, language) -> None:
    slide = prs.slides.add_slide(blank)
    _set_background(slide, cfg)
    label = "研究报告" if language == "Chinese" else "RESEARCH PRESENTATION"
    _add_text(
        slide,
        Inches(1.5),
        Inches(1.4),
        Inches(10.33),
        Inches(0.4),
        label,
        cfg["body_font"],
        13,
        True,
        cfg["accent_color"],
        align=PP_ALIGN.CENTER,
    )
    title = outline["presentation_title"]
    _add_text(
        slide,
        Inches(1.0),
        Inches(2.0),
        Inches(11.33),
        Inches(1.6),
        title,
        cfg["title_font"],
        _size_by_length(title, _ACADEMIC_COVER_TITLE),
        True,
        cfg["title_color"],
        align=PP_ALIGN.CENTER,
        anchor=MSO_ANCHOR.TOP,
    )
    _add_rect(slide, Inches((13.333 - 2.4) / 2.0), Inches(3.85), Inches(2.4), Inches(0.02), cfg["accent_color"])
    if outline["target_audience"]:
        _add_text(
            slide,
            Inches(1.5),
            Inches(4.1),
            Inches(10.33),
            Inches(0.5),
            outline["target_audience"],
            cfg["body_font"],
            15,
            False,
            cfg["muted_color"],
            align=PP_ALIGN.CENTER,
        )
    _add_text(
        slide,
        Inches(1.5),
        Inches(6.6),
        Inches(10.33),
        Inches(0.4),
        "SlideCraft AI",
        cfg["body_font"],
        11,
        False,
        cfg["muted_color"],
        align=PP_ALIGN.CENTER,
    )


def _academic_header(slide, slide_data, ordinal, deck_title, cfg, language) -> Dict[str, float]:
    _add_text(
        slide,
        Inches(0.9),
        Inches(0.2),
        Inches(8.0),
        Inches(0.3),
        _truncate(deck_title, 52),
        cfg["body_font"],
        8,
        False,
        cfg["muted_color"],
    )
    _add_rect(slide, Inches(0.9), Inches(0.5), Inches(11.53), Inches(0.015), cfg["border_color"])
    _add_text(
        slide,
        Inches(0.9),
        Inches(0.62),
        Inches(1.0),
        Inches(0.35),
        f"{ordinal}.",
        cfg["title_font"],
        12,
        True,
        cfg["accent_color"],
    )
    _add_text(
        slide,
        Inches(0.9),
        Inches(0.98),
        Inches(11.53),
        Inches(0.7),
        slide_data["title"],
        cfg["title_font"],
        _size_by_length(slide_data["title"], _ACADEMIC_TITLE),
        True,
        cfg["title_color"],
        anchor=MSO_ANCHOR.TOP,
    )
    _add_rect(slide, Inches(0.9), Inches(1.78), Inches(11.53), Inches(0.015), cfg["border_color"])
    return _rect(0.9, 1.95, 11.53, 4.55)


def _academic_footer(slide, page, total, deck_title, cfg) -> None:
    _add_rect(slide, Inches(0.9), Inches(6.8), Inches(11.53), Inches(0.015), cfg["border_color"])
    _add_text(
        slide,
        Inches(0.9),
        Inches(6.86),
        Inches(8.0),
        Inches(0.28),
        _truncate(deck_title, 52),
        cfg["body_font"],
        8,
        False,
        cfg["muted_color"],
    )
    if page is not None:
        _add_text(
            slide,
            Inches(11.5),
            Inches(6.86),
            Inches(1.1),
            Inches(0.28),
            f"{page} / {total}",
            cfg["body_font"],
            8,
            False,
            cfg["muted_color"],
            align=PP_ALIGN.RIGHT,
        )


def _academic_bullets(slide, sd, cfg, rect) -> None:
    _add_list(
        slide,
        sd["key_points"],
        rect,
        cfg,
        marker="•  ",
        size=_bullet_size(sd["key_points"], rect["width"]) - 2.0,
        space_after=12.0,
    )


def _academic_two_column(slide, sd, cfg, rect) -> None:
    points = sd["key_points"]
    mid = (len(points) + 1) // 2
    col_w = (rect["width"] - 0.4) / 2.0
    _add_rect(
        slide,
        Inches(rect["left"] + col_w + 0.2 - 0.01),
        Inches(rect["top"]),
        Inches(0.02),
        Inches(rect["height"]),
        cfg["border_color"],
    )
    _add_list(slide, points[:mid], _rect(rect["left"], rect["top"], col_w, rect["height"]), cfg, size=_bullet_size(points[:mid], col_w) - 2.0)
    _add_list(slide, points[mid:], _rect(rect["left"] + col_w + 0.4, rect["top"], col_w, rect["height"]), cfg, size=_bullet_size(points[mid:], col_w) - 2.0)


def _academic_process(slide, sd, cfg, rect) -> None:
    points = sd["key_points"]
    texts = [_step_parts(p, i)[1] for i, p in enumerate(points)]
    _add_rect(slide, Inches(rect["left"]), Inches(rect["top"]), Inches(0.03), Inches(rect["height"]), cfg["accent_color"])
    _add_list(
        slide,
        texts,
        _rect(rect["left"] + 0.35, rect["top"] + 0.1, rect["width"] - 0.35, rect["height"] - 0.1),
        cfg,
        numbered=True,
        marker_color=cfg["accent_color"],
        size=17.0,
        space_after=16.0,
    )


def _academic_comparison(slide, sd, cfg, rect) -> None:
    points = sd["key_points"]
    col_w = (rect["width"] - 0.4) / 2.0
    _add_rect(
        slide,
        Inches(rect["left"] + col_w + 0.2 - 0.01),
        Inches(rect["top"]),
        Inches(0.02),
        Inches(rect["height"]),
        cfg["border_color"],
    )
    for c, point in enumerate(points):
        heading, detail = _split_comparison_point(point)
        x = rect["left"] + c * (col_w + 0.4)
        _add_text(
            slide,
            Inches(x),
            Inches(rect["top"]),
            Inches(col_w),
            Inches(0.5),
            heading,
            cfg["title_font"],
            18,
            True,
            cfg["title_color"],
        )
        if detail:
            _add_text(
                slide,
                Inches(x),
                Inches(rect["top"] + 0.55),
                Inches(col_w),
                Inches(rect["height"] - 0.55),
                detail,
                cfg["body_font"],
                14,
                False,
                cfg["body_color"],
            )


def _academic_takeaway(slide, sd, cfg, rect) -> None:
    points = sd["key_points"]
    lead, rest = points[0], points[1:]
    box_h = 1.05
    _add_rect(
        slide,
        Inches(rect["left"]),
        Inches(rect["top"]),
        Inches(rect["width"]),
        Inches(box_h),
        cfg["surface_color"],
        line_color=cfg["border_color"],
    )
    _add_text(
        slide,
        Inches(rect["left"] + 0.3),
        Inches(rect["top"] + 0.08),
        Inches(rect["width"] - 0.6),
        Inches(0.25),
        "KEY FINDINGS" if True else "",
        cfg["body_font"],
        9,
        True,
        cfg["accent_color"],
    )
    _add_text(
        slide,
        Inches(rect["left"] + 0.3),
        Inches(rect["top"] + 0.32),
        Inches(rect["width"] - 0.6),
        Inches(box_h - 0.4),
        lead,
        cfg["title_font"],
        17,
        True,
        cfg["title_color"],
        anchor=MSO_ANCHOR.MIDDLE,
    )
    _add_list(
        slide,
        rest,
        _rect(rect["left"], rect["top"] + box_h + 0.3, rect["width"], rect["height"] - box_h - 0.3),
        cfg,
        size=_bullet_size(rest, rect["width"]) - 2.0,
    )


def _academic_callout(slide, sd, cfg, rect) -> None:
    point = sd["key_points"][0]
    kind = _callout_kind(point)
    _add_rect(
        slide,
        Inches(rect["left"] + 1.2),
        Inches(rect["top"] + 0.3),
        Inches(rect["width"] - 2.4),
        Inches(rect["height"] - 1.0),
        cfg["surface_color"],
        line_color=cfg["border_color"],
    )
    _add_rect(
        slide,
        Inches(rect["left"] + 1.2),
        Inches(rect["top"] + 0.3),
        Inches(0.06),
        Inches(rect["height"] - 1.0),
        cfg["accent_color"],
    )
    if kind == "stat":
        latin, bold, color = cfg["title_font"], True, cfg["accent_color"]
    elif kind == "quote":
        latin, bold, color = cfg["body_font"], False, cfg["body_color"]
    else:
        latin, bold, color = cfg["title_font"], True, cfg["title_color"]
    _add_text(
        slide,
        Inches(rect["left"] + 1.7),
        Inches(rect["top"] + 0.55),
        Inches(rect["width"] - 3.4),
        Inches(rect["height"] - 1.5),
        point,
        latin,
        _callout_size(point),
        bold,
        color,
        align=PP_ALIGN.CENTER,
        anchor=MSO_ANCHOR.MIDDLE,
    )
    if kind == "stat":
        _add_text(
            slide,
            Inches(rect["left"] + 1.2),
            Inches(rect["top"] + rect["height"] - 0.55),
            Inches(rect["width"] - 2.4),
            Inches(0.3),
            "Figure 1. Key statistic.",
            cfg["body_font"],
            10,
            False,
            cfg["muted_color"],
        )


_ACADEMIC_LAYOUTS = {
    "bullets": _academic_bullets,
    "two_column": _academic_two_column,
    "process": _academic_process,
    "comparison": _academic_comparison,
    "takeaway": _academic_takeaway,
    "callout": _academic_callout,
}


def _content_academic(slide, slide_data, page, total, ordinal, deck_title, cfg, language) -> None:
    rect = _academic_header(slide, slide_data, ordinal, deck_title, cfg, language)
    _ACADEMIC_LAYOUTS[choose_layout(slide_data)](slide, slide_data, cfg, rect)
    _academic_footer(slide, page, total, deck_title, cfg)


def _conclusion_academic(prs, blank, outline, page, cfg, language) -> None:
    slide = prs.slides.add_slide(blank)
    _set_background(slide, cfg)
    heading = "谢谢" if language == "Chinese" else "Thank You"
    _add_text(
        slide,
        Inches(1.0),
        Inches(2.6),
        Inches(11.33),
        Inches(1.0),
        heading,
        cfg["title_font"],
        36,
        True,
        cfg["title_color"],
        align=PP_ALIGN.CENTER,
        anchor=MSO_ANCHOR.MIDDLE,
    )
    _add_rect(slide, Inches((13.333 - 2.0) / 2.0), Inches(3.85), Inches(2.0), Inches(0.02), cfg["accent_color"])
    _add_text(
        slide,
        Inches(1.0),
        Inches(4.15),
        Inches(11.33),
        Inches(0.6),
        outline["presentation_title"],
        cfg["body_font"],
        15,
        False,
        cfg["muted_color"],
        align=PP_ALIGN.CENTER,
    )
    _add_text(
        slide,
        Inches(1.0),
        Inches(5.6),
        Inches(11.33),
        Inches(0.4),
        "SlideCraft AI",
        cfg["body_font"],
        11,
        False,
        cfg["muted_color"],
        align=PP_ALIGN.CENTER,
    )
    _academic_footer(slide, page, page, outline["presentation_title"], cfg)


# ── Design dispatch ─────────────────────────────────────────────────


_COVERS = {
    "business": _cover_business,
    "technology": _cover_technology,
    "academic": _cover_academic,
}
_CONTENT = {
    "business": _content_business,
    "technology": _content_technology,
    "academic": _content_academic,
}
_CONCLUSIONS = {
    "business": _conclusion_business,
    "technology": _conclusion_technology,
    "academic": _conclusion_academic,
}


def _add_cover(prs, blank, outline, cfg, language, design) -> None:
    _COVERS[design](prs, blank, outline, cfg, language)


def _add_content(prs, blank, slide_data, page, total, ordinal, deck_title, cfg, language, design) -> None:
    slide = prs.slides.add_slide(blank)
    _set_background(slide, cfg)
    if cfg["accent_bar"]:
        _add_accent_bar(slide, cfg)
    _CONTENT[design](slide, slide_data, page, total, ordinal, deck_title, cfg, language)
    if slide_data["speaker_notes"]:
        slide.notes_slide.notes_text_frame.text = slide_data["speaker_notes"]


def _add_conclusion(prs, blank, outline, page, cfg, language, design) -> None:
    _CONCLUSIONS[design](prs, blank, outline, page, cfg, language)
