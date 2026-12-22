# NOTE: Static reference example migrated from the original LLM原理版 replication deck.
# Treat this as a structural and choreography reference only.
#!/usr/bin/env python3
"""
Build `LLM原理版_动效复刻.pptx` cleanly from scratch using python-pptx + lxml
with assets extracted from `LLM原理版.html` and native OpenXML animations.

Usage:
    python build_deck.py [--audit] [--out PATH]
"""

from __future__ import annotations

import argparse
from dataclasses import dataclass
import json
from pathlib import Path
import sys
import zipfile

from lxml import etree
from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

from extract_assets import ASSETS_DIR, extract_all
from ooxml_anim import (
    NS_A,
    NS_P,
    SlideTimeline,
    Wave,
    a_el,
    a_sub,
    apply_needle_gradient,
    set_run_font,
    set_shape_fill_alpha,
    set_slide_size_16x9,
)

# Color Palette (Solid equivalents blended onto #F5F2E9)
BG_CREAM = RGBColor(0xF5, 0xF2, 0xE9)
INK = RGBColor(0x13, 0x2B, 0x49)
MUTED = RGBColor(0x62, 0x70, 0x80)
MUTED_MATRIX = RGBColor(0x8B, 0x99, 0xAA)
DIVIDER = RGBColor(0xD2, 0xD7, 0xDD)
BLUE = RGBColor(0x24, 0x59, 0xD3)
PALE_BLUE = RGBColor(0xE8, 0xEE, 0xFB)
HUGE_FN_BG = RGBColor(0xED, 0xF1, 0xFA)
ORANGE = RGBColor(0xD8, 0x5A, 0x2A)
PALE_ORANGE = RGBColor(0xF9, 0xE7, 0xDC)
PEACH_PILL = RGBColor(0xF6, 0xE7, 0xDD)
PEACH_BORDER = RGBColor(0xDC, 0xBA, 0x9F)

ARC_BORDER = RGBColor(0xE4, 0xE6, 0xE3)
ORBIT_BORDER = RGBColor(0xB7, 0xC9, 0xD7)
ROUTE_GRAY = RGBColor(0xB5, 0xC4, 0xD7)
BOX_FILL = RGBColor(0xF9, 0xF7, 0xF2)
NODE_FILL = RGBColor(0xFA, 0xF9, 0xF5)
CARD_FILL = RGBColor(0xFA, 0xF8, 0xF3)
DIAL_CARD_FILL = RGBColor(0xFB, 0xFA, 0xF6)
DIAL_FACE_FILL = RGBColor(0xEC, 0xF1, 0xFC)
DIAL_CARD_BORDER = RGBColor(0xB8, 0xC6, 0xD8)

BORDER_BLUE_LIGHT = RGBColor(0xAE, 0xBE, 0xD8)
BORDER_BLUE_TOKEN = RGBColor(0xA9, 0xBE, 0xE9)
BORDER_BLUE_MID = RGBColor(0x9C, 0xB3, 0xDB)
BORDER_BLUE_SIMPLE = RGBColor(0x9B, 0xB4, 0xE5)
BORDER_ORANGE_MID = RGBColor(0xDF, 0x9E, 0x7D)
BORDER_IMAGE_MODEL = RGBColor(0xD2, 0xB2, 0x9A)
BORDER_BRIDGE = RGBColor(0xBD, 0xCB, 0xDC)
BORDER_BRACKET = RGBColor(0xD0, 0xD7, 0xE5)

CELL_BLUE_BG = RGBColor(0xD6, 0xE2, 0xFA)
CELL_ORANGE_BG = RGBColor(0xF3, 0xDF, 0xD3)
TRACK_BG = RGBColor(0xDC, 0xE2, 0xEB)
BAR_CLEAR = RGBColor(0x93, 0xA7, 0xC9)
BAR_OTHER = RGBColor(0xB9, 0xC3, 0xD3)
BAR_NEUTRAL = RGBColor(0x8D, 0xA4, 0xBF)
Q_PLACEHOLDER = RGBColor(0xAF, 0xBB, 0xCC)

DEFAULT_OUT = Path(__file__).resolve().parent.parent / "LLM原理版_动效复刻.pptx"
STAGE_W_IN = 13.333333333333334
STAGE_H_IN = 7.5


def ensure_assets() -> dict[str, Path]:
    needed = [
        "hero_machine.png",
        "chat_strip_1.png",
        "chat_strip_2.png",
        "chat_strip_3.png",
        "console_art.png",
        "model_node.png",
        "generated_calligraphy.png",
        "checkerboard_bg.png",
    ]
    if not all((ASSETS_DIR / n).exists() for n in needed):
        extract_all()
    return {n: ASSETS_DIR / n for n in needed}


def add_rect(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    fill_rgb: RGBColor | None = None,
    border_rgb: RGBColor | None = None,
    border_pt: float = 1.0,
    shape_type=MSO_SHAPE.RECTANGLE,
    adj: float | None = None,
    no_shadow: bool = False,
):
    shp = slide.shapes.add_shape(
        shape_type, Inches(left), Inches(top), Inches(width), Inches(height)
    )
    if no_shadow:
        shp.shadow.inherit = False
    if adj is not None and len(shp.adjustments) > 0:
        shp.adjustments[0] = adj
    if fill_rgb is not None:
        shp.fill.solid()
        shp.fill.fore_color.rgb = fill_rgb
    else:
        shp.fill.background()
    if border_rgb is not None:
        shp.line.color.rgb = border_rgb
        shp.line.width = Pt(border_pt)
    else:
        shp.line.fill.background()
    return shp


def add_text_runs(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    paragraphs: list[dict],
    word_wrap: bool = True,
    v_anchor: MSO_ANCHOR = MSO_ANCHOR.TOP,
    margins: tuple[float, float, float, float] = (0.02, 0.02, 0.0, 0.0),
):
    """Add textbox with explicit run formatting (all runs >= 12pt + Microsoft YaHei EA)."""
    tb = slide.shapes.add_textbox(
        Inches(left), Inches(top), Inches(width), Inches(height)
    )
    tf = tb.text_frame
    tf.word_wrap = word_wrap
    tf.vertical_anchor = v_anchor
    tf.margin_left = Inches(margins[0])
    tf.margin_right = Inches(margins[1])
    tf.margin_top = Inches(margins[2])
    tf.margin_bottom = Inches(margins[3])

    for p_idx, p_spec in enumerate(paragraphs):
        p = tf.paragraphs[0] if p_idx == 0 else tf.add_paragraph()
        p.alignment = p_spec.get("align", PP_ALIGN.LEFT)
        if "line_spacing" in p_spec:
            p.line_spacing = p_spec["line_spacing"]
        if "space_after" in p_spec:
            p.space_after = Pt(p_spec["space_after"])
        for r_spec in p_spec["runs"]:
            r = p.add_run()
            r.text = r_spec["text"]
            set_run_font(
                r,
                latin_font=r_spec.get("font", "Segoe UI"),
                size_pt=r_spec["size"],
                color_rgb=r_spec.get("color", INK),
                bold=r_spec.get("bold", False),
                underline=r_spec.get("underline", False),
                baseline=r_spec.get("baseline"),
            )
    return tb


def set_shape_text(
    shp,
    paragraphs: list[dict],
    v_anchor: MSO_ANCHOR = MSO_ANCHOR.MIDDLE,
    word_wrap: bool = True,
    margins: tuple[float, float, float, float] = (0.04, 0.04, 0.02, 0.02),
):
    tf = shp.text_frame
    tf.word_wrap = word_wrap
    tf.vertical_anchor = v_anchor
    tf.margin_left = Inches(margins[0])
    tf.margin_right = Inches(margins[1])
    tf.margin_top = Inches(margins[2])
    tf.margin_bottom = Inches(margins[3])
    for p_idx, p_spec in enumerate(paragraphs):
        p = tf.paragraphs[0] if p_idx == 0 else tf.add_paragraph()
        p.alignment = p_spec.get("align", PP_ALIGN.CENTER)
        if "line_spacing" in p_spec:
            p.line_spacing = p_spec["line_spacing"]
        if "space_after" in p_spec:
            p.space_after = Pt(p_spec["space_after"])
        for r_spec in p_spec["runs"]:
            r = p.add_run()
            r.text = r_spec["text"]
            set_run_font(
                r,
                latin_font=r_spec.get("font", "Segoe UI"),
                size_pt=r_spec["size"],
                color_rgb=r_spec.get("color", INK),
                bold=r_spec.get("bold", False),
                underline=r_spec.get("underline", False),
                baseline=r_spec.get("baseline"),
            )
    return shp


def add_pill_shape(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    text: str,
    fill_rgb: RGBColor = NODE_FILL,
    border_rgb: RGBColor = BORDER_BLUE_LIGHT,
    text_rgb: RGBColor = INK,
    font_size: float = 14.0,
    bold: bool = True,
    border_pt: float = 1.0,
    adj: float = 0.5,
):
    shp = add_rect(
        slide,
        left,
        top,
        width,
        height,
        fill_rgb=fill_rgb,
        border_rgb=border_rgb,
        border_pt=border_pt,
        shape_type=MSO_SHAPE.ROUNDED_RECTANGLE,
        adj=adj,
    )
    set_shape_text(
        shp,
        [
            {
                "align": PP_ALIGN.CENTER,
                "runs": [
                    {"text": text, "size": font_size, "color": text_rgb, "bold": bold}
                ],
            }
        ],
        word_wrap=False,
    )
    return shp


def add_chrome(
    slide,
    folio_text: str,
    eyebrow_text: str,
    is_cover: bool = False,
) -> None:
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = BG_CREAM

    # Top-right decorative circle (.slide:before)
    add_rect(
        slide,
        11.493,
        -1.597,
        3.264,
        3.264,
        fill_rgb=None,
        border_rgb=ARC_BORDER,
        border_pt=0.75,
        shape_type=MSO_SHAPE.OVAL,
        no_shadow=True,
    )

    # Bottom hairline (.slide:after)
    add_rect(
        slide,
        0.653,
        7.035,
        12.028,
        0.014,
        fill_rgb=DIVIDER,
        border_rgb=None,
        no_shadow=True,
    )

    # Folio
    add_text_runs(
        slide,
        11.650,
        7.090,
        1.031,
        0.260,
        [
            {
                "align": PP_ALIGN.RIGHT,
                "runs": [
                    {
                        "text": folio_text,
                        "font": "Consolas",
                        "size": 12.0,
                        "color": MUTED,
                    }
                ],
            }
        ],
        word_wrap=False,
    )

    # Eyebrow dot + label
    if is_cover:
        add_rect(
            slide,
            0.653,
            0.610,
            0.100,
            0.100,
            fill_rgb=BLUE,
            border_rgb=None,
            shape_type=MSO_SHAPE.OVAL,
        )
        add_text_runs(
            slide,
            0.860,
            0.520,
            6.500,
            0.280,
            [
                {
                    "runs": [
                        {
                            "text": eyebrow_text,
                            "size": 14.0,
                            "color": MUTED,
                            "bold": True,
                        }
                    ]
                }
            ],
            word_wrap=False,
        )
    else:
        add_rect(
            slide,
            0.653,
            0.590,
            0.085,
            0.085,
            fill_rgb=BLUE,
            border_rgb=None,
            shape_type=MSO_SHAPE.OVAL,
        )
        add_text_runs(
            slide,
            0.840,
            0.515,
            11.840,
            0.260,
            [
                {
                    "runs": [
                        {
                            "text": eyebrow_text,
                            "size": 12.0,
                            "color": MUTED,
                            "bold": True,
                        }
                    ]
                }
            ],
            word_wrap=False,
        )


def _sample_cubic(
    p0: tuple[float, float],
    c1: tuple[float, float],
    c2: tuple[float, float],
    p1: tuple[float, float],
    steps: int = 16,
) -> list[tuple[float, float]]:
    pts: list[tuple[float, float]] = []
    for i in range(1, steps + 1):
        t = i / steps
        mt = 1.0 - t
        x = (
            mt**3 * p0[0]
            + 3 * mt**2 * t * c1[0]
            + 3 * mt * t**2 * c2[0]
            + t**3 * p1[0]
        )
        y = (
            mt**3 * p0[1]
            + 3 * mt**2 * t * c1[1]
            + 3 * mt * t**2 * c2[1]
            + t**3 * p1[1]
        )
        pts.append((x, y))
    return pts


def add_route_polyline(
    slide,
    points_in: list[tuple[float, float]],
    color: RGBColor = ROUTE_GRAY,
    width_pt: float = 2.0,
    dashed: bool = False,
    arrow_end: bool = True,
):
    x0, y0 = points_in[0]
    fb = slide.shapes.build_freeform(Inches(x0), Inches(y0))
    fb.add_line_segments([(Inches(x), Inches(y)) for x, y in points_in[1:]], close=False)
    shp = fb.convert_to_shape()
    shp.shadow.inherit = False
    shp.fill.background()
    shp.line.color.rgb = color
    shp.line.width = Pt(width_pt)
    ln = shp._element.spPr.find(f"{{{NS_A}}}ln")
    if ln is not None:
        if dashed:
            a_sub(ln, "prstDash", {"val": "dash"})
        if arrow_end:
            a_sub(ln, "tailEnd", {"type": "triangle", "w": "med", "len": "med"})
    return shp


def add_packet_dot(
    slide,
    start_x_in: float,
    start_y_in: float,
    color: RGBColor = BLUE,
    diam_in: float = 0.118,
):
    r = diam_in / 2.0
    return add_rect(
        slide,
        start_x_in - r,
        start_y_in - r,
        diam_in,
        diam_in,
        fill_rgb=color,
        border_rgb=None,
        shape_type=MSO_SHAPE.OVAL,
    )


def points_to_motion_path(points_in: list[tuple[float, float]]) -> tuple[str, str]:
    x0, y0 = points_in[0]
    parts = ["M 0 0"]
    pts_types = ["A"]
    for x, y in points_in[1:]:
        dx = (x - x0) / STAGE_W_IN
        dy = (y - y0) / STAGE_H_IN
        parts.append(f"L {dx:.5f} {dy:.5f}")
        pts_types.append("A")
    parts.append("E")
    return " ".join(parts), "".join(pts_types)


# ---------------------------------------------------------------------------
# Slide 1 (01 / 10) — Cover (3 clicks)
# ---------------------------------------------------------------------------
def build_slide_1(prs: Presentation, assets: dict[str, Path]) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_chrome(slide, "01 / 10", "AI IS ALREADY PART OF OUR LIVES.", is_cover=True)

    add_text_runs(
        slide,
        0.667,
        1.528,
        4.800,
        2.400,
        [
            {
                "line_spacing": 1.02,
                "runs": [
                    {"text": "How large\nlanguage\n", "size": 48.0, "color": INK, "bold": True},
                    {"text": "models work", "size": 48.0, "color": BLUE, "bold": True},
                ],
            }
        ],
    )

    add_text_runs(
        slide,
        0.722,
        4.375,
        4.500,
        0.780,
        [
            {
                "line_spacing": 1.25,
                "runs": [
                    {
                        "text": "We use it every day.\nBut what is happening inside?",
                        "size": 18.0,
                        "color": MUTED,
                    }
                ],
            }
        ],
    )

    orbit = add_rect(
        slide,
        7.063,
        1.799,
        5.681,
        3.931,
        fill_rgb=None,
        border_rgb=ORBIT_BORDER,
        border_pt=1.0,
        shape_type=MSO_SHAPE.OVAL,
        no_shadow=True,
    )
    orbit.rotation = -22.0

    slide.shapes.add_picture(
        str(assets["hero_machine.png"]),
        Inches(7.116),
        Inches(1.688),
        Inches(5.796),
        Inches(4.347),
    )

    add_text_runs(
        slide,
        8.450,
        6.390,
        4.150,
        0.320,
        [
            {
                "align": PP_ALIGN.RIGHT,
                "runs": [
                    {
                        "text": "From everyday use to the mechanism inside.",
                        "size": 14.0,
                        "color": MUTED,
                    }
                ],
            }
        ],
        word_wrap=False,
    )

    pill1 = add_pill_shape(slide, 0.729, 5.424, 1.080, 0.451, "Writing")
    pill2 = add_pill_shape(slide, 1.920, 5.424, 1.180, 0.451, "Learning")
    pill3 = add_pill_shape(slide, 3.210, 5.424, 1.180, 0.451, "Creating")

    tl = SlideTimeline()
    for p_shp in (pill1, pill2, pill3):
        tl.add_click([Wave(0, [tl.float_in(p_shp.shape_id, dur_ms=500)])])
    tl.finalize(slide)


# ---------------------------------------------------------------------------
# Slide 2 (02 / 10) — Real-World Hook (1 click)
# ---------------------------------------------------------------------------
def build_slide_2(prs: Presentation, assets: dict[str, Path]) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_chrome(slide, "02 / 10", "THE QUESTION THAT STARTED THIS TALK")

    add_text_runs(
        slide,
        0.653,
        0.924,
        12.028,
        0.720,
        [{"runs": [{"text": "Like this.", "size": 45.0, "color": INK, "bold": True}]}],
        word_wrap=False,
    )

    s1 = slide.shapes.add_picture(
        str(assets["chat_strip_1.png"]),
        Inches(0.917),
        Inches(2.146),
        Inches(10.486),
        Inches(1.299),
    )
    s1.rotation = -0.65

    s2 = slide.shapes.add_picture(
        str(assets["chat_strip_2.png"]),
        Inches(1.056),
        Inches(3.590),
        Inches(10.486),
        Inches(1.299),
    )
    s2.rotation = 0.50

    s3 = slide.shapes.add_picture(
        str(assets["chat_strip_3.png"]),
        Inches(0.861),
        Inches(5.035),
        Inches(11.528),
        Inches(1.299),
    )
    s3.rotation = -0.30

    add_text_runs(
        slide,
        8.550,
        6.580,
        3.850,
        0.280,
        [
            {
                "align": PP_ALIGN.RIGHT,
                "runs": [
                    {
                        "text": "A friend's real messages · Original Chinese",
                        "size": 12.0,
                        "color": MUTED,
                    }
                ],
            }
        ],
        word_wrap=False,
    )

    # Click 1: cream scrim + bridge card
    scrim = add_rect(
        slide, 0.800, 2.000, 11.750, 4.500, fill_rgb=BG_CREAM, border_rgb=None, no_shadow=True
    )
    set_shape_fill_alpha(scrim, "F5F2E9", 87)

    bridge_bg = add_rect(
        slide,
        1.326,
        2.854,
        10.681,
        2.354,
        fill_rgb=BG_CREAM,
        border_rgb=BORDER_BRIDGE,
        border_pt=1.0,
        shape_type=MSO_SHAPE.ROUNDED_RECTANGLE,
        adj=0.08,
    )
    bridge_eyebrow = add_text_runs(
        slide,
        1.819,
        3.220,
        9.694,
        0.280,
        [
            {
                "align": PP_ALIGN.CENTER,
                "runs": [
                    {
                        "text": "ONE FRUSTRATING IMAGE-EDITING REQUEST",
                        "size": 12.5,
                        "color": MUTED,
                        "bold": True,
                    }
                ],
            }
        ],
        word_wrap=False,
    )
    bridge_title = add_text_runs(
        slide,
        1.819,
        3.630,
        9.694,
        1.200,
        [
            {
                "align": PP_ALIGN.CENTER,
                "line_spacing": 1.12,
                "runs": [
                    {
                        "text": "How do large language models\n",
                        "size": 36.0,
                        "color": INK,
                        "bold": True,
                    },
                    {"text": "actually work?", "size": 36.0, "color": BLUE, "bold": True},
                ],
            }
        ],
    )

    tl = SlideTimeline()
    tl.add_click(
        [
            Wave(
                0,
                [
                    tl.fade_in(scrim.shape_id, dur_ms=420),
                    tl.float_in(bridge_bg.shape_id, dur_ms=520, delay_ms=100),
                    tl.float_in(bridge_eyebrow.shape_id, dur_ms=520, delay_ms=100),
                    tl.float_in(bridge_title.shape_id, dur_ms=520, delay_ms=100),
                ],
            )
        ]
    )
    tl.finalize(slide)


# ---------------------------------------------------------------------------
# Slide 3 (03 / 10) — Concept Core (4 clicks)
# ---------------------------------------------------------------------------
def build_slide_3(prs: Presentation, assets: dict[str, Path]) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_chrome(slide, "03 / 10", "01 / THE IDEA")

    add_text_runs(
        slide,
        0.653,
        0.924,
        12.028,
        0.620,
        [
            {
                "runs": [
                    {"text": "A function with ", "size": 37.5, "color": INK, "bold": True},
                    {"text": "many parameters.", "size": 37.5, "color": BLUE, "bold": True},
                ]
            }
        ],
        word_wrap=False,
    )

    # --- Simple Scene (visible at t=0) ---
    simple_in = add_rect(
        slide,
        1.028,
        2.750,
        2.118,
        1.944,
        fill_rgb=NODE_FILL,
        border_rgb=DIVIDER,
        border_pt=1.0,
        shape_type=MSO_SHAPE.ROUNDED_RECTANGLE,
        adj=0.09,
    )
    set_shape_text(
        simple_in,
        [
            {
                "align": PP_ALIGN.CENTER,
                "space_after": 6,
                "runs": [{"text": "Input x", "size": 14.0, "color": MUTED}],
            },
            {
                "align": PP_ALIGN.CENTER,
                "runs": [{"text": "2", "size": 56.0, "color": INK, "bold": True}],
            },
        ],
    )

    simple_fn = add_rect(
        slide,
        5.083,
        2.431,
        3.125,
        2.597,
        fill_rgb=PALE_BLUE,
        border_rgb=BORDER_BLUE_SIMPLE,
        border_pt=1.0,
        shape_type=MSO_SHAPE.ROUNDED_RECTANGLE,
        adj=0.09,
    )
    set_shape_text(
        simple_fn,
        [
            {
                "align": PP_ALIGN.CENTER,
                "space_after": 10,
                "runs": [{"text": "A familiar function", "size": 14.0, "color": MUTED}],
            },
            {
                "align": PP_ALIGN.CENTER,
                "space_after": 10,
                "runs": [{"text": "f(x) = 2x + 1", "size": 28.0, "color": INK, "bold": True}],
            },
            {
                "align": PP_ALIGN.CENTER,
                "runs": [{"text": "Transform the input.", "size": 14.0, "color": MUTED}],
            },
        ],
    )

    simple_out_box = add_rect(
        slide,
        10.125,
        2.750,
        2.118,
        1.944,
        fill_rgb=NODE_FILL,
        border_rgb=DIVIDER,
        border_pt=1.0,
        shape_type=MSO_SHAPE.ROUNDED_RECTANGLE,
        adj=0.09,
    )
    set_shape_text(
        simple_out_box,
        [
            {
                "align": PP_ALIGN.CENTER,
                "runs": [{"text": "Output y", "size": 14.0, "color": MUTED}],
            }
        ],
        v_anchor=MSO_ANCHOR.TOP,
        margins=(0.04, 0.04, 0.22, 0.04),
    )

    simple_val_q = add_text_runs(
        slide,
        10.125,
        3.400,
        2.118,
        1.100,
        [
            {
                "align": PP_ALIGN.CENTER,
                "runs": [{"text": "?", "size": 56.0, "color": BLUE, "bold": True}],
            }
        ],
        v_anchor=MSO_ANCHOR.MIDDLE,
    )
    simple_val_5 = add_text_runs(
        slide,
        10.125,
        3.400,
        2.118,
        1.100,
        [
            {
                "align": PP_ALIGN.CENTER,
                "runs": [{"text": "5", "size": 56.0, "color": BLUE, "bold": True}],
            }
        ],
        v_anchor=MSO_ANCHOR.MIDDLE,
    )

    line_s_in = add_route_polyline(
        slide, [(3.146, 3.722), (5.083, 3.722)], color=ROUTE_GRAY, width_pt=2.25
    )
    line_s_out = add_route_polyline(
        slide, [(8.208, 3.722), (10.125, 3.722)], color=ROUTE_GRAY, width_pt=2.25
    )

    simple_caption = add_text_runs(
        slide,
        1.076,
        5.750,
        5.200,
        0.420,
        [
            {
                "runs": [
                    {"text": "An input goes in. ", "size": 19.0, "color": INK},
                    {"text": "A result comes out.", "size": 19.0, "color": BLUE},
                ]
            }
        ],
        word_wrap=False,
    )

    pkt_s_in = add_packet_dot(slide, 3.146, 3.722, BLUE)
    pkt_s_out = add_packet_dot(slide, 8.208, 3.722, BLUE)

    # --- Model Scene (hidden at t=0, enters Click 2+) ---
    m_in_hdr = add_text_runs(
        slide,
        0.806,
        2.438,
        2.600,
        0.260,
        [{"runs": [{"text": "INPUT TEXT", "size": 12.0, "color": MUTED, "bold": True}]}],
        word_wrap=False,
    )
    m_in_quote = add_text_runs(
        slide,
        0.806,
        2.819,
        3.100,
        0.480,
        [{"runs": [{"text": "“The sky is …”", "size": 26.0, "color": INK, "bold": True}]}],
        word_wrap=False,
    )
    m_tok1 = add_pill_shape(
        slide, 0.806, 3.434, 0.680, 0.438, "The", PALE_BLUE, BORDER_BLUE_TOKEN, BLUE, 15.5, adj=0.22
    )
    m_tok2 = add_pill_shape(
        slide, 1.560, 3.434, 0.660, 0.438, "sky", PALE_BLUE, BORDER_BLUE_TOKEN, BLUE, 15.5, adj=0.22
    )
    m_tok3 = add_pill_shape(
        slide, 2.290, 3.434, 0.500, 0.438, "is", PALE_BLUE, BORDER_BLUE_TOKEN, BLUE, 15.5, adj=0.22
    )
    m_in_note = add_text_runs(
        slide,
        0.806,
        4.050,
        2.900,
        0.320,
        [{"runs": [{"text": "Text → tokens → numbers", "size": 14.0, "color": MUTED}]}],
        word_wrap=False,
    )

    line_c_in = add_route_polyline(
        slide, [(3.806, 3.639), (4.920, 3.639)], color=ROUTE_GRAY, width_pt=2.25
    )
    line_c_out = add_route_polyline(
        slide, [(9.120, 3.639), (10.069, 3.639)], color=ROUTE_GRAY, width_pt=2.25
    )

    huge_fn = add_rect(
        slide,
        4.920,
        2.139,
        4.200,
        2.986,
        fill_rgb=HUGE_FN_BG,
        border_rgb=BORDER_BLUE_MID,
        border_pt=1.5,
        shape_type=MSO_SHAPE.ROUNDED_RECTANGLE,
        adj=0.07,
    )
    huge_fn_title = add_text_runs(
        slide,
        4.920,
        2.260,
        4.200,
        0.520,
        [{"align": PP_ALIGN.CENTER, "runs": [{"text": "LLM", "size": 32.0, "color": INK, "bold": True}]}],
        word_wrap=False,
    )
    huge_fn_sub = add_text_runs(
        slide,
        4.920,
        2.800,
        4.200,
        0.320,
        [
            {
                "align": PP_ALIGN.CENTER,
                "runs": [{"text": "A much bigger function", "size": 14.0, "color": MUTED}],
            }
        ],
        word_wrap=False,
    )
    m_q_mark = add_text_runs(
        slide,
        10.361,
        3.111,
        0.700,
        1.050,
        [
            {
                "align": PP_ALIGN.CENTER,
                "runs": [{"text": "?", "size": 58.0, "color": Q_PLACEHOLDER, "bold": True}],
            }
        ],
        word_wrap=False,
    )

    # Click 3: 28-cell parameter grid + formula
    grid_cells = []
    orange_indices = {5, 10, 15, 20, 25}
    for idx in range(1, 29):
        r_i = (idx - 1) // 7
        c_i = (idx - 1) % 7
        cx = 5.120 + c_i * (0.490 + 0.060)
        cy = 3.260 + r_i * (0.370 + 0.060)
        is_orange = idx in orange_indices
        bg_c = CELL_ORANGE_BG if is_orange else CELL_BLUE_BG
        fg_c = ORANGE if is_orange else BLUE
        cell = add_rect(
            slide,
            cx,
            cy,
            0.490,
            0.370,
            fill_rgb=bg_c,
            border_rgb=None,
            shape_type=MSO_SHAPE.ROUNDED_RECTANGLE,
            adj=0.18,
        )
        if idx <= 21:
            runs = [
                {"text": "a", "size": 12.5, "color": fg_c, "bold": True},
                {"text": str(idx), "size": 12.0, "color": fg_c, "bold": True, "baseline": -25000},
            ]
        elif idx in (22, 24, 26, 28):
            runs = [{"text": "···", "size": 12.5, "color": fg_c, "bold": True}]
        elif idx == 23:
            runs = [
                {"text": "a", "size": 12.5, "color": fg_c, "bold": True},
                {"text": "n", "size": 12.0, "color": fg_c, "bold": True, "baseline": -25000},
            ]
        elif idx == 25:
            runs = [
                {"text": "a", "size": 12.5, "color": fg_c, "bold": True},
                {"text": "n+1", "size": 12.0, "color": fg_c, "bold": True, "baseline": -25000},
            ]
        else:
            runs = [
                {"text": "a", "size": 12.5, "color": fg_c, "bold": True},
                {"text": "n+2", "size": 12.0, "color": fg_c, "bold": True, "baseline": -25000},
            ]
        set_shape_text(
            cell,
            [{"align": PP_ALIGN.CENTER, "runs": runs}],
            word_wrap=False,
            margins=(0.01, 0.01, 0.01, 0.01),
        )
        grid_cells.append(cell)

    formula_line = add_rect(
        slide, 0.965, 5.583, 11.403, 0.014, fill_rgb=DIVIDER, border_rgb=None, no_shadow=True
    )
    formula_txt = add_text_runs(
        slide,
        1.104,
        5.755,
        11.125,
        0.480,
        [
            {
                "align": PP_ALIGN.CENTER,
                "runs": [
                    {"text": "f(x) = a", "font": "Consolas", "size": 20.0, "color": INK, "bold": True},
                    {"text": "1", "font": "Consolas", "size": 12.0, "color": INK, "bold": True, "baseline": -25000},
                    {"text": "x", "font": "Consolas", "size": 20.0, "color": INK, "bold": True},
                    {"text": "1", "font": "Consolas", "size": 12.0, "color": INK, "bold": True, "baseline": -25000},
                    {"text": " + a", "font": "Consolas", "size": 20.0, "color": INK, "bold": True},
                    {"text": "2", "font": "Consolas", "size": 12.0, "color": INK, "bold": True, "baseline": -25000},
                    {"text": "x", "font": "Consolas", "size": 20.0, "color": INK, "bold": True},
                    {"text": "2", "font": "Consolas", "size": 12.0, "color": INK, "bold": True, "baseline": -25000},
                    {"text": " + a", "font": "Consolas", "size": 20.0, "color": INK, "bold": True},
                    {"text": "3", "font": "Consolas", "size": 12.0, "color": INK, "bold": True, "baseline": -25000},
                    {"text": "x", "font": "Consolas", "size": 20.0, "color": INK, "bold": True},
                    {"text": "3", "font": "Consolas", "size": 12.0, "color": INK, "bold": True, "baseline": -25000},
                    {"text": " + ··· + a", "font": "Consolas", "size": 20.0, "color": INK, "bold": True},
                    {"text": "999999", "font": "Consolas", "size": 12.0, "color": INK, "bold": True, "baseline": -25000},
                    {"text": "x", "font": "Consolas", "size": 20.0, "color": INK, "bold": True},
                    {"text": "999999", "font": "Consolas", "size": 12.0, "color": INK, "bold": True, "baseline": -25000},
                ]
            }
        ],
        word_wrap=False,
    )
    formula_note = add_text_runs(
        slide,
        1.104,
        6.330,
        11.125,
        0.340,
        [
            {
                "align": PP_ALIGN.CENTER,
                "runs": [
                    {
                        "text": "A simple illustration of parameters. Real models contain many layers.",
                        "size": 14.0,
                        "color": MUTED,
                    }
                ]
            }
        ],
        word_wrap=False,
    )

    # Click 4: Complex packets + model output probabilities
    pkt_c_in = add_packet_dot(slide, 3.806, 3.639, BLUE)
    pkt_c_out = add_packet_dot(slide, 9.120, 3.639, BLUE)

    out_hdr = add_text_runs(
        slide,
        10.139,
        2.431,
        2.410,
        0.580,
        [
            {
                "line_spacing": 1.15,
                "runs": [
                    {
                        "text": "Next-token\nprobabilities",
                        "size": 16.0,
                        "color": INK,
                        "bold": True,
                    }
                ],
            }
        ],
    )

    prob_shapes_static_group = []
    prob_bars = []
    m_probs = [
        ("blue", "62%", 1.494, BLUE, BLUE),
        ("clear", "27%", 0.651, INK, BAR_CLEAR),
        ("other", "11%", 0.265, INK, BAR_OTHER),
    ]
    for i, (lbl, pct_txt, bar_w, txt_c, bar_c) in enumerate(m_probs):
        ry = 3.220 + i * 0.560
        lbl_tb = add_text_runs(
            slide,
            10.139,
            ry,
            1.400,
            0.280,
            [{"runs": [{"text": lbl, "size": 15.0, "color": txt_c, "bold": True}]}],
            word_wrap=False,
        )
        pct_tb = add_text_runs(
            slide,
            11.550,
            ry,
            0.999,
            0.280,
            [
                {
                    "align": PP_ALIGN.RIGHT,
                    "runs": [{"text": pct_txt, "font": "Consolas", "size": 14.0, "color": txt_c, "bold": True}],
                }
            ],
            word_wrap=False,
        )
        trk = add_rect(
            slide,
            10.139,
            ry + 0.310,
            2.410,
            0.090,
            fill_rgb=TRACK_BG,
            shape_type=MSO_SHAPE.ROUNDED_RECTANGLE,
            adj=0.5,
        )
        bar = add_rect(
            slide,
            10.139,
            ry + 0.310,
            bar_w,
            0.090,
            fill_rgb=bar_c,
            shape_type=MSO_SHAPE.ROUNDED_RECTANGLE,
            adj=0.5,
        )
        prob_shapes_static_group.extend([lbl_tb, pct_tb, trk])
        prob_bars.append(bar)

    # --- Choreography ---
    tl = SlideTimeline()
    p_s_in_path, p_s_in_pts = points_to_motion_path([(3.146, 3.722), (5.083, 3.722)])
    p_s_out_path, p_s_out_pts = points_to_motion_path([(8.208, 3.722), (10.125, 3.722)])
    p_c_in_path, p_c_in_pts = points_to_motion_path([(3.806, 3.639), (4.920, 3.639)])
    p_c_out_path, p_c_out_pts = points_to_motion_path([(9.120, 3.639), (10.069, 3.639)])

    # Click 1: simple packet + '?' -> '5'
    tl.add_click(
        [
            Wave(0, tl.packet_travel(pkt_s_in.shape_id, p_s_in_path, p_s_in_pts, dur_ms=650)),
            Wave(
                670,
                tl.packet_travel(pkt_s_out.shape_id, p_s_out_path, p_s_out_pts, dur_ms=650)
                + [
                    tl.fade_out(simple_val_q.shape_id, dur_ms=220, delay_ms=280),
                    tl.fade_in(simple_val_5.shape_id, dur_ms=260, delay_ms=340),
                ],
            ),
        ]
    )

    # Click 2: crossfade Simple Scene -> Model Scene
    simple_exit_shapes = [
        simple_in,
        simple_fn,
        simple_out_box,
        simple_val_5,
        line_s_in,
        line_s_out,
        simple_caption,
    ]
    model_base_shapes = [
        m_in_hdr,
        m_in_quote,
        m_tok1,
        m_tok2,
        m_tok3,
        m_in_note,
        line_c_in,
        line_c_out,
        huge_fn,
        huge_fn_title,
        huge_fn_sub,
        m_q_mark,
    ]
    tl.add_click(
        [
            Wave(0, [tl.fade_out(s.shape_id, dur_ms=320) for s in simple_exit_shapes]),
            Wave(240, [tl.fade_in(s.shape_id, dur_ms=420) for s in model_base_shapes]),
        ]
    )

    # Click 3: 28-cell grid scale_in + formula float_in
    c3_items = [
        tl.scale_in(
            cell.shape_id,
            from_pct=65000,
            to_pct=100000,
            dur_ms=550,
            delay_ms=(idx // 7) * 45,
        )
        for idx, cell in enumerate(grid_cells)
    ]
    c3_items.extend(
        [
            tl.fade_in(formula_line.shape_id, dur_ms=350, delay_ms=140),
            tl.float_in(formula_txt.shape_id, dur_ms=450, delay_ms=160),
            tl.float_in(formula_note.shape_id, dur_ms=450, delay_ms=200),
        ]
    )
    tl.add_click([Wave(0, c3_items)])

    # Click 4: complex packet + probability bars
    w1_c4 = tl.packet_travel(pkt_c_out.shape_id, p_c_out_path, p_c_out_pts, dur_ms=550)
    w1_c4.append(tl.fade_out(m_q_mark.shape_id, dur_ms=220, delay_ms=150))
    w1_c4.append(tl.fade_in(out_hdr.shape_id, dur_ms=320, delay_ms=220))
    for s in prob_shapes_static_group:
        w1_c4.append(tl.fade_in(s.shape_id, dur_ms=320, delay_ms=240))
    for idx, b in enumerate(prob_bars):
        w1_c4.append(tl.wipe_in(b.shape_id, "right", dur_ms=420, delay_ms=280 + idx * 100))

    tl.add_click(
        [
            Wave(0, tl.packet_travel(pkt_c_in.shape_id, p_c_in_path, p_c_in_pts, dur_ms=550)),
            Wave(570, w1_c4),
        ]
    )
    tl.finalize(slide)


# ---------------------------------------------------------------------------
# Slide 4 (04 / 10) — Untrained Baseline (2 clicks)
# ---------------------------------------------------------------------------
def build_slide_4(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_chrome(slide, "04 / 10", "02 / TRAINING")

    add_text_runs(
        slide,
        0.653,
        0.924,
        12.028,
        0.650,
        [
            {
                "runs": [
                    {"text": "Before ", "size": 39.0, "color": INK, "bold": True},
                    {"text": "training.", "size": 39.0, "color": ORANGE, "bold": True},
                ]
            }
        ],
        word_wrap=False,
    )

    add_text_runs(
        slide,
        0.882,
        2.097,
        3.400,
        0.980,
        [
            {
                "line_spacing": 1.15,
                "runs": [
                    {
                        "text": "The color of\na banana is …",
                        "size": 28.5,
                        "color": INK,
                        "bold": True,
                    }
                ],
            }
        ],
    )

    add_rect(
        slide,
        0.896,
        3.556,
        4.229,
        1.903,
        fill_rgb=BOX_FILL,
        border_rgb=DIVIDER,
        border_pt=1.0,
        shape_type=MSO_SHAPE.ROUNDED_RECTANGLE,
        adj=0.08,
    )
    add_text_runs(
        slide,
        1.118,
        3.736,
        3.785,
        0.260,
        [
            {
                "runs": [
                    {
                        "text": "RANDOM STARTING PARAMETERS",
                        "size": 12.0,
                        "color": MUTED,
                        "bold": True,
                    }
                ]
            }
        ],
        word_wrap=False,
    )
    add_text_runs(
        slide,
        1.118,
        4.120,
        3.785,
        1.150,
        [
            {
                "line_spacing": 1.45,
                "runs": [
                    {
                        "text": "−0.71  +0.08  −0.39\n+0.42  −0.56  +0.91\n−0.13  +0.67  −0.25",
                        "font": "Consolas",
                        "size": 14.0,
                        "color": MUTED_MATRIX,
                    }
                ],
            }
        ],
    )

    # Click 1: Predictions + Note
    pred_hdr = add_text_runs(
        slide,
        6.458,
        2.160,
        4.500,
        0.260,
        [
            {
                "runs": [
                    {
                        "text": "ILLUSTRATIVE PREDICTIONS",
                        "size": 12.0,
                        "color": MUTED,
                        "bold": True,
                    }
                ]
            }
        ],
        word_wrap=False,
    )
    rows = [
        ("basketball", "54%", 1.725, ORANGE, True),
        ("hello", "22%", 0.703, BAR_NEUTRAL, False),
        ("yellow", "0.032%", 0.030, BLUE, True),
        ("other", "23.968%", 0.766, BAR_NEUTRAL, False),
    ]
    c1_items = [tl_hdr := SlideTimeline.float_in(pred_hdr.shape_id, dur_ms=420)]
    del tl_hdr
    c1_fade_shapes = []
    c1_bars = []
    for i, (lbl, pct_txt, bar_w, bar_c, is_accent) in enumerate(rows):
        ry = 2.549 + i * 0.444
        lbl_c = ORANGE if lbl == "basketball" else (BLUE if lbl == "yellow" else INK)
        lbl_tb = add_text_runs(
            slide,
            6.458,
            ry,
            1.300,
            0.280,
            [{"runs": [{"text": lbl, "size": 14.5, "color": lbl_c, "bold": is_accent}]}],
            word_wrap=False,
        )
        trk = add_rect(
            slide,
            7.833,
            ry + 0.060,
            3.194,
            0.167,
            fill_rgb=TRACK_BG,
            shape_type=MSO_SHAPE.ROUNDED_RECTANGLE,
            adj=0.5,
        )
        bar = add_rect(
            slide,
            7.833,
            ry + 0.060,
            bar_w,
            0.167,
            fill_rgb=bar_c,
            shape_type=MSO_SHAPE.ROUNDED_RECTANGLE,
            adj=0.5,
        )
        val_tb = add_text_runs(
            slide,
            11.174,
            ry,
            1.050,
            0.280,
            [
                {
                    "align": PP_ALIGN.RIGHT,
                    "runs": [
                        {
                            "text": pct_txt,
                            "font": "Consolas",
                            "size": 14.0,
                            "color": lbl_c if is_accent else MUTED,
                            "bold": is_accent,
                        }
                    ],
                }
            ],
            word_wrap=False,
        )
        c1_fade_shapes.extend([lbl_tb, trk, val_tb])
        c1_bars.append(bar)

    note_tb = add_text_runs(
        slide,
        6.493,
        5.042,
        4.200,
        0.300,
        [{"runs": [{"text": "Toy probabilities for this demonstration.", "size": 14.0, "color": MUTED}]}],
        word_wrap=False,
    )
    c1_fade_shapes.append(note_tb)

    # Click 2: Bad output
    bad_out = add_text_runs(
        slide,
        0.903,
        5.931,
        11.528,
        0.480,
        [
            {
                "runs": [
                    {"text": "The color of a banana is ", "size": 24.0, "color": INK},
                    {
                        "text": "basketball.",
                        "size": 24.0,
                        "color": ORANGE,
                        "bold": True,
                        "underline": True,
                    },
                ]
            }
        ],
        word_wrap=False,
    )

    tl = SlideTimeline()
    w1_items = [tl.float_in(pred_hdr.shape_id, dur_ms=420)]
    for s in c1_fade_shapes:
        w1_items.append(tl.fade_in(s.shape_id, dur_ms=350, delay_ms=80))
    for idx, b in enumerate(c1_bars):
        w1_items.append(tl.wipe_in(b.shape_id, "right", dur_ms=450, delay_ms=140 + idx * 80))
    tl.add_click([Wave(0, w1_items)])
    tl.add_click([Wave(0, [tl.float_in(bad_out.shape_id, dur_ms=480)])])
    tl.finalize(slide)


# ---------------------------------------------------------------------------
# Slide 5 (05 / 10) — Training Feedback Loop (5 clicks)
# ---------------------------------------------------------------------------
def build_slide_5(prs: Presentation, assets: dict[str, Path]) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_chrome(slide, "05 / 10", "02 / TRAINING")

    add_text_runs(
        slide,
        0.653,
        0.924,
        12.028,
        0.620,
        [
            {
                "runs": [
                    {"text": "Learning by ", "size": 36.5, "color": INK, "bold": True},
                    {"text": "turning the knobs.", "size": 36.5, "color": BLUE, "bold": True},
                ]
            }
        ],
        word_wrap=False,
    )

    add_text_runs(
        slide,
        0.903,
        1.903,
        4.200,
        0.340,
        [{"runs": [{"text": "The color of a banana is …", "size": 17.5, "color": INK, "bold": True}]}],
        word_wrap=False,
    )

    # Live dials card
    add_rect(
        slide,
        1.028,
        2.458,
        3.625,
        0.889,
        fill_rgb=DIAL_CARD_FILL,
        border_rgb=DIAL_CARD_BORDER,
        border_pt=1.0,
        shape_type=MSO_SHAPE.ROUNDED_RECTANGLE,
        adj=0.17,
    )

    dial_xs = [1.250, 1.917, 2.583, 3.250, 3.917]
    init_angles = [-71.0, 32.0, -18.0, 96.0, -49.0]
    delta_c3 = [47.0, 40.0, 40.0, -42.0, 47.0]
    delta_c4 = [52.0, 40.0, 40.0, -43.0, 43.0]
    needles = []
    for idx, (dx, ang) in enumerate(zip(dial_xs, init_angles)):
        ring_c = BLUE if idx % 2 == 0 else ORANGE
        hex_c = "2459D3" if idx % 2 == 0 else "D85A2A"
        add_rect(
            slide,
            dx,
            2.646,
            0.514,
            0.514,
            fill_rgb=DIAL_FACE_FILL,
            border_rgb=ring_c,
            border_pt=2.25,
            shape_type=MSO_SHAPE.OVAL,
        )
        cx = dx + 0.257
        cy = 2.903
        needle = add_rect(
            slide,
            cx - 0.022,
            cy - 0.210,
            0.044,
            0.420,
            fill_rgb=ring_c,
            border_rgb=None,
        )
        apply_needle_gradient(needle, hex_c)
        needle.rotation = ang
        needles.append(needle)
        # Center pivot cap
        add_rect(
            slide,
            cx - 0.045,
            cy - 0.045,
            0.090,
            0.090,
            fill_rgb=INK,
            border_rgb=None,
            shape_type=MSO_SHAPE.OVAL,
        )

    add_text_runs(
        slide,
        1.118,
        3.380,
        2.500,
        0.280,
        [{"runs": [{"text": "Model parameters", "size": 14.0, "color": MUTED}]}],
        word_wrap=False,
    )

    slide.shapes.add_picture(
        str(assets["console_art.png"]),
        Inches(1.451),
        Inches(3.632),
        Inches(2.694),
        Inches(2.021),
    )

    # Probabilities static labels & tracks
    prob_labels = [
        ("basketball", ORANGE, True),
        ("hello", INK, False),
        ("yellow", BLUE, True),
        ("other", INK, False),
    ]
    for i, (lbl, c, bld) in enumerate(prob_labels):
        ry = 3.200 + i * 0.450
        add_text_runs(
            slide,
            7.201,
            ry,
            1.300,
            0.280,
            [{"runs": [{"text": lbl, "size": 14.0, "color": c, "bold": bld}]}],
            word_wrap=False,
        )
        add_rect(
            slide,
            8.562,
            ry + 0.060,
            2.576,
            0.167,
            fill_rgb=TRACK_BG,
            shape_type=MSO_SHAPE.ROUNDED_RECTANGLE,
            adj=0.5,
        )

    # 3 stages of bars & values
    stages_data = [
        [("54%", 1.391, ORANGE, True), ("22%", 0.567, BAR_NEUTRAL, False), ("0.032%", 0.030, BLUE, True), ("23.968%", 0.617, BAR_NEUTRAL, False)],
        [("28%", 0.721, ORANGE, True), ("15%", 0.386, BAR_NEUTRAL, False), ("31%", 0.799, BLUE, True), ("26%", 0.670, BAR_NEUTRAL, False)],
        [("2%", 0.052, ORANGE, True), ("1%", 0.026, BAR_NEUTRAL, False), ("84%", 2.164, BLUE, True), ("13%", 0.335, BAR_NEUTRAL, False)],
    ]
    stage_bars: list[list] = []
    stage_vals: list[list] = []
    for st_idx, st_rows in enumerate(stages_data):
        s_bars = []
        s_vals = []
        for i, (pct_txt, bw, bc, is_acc) in enumerate(st_rows):
            ry = 3.200 + i * 0.450
            bar = add_rect(
                slide,
                8.562,
                ry + 0.060,
                bw,
                0.167,
                fill_rgb=bc,
                shape_type=MSO_SHAPE.ROUNDED_RECTANGLE,
                adj=0.5,
            )
            val_c = prob_labels[i][1] if is_acc else MUTED
            val = add_text_runs(
                slide,
                11.200,
                ry,
                1.080,
                0.280,
                [
                    {
                        "align": PP_ALIGN.RIGHT,
                        "runs": [{"text": pct_txt, "font": "Consolas", "size": 14.0, "color": val_c, "bold": is_acc}],
                    }
                ],
                word_wrap=False,
            )
            s_bars.append(bar)
            s_vals.append(val)
        stage_bars.append(s_bars)
        stage_vals.append(s_vals)

    add_text_runs(
        slide,
        7.215,
        5.250,
        5.000,
        0.280,
        [
            {
                "runs": [
                    {
                        "text": "Illustrative parameter adjustments and probabilities.",
                        "size": 12.0,
                        "color": MUTED,
                    }
                ]
            }
        ],
        word_wrap=False,
    )

    # Step track (swap active <-> inactive pills cleanly so zero overlap exists!)
    step_defs = [
        ("Predict", 1.076, 1.450),
        ("Compare", 3.176, 1.650),
        ("Adjust parameters", 5.476, 2.750),
        ("Predict again", 8.876, 2.200),
    ]
    arrow_xs = [2.626, 4.926, 8.326]
    for ax in arrow_xs:
        add_text_runs(
            slide,
            ax,
            5.771,
            0.450,
            0.424,
            [{"align": PP_ALIGN.CENTER, "runs": [{"text": "→", "size": 16.0, "color": MUTED}]}],
            v_anchor=MSO_ANCHOR.MIDDLE,
        )

    inactive_pills = []
    active_pills = []
    for idx, (lbl, sx, sw) in enumerate(step_defs):
        # Active pill is initial for idx==0, inactive pill is initial for idx>0
        inact = add_pill_shape(
            slide, sx, 5.771, sw, 0.424, lbl, NODE_FILL, DIVIDER, INK, 14.0, bold=True
        )
        act = add_pill_shape(
            slide, sx, 5.771, sw, 0.424, lbl, PALE_BLUE, BORDER_BLUE_TOKEN, BLUE, 14.0, bold=True
        )
        inactive_pills.append(inact)
        active_pills.append(act)

    # Click 1: target card
    target_card = add_rect(
        slide,
        7.083,
        1.875,
        5.236,
        1.021,
        fill_rgb=BOX_FILL,
        border_rgb=DIVIDER,
        border_pt=1.0,
        shape_type=MSO_SHAPE.ROUNDED_RECTANGLE,
        adj=0.14,
    )
    set_shape_text(
        target_card,
        [
            {
                "align": PP_ALIGN.LEFT,
                "space_after": 4,
                "runs": [
                    {
                        "text": "NEXT WORD IN THE TRAINING TEXT",
                        "size": 12.0,
                        "color": MUTED,
                        "bold": True,
                    }
                ],
            },
            {
                "align": PP_ALIGN.LEFT,
                "runs": [{"text": "yellow", "size": 24.0, "color": BLUE, "bold": True}],
            },
        ],
        v_anchor=MSO_ANCHOR.MIDDLE,
        margins=(0.24, 0.16, 0.08, 0.08),
    )

    # Click 2: Compare error node + feedback routes
    error_node = add_rect(
        slide,
        5.330,
        3.420,
        1.420,
        0.800,
        fill_rgb=PALE_ORANGE,
        border_rgb=BORDER_ORANGE_MID,
        border_pt=1.5,
        shape_type=MSO_SHAPE.ROUNDED_RECTANGLE,
        adj=0.16,
    )
    set_shape_text(
        error_node,
        [
            {
                "align": PP_ALIGN.CENTER,
                "space_after": 2,
                "runs": [{"text": "Compare", "size": 15.0, "color": ORANGE, "bold": True}],
            },
            {
                "align": PP_ALIGN.CENTER,
                "line_spacing": 1.05,
                "runs": [{"text": "prediction\nvs. target", "size": 12.0, "color": ORANGE}],
            },
        ],
        word_wrap=True,
        margins=(0.04, 0.04, 0.04, 0.04),
    )

    compare_pts = [(7.083, 3.819), (6.750, 3.819)]
    adjust_pts = (
        [(5.330, 3.819), (5.080, 3.819)]
        + _sample_cubic((5.080, 3.819), (4.960, 3.819), (4.960, 3.690), (4.960, 3.450), 8)
        + [(4.960, 3.040)]
        + _sample_cubic((4.960, 3.040), (4.960, 2.860), (4.860, 2.805), (4.653, 2.805), 8)
    )
    predict_pts = (
        [(4.653, 4.910), (5.800, 4.910)]
        + _sample_cubic((5.800, 4.910), (6.150, 4.910), (6.350, 4.820), (6.520, 4.650), 8)
        + [(7.188, 4.215)]
    )

    route_compare = add_route_polyline(slide, compare_pts, color=ORANGE, width_pt=2.0)
    route_adjust = add_route_polyline(slide, adjust_pts, color=ORANGE, width_pt=2.0)
    route_predict = add_route_polyline(slide, predict_pts, color=BLUE, width_pt=2.0)

    # Dedicated dots per click packet
    pkt_c2_compare = add_packet_dot(slide, *compare_pts[0], ORANGE)
    pkt_c3_adjust = add_packet_dot(slide, *adjust_pts[0], ORANGE)
    pkt_c3_predict = add_packet_dot(slide, *predict_pts[0], BLUE)
    pkt_c4_compare = add_packet_dot(slide, *compare_pts[0], ORANGE)
    pkt_c4_adjust = add_packet_dot(slide, *adjust_pts[0], ORANGE)
    pkt_c4_predict = add_packet_dot(slide, *predict_pts[0], BLUE)

    # Click 5: trained output
    trained_out = add_text_runs(
        slide,
        1.090,
        6.361,
        6.000,
        0.360,
        [
            {
                "runs": [
                    {"text": "The color of a banana is ", "size": 18.5, "color": INK},
                    {"text": "yellow.", "size": 18.5, "color": BLUE, "bold": True},
                ]
            }
        ],
        word_wrap=False,
    )

    # --- Choreography ---
    tl = SlideTimeline()
    # Predict-inactive starts hidden so Predict-active is visible at t=0
    tl.register_entr(inactive_pills[0].shape_id)
    # Compare/Adjust/Predict-again active pills start hidden
    for idx in (1, 2, 3):
        tl.register_entr(active_pills[idx].shape_id)

    p_cmp_path, p_cmp_pts = points_to_motion_path(compare_pts)
    p_adj_path, p_adj_pts = points_to_motion_path(adjust_pts)
    p_prd_path, p_prd_pts = points_to_motion_path(predict_pts)

    # Click 1: Target card
    tl.add_click([Wave(0, [tl.float_in(target_card.shape_id, dur_ms=480)])])

    # Click 2: Swap Predict->Compare pill + error_node + routes + compare packet
    tl.add_click(
        [
            Wave(
                0,
                [
                    tl.fade_out(active_pills[0].shape_id, dur_ms=200),
                    tl.fade_in(inactive_pills[0].shape_id, dur_ms=200),
                    tl.fade_out(inactive_pills[1].shape_id, dur_ms=200),
                    tl.fade_in(active_pills[1].shape_id, dur_ms=200),
                    tl.float_in(error_node.shape_id, dur_ms=450),
                    tl.fade_in(route_compare.shape_id, dur_ms=400, delay_ms=100),
                    tl.fade_in(route_adjust.shape_id, dur_ms=400, delay_ms=100),
                    tl.fade_in(route_predict.shape_id, dur_ms=400, delay_ms=100),
                ],
            ),
            Wave(360, tl.packet_travel(pkt_c2_compare.shape_id, p_cmp_path, p_cmp_pts, dur_ms=550)),
        ]
    )

    # Click 3: Compare->Adjust pill + adjust packet -> predict packet + 5 dials + Stage 0->1 bars
    w1_c3 = tl.packet_travel(pkt_c3_predict.shape_id, p_prd_path, p_prd_pts, dur_ms=700)
    for needle, deg in zip(needles, delta_c3):
        w1_c3.append(tl.rotate_by(needle.shape_id, deg, dur_ms=850))
    for s_bar, s_val in zip(stage_bars[0], stage_vals[0]):
        w1_c3.append(tl.fade_out(s_bar.shape_id, dur_ms=220))
        w1_c3.append(tl.fade_out(s_val.shape_id, dur_ms=220))
    for s_bar, s_val in zip(stage_bars[1], stage_vals[1]):
        w1_c3.append(tl.wipe_in(s_bar.shape_id, "right", dur_ms=420, delay_ms=240))
        w1_c3.append(tl.fade_in(s_val.shape_id, dur_ms=320, delay_ms=240))

    tl.add_click(
        [
            Wave(
                0,
                [
                    tl.fade_out(active_pills[1].shape_id, dur_ms=200),
                    tl.fade_in(inactive_pills[1].shape_id, dur_ms=200),
                    tl.fade_out(inactive_pills[2].shape_id, dur_ms=200),
                    tl.fade_in(active_pills[2].shape_id, dur_ms=200),
                ]
                + tl.packet_travel(pkt_c3_adjust.shape_id, p_adj_path, p_adj_pts, dur_ms=700),
            ),
            Wave(720, w1_c3),
        ]
    )

    # Click 4: Adjust->Predict again pill + 3-packet loop + 5 dials + Stage 1->2 bars
    w2_c4 = tl.packet_travel(pkt_c4_predict.shape_id, p_prd_path, p_prd_pts, dur_ms=650)
    for needle, deg in zip(needles, delta_c4):
        w2_c4.append(tl.rotate_by(needle.shape_id, deg, dur_ms=850))
    for s_bar, s_val in zip(stage_bars[1], stage_vals[1]):
        w2_c4.append(tl.fade_out(s_bar.shape_id, dur_ms=220))
        w2_c4.append(tl.fade_out(s_val.shape_id, dur_ms=220))
    for s_bar, s_val in zip(stage_bars[2], stage_vals[2]):
        w2_c4.append(tl.wipe_in(s_bar.shape_id, "right", dur_ms=420, delay_ms=240))
        w2_c4.append(tl.fade_in(s_val.shape_id, dur_ms=320, delay_ms=240))

    tl.add_click(
        [
            Wave(
                0,
                [
                    tl.fade_out(active_pills[2].shape_id, dur_ms=200),
                    tl.fade_in(inactive_pills[2].shape_id, dur_ms=200),
                    tl.fade_out(inactive_pills[3].shape_id, dur_ms=200),
                    tl.fade_in(active_pills[3].shape_id, dur_ms=200),
                ]
                + tl.packet_travel(pkt_c4_compare.shape_id, p_cmp_path, p_cmp_pts, dur_ms=500),
            ),
            Wave(520, tl.packet_travel(pkt_c4_adjust.shape_id, p_adj_path, p_adj_pts, dur_ms=650)),
            Wave(1190, w2_c4),
        ]
    )

    # Click 5: Trained output
    tl.add_click([Wave(0, [tl.float_in(trained_out.shape_id, dur_ms=480)])])
    tl.finalize(slide)


# ---------------------------------------------------------------------------
# Slide 6 (06 / 10) — Scale & Repetition (3 clicks)
# ---------------------------------------------------------------------------
def build_slide_6(prs: Presentation, assets: dict[str, Path]) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_chrome(slide, "06 / 10", "02 / TRAINING")

    add_text_runs(
        slide,
        0.653,
        0.924,
        12.028,
        0.650,
        [
            {
                "runs": [
                    {"text": "Repeat. ", "size": 39.5, "color": INK, "bold": True},
                    {"text": "Again and again.", "size": 39.5, "color": BLUE, "bold": True},
                ]
            }
        ],
        word_wrap=False,
    )

    examples = [
        ("The color of a banana is ", "yellow."),
        ("A question can end with ", "?"),
        ("Water freezes into ", "ice."),
        ("She opened the door and ", "walked in."),
        ("Two plus two equals ", "four."),
        ("The sun rises in the ", "east."),
    ]
    feed_cards = []
    feed_highlights = []
    for i, (prefix, kw) in enumerate(examples):
        fy = 2.167 + i * (0.490 + 0.097)
        card = add_rect(
            slide,
            0.854,
            fy,
            3.650,
            0.490,
            fill_rgb=CARD_FILL,
            border_rgb=DIVIDER,
            border_pt=1.0,
            shape_type=MSO_SHAPE.ROUNDED_RECTANGLE,
            adj=0.16,
        )
        set_shape_text(
            card,
            [
                {
                    "align": PP_ALIGN.LEFT,
                    "runs": [
                        {"text": prefix, "size": 14.0, "color": INK},
                        {"text": kw, "size": 14.0, "color": INK, "bold": True},
                    ],
                }
            ],
            word_wrap=False,
            margins=(0.14, 0.10, 0.02, 0.02),
        )
        feed_cards.append(card)
        if i < 5:
            # Empty highlight frame (no text) for the 5 animated feed pulses
            hl = add_rect(
                slide,
                0.854,
                fy,
                3.650,
                0.490,
                fill_rgb=PALE_BLUE,
                border_rgb=BLUE,
                border_pt=1.75,
                shape_type=MSO_SHAPE.ROUNDED_RECTANGLE,
                adj=0.16,
            )
            set_shape_fill_alpha(hl, "E8EEFB", 38)
            feed_highlights.append(hl)

    examples_pts = [(4.504, 3.917), (5.861, 3.917)]
    repeat_pts = [
        (8.549, 5.014),
        (9.050, 5.014),
        (9.050, 6.146),
        (5.060, 6.146),
        (5.060, 5.014),
        (5.861, 5.014),
    ]
    add_route_polyline(slide, examples_pts, color=ROUTE_GRAY, width_pt=2.0, dashed=True)
    add_route_polyline(slide, repeat_pts, color=ORANGE, width_pt=2.0, dashed=True)

    machine_box = add_rect(
        slide,
        5.861,
        2.403,
        2.688,
        2.882,
        fill_rgb=HUGE_FN_BG,
        border_rgb=BORDER_BLUE_TOKEN,
        border_pt=1.5,
        shape_type=MSO_SHAPE.ROUNDED_RECTANGLE,
        adj=0.09,
    )
    slide.shapes.add_picture(
        str(assets["model_node.png"]),
        Inches(6.194),
        Inches(2.694),
        Inches(2.021),
        Inches(1.516),
    )
    lbl_the_model = add_text_runs(
        slide,
        5.961,
        4.300,
        2.488,
        0.380,
        [{"align": PP_ALIGN.CENTER, "runs": [{"text": "The model", "size": 19.5, "color": INK, "bold": True}]}],
        word_wrap=False,
    )
    lbl_trained_model = add_text_runs(
        slide,
        5.961,
        4.300,
        2.488,
        0.380,
        [{"align": PP_ALIGN.CENTER, "runs": [{"text": "Trained model", "size": 19.5, "color": BLUE, "bold": True}]}],
        word_wrap=False,
    )
    add_text_runs(
        slide,
        5.961,
        4.710,
        2.488,
        0.280,
        [{"align": PP_ALIGN.CENTER, "runs": [{"text": "Billions of parameters", "size": 12.0, "color": MUTED}]}],
        word_wrap=False,
    )

    add_text_runs(
        slide,
        5.180,
        5.639,
        3.750,
        0.300,
        [
            {
                "align": PP_ALIGN.CENTER,
                "runs": [
                    {
                        "text": "Predict → Compare → Adjust → Repeat",
                        "size": 14.0,
                        "color": BLUE,
                        "bold": True,
                    }
                ],
            }
        ],
        word_wrap=False,
    )

    add_text_runs(
        slide,
        9.681,
        2.500,
        2.826,
        0.260,
        [{"runs": [{"text": "EXAMPLES SEEN", "size": 12.0, "color": MUTED, "bold": True}]}],
        word_wrap=False,
    )
    counter_strs = ["1", "100", "10,000", "1 million", "1 billion+"]
    counter_tbs = [
        add_text_runs(
            slide,
            9.681,
            2.840,
            2.826,
            0.650,
            [{"runs": [{"text": cs, "size": 39.0, "color": BLUE, "bold": True}]}],
            word_wrap=False,
        )
        for cs in counter_strs
    ]
    add_text_runs(
        slide,
        9.681,
        3.550,
        2.826,
        0.320,
        [{"runs": [{"text": "Across vast amounts of text.", "size": 14.0, "color": MUTED}]}],
        word_wrap=False,
    )

    # Click 1 packet dots
    ex_dots = [add_packet_dot(slide, *examples_pts[0], BLUE) for _ in range(5)]
    rep_dots = [add_packet_dot(slide, *repeat_pts[0], ORANGE) for _ in range(2)]

    # Click 2: repeat summary
    summary_tb = add_text_runs(
        slide,
        9.729,
        4.472,
        2.800,
        1.150,
        [
            {"space_after": 6, "runs": [{"text": "Words in context.", "size": 14.5, "color": INK, "bold": True}]},
            {"space_after": 6, "runs": [{"text": "Patterns in sentences.", "size": 14.5, "color": INK, "bold": True}]},
            {"runs": [{"text": "Ways to continue.", "size": 14.5, "color": INK, "bold": True}]},
        ],
    )

    # Click 3: feed dim scrim + learned pattern
    feed_scrim = add_rect(
        slide, 0.800, 2.100, 3.760, 3.550, fill_rgb=BG_CREAM, border_rgb=None, no_shadow=True
    )
    set_shape_fill_alpha(feed_scrim, "F5F2E9", 57)

    learned_tb = add_text_runs(
        slide,
        0.972,
        6.361,
        11.389,
        0.400,
        [
            {
                "align": PP_ALIGN.CENTER,
                "runs": [
                    {"text": "Language patterns become ", "size": 21.0, "color": INK, "bold": True},
                    {"text": "model parameters.", "size": 21.0, "color": BLUE, "bold": True},
                ],
            }
        ],
        word_wrap=False,
    )

    tl = SlideTimeline()
    p_ex_path, p_ex_pts = points_to_motion_path(examples_pts)
    p_rep_path, p_rep_pts = points_to_motion_path(repeat_pts)

    # Click 1: 5 waves (650ms cadence)
    c1_waves: list[Wave] = []
    for p_idx in range(5):
        items = []
        if p_idx > 0:
            items.append(tl.fade_out(counter_tbs[p_idx - 1].shape_id, dur_ms=160))
            items.append(tl.fade_in(counter_tbs[p_idx].shape_id, dur_ms=200))
        items.append(tl.fade_in(feed_highlights[p_idx].shape_id, dur_ms=140))
        items.append(tl.fade_out(feed_highlights[p_idx].shape_id, dur_ms=180, delay_ms=420))
        items.extend(tl.packet_travel(ex_dots[p_idx].shape_id, p_ex_path, p_ex_pts, dur_ms=480))
        if p_idx == 0:
            items.extend(tl.packet_travel(rep_dots[0].shape_id, p_rep_path, p_rep_pts, dur_ms=620, delay_ms=60))
        elif p_idx == 4:
            items.extend(tl.packet_travel(rep_dots[1].shape_id, p_rep_path, p_rep_pts, dur_ms=620, delay_ms=60))
        c1_waves.append(Wave(delay_ms=p_idx * 650, items=items))
    tl.add_click(c1_waves)

    # Click 2: repeat summary
    tl.add_click([Wave(0, [tl.float_in(summary_tb.shape_id, dur_ms=480)])])

    # Click 3: dim feed, update model label, highlight machine fill, reveal learned pattern
    tl.add_click(
        [
            Wave(
                0,
                [
                    tl.fade_in(feed_scrim.shape_id, dur_ms=420),
                    tl.fade_out(lbl_the_model.shape_id, dur_ms=200),
                    tl.fade_in(lbl_trained_model.shape_id, dur_ms=260, delay_ms=100),
                    tl.color_change(machine_box.shape_id, "E8EEFB", "fillcolor", dur_ms=400),
                    tl.float_in(learned_tb.shape_id, dur_ms=480, delay_ms=120),
                ],
            )
        ]
    )
    tl.finalize(slide)


# ---------------------------------------------------------------------------
# Slide 7 (07 / 10) — Autoregressive Inference (5 clicks)
# ---------------------------------------------------------------------------
def build_slide_7(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_chrome(slide, "07 / 10", "03 / INFERENCE")

    add_text_runs(
        slide,
        0.653,
        0.924,
        12.028,
        0.650,
        [
            {
                "runs": [
                    {"text": "One token ", "size": 39.0, "color": INK, "bold": True},
                    {"text": "at a time.", "size": 39.0, "color": BLUE, "bold": True},
                ]
            }
        ],
        word_wrap=False,
    )

    add_rect(slide, 0.812, 1.938, 11.708, 0.014, fill_rgb=DIVIDER, border_rgb=None, no_shadow=True)
    add_text_runs(
        slide,
        0.812,
        2.220,
        1.750,
        0.260,
        [{"runs": [{"text": "YOUR QUESTION", "size": 12.0, "color": MUTED, "bold": True}]}],
        word_wrap=False,
    )
    add_text_runs(
        slide,
        2.614,
        2.100,
        9.000,
        0.480,
        [{"runs": [{"text": "Why is the sky blue?", "size": 24.5, "color": INK, "bold": True}]}],
        word_wrap=False,
    )

    gen_loop_box = add_rect(
        slide,
        0.917,
        5.660,
        7.800,
        0.480,
        fill_rgb=BG_CREAM,
        border_rgb=None,
        shape_type=MSO_SHAPE.ROUNDED_RECTANGLE,
        adj=0.25,
    )
    set_shape_text(
        gen_loop_box,
        [
            {
                "align": PP_ALIGN.LEFT,
                "runs": [
                    {"text": "Context  ", "size": 15.0, "color": INK},
                    {"text": "→  ", "size": 21.0, "color": ORANGE, "bold": True},
                    {"text": "Predict & select  ", "size": 15.0, "color": INK},
                    {"text": "→  ", "size": 21.0, "color": ORANGE, "bold": True},
                    {"text": "Add to context  ", "size": 15.0, "color": BLUE, "bold": True},
                    {"text": "↶", "size": 21.0, "color": ORANGE, "bold": True},
                ],
            }
        ],
        word_wrap=False,
        margins=(0.12, 0.12, 0.02, 0.02),
    )

    add_text_runs(
        slide,
        0.931,
        6.500,
        5.800,
        0.300,
        [
            {
                "runs": [
                    {
                        "text": "The context grows. The trained parameters stay fixed.",
                        "size": 14.0,
                        "color": MUTED,
                    }
                ]
            }
        ],
        word_wrap=False,
    )
    add_text_runs(
        slide,
        9.900,
        6.528,
        2.480,
        0.280,
        [
            {
                "align": PP_ALIGN.RIGHT,
                "runs": [{"text": "Simplified token boundaries.", "size": 12.0, "color": MUTED}],
            }
        ],
        word_wrap=False,
    )

    # 5 growing bracket stages (empty rounded rectangles, swapped per click)
    bracket_sizes = [
        (1.736, 1.521),
        (3.063, 1.521),
        (4.674, 1.521),
        (6.389, 1.521),
        (11.583, 2.250),
    ]
    brackets = [
        add_rect(
            slide,
            0.826,
            2.778,
            bw,
            bh,
            fill_rgb=None,
            border_rgb=BORDER_BRACKET,
            border_pt=1.5,
            shape_type=MSO_SHAPE.ROUNDED_RECTANGLE,
            adj=0.06,
        )
        for bw, bh in bracket_sizes
    ]

    # 4 token cards + continuation
    token_specs = [
        ("The", 0.931, 1.160),
        ("sky", 2.208, 1.134),
        ("looks", 3.460, 1.519),
        ("blue", 5.099, 1.274),
    ]
    tokens = [
        add_pill_shape(
            slide,
            tx,
            3.021,
            tw,
            0.944,
            lbl,
            PALE_BLUE,
            BORDER_BLUE_TOKEN,
            BLUE,
            font_size=37.5,
            bold=True,
            adj=0.14,
        )
        for lbl, tx, tw in token_specs
    ]

    continuation = add_text_runs(
        slide,
        0.993,
        4.347,
        11.200,
        0.460,
        [
            {
                "runs": [
                    {
                        "text": "because air scatters blue light more strongly.",
                        "size": 23.5,
                        "color": INK,
                        "bold": True,
                    }
                ]
            }
        ],
        word_wrap=False,
    )

    tl = SlideTimeline()
    reveal_items = tokens + [continuation]
    for idx in range(5):
        items = [
            tl.float_in(reveal_items[idx].shape_id, dur_ms=420),
            tl.wipe_in(
                brackets[idx].shape_id,
                "down" if idx == 4 else "right",
                dur_ms=360,
                delay_ms=40,
            ),
            tl.color_change(gen_loop_box.shape_id, "E8EEFB", "fillcolor", dur_ms=200),
            tl.color_change(
                gen_loop_box.shape_id, "F5F2E9", "fillcolor", dur_ms=260, delay_ms=220
            ),
        ]
        if idx > 0:
            items.append(tl.fade_out(brackets[idx - 1].shape_id, dur_ms=160))
        tl.add_click([Wave(0, items)])
    tl.finalize(slide)


# ---------------------------------------------------------------------------
# Slide 8 (08 / 10) — Tool Use (4 clicks)
# ---------------------------------------------------------------------------
def build_slide_8(prs: Presentation, assets: dict[str, Path]) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_chrome(slide, "08 / 10", "04 / BACK TO THE IMAGE REQUEST")

    add_text_runs(
        slide,
        0.653,
        0.924,
        12.028,
        0.650,
        [
            {
                "runs": [
                    {"text": "When words ", "size": 38.0, "color": INK, "bold": True},
                    {"text": "need tools.", "size": 38.0, "color": ORANGE, "bold": True},
                ]
            }
        ],
        word_wrap=False,
    )

    add_text_runs(
        slide,
        0.875,
        1.812,
        3.850,
        0.340,
        [
            {
                "runs": [
                    {
                        "text": "“Extract this element from the image.”",
                        "size": 15.5,
                        "color": MUTED,
                    }
                ]
            }
        ],
        word_wrap=False,
    )

    slide.shapes.add_picture(
        str(assets["model_node.png"]),
        Inches(1.111),
        Inches(3.243),
        Inches(2.028),
        Inches(1.521),
    )
    add_text_runs(
        slide,
        0.993,
        4.993,
        2.264,
        0.350,
        [{"align": PP_ALIGN.CENTER, "runs": [{"text": "LLM", "size": 20.0, "color": INK, "bold": True}]}],
        word_wrap=False,
    )
    add_text_runs(
        slide,
        0.993,
        5.394,
        2.264,
        0.280,
        [{"align": PP_ALIGN.CENTER, "runs": [{"text": "Writes instructions", "size": 12.0, "color": MUTED}]}],
        word_wrap=False,
    )

    edit_tool = add_rect(
        slide,
        5.456,
        4.090,
        2.650,
        1.465,
        fill_rgb=CARD_FILL,
        border_rgb=BORDER_BRIDGE,
        border_pt=1.5,
        shape_type=MSO_SHAPE.ROUNDED_RECTANGLE,
        adj=0.14,
    )
    set_shape_text(
        edit_tool,
        [
            {"align": PP_ALIGN.CENTER, "space_after": 6, "runs": [{"text": "▧", "size": 26.0, "color": ORANGE, "bold": True}]},
            {"align": PP_ALIGN.CENTER, "runs": [{"text": "Image-editing tool", "size": 18.0, "color": INK, "bold": True}]},
        ],
        word_wrap=False,
    )

    req_pts = (
        [(3.299, 4.090)]
        + _sample_cubic((3.299, 4.090), (3.986, 4.090), (4.028, 2.701), (4.799, 2.701), 16)
    )
    params_pts = [(6.771, 3.701), (6.771, 4.090)]
    result_pts = [(8.106, 4.826), (9.986, 4.826)]

    add_route_polyline(slide, req_pts, color=ROUTE_GRAY, width_pt=2.0)
    add_route_polyline(slide, params_pts, color=ROUTE_GRAY, width_pt=2.0)
    add_route_polyline(slide, result_pts, color=ROUTE_GRAY, width_pt=2.0)

    pkt_req = add_packet_dot(slide, *req_pts[0], BLUE)
    pkt_par = add_packet_dot(slide, *params_pts[0], ORANGE)
    pkt_res = add_packet_dot(slide, *result_pts[0], ORANGE)

    # Click 1: tool-params panel
    tool_params_box = add_rect(
        slide,
        4.799,
        1.875,
        3.944,
        1.826,
        fill_rgb=NODE_FILL,
        border_rgb=BORDER_BLUE_MID,
        border_pt=1.25,
        shape_type=MSO_SHAPE.ROUNDED_RECTANGLE,
        adj=0.10,
    )
    tp_hdr = add_text_runs(
        slide,
        5.010,
        2.020,
        3.500,
        0.260,
        [{"runs": [{"text": "TOOL REQUEST · EXAMPLE", "size": 12.0, "color": BLUE, "bold": True}]}],
        word_wrap=False,
    )
    tp_rows = [
        ("Target", "Lettering"),
        ("Region", "Selected element"),
        ("Aspect ratio", "16:9"),
        ("Format", "JPEG"),
    ]
    tp_tbs = [tool_params_box, tp_hdr]
    for i, (k, v) in enumerate(tp_rows):
        ry = 2.340 + i * 0.320
        tk = add_text_runs(
            slide, 5.010, ry, 1.500, 0.280, [{"runs": [{"text": k, "size": 14.0, "color": MUTED}]}], word_wrap=False
        )
        tv = add_text_runs(
            slide,
            6.550,
            ry,
            2.000,
            0.280,
            [{"align": PP_ALIGN.RIGHT, "runs": [{"text": v, "size": 14.0, "color": INK, "bold": True}]}],
            word_wrap=False,
        )
        tp_tbs.extend([tk, tv])

    # Click 3: Execute label + tool result
    exec_lbl = add_text_runs(
        slide,
        8.600,
        4.460,
        0.950,
        0.280,
        [{"align": PP_ALIGN.CENTER, "runs": [{"text": "Execute", "size": 12.0, "color": MUTED}]}],
        word_wrap=False,
    )
    tool_result = add_rect(
        slide,
        9.986,
        3.917,
        2.382,
        1.694,
        fill_rgb=CARD_FILL,
        border_rgb=BORDER_BRIDGE,
        border_pt=1.25,
        shape_type=MSO_SHAPE.ROUNDED_RECTANGLE,
        adj=0.12,
    )
    set_shape_text(
        tool_result,
        [
            {"align": PP_ALIGN.CENTER, "space_after": 6, "runs": [{"text": "▧", "size": 29.0, "color": BLUE, "bold": True}]},
            {"align": PP_ALIGN.CENTER, "space_after": 4, "runs": [{"text": "Edited image", "size": 16.5, "color": INK, "bold": True}]},
            {"align": PP_ALIGN.CENTER, "runs": [{"text": "The tool's output", "size": 12.0, "color": MUTED}]},
        ],
        word_wrap=False,
    )

    # Click 4: weak links
    weak_lbl = add_text_runs(
        slide,
        0.986,
        6.180,
        1.950,
        0.520,
        [
            {
                "line_spacing": 1.15,
                "runs": [{"text": "What can affect\nthe result?", "size": 14.0, "color": MUTED}],
            }
        ],
    )
    weak_pills = [
        add_pill_shape(slide, 4.097, 6.229, 1.780, 0.451, "Tool selection", PEACH_PILL, PEACH_BORDER, INK, 14.0),
        add_pill_shape(slide, 7.486, 6.229, 1.520, 0.451, "Parameters", PEACH_PILL, PEACH_BORDER, INK, 14.0),
        add_pill_shape(slide, 10.676, 6.229, 1.780, 0.451, "Output quality", PEACH_PILL, PEACH_BORDER, INK, 14.0),
    ]

    tl = SlideTimeline()
    p_req_path, p_req_pts = points_to_motion_path(req_pts)
    p_par_path, p_par_pts = points_to_motion_path(params_pts)
    p_res_path, p_res_pts = points_to_motion_path(result_pts)

    # Click 1
    tl.add_click(
        [
            Wave(0, tl.packet_travel(pkt_req.shape_id, p_req_path, p_req_pts, dur_ms=620)),
            Wave(450, [tl.float_in(s.shape_id, dur_ms=420) for s in tp_tbs]),
        ]
    )
    # Click 2
    tl.add_click(
        [
            Wave(0, tl.packet_travel(pkt_par.shape_id, p_par_path, p_par_pts, dur_ms=480)),
            Wave(360, [tl.color_change(edit_tool.shape_id, "F9E7DC", "fillcolor", dur_ms=420)]),
        ]
    )
    # Click 3
    tl.add_click(
        [
            Wave(
                0,
                tl.packet_travel(pkt_res.shape_id, p_res_path, p_res_pts, dur_ms=620)
                + [tl.fade_in(exec_lbl.shape_id, dur_ms=260)],
            ),
            Wave(500, [tl.float_in(tool_result.shape_id, dur_ms=450)]),
        ]
    )
    # Click 4
    c4_items = [tl.float_in(weak_lbl.shape_id, dur_ms=400)]
    for idx, wp in enumerate(weak_pills):
        c4_items.append(tl.float_in(wp.shape_id, dur_ms=420, delay_ms=100 + idx * 100))
    tl.add_click([Wave(0, c4_items)])
    tl.finalize(slide)


# ---------------------------------------------------------------------------
# Slide 9 (09 / 10) — Text-to-Image Route (5 clicks)
# ---------------------------------------------------------------------------
def build_slide_9(prs: Presentation, assets: dict[str, Path]) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_chrome(slide, "09 / 10", "04 / ANOTHER ROUTE TO AN IMAGE")

    add_text_runs(
        slide,
        0.653,
        0.924,
        12.028,
        0.650,
        [
            {
                "runs": [
                    {"text": "Describe it. ", "size": 39.0, "color": INK, "bold": True},
                    {"text": "Generate it.", "size": 39.0, "color": BLUE, "bold": True},
                ]
            }
        ],
        word_wrap=False,
    )

    add_text_runs(
        slide,
        0.889,
        1.868,
        6.500,
        0.320,
        [
            {
                "runs": [
                    {
                        "text": "The goal: a winter-themed Chinese calligraphy title.",
                        "size": 15.0,
                        "color": MUTED,
                    }
                ]
            }
        ],
        word_wrap=False,
    )

    # Prompt panel shell
    add_rect(
        slide,
        0.854,
        2.590,
        5.181,
        3.215,
        fill_rgb=NODE_FILL,
        border_rgb=BORDER_BRIDGE,
        border_pt=1.0,
        shape_type=MSO_SHAPE.ROUNDED_RECTANGLE,
        adj=0.08,
    )
    add_text_runs(
        slide,
        1.083,
        2.770,
        3.200,
        0.260,
        [{"runs": [{"text": "LLM → DETAILED PROMPT", "size": 12.0, "color": BLUE, "bold": True}]}],
        word_wrap=False,
    )
    add_text_runs(
        slide,
        4.900,
        2.770,
        0.900,
        0.260,
        [
            {
                "align": PP_ALIGN.RIGHT,
                "runs": [{"text": "01—04", "font": "Consolas", "size": 12.0, "color": BLUE}],
            }
        ],
        word_wrap=False,
    )

    p2m_pts = [(6.035, 4.174), (7.243, 4.174)]
    i2o_pts = [(9.174, 4.174), (10.146, 4.174)]
    add_route_polyline(slide, p2m_pts, color=ROUTE_GRAY, width_pt=2.0)
    add_route_polyline(slide, i2o_pts, color=ROUTE_GRAY, width_pt=2.0)

    pkt_p2m = add_packet_dot(slide, *p2m_pts[0], BLUE)
    pkt_i2o = add_packet_dot(slide, *i2o_pts[0], ORANGE)

    add_text_runs(
        slide,
        0.875,
        6.285,
        11.583,
        0.360,
        [
            {
                "align": PP_ALIGN.CENTER,
                "runs": [
                    {"text": "Goal  ", "size": 15.0, "color": INK},
                    {"text": "→  ", "size": 19.0, "color": ORANGE, "bold": True},
                    {"text": "Detailed prompt  ", "size": 15.0, "color": BLUE, "bold": True},
                    {"text": "→  ", "size": 19.0, "color": ORANGE, "bold": True},
                    {"text": "Image model  ", "size": 15.0, "color": INK},
                    {"text": "→  ", "size": 19.0, "color": ORANGE, "bold": True},
                    {"text": "New image", "size": 15.0, "color": INK},
                ],
            }
        ],
        word_wrap=False,
    )

    # Clicks 1, 2, 3: 3 prompt sections
    sec_specs = [
        (3.118, 0.720, "Subject", "The Chinese title “Winter in Jinan”."),
        (3.838, 0.720, "Style", "Expressive black brush calligraphy."),
        (
            4.558,
            0.928,
            "Layout & output",
            "One line. Complete strokes. Isolated lettering.\nNo scenery. Transparent background.",
        ),
    ]
    sec_groups = []
    for sy, sh, hdr, body in sec_specs:
        hl = add_rect(
            slide, 1.083, sy, 4.722, 0.014, fill_rgb=DIVIDER, border_rgb=None, no_shadow=True
        )
        tb = add_text_runs(
            slide,
            1.083,
            sy + 0.080,
            4.722,
            sh - 0.100,
            [
                {"space_after": 3, "runs": [{"text": hdr, "size": 12.0, "color": MUTED, "bold": True}]},
                {"line_spacing": 1.15, "runs": [{"text": body, "size": 14.0, "color": INK}]},
            ],
        )
        sec_groups.append([hl, tb])

    # Click 4: Image model
    img_model = add_rect(
        slide,
        7.243,
        3.444,
        1.931,
        1.562,
        fill_rgb=PALE_ORANGE,
        border_rgb=BORDER_IMAGE_MODEL,
        border_pt=1.5,
        shape_type=MSO_SHAPE.ROUNDED_RECTANGLE,
        adj=0.14,
    )
    set_shape_text(
        img_model,
        [
            {"align": PP_ALIGN.CENTER, "space_after": 6, "runs": [{"text": "✦", "size": 28.0, "color": ORANGE, "bold": True}]},
            {"align": PP_ALIGN.CENTER, "runs": [{"text": "Image model", "size": 17.5, "color": INK, "bold": True}]},
        ],
        word_wrap=False,
    )

    # Click 5: Generated card
    gen_card = add_rect(
        slide,
        10.146,
        2.924,
        2.451,
        2.368,
        fill_rgb=DIAL_CARD_FILL,
        border_rgb=BORDER_BRIDGE,
        border_pt=1.25,
        shape_type=MSO_SHAPE.ROUNDED_RECTANGLE,
        adj=0.10,
    )
    gen_cb = slide.shapes.add_picture(
        str(assets["checkerboard_bg.png"]),
        Inches(10.299),
        Inches(3.076),
        Inches(2.146),
        Inches(1.431),
    )
    gen_img = slide.shapes.add_picture(
        str(assets["generated_calligraphy.png"]),
        Inches(10.299),
        Inches(3.434),
        Inches(2.146),
        Inches(0.715),
    )
    gen_title = add_text_runs(
        slide,
        10.299,
        4.620,
        2.146,
        0.300,
        [{"align": PP_ALIGN.CENTER, "runs": [{"text": "A new image", "size": 15.0, "color": INK, "bold": True}]}],
        word_wrap=False,
    )
    gen_sub = add_text_runs(
        slide,
        10.299,
        4.940,
        2.146,
        0.260,
        [{"align": PP_ALIGN.CENTER, "runs": [{"text": "Newly generated example", "size": 12.0, "color": MUTED}]}],
        word_wrap=False,
    )

    tl = SlideTimeline()
    p_p2m_path, p_p2m_pts = points_to_motion_path(p2m_pts)
    p_i2o_path, p_i2o_pts = points_to_motion_path(i2o_pts)

    for grp in sec_groups:
        tl.add_click([Wave(0, [tl.float_in(s.shape_id, dur_ms=420) for s in grp])])

    tl.add_click(
        [
            Wave(0, tl.packet_travel(pkt_p2m.shape_id, p_p2m_path, p_p2m_pts, dur_ms=580)),
            Wave(
                440,
                [
                    tl.float_in(img_model.shape_id, dur_ms=420),
                    tl.scale_pulse(img_model.shape_id, peak_pct=105000, dur_ms=460, delay_ms=260),
                ],
            ),
        ]
    )

    tl.add_click(
        [
            Wave(0, tl.packet_travel(pkt_i2o.shape_id, p_i2o_path, p_i2o_pts, dur_ms=580)),
            Wave(
                440,
                [
                    tl.float_in(s.shape_id, dur_ms=440)
                    for s in (gen_card, gen_cb, gen_img, gen_title, gen_sub)
                ],
            ),
        ]
    )
    tl.finalize(slide)


# ---------------------------------------------------------------------------
# Slide 10 (10 / 10) — Takeaway (2 clicks)
# ---------------------------------------------------------------------------
def build_slide_10(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_chrome(slide, "10 / 10", "THE IDEA TO TAKE AWAY")

    add_text_runs(
        slide,
        0.653,
        0.924,
        12.028,
        1.250,
        [
            {
                "line_spacing": 1.12,
                "runs": [
                    {"text": "Understand the model.\n", "size": 41.5, "color": INK, "bold": True},
                    {"text": "Use it better.", "size": 41.5, "color": BLUE, "bold": True},
                ],
            }
        ],
    )

    add_pill_shape(
        slide, 2.281, 3.007, 2.296, 0.778, "Input tokens", PALE_BLUE, BORDER_BLUE_TOKEN, BLUE, 22.5, adj=0.16
    )
    add_text_runs(
        slide,
        4.944,
        3.115,
        0.400,
        0.560,
        [{"align": PP_ALIGN.CENTER, "runs": [{"text": "→", "size": 31.0, "color": ORANGE, "bold": True}]}],
        v_anchor=MSO_ANCHOR.MIDDLE,
    )
    center_box = add_rect(
        slide,
        5.640,
        2.653,
        2.278,
        1.486,
        fill_rgb=CARD_FILL,
        border_rgb=BORDER_BLUE_MID,
        border_pt=1.5,
        shape_type=MSO_SHAPE.ROUNDED_RECTANGLE,
        adj=0.14,
    )
    set_shape_text(
        center_box,
        [
            {"align": PP_ALIGN.CENTER, "space_after": 6, "runs": [{"text": "f(input)", "size": 36.0, "color": INK, "bold": True}]},
            {"align": PP_ALIGN.CENTER, "runs": [{"text": "Learned parameters", "size": 14.0, "color": MUTED}]},
        ],
        word_wrap=False,
    )
    add_text_runs(
        slide,
        8.286,
        3.115,
        0.400,
        0.560,
        [{"align": PP_ALIGN.CENTER, "runs": [{"text": "→", "size": 31.0, "color": ORANGE, "bold": True}]}],
        v_anchor=MSO_ANCHOR.MIDDLE,
    )
    add_pill_shape(
        slide, 8.982, 3.007, 2.071, 0.778, "Next token", PALE_BLUE, BORDER_BLUE_TOKEN, BLUE, 22.5, adj=0.16
    )

    core_stmt = add_text_runs(
        slide,
        1.083,
        4.722,
        11.167,
        0.950,
        [
            {
                "align": PP_ALIGN.CENTER,
                "line_spacing": 1.18,
                "runs": [
                    {"text": "A parameterized function\nthat ", "size": 25.0, "color": INK, "bold": True},
                    {"text": "predicts what comes next.", "size": 25.0, "color": BLUE, "bold": True},
                ],
            }
        ],
    )
    closing_line = add_text_runs(
        slide,
        1.139,
        5.979,
        11.056,
        0.380,
        [
            {
                "align": PP_ALIGN.CENTER,
                "runs": [
                    {
                        "text": "Understand the mechanism. Choose how to work with AI.",
                        "size": 17.5,
                        "color": BLUE,
                    }
                ],
            }
        ],
        word_wrap=False,
    )

    tl = SlideTimeline()
    tl.add_click([Wave(0, [tl.float_in(core_stmt.shape_id, dur_ms=480)])])
    tl.add_click([Wave(0, [tl.float_in(closing_line.shape_id, dur_ms=480)])])
    tl.finalize(slide)


# ---------------------------------------------------------------------------
# OpenXML & State-Aware Overlap Audit (--audit)
# ---------------------------------------------------------------------------
def _boxes_overlap(
    a: tuple[int, int, int, int], b: tuple[int, int, int, int], tol: int = 20000
) -> bool:
    ax1, ay1, ax2, ay2 = a
    bx1, by1, bx2, by2 = b
    ix1, iy1 = max(ax1, bx1), max(ay1, by1)
    ix2, iy2 = min(ax2, bx2), min(ay2, by2)
    return (ix2 - ix1) > tol and (iy2 - iy1) > tol


def _is_contained(
    inner: tuple[int, int, int, int], outer: tuple[int, int, int, int]
) -> bool:
    return (
        inner[0] >= outer[0] - 5000
        and inner[1] >= outer[1] - 5000
        and inner[2] <= outer[2] + 5000
        and inner[3] <= outer[3] + 5000
    )


def audit_pptx(pptx_path: Path) -> dict:
    errors: list[str] = []
    expected_clicks = [3, 1, 4, 2, 5, 3, 5, 4, 5, 2]

    with zipfile.ZipFile(pptx_path, "r") as zf:
        pres_xml = etree.fromstring(zf.read("ppt/presentation.xml"))
        sld_sz = pres_xml.find(f"{{{NS_P}}}sldSz")
        sz_info = dict(sld_sz.attrib) if sld_sz is not None else {}
        if sz_info.get("cx") != "12192000" or sz_info.get("cy") != "6858000":
            errors.append(f"Unexpected sldSz dimensions: {sz_info}")
        if sz_info.get("type") != "screen16x9":
            errors.append(f"Expected sldSz/@type='screen16x9', got {sz_info.get('type')}")

        slide_files = sorted(
            [n for n in zf.namelist() if n.startswith("ppt/slides/slide") and n.endswith(".xml")],
            key=lambda s: int(s.rsplit("slide", 1)[1].split(".")[0]),
        )
        if len(slide_files) != 10:
            errors.append(f"Expected 10 slides, found {len(slide_files)}")

        clicks_per_slide: list[int] = []
        min_font_pt = 999.0
        bad_fonts: list[str] = []
        calcmode_errors = 0
        animclr_ns_errors = 0
        dangling_spids: list[str] = []
        state_overlaps: list[str] = []
        picture_ar_warnings: list[str] = []
        bld_exit_first_errors: list[str] = []
        timeline_state_errors: list[str] = []
        front_overlay_errors: list[str] = []

        for s_idx, sf in enumerate(slide_files, start=1):
            sld = etree.fromstring(zf.read(sf))
            tags = [etree.QName(ch).localname for ch in sld]
            for req in ("cSld", "clrMapOvr", "transition", "timing"):
                if req not in tags:
                    errors.append(f"Slide {s_idx}: missing <p:{req}>")
            if "transition" in tags and "timing" in tags:
                if tags.index("transition") > tags.index("timing"):
                    errors.append(f"Slide {s_idx}: transition appears after timing")

            # Shape registry & text bboxes & z-order
            sp_boxes: dict[int, tuple[int, int, int, int]] = {}
            sp_text: dict[int, str] = {}
            sp_z: dict[int, int] = {}
            sp_is_sp: set[int] = set()
            sp_filled_or_bordered: set[int] = set()
            sp_tree = sld.find(f".//{{{NS_P}}}cSld/{{{NS_P}}}spTree")
            for z_idx, el in enumerate(sp_tree):
                tag = etree.QName(el).localname
                if tag not in ("sp", "pic"):
                    continue
                nv = el.find(f"{{{NS_P}}}nvSpPr" if tag == "sp" else f"{{{NS_P}}}nvPicPr")
                c_nv = nv.find(f"{{{NS_P}}}cNvPr")
                spid = int(c_nv.get("id"))
                sp_z[spid] = z_idx
                spPr = el.find(f"{{{NS_P}}}spPr")
                xfrm = spPr.find(f"{{{NS_A}}}xfrm") if spPr is not None else None
                if xfrm is not None:
                    off = xfrm.find(f"{{{NS_A}}}off")
                    ext = xfrm.find(f"{{{NS_A}}}ext")
                    x, y = int(off.get("x")), int(off.get("y"))
                    cx, cy = int(ext.get("cx")), int(ext.get("cy"))
                    sp_boxes[spid] = (x, y, x + cx, y + cy)
                    if tag == "pic" and cy > 0:
                        ar = cx / cy
                        if not (
                            abs(ar - 4 / 3) < 0.02
                            or abs(ar - 3.0) < 0.02
                            or abs(ar - 1510 / 187) < 0.05
                            or abs(ar - 1660 / 187) < 0.05
                            or abs(ar - 618 / 412) < 0.02
                        ):
                            picture_ar_warnings.append(f"Slide {s_idx} pic {spid} AR={ar:.3f}")

                if tag == "sp":
                    sp_is_sp.add(spid)
                    tx_parts = [t.text for t in el.findall(f".//{{{NS_A}}}t") if t.text]
                    joined = "".join(tx_parts).strip()
                    if joined:
                        sp_text[spid] = joined
                    if spPr is not None:
                        has_fill = any(
                            spPr.find(f"{{{NS_A}}}{ft}") is not None
                            for ft in ("solidFill", "gradFill", "blipFill", "pattFill")
                        )
                        ln_el = spPr.find(f"{{{NS_A}}}ln")
                        has_border = ln_el is not None and any(
                            ln_el.find(f"{{{NS_A}}}{ft}") is not None
                            for ft in ("solidFill", "gradFill", "pattFill")
                        )
                        if has_fill or has_border:
                            sp_filled_or_bordered.add(spid)

                # Check schema order in spPr: gradFill must precede ln
                if spPr is not None:
                    sp_tags = [etree.QName(c).localname for c in spPr]
                    if "gradFill" in sp_tags and "ln" in sp_tags:
                        if sp_tags.index("gradFill") > sp_tags.index("ln"):
                            errors.append(f"Slide {s_idx} spid {spid}: gradFill after ln")

            # Font audit
            for rPr in sld.findall(f".//{{{NS_A}}}rPr"):
                sz_attr = rPr.get("sz")
                if sz_attr is not None:
                    pt_val = int(sz_attr) / 100.0
                    min_font_pt = min(min_font_pt, pt_val)
                    if pt_val < 12.0:
                        errors.append(f"Slide {s_idx}: font size {pt_val}pt < 12pt")
                for tf_el in rPr:
                    face = tf_el.get("typeface", "")
                    if face in ("Bricolage Grotesque", "DM Sans"):
                        bad_fonts.append(f"Slide {s_idx}: {face}")

            # Timing audit
            timing = sld.find(f"{{{NS_P}}}timing")
            ctn_ids = [int(c.get("id")) for c in timing.findall(f".//{{{NS_P}}}cTn")]
            if ctn_ids != list(range(1, len(ctn_ids) + 1)):
                errors.append(f"Slide {s_idx}: cTn/@id not sequential 1..N (got {ctn_ids[:10]}...)")

            for anim_el in timing.findall(f".//{{{NS_P}}}anim"):
                if "calcMode" in anim_el.attrib or anim_el.get("calcmode") != "lin":
                    calcmode_errors += 1

            for ac in timing.findall(f".//{{{NS_P}}}animClr"):
                if ac.findall(f".//{{{NS_P}}}srgbClr"):
                    animclr_ns_errors += 1

            sp_tgt_all: set[int] = set()
            for sp_tgt in timing.findall(f".//{{{NS_P}}}spTgt"):
                tgt_sid = int(sp_tgt.get("spid"))
                sp_tgt_all.add(tgt_sid)
                if tgt_sid not in sp_boxes:
                    dangling_spids.append(f"Slide {s_idx} spTgt={tgt_sid}")

            bld_spids = set()
            for bp in timing.findall(f".//{{{NS_P}}}bldLst/{{{NS_P}}}bldP"):
                sid = int(bp.get("spid"))
                if sid not in sp_boxes:
                    dangling_spids.append(f"Slide {s_idx} bldP={sid}")
                bld_spids.add(sid)

            # Click groups & chronological state simulation
            main_seq = timing.find(f".//{{{NS_P}}}cTn[@nodeType='mainSeq']")
            click_pars = list(main_seq.find(f"{{{NS_P}}}childTnLst"))
            click_effects = timing.findall(f".//{{{NS_P}}}cTn[@nodeType='clickEffect']")
            clicks_per_slide.append(len(click_effects))
            if len(click_pars) != len(click_effects):
                errors.append(
                    f"Slide {s_idx}: {len(click_pars)} click groups vs {len(click_effects)} clickEffect"
                )

            first_event: dict[int, str] = {}
            visible = set(sp_boxes.keys()) - bld_spids
            for step_idx in range(0, len(click_pars) + 1):
                if step_idx > 0:
                    c_par = click_pars[step_idx - 1]
                    c_child = c_par.find(f"{{{NS_P}}}cTn/{{{NS_P}}}childTnLst")
                    waves = list(c_child) if c_child is not None else [c_par]
                    for w_idx, w_par in enumerate(waves):
                        w_ctn = w_par.find(f"{{{NS_P}}}cTn")
                        if w_ctn is not None and w_ctn.get("presetClass") in ("entr", "exit"):
                            eff_ctns = [w_ctn]
                        else:
                            w_child = (
                                w_ctn.find(f"{{{NS_P}}}childTnLst") if w_ctn is not None else None
                            )
                            eff_ctns = [
                                e_par.find(f"{{{NS_P}}}cTn")
                                for e_par in (list(w_child) if w_child is not None else [])
                                if e_par.find(f"{{{NS_P}}}cTn") is not None
                            ]
                        events = []
                        for o_idx, e_ctn in enumerate(eff_ctns):
                            pclass = e_ctn.get("presetClass")
                            if pclass not in ("entr", "exit"):
                                continue
                            cond = e_ctn.find(f"{{{NS_P}}}stCondLst/{{{NS_P}}}cond")
                            d_raw = cond.get("delay", "0") if cond is not None else "0"
                            d_ms = int(d_raw) if d_raw.isdigit() else 0
                            targets = sorted(
                                {int(st.get("spid")) for st in e_ctn.findall(f".//{{{NS_P}}}spTgt")}
                            )
                            events.append((d_ms, 0 if pclass == "entr" else 1, o_idx, pclass, e_ctn, targets))
                        events.sort(key=lambda t: (t[0], t[1], t[2]))
                        for d_ms, _, _, pclass, e_ctn, targets in events:
                            for sid in targets:
                                first_event.setdefault(sid, pclass)
                                if pclass == "entr":
                                    if sid in visible:
                                        timeline_state_errors.append(
                                            f"Slide {s_idx} click {step_idx} wave {w_idx} t={d_ms}: 'entr' on already-visible spid={sid}"
                                        )
                                    visible.add(sid)
                                elif pclass == "exit":
                                    if sid not in visible:
                                        timeline_state_errors.append(
                                            f"Slide {s_idx} click {step_idx} wave {w_idx} t={d_ms}: 'exit' on already-hidden spid={sid}"
                                        )
                                    vis_sets = [
                                        sv.get("val")
                                        for sv in e_ctn.findall(f".//{{{NS_P}}}set/{{{NS_P}}}to/{{{NS_P}}}strVal")
                                    ]
                                    if vis_sets and vis_sets[-1] == "hidden":
                                        visible.discard(sid)

                # Check text-bearing visible shapes for non-contained overlaps
                vis_text_ids = sorted(sid for sid in visible if sid in sp_text)
                for i in range(len(vis_text_ids)):
                    for j in range(i + 1, len(vis_text_ids)):
                        s1, s2 = vis_text_ids[i], vis_text_ids[j]
                        b1, b2 = sp_boxes[s1], sp_boxes[s2]
                        if _boxes_overlap(b1, b2) and not (_is_contained(b1, b2) or _is_contained(b2, b1)):
                            state_overlaps.append(
                                f"Slide {s_idx} step {step_idx}: '{sp_text[s1][:20]}' vs '{sp_text[s2][:20]}'"
                            )

                # Check unanimated filled/bordered empty front overlay shapes covering text-bearing shapes
                unanim_empty_front = sorted(
                    sid
                    for sid in visible
                    if sid in sp_is_sp
                    and sid in sp_filled_or_bordered
                    and sid not in sp_text
                    and sid not in bld_spids
                    and sid not in sp_tgt_all
                )
                for s_front in unanim_empty_front:
                    bf = sp_boxes[s_front]
                    for s_back in vis_text_ids:
                        if sp_z[s_front] > sp_z[s_back] and _boxes_overlap(bf, sp_boxes[s_back]):
                            front_overlay_errors.append(
                                f"Slide {s_idx} step {step_idx}: unanimated empty front spid={s_front} covers '{sp_text[s_back][:24]}' (spid={s_back})"
                            )

            for sid in sorted(bld_spids):
                if first_event.get(sid) == "exit":
                    bld_exit_first_errors.append(
                        f"Slide {s_idx} spid={sid}: first timeline event is 'exit' but shape is in <p:bldLst>"
                    )

        if clicks_per_slide != expected_clicks:
            errors.append(f"Expected clicks {expected_clicks}, got {clicks_per_slide}")
        if bad_fonts:
            errors.append(f"Disallowed fonts: {bad_fonts}")
        if calcmode_errors:
            errors.append(f"calcmode errors: {calcmode_errors}")
        if animclr_ns_errors:
            errors.append(f"animClr p:srgbClr namespace errors: {animclr_ns_errors}")
        if dangling_spids:
            errors.append(f"Dangling spids: {dangling_spids}")
        if bld_exit_first_errors:
            errors.append(f"<p:bldLst> exit-before-entr errors: {bld_exit_first_errors}")
        if timeline_state_errors:
            errors.append(f"Timeline state transition errors: {timeline_state_errors}")
        if state_overlaps:
            errors.append(f"State-concurrent text overlaps: {state_overlaps}")
        if front_overlay_errors:
            errors.append(f"Unanimated empty front overlay errors: {front_overlay_errors}")
        if picture_ar_warnings:
            errors.append(f"Picture aspect ratio warnings: {picture_ar_warnings}")

    return {
        "ok": len(errors) == 0,
        "pptx_path": str(pptx_path),
        "sldSz": sz_info,
        "slide_count": len(slide_files),
        "clicks_per_slide": clicks_per_slide,
        "total_clicks": sum(clicks_per_slide),
        "total_states": len(slide_files) + sum(clicks_per_slide),
        "min_font_pt": min_font_pt,
        "errors": errors,
    }


def build_deck(out_path: Path) -> Path:
    assets = ensure_assets()
    prs = Presentation()
    set_slide_size_16x9(prs)

    build_slide_1(prs, assets)
    build_slide_2(prs, assets)
    build_slide_3(prs, assets)
    build_slide_4(prs)
    build_slide_5(prs, assets)
    build_slide_6(prs, assets)
    build_slide_7(prs)
    build_slide_8(prs, assets)
    build_slide_9(prs, assets)
    build_slide_10(prs)

    out_path.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out_path))
    return out_path


def main() -> int:
    parser = argparse.ArgumentParser(description="Build LLM原理版_动效复刻.pptx")
    parser.add_argument("--out", type=Path, default=DEFAULT_OUT)
    parser.add_argument("--audit", action="store_true", help="Run OpenXML & overlap audit")
    args = parser.parse_args()

    out = build_deck(args.out)
    print(f"Built: {out} ({out.stat().st_size} bytes)")
    if args.audit:
        report = audit_pptx(out)
        print(json.dumps(report, indent=2, ensure_ascii=False))
        return 0 if report["ok"] else 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

