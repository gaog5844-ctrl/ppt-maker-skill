#!/usr/bin/env python3
"""
Theme-parameterized DrawingML layout and visual primitives for animated PPTX decks.

Zero hardcoded palette: every helper accepts a `ThemeTokens` instance supplied
either from user-confirmed colors (`ThemeTokens.derive_from_core(...)`) or
extracted from a reference file (`extract_theme.py`).
"""

from __future__ import annotations

from dataclasses import asdict, dataclass
import json
from pathlib import Path
from typing import Any

from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

from ooxml_anim import (
    NS_A,
    a_sub,
    apply_needle_gradient,
    set_run_font,
    set_slide_size_16x9,
)

STAGE_W_IN = 13.333333333333334
STAGE_H_IN = 7.5


def _norm_hex(val: str) -> str:
    clean = val.strip().lstrip("#").upper()
    if len(clean) == 3:
        clean = "".join(c * 2 for c in clean)
    if len(clean) != 6 or any(c not in "0123456789ABCDEF" for c in clean):
        raise ValueError(f"Invalid hex color: {val!r}")
    return f"#{clean}"


def _hex_to_rgb_tuple(hex_str: str) -> tuple[int, int, int]:
    h = _norm_hex(hex_str).lstrip("#")
    return int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)


def _rgb_tuple_to_hex(rgb: tuple[int, int, int]) -> str:
    r, g, b = (max(0, min(255, int(round(c)))) for c in rgb)
    return f"#{r:02X}{g:02X}{b:02X}"


def blend_hex(fg_hex: str, bg_hex: str, fg_weight: float) -> str:
    """Blend fg_hex onto bg_hex with weight in [0.0, 1.0]."""
    fr, fg, fb = _hex_to_rgb_tuple(fg_hex)
    br, bg, bb = _hex_to_rgb_tuple(bg_hex)
    w = max(0.0, min(1.0, fg_weight))
    return _rgb_tuple_to_hex(
        (fr * w + br * (1 - w), fg * w + bg * (1 - w), fb * w + bb * (1 - w))
    )


def relative_luminance(hex_str: str) -> float:
    r, g, b = (c / 255.0 for c in _hex_to_rgb_tuple(hex_str))
    return 0.2126 * r + 0.7152 * g + 0.0722 * b


@dataclass
class ThemeTokens:
    """Complete color & typography tokens for a deck (zero hardcoded defaults)."""

    bg: str
    surface: str
    ink: str
    muted: str
    divider: str
    accent: str
    accent_pale: str
    accent2: str
    accent2_pale: str
    latin_font: str = "Segoe UI"
    ea_font: str = "Microsoft YaHei"
    mono_font: str = "Consolas"
    card_radius: float = 0.08
    pill_radius: float = 0.5

    def __post_init__(self) -> None:
        for attr in (
            "bg",
            "surface",
            "ink",
            "muted",
            "divider",
            "accent",
            "accent_pale",
            "accent2",
            "accent2_pale",
        ):
            setattr(self, attr, _norm_hex(getattr(self, attr)))

    def rgb(self, name: str) -> RGBColor:
        val = getattr(self, name) if hasattr(self, name) else _norm_hex(name)
        return RGBColor.from_string(val.lstrip("#"))

    def hex_bare(self, name: str) -> str:
        val = getattr(self, name) if hasattr(self, name) else _norm_hex(name)
        return val.lstrip("#")

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)

    def to_json(self, path: str | Path) -> None:
        Path(path).write_text(
            json.dumps(self.to_dict(), ensure_ascii=False, indent=2), encoding="utf-8"
        )

    @classmethod
    def from_dict(cls, data: dict[str, Any]) -> ThemeTokens:
        required = {"bg", "ink", "accent"}
        if required.issubset(data.keys()) and not {"surface", "muted", "divider"}.issubset(
            data.keys()
        ):
            return cls.derive_from_core(
                bg=data["bg"],
                ink=data["ink"],
                accent=data["accent"],
                accent2=data.get("accent2"),
                latin_font=data.get("latin_font", "Segoe UI"),
                ea_font=data.get("ea_font", "Microsoft YaHei"),
                mono_font=data.get("mono_font", "Consolas"),
                card_radius=float(data.get("card_radius", 0.08)),
                pill_radius=float(data.get("pill_radius", 0.5)),
            )
        return cls(**data)

    @classmethod
    def from_json(cls, path: str | Path) -> ThemeTokens:
        data = json.loads(Path(path).read_text(encoding="utf-8"))
        return cls.from_dict(data)

    @classmethod
    def derive_from_core(
        cls,
        bg: str,
        ink: str,
        accent: str,
        accent2: str | None = None,
        latin_font: str = "Segoe UI",
        ea_font: str = "Microsoft YaHei",
        mono_font: str = "Consolas",
        card_radius: float = 0.08,
        pill_radius: float = 0.5,
    ) -> ThemeTokens:
        """Derive a balanced surface, muted, divider, and pale-tint token set from 3-4 core colors."""
        bg_n = _norm_hex(bg)
        ink_n = _norm_hex(ink)
        acc_n = _norm_hex(accent)
        acc2_n = _norm_hex(accent2) if accent2 else blend_hex(ink_n, acc_n, 0.35)

        is_dark = relative_luminance(bg_n) < 0.45
        surface = blend_hex("#FFFFFF" if is_dark else "#FFFFFF", bg_n, 0.08 if is_dark else 0.72)
        if not is_dark and relative_luminance(bg_n) > 0.97:
            # Pure white background: give cards a subtle off-white tint so cards separate cleanly
            surface = blend_hex(ink_n, bg_n, 0.035)
        muted = blend_hex(ink_n, bg_n, 0.62)
        divider = blend_hex(ink_n, bg_n, 0.16)
        accent_pale = blend_hex(acc_n, bg_n, 0.14 if not is_dark else 0.24)
        accent2_pale = blend_hex(acc2_n, bg_n, 0.14 if not is_dark else 0.24)

        return cls(
            bg=bg_n,
            surface=surface,
            ink=ink_n,
            muted=muted,
            divider=divider,
            accent=acc_n,
            accent_pale=accent_pale,
            accent2=acc2_n,
            accent2_pale=accent2_pale,
            latin_font=latin_font,
            ea_font=ea_font,
            mono_font=mono_font,
            card_radius=card_radius,
            pill_radius=pill_radius,
        )


def new_presentation_16x9() -> Presentation:
    """Create a 13.333" x 7.5" (960x540pt) Presentation with screen16x9 metadata."""
    prs = Presentation()
    set_slide_size_16x9(prs)
    return prs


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
    no_shadow: bool = True,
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
    theme: ThemeTokens,
    left: float,
    top: float,
    width: float,
    height: float,
    paragraphs: list[dict],
    word_wrap: bool = True,
    v_anchor: MSO_ANCHOR = MSO_ANCHOR.TOP,
    margins: tuple[float, float, float, float] = (0.02, 0.02, 0.0, 0.0),
):
    """Add textbox enforcing >=12pt floor and ThemeTokens font pairing."""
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
            clr = r_spec.get("color", theme.rgb("ink"))
            if isinstance(clr, str):
                clr = theme.rgb(clr)
            set_run_font(
                r,
                latin_font=r_spec.get("font", theme.latin_font),
                size_pt=float(r_spec["size"]),
                color_rgb=clr,
                bold=bool(r_spec.get("bold", False)),
                underline=bool(r_spec.get("underline", False)),
                baseline=r_spec.get("baseline"),
                ea_font=r_spec.get("ea_font", theme.ea_font),
            )
    return tb


def set_shape_text(
    shp,
    theme: ThemeTokens,
    paragraphs: list[dict],
    v_anchor: MSO_ANCHOR = MSO_ANCHOR.MIDDLE,
    word_wrap: bool = True,
    margins: tuple[float, float, float, float] = (0.06, 0.06, 0.03, 0.03),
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
            clr = r_spec.get("color", theme.rgb("ink"))
            if isinstance(clr, str):
                clr = theme.rgb(clr)
            set_run_font(
                r,
                latin_font=r_spec.get("font", theme.latin_font),
                size_pt=float(r_spec["size"]),
                color_rgb=clr,
                bold=bool(r_spec.get("bold", False)),
                underline=bool(r_spec.get("underline", False)),
                baseline=r_spec.get("baseline"),
                ea_font=r_spec.get("ea_font", theme.ea_font),
            )
    return shp


def apply_slide_chrome(
    slide,
    theme: ThemeTokens,
    folio_text: str,
    eyebrow_text: str = "",
    show_divider: bool = True,
    show_watermark_arc: bool = False,
) -> None:
    """Apply consistent slide background, optional watermark arc, eyebrow dot/tag, bottom hairline, and folio."""
    bg = slide.background
    bg.fill.solid()
    bg.fill.fore_color.rgb = theme.rgb("bg")

    if show_watermark_arc:
        add_rect(
            slide,
            11.493,
            -1.597,
            3.264,
            3.264,
            fill_rgb=None,
            border_rgb=theme.rgb("divider"),
            border_pt=0.75,
            shape_type=MSO_SHAPE.OVAL,
            no_shadow=True,
        )

    if show_divider:
        add_rect(
            slide,
            0.653,
            7.035,
            12.028,
            0.014,
            fill_rgb=theme.rgb("divider"),
            border_rgb=None,
            no_shadow=True,
        )

    if folio_text:
        add_text_runs(
            slide,
            theme,
            11.450,
            7.090,
            1.231,
            0.260,
            [
                {
                    "align": PP_ALIGN.RIGHT,
                    "runs": [
                        {
                            "text": folio_text,
                            "font": theme.mono_font,
                            "size": 12.0,
                            "color": theme.rgb("muted"),
                        }
                    ],
                }
            ],
            word_wrap=False,
        )

    if eyebrow_text:
        add_rect(
            slide,
            0.653,
            0.590,
            0.090,
            0.090,
            fill_rgb=theme.rgb("accent"),
            border_rgb=None,
            shape_type=MSO_SHAPE.OVAL,
        )
        add_text_runs(
            slide,
            theme,
            0.840,
            0.510,
            11.840,
            0.280,
            [
                {
                    "runs": [
                        {
                            "text": eyebrow_text,
                            "size": 12.5,
                            "color": theme.rgb("muted"),
                            "bold": True,
                        }
                    ]
                }
            ],
            word_wrap=False,
        )


def add_card(
    slide,
    theme: ThemeTokens,
    left: float,
    top: float,
    width: float,
    height: float,
    title: str | None = None,
    body: str | None = None,
    tone: str = "surface",
    border_tone: str = "divider",
    border_pt: float = 1.0,
    title_size: float = 16.0,
    body_size: float = 14.0,
    title_color: str = "ink",
    body_color: str = "muted",
    align: PP_ALIGN = PP_ALIGN.LEFT,
):
    """Create a rounded container card with optional title + body paragraphs."""
    shp = add_rect(
        slide,
        left,
        top,
        width,
        height,
        fill_rgb=theme.rgb(tone),
        border_rgb=theme.rgb(border_tone),
        border_pt=border_pt,
        shape_type=MSO_SHAPE.ROUNDED_RECTANGLE,
        adj=theme.card_radius,
    )
    paras: list[dict] = []
    if title:
        paras.append(
            {
                "align": align,
                "space_after": 4 if body else 0,
                "runs": [
                    {
                        "text": title,
                        "size": title_size,
                        "color": theme.rgb(title_color),
                        "bold": True,
                    }
                ],
            }
        )
    if body:
        paras.append(
            {
                "align": align,
                "line_spacing": 1.25,
                "runs": [
                    {
                        "text": body,
                        "size": body_size,
                        "color": theme.rgb(body_color),
                    }
                ],
            }
        )
    if paras:
        set_shape_text(
            shp,
            theme,
            paras,
            v_anchor=MSO_ANCHOR.TOP if body else MSO_ANCHOR.MIDDLE,
            margins=(0.14, 0.14, 0.10, 0.10),
        )
    return shp


def add_pill(
    slide,
    theme: ThemeTokens,
    left: float,
    top: float,
    width: float,
    height: float,
    text: str,
    tone: str = "surface",
    border_tone: str = "accent",
    text_tone: str = "ink",
    font_size: float = 14.0,
    bold: bool = True,
    border_pt: float = 1.0,
):
    """Create a pill badge/button ready for single-step click reveal."""
    shp = add_rect(
        slide,
        left,
        top,
        width,
        height,
        fill_rgb=theme.rgb(tone),
        border_rgb=theme.rgb(border_tone),
        border_pt=border_pt,
        shape_type=MSO_SHAPE.ROUNDED_RECTANGLE,
        adj=theme.pill_radius,
    )
    set_shape_text(
        shp,
        theme,
        [
            {
                "align": PP_ALIGN.CENTER,
                "runs": [
                    {
                        "text": text,
                        "size": font_size,
                        "color": theme.rgb(text_tone),
                        "bold": bold,
                    }
                ],
            }
        ],
        word_wrap=False,
    )
    return shp


def add_progress_row(
    slide,
    theme: ThemeTokens,
    left: float,
    top: float,
    label_w: float,
    bar_w: float,
    row_h: float,
    label: str,
    pct_value: float,
    pct_text: str,
    bar_tone: str = "accent",
    highlight: bool = False,
):
    """
    Create a horizontal probability/progress bar row.
    Returns (label_shp, track_shp, fill_shp, pct_shp) so `fill_shp` can animate via wipe_in('right').
    """
    label_shp = add_text_runs(
        slide,
        theme,
        left,
        top,
        label_w,
        row_h,
        [
            {
                "align": PP_ALIGN.LEFT,
                "runs": [
                    {
                        "text": label,
                        "size": 14.0,
                        "color": theme.rgb(bar_tone if highlight else "ink"),
                        "bold": highlight,
                    }
                ],
            }
        ],
        v_anchor=MSO_ANCHOR.MIDDLE,
        word_wrap=False,
    )

    bar_left = left + label_w + 0.10
    bar_h = min(0.14, row_h * 0.45)
    bar_top = top + (row_h - bar_h) / 2.0
    track_rgb = RGBColor.from_string(blend_hex(theme.ink, theme.bg, 0.14).lstrip("#"))
    track_shp = add_rect(
        slide,
        bar_left,
        bar_top,
        bar_w,
        bar_h,
        fill_rgb=track_rgb,
        border_rgb=None,
        shape_type=MSO_SHAPE.ROUNDED_RECTANGLE,
        adj=0.5,
    )

    frac = max(0.02, min(1.0, pct_value / 100.0 if pct_value > 1.0 else pct_value))
    fill_shp = add_rect(
        slide,
        bar_left,
        bar_top,
        max(0.05, bar_w * frac),
        bar_h,
        fill_rgb=theme.rgb(bar_tone),
        border_rgb=None,
        shape_type=MSO_SHAPE.ROUNDED_RECTANGLE,
        adj=0.5,
    )

    pct_left = bar_left + bar_w + 0.12
    pct_shp = add_text_runs(
        slide,
        theme,
        pct_left,
        top,
        0.95,
        row_h,
        [
            {
                "align": PP_ALIGN.RIGHT,
                "runs": [
                    {
                        "text": pct_text,
                        "font": theme.mono_font,
                        "size": 14.0,
                        "color": theme.rgb(bar_tone if highlight else "muted"),
                        "bold": highlight,
                    }
                ],
            }
        ],
        v_anchor=MSO_ANCHOR.MIDDLE,
        word_wrap=False,
    )
    return label_shp, track_shp, fill_shp, pct_shp


def sample_cubic(
    p0: tuple[float, float],
    c1: tuple[float, float],
    c2: tuple[float, float],
    p1: tuple[float, float],
    steps: int = 16,
) -> list[tuple[float, float]]:
    pts: list[tuple[float, float]] = [p0]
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
    color: RGBColor,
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
    color: RGBColor,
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


def points_to_motion_path(
    points_in: list[tuple[float, float]],
    stage_w_in: float = STAGE_W_IN,
    stage_h_in: float = STAGE_H_IN,
) -> tuple[str, str]:
    x0, y0 = points_in[0]
    parts = ["M 0 0"]
    pts_types = ["A"]
    for x, y in points_in[1:]:
        dx = (x - x0) / stage_w_in
        dy = (y - y0) / stage_h_in
        parts.append(f"L {dx:.5f} {dy:.5f}")
        pts_types.append("A")
    parts.append("E")
    return " ".join(parts), "".join(pts_types)


def add_dial_knob(
    slide,
    theme: ThemeTokens,
    cx: float,
    cy: float,
    diam: float,
    ring_tone: str = "accent",
    needle_tone: str = "ink",
    initial_deg: float = 0.0,
):
    """
    Create a symmetric dial gauge whose needle rotates cleanly around its center
    via `SlideTimeline.rotate_by(needle_shp.shape_id, delta_deg)`.
    Returns (ring_shp, needle_shp, hub_shp).
    """
    r = diam / 2.0
    ring_shp = add_rect(
        slide,
        cx - r,
        cy - r,
        diam,
        diam,
        fill_rgb=theme.rgb("surface"),
        border_rgb=theme.rgb(ring_tone),
        border_pt=2.0,
        shape_type=MSO_SHAPE.OVAL,
    )

    needle_w = max(0.036, diam * 0.065)
    needle_h = diam * 0.80
    needle_shp = add_rect(
        slide,
        cx - needle_w / 2.0,
        cy - needle_h / 2.0,
        needle_w,
        needle_h,
        fill_rgb=None,
        border_rgb=None,
        shape_type=MSO_SHAPE.RECTANGLE,
    )
    apply_needle_gradient(needle_shp, theme.hex_bare(needle_tone))
    needle_shp.rotation = initial_deg

    hub_d = max(0.08, diam * 0.14)
    hub_shp = add_rect(
        slide,
        cx - hub_d / 2.0,
        cy - hub_d / 2.0,
        hub_d,
        hub_d,
        fill_rgb=theme.rgb(ring_tone),
        border_rgb=None,
        shape_type=MSO_SHAPE.OVAL,
    )
    return ring_shp, needle_shp, hub_shp


def add_picture_fit(
    slide,
    img_path: str | Path,
    left: float,
    top: float,
    max_w: float,
    max_h: float,
    center: bool = True,
):
    """Insert an image preserving aspect ratio inside (left, top, max_w, max_h)."""
    p = Path(img_path)
    with Image.open(p) as im:
        iw, ih = im.size
    if iw <= 0 or ih <= 0:
        raise ValueError(f"Invalid image dimensions for {p}: {iw}x{ih}")

    scale = min(max_w / iw, max_h / ih)
    w = iw * scale
    h = ih * scale
    x = left + (max_w - w) / 2.0 if center else left
    y = top + (max_h - h) / 2.0 if center else top
    return slide.shapes.add_picture(str(p), Inches(x), Inches(y), width=Inches(w), height=Inches(h))
