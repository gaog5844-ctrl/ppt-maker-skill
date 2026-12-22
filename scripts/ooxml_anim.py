#!/usr/bin/env python3
"""
Reusable native OpenXML animation & transition engine for python-pptx + lxml.

Implements ECMA-376 <p:transition> and <p:timing> primitives verified against
Microsoft PowerPoint 16.0 COM:
- Explicit p:sldSz/@type="screen16x9" (12192000 x 6858000 EMU)
- Strict CT_Slide child ordering (cSld, clrMapOvr, transition, timing, extLst)
- Sibling <p:par> wave wrappers with cumulative delay for afterEffect chains
- Lowercase calcmode="lin"
- DrawingML <a:srgbClr> inside <p:animClr>
- Gradient-counterweight needle fill (<a:gradFill> inserted before <a:ln>)
- Entrance (fade, float, fly, wipe, scale), Exit (omitting exit-only shapes
  from <p:bldLst>), Scale pulse, Rotate, Color Change, and Relative
  <p:animMotion> paths.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import Callable, Iterable, Sequence

from lxml import etree
import pptx
from pptx.dml.color import RGBColor
from pptx.util import Pt

NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS_P14 = "http://schemas.microsoft.com/office/powerpoint/2010/main"

NSMAP = {"p": NS_P, "a": NS_A, "p14": NS_P14}


def p_el(tag: str, attrib: dict[str, str] | None = None) -> etree._Element:
    return etree.Element(f"{{{NS_P}}}{tag}", attrib or {})


def p_sub(
    parent: etree._Element, tag: str, attrib: dict[str, str] | None = None
) -> etree._Element:
    return etree.SubElement(parent, f"{{{NS_P}}}{tag}", attrib or {})


def a_el(tag: str, attrib: dict[str, str] | None = None) -> etree._Element:
    return etree.Element(f"{{{NS_A}}}{tag}", attrib or {})


def a_sub(
    parent: etree._Element, tag: str, attrib: dict[str, str] | None = None
) -> etree._Element:
    return etree.SubElement(parent, f"{{{NS_A}}}{tag}", attrib or {})


def set_slide_size_16x9(prs: pptx.Presentation) -> None:
    """Enforce exact 13.333" x 7.5" (1920x1080 @ 144dpi) with type="screen16x9"."""
    prs.slide_width = 12192000
    prs.slide_height = 6858000
    sld_sz = prs._element.find(f"{{{NS_P}}}sldSz")
    if sld_sz is not None:
        sld_sz.set("cx", "12192000")
        sld_sz.set("cy", "6858000")
        sld_sz.set("type", "screen16x9")


def set_run_font(
    run,
    latin_font: str = "Segoe UI",
    size_pt: float = 14.0,
    color_rgb: RGBColor | None = None,
    bold: bool = False,
    underline: bool = False,
    baseline: int | None = None,
    ea_font: str = "Microsoft YaHei",
) -> None:
    """Apply run font formatting with strict >=12pt floor and latin/ea/cs schema order."""
    if size_pt < 12.0:
        raise ValueError(f"Typography floor violation: size_pt={size_pt} < 12.0")
    run.font.name = latin_font
    run.font.size = Pt(size_pt)
    run.font.bold = bold
    if underline:
        run.font.underline = True
    if color_rgb is not None:
        run.font.color.rgb = color_rgb

    rPr = run._r.get_or_add_rPr()
    if baseline is not None:
        rPr.set("baseline", str(baseline))

    # Ensure <a:ea> and <a:cs> follow schema order (latin, ea, cs)
    for tag in ("ea", "cs"):
        for old in list(rPr.findall(f"{{{NS_A}}}{tag}")):
            rPr.remove(old)

    latin = rPr.find(f"{{{NS_A}}}latin")
    ea_el = a_el("ea", {"typeface": ea_font})
    cs_el = a_el("cs", {"typeface": latin_font})
    if latin is not None:
        idx = list(rPr).index(latin)
        rPr.insert(idx + 1, ea_el)
        rPr.insert(idx + 2, cs_el)
    else:
        rPr.append(ea_el)
        rPr.append(cs_el)


def set_shape_fill_alpha(shape, hex_rgb: str, alpha_pct: int) -> None:
    """Set solid fill color with alpha (0..100, e.g. 87 => 87000)."""
    shape.fill.solid()
    shape.fill.fore_color.rgb = RGBColor.from_string(hex_rgb.lstrip("#"))
    spPr = shape._element.spPr
    solid_fill = spPr.find(f"{{{NS_A}}}solidFill")
    if solid_fill is not None:
        srgb = solid_fill.find(f"{{{NS_A}}}srgbClr")
        if srgb is not None:
            for old in list(srgb.findall(f"{{{NS_A}}}alpha")):
                srgb.remove(old)
            a_sub(srgb, "alpha", {"val": str(alpha_pct * 1000)})


def apply_needle_gradient(shape, hex_rgb: str) -> None:
    """
    Style a symmetric dial-needle rectangle so only the top half (0%..49%) is
    opaque and the bottom half (50%..100%) is transparent counterweight, keeping
    the geometric pivot at the exact dial center.

    Inserts <a:gradFill> BEFORE <a:ln> in <p:spPr> to respect CT_ShapeProperties.
    """
    spPr = shape._element.spPr
    for tag in ("noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill"):
        for old in list(spPr.findall(f"{{{NS_A}}}{tag}")):
            spPr.remove(old)

    clean_hex = hex_rgb.lstrip("#")
    grad = a_el("gradFill", {"flip": "none", "rotWithShape": "1"})
    gs_lst = a_sub(grad, "gsLst")
    stops = [
        ("0", "100000"),
        ("48000", "100000"),
        ("50000", "0"),
        ("100000", "0"),
    ]
    for pos, alpha in stops:
        gs = a_sub(gs_lst, "gs", {"pos": pos})
        clr = a_sub(gs, "srgbClr", {"val": clean_hex})
        a_sub(clr, "alpha", {"val": alpha})
    a_sub(grad, "lin", {"ang": "5400000", "scaled": "1"})

    ln = spPr.find(f"{{{NS_A}}}ln")
    if ln is not None:
        idx = list(spPr).index(ln)
        spPr.insert(idx, grad)
    else:
        spPr.append(grad)

    # Clear outline
    shape.line.fill.background()


class IdGen:
    def __init__(self, start: int = 1) -> None:
        self._next = start

    def nxt(self) -> str:
        val = str(self._next)
        self._next += 1
        return val


def build_visibility_set(
    ids: IdGen, spid: int, visible: bool = True, delay_ms: int = 0
) -> etree._Element:
    s = p_el("set")
    cb = p_sub(s, "cBhvr")
    ctn = p_sub(cb, "cTn", {"id": ids.nxt(), "dur": "1", "fill": "hold"})
    st = p_sub(ctn, "stCondLst")
    p_sub(st, "cond", {"delay": str(delay_ms)})
    tgt = p_sub(cb, "tgtEl")
    p_sub(tgt, "spTgt", {"spid": str(spid)})
    anl = p_sub(cb, "attrNameLst")
    p_sub(anl, "attrName").text = "style.visibility"
    to = p_sub(s, "to")
    p_sub(to, "strVal", {"val": "visible" if visible else "hidden"})
    return s


def build_fade_in(
    ids: IdGen, spid: int, node_type: str, dur_ms: int = 400, delay_ms: int = 0
) -> etree._Element:
    par = p_el("par")
    ctn = p_sub(
        par,
        "cTn",
        {
            "id": ids.nxt(),
            "presetID": "10",
            "presetClass": "entr",
            "presetSubtype": "0",
            "fill": "hold",
            "nodeType": node_type,
        },
    )
    p_sub(p_sub(ctn, "stCondLst"), "cond", {"delay": str(delay_ms)})
    child = p_sub(ctn, "childTnLst")
    child.append(build_visibility_set(ids, spid, visible=True, delay_ms=0))

    ae = p_sub(child, "animEffect", {"transition": "in", "filter": "fade"})
    cb = p_sub(ae, "cBhvr")
    p_sub(cb, "cTn", {"id": ids.nxt(), "dur": str(dur_ms)})
    p_sub(p_sub(cb, "tgtEl"), "spTgt", {"spid": str(spid)})
    return par


def build_fade_out(
    ids: IdGen, spid: int, node_type: str, dur_ms: int = 350, delay_ms: int = 0
) -> etree._Element:
    par = p_el("par")
    ctn = p_sub(
        par,
        "cTn",
        {
            "id": ids.nxt(),
            "presetID": "10",
            "presetClass": "exit",
            "presetSubtype": "0",
            "fill": "hold",
            "nodeType": node_type,
        },
    )
    p_sub(p_sub(ctn, "stCondLst"), "cond", {"delay": str(delay_ms)})
    child = p_sub(ctn, "childTnLst")

    ae = p_sub(child, "animEffect", {"transition": "out", "filter": "fade"})
    cb = p_sub(ae, "cBhvr")
    p_sub(cb, "cTn", {"id": ids.nxt(), "dur": str(dur_ms)})
    p_sub(p_sub(cb, "tgtEl"), "spTgt", {"spid": str(spid)})

    child.append(build_visibility_set(ids, spid, visible=False, delay_ms=dur_ms))
    return par


def build_float_in(
    ids: IdGen,
    spid: int,
    node_type: str,
    dur_ms: int = 500,
    delay_ms: int = 0,
    offset_y: str = "#ppt_y+.04",
) -> etree._Element:
    par = p_el("par")
    ctn = p_sub(
        par,
        "cTn",
        {
            "id": ids.nxt(),
            "presetID": "42",
            "presetClass": "entr",
            "presetSubtype": "0",
            "fill": "hold",
            "nodeType": node_type,
        },
    )
    p_sub(p_sub(ctn, "stCondLst"), "cond", {"delay": str(delay_ms)})
    child = p_sub(ctn, "childTnLst")
    child.append(build_visibility_set(ids, spid, visible=True, delay_ms=0))

    ae = p_sub(child, "animEffect", {"transition": "in", "filter": "fade"})
    cb1 = p_sub(ae, "cBhvr")
    p_sub(cb1, "cTn", {"id": ids.nxt(), "dur": str(dur_ms)})
    p_sub(p_sub(cb1, "tgtEl"), "spTgt", {"spid": str(spid)})

    anim_y = p_sub(child, "anim", {"calcmode": "lin", "valueType": "num"})
    cb2 = p_sub(anim_y, "cBhvr", {"additive": "base"})
    p_sub(cb2, "cTn", {"id": ids.nxt(), "dur": str(dur_ms), "fill": "hold"})
    p_sub(p_sub(cb2, "tgtEl"), "spTgt", {"spid": str(spid)})
    p_sub(p_sub(cb2, "attrNameLst"), "attrName").text = "ppt_y"
    tav = p_sub(anim_y, "tavLst")
    t0 = p_sub(tav, "tav", {"tm": "0"})
    p_sub(p_sub(t0, "val"), "strVal", {"val": offset_y})
    t1 = p_sub(tav, "tav", {"tm": "100000"})
    p_sub(p_sub(t1, "val"), "strVal", {"val": "#ppt_y"})
    return par


def build_fly_in(
    ids: IdGen,
    spid: int,
    node_type: str,
    direction: str = "bottom",
    dur_ms: int = 450,
    delay_ms: int = 0,
    dist: float = 0.06,
) -> etree._Element:
    """Directional fly-in (bottom, top, left, right) paired with smooth fade."""
    cfg = {
        "bottom": ("4", "ppt_y", f"#ppt_y+{dist:.4f}", "#ppt_y"),
        "top": ("1", "ppt_y", f"#ppt_y-{dist:.4f}", "#ppt_y"),
        "right": ("2", "ppt_x", f"#ppt_x+{dist:.4f}", "#ppt_x"),
        "left": ("8", "ppt_x", f"#ppt_x-{dist:.4f}", "#ppt_x"),
    }
    subtype, attr_name, start_expr, end_expr = cfg.get(direction, cfg["bottom"])

    par = p_el("par")
    ctn = p_sub(
        par,
        "cTn",
        {
            "id": ids.nxt(),
            "presetID": "2",
            "presetClass": "entr",
            "presetSubtype": subtype,
            "fill": "hold",
            "nodeType": node_type,
        },
    )
    p_sub(p_sub(ctn, "stCondLst"), "cond", {"delay": str(delay_ms)})
    child = p_sub(ctn, "childTnLst")
    child.append(build_visibility_set(ids, spid, visible=True, delay_ms=0))

    ae = p_sub(child, "animEffect", {"transition": "in", "filter": "fade"})
    cb1 = p_sub(ae, "cBhvr")
    p_sub(cb1, "cTn", {"id": ids.nxt(), "dur": str(min(dur_ms, 280))})
    p_sub(p_sub(cb1, "tgtEl"), "spTgt", {"spid": str(spid)})

    anim = p_sub(child, "anim", {"calcmode": "lin", "valueType": "num"})
    cb2 = p_sub(anim, "cBhvr", {"additive": "base"})
    p_sub(
        cb2,
        "cTn",
        {"id": ids.nxt(), "dur": str(dur_ms), "decel": "50000", "fill": "hold"},
    )
    p_sub(p_sub(cb2, "tgtEl"), "spTgt", {"spid": str(spid)})
    p_sub(p_sub(cb2, "attrNameLst"), "attrName").text = attr_name
    tav = p_sub(anim, "tavLst")
    t0 = p_sub(tav, "tav", {"tm": "0"})
    p_sub(p_sub(t0, "val"), "strVal", {"val": start_expr})
    t1 = p_sub(tav, "tav", {"tm": "100000"})
    p_sub(p_sub(t1, "val"), "strVal", {"val": end_expr})
    return par


def build_wipe_in(
    ids: IdGen,
    spid: int,
    node_type: str,
    direction: str = "right",
    dur_ms: int = 450,
    delay_ms: int = 0,
) -> etree._Element:
    subtype_map = {"up": "1", "right": "8", "down": "4", "left": "2"}
    par = p_el("par")
    ctn = p_sub(
        par,
        "cTn",
        {
            "id": ids.nxt(),
            "presetID": "22",
            "presetClass": "entr",
            "presetSubtype": subtype_map.get(direction, "8"),
            "fill": "hold",
            "nodeType": node_type,
        },
    )
    p_sub(p_sub(ctn, "stCondLst"), "cond", {"delay": str(delay_ms)})
    child = p_sub(ctn, "childTnLst")
    child.append(build_visibility_set(ids, spid, visible=True, delay_ms=0))

    ae = p_sub(child, "animEffect", {"transition": "in", "filter": f"wipe({direction})"})
    cb = p_sub(ae, "cBhvr")
    p_sub(cb, "cTn", {"id": ids.nxt(), "dur": str(dur_ms)})
    p_sub(p_sub(cb, "tgtEl"), "spTgt", {"spid": str(spid)})
    return par


def build_scale_in(
    ids: IdGen,
    spid: int,
    node_type: str,
    from_pct: int = 65000,
    to_pct: int = 100000,
    dur_ms: int = 650,
    delay_ms: int = 0,
) -> etree._Element:
    par = p_el("par")
    ctn = p_sub(
        par,
        "cTn",
        {
            "id": ids.nxt(),
            "presetID": "23",
            "presetClass": "entr",
            "presetSubtype": "0",
            "fill": "hold",
            "nodeType": node_type,
        },
    )
    p_sub(p_sub(ctn, "stCondLst"), "cond", {"delay": str(delay_ms)})
    child = p_sub(ctn, "childTnLst")
    child.append(build_visibility_set(ids, spid, visible=True, delay_ms=0))

    ae = p_sub(child, "animEffect", {"transition": "in", "filter": "fade"})
    cb1 = p_sub(ae, "cBhvr")
    p_sub(cb1, "cTn", {"id": ids.nxt(), "dur": str(min(dur_ms, 300))})
    p_sub(p_sub(cb1, "tgtEl"), "spTgt", {"spid": str(spid)})

    asc = p_sub(child, "animScale")
    cb2 = p_sub(asc, "cBhvr")
    p_sub(cb2, "cTn", {"id": ids.nxt(), "dur": str(dur_ms), "decel": "50000", "fill": "hold"})
    p_sub(p_sub(cb2, "tgtEl"), "spTgt", {"spid": str(spid)})
    p_sub(asc, "from", {"x": str(from_pct), "y": str(from_pct)})
    p_sub(asc, "to", {"x": str(to_pct), "y": str(to_pct)})
    return par


def build_scale_pulse(
    ids: IdGen,
    spid: int,
    node_type: str,
    peak_pct: int = 105000,
    dur_ms: int = 500,
    delay_ms: int = 0,
) -> etree._Element:
    half = max(100, dur_ms // 2)
    par = p_el("par")
    ctn = p_sub(
        par,
        "cTn",
        {
            "id": ids.nxt(),
            "presetID": "6",
            "presetClass": "emph",
            "presetSubtype": "0",
            "fill": "hold",
            "nodeType": node_type,
        },
    )
    p_sub(p_sub(ctn, "stCondLst"), "cond", {"delay": str(delay_ms)})
    child = p_sub(ctn, "childTnLst")

    asc1 = p_sub(child, "animScale")
    cb1 = p_sub(asc1, "cBhvr")
    p_sub(cb1, "cTn", {"id": ids.nxt(), "dur": str(half), "fill": "hold"})
    p_sub(p_sub(cb1, "tgtEl"), "spTgt", {"spid": str(spid)})
    p_sub(asc1, "from", {"x": "100000", "y": "100000"})
    p_sub(asc1, "to", {"x": str(peak_pct), "y": str(peak_pct)})

    asc2 = p_sub(child, "animScale")
    cb2 = p_sub(asc2, "cBhvr")
    c2 = p_sub(cb2, "cTn", {"id": ids.nxt(), "dur": str(half), "fill": "hold"})
    p_sub(p_sub(c2, "stCondLst"), "cond", {"delay": str(half)})
    p_sub(p_sub(cb2, "tgtEl"), "spTgt", {"spid": str(spid)})
    p_sub(asc2, "from", {"x": str(peak_pct), "y": str(peak_pct)})
    p_sub(asc2, "to", {"x": "100000", "y": "100000"})
    return par


def build_rotate_by(
    ids: IdGen,
    spid: int,
    node_type: str,
    deg_delta: float,
    dur_ms: int = 800,
    delay_ms: int = 0,
) -> etree._Element:
    par = p_el("par")
    ctn = p_sub(
        par,
        "cTn",
        {
            "id": ids.nxt(),
            "presetID": "8",
            "presetClass": "emph",
            "presetSubtype": "0",
            "fill": "hold",
            "nodeType": node_type,
        },
    )
    p_sub(p_sub(ctn, "stCondLst"), "cond", {"delay": str(delay_ms)})
    child = p_sub(ctn, "childTnLst")

    ar = p_sub(child, "animRot", {"by": str(int(round(deg_delta * 60000)))})
    cb = p_sub(ar, "cBhvr", {"accumulate": "always"})
    p_sub(cb, "cTn", {"id": ids.nxt(), "dur": str(dur_ms), "decel": "50000", "fill": "hold"})
    p_sub(p_sub(cb, "tgtEl"), "spTgt", {"spid": str(spid)})
    p_sub(p_sub(cb, "attrNameLst"), "attrName").text = "r"
    return par


def build_color_change(
    ids: IdGen,
    spid: int,
    node_type: str,
    hex_rgb: str,
    attr_name: str = "fillcolor",
    dur_ms: int = 400,
    delay_ms: int = 0,
) -> etree._Element:
    par = p_el("par")
    ctn = p_sub(
        par,
        "cTn",
        {
            "id": ids.nxt(),
            "presetID": "6",
            "presetClass": "emph",
            "presetSubtype": "0",
            "fill": "hold",
            "nodeType": node_type,
        },
    )
    p_sub(p_sub(ctn, "stCondLst"), "cond", {"delay": str(delay_ms)})
    child = p_sub(ctn, "childTnLst")

    ac = p_sub(child, "animClr", {"clrSpc": "rgb", "dir": "cw"})
    cb = p_sub(ac, "cBhvr")
    p_sub(cb, "cTn", {"id": ids.nxt(), "dur": str(dur_ms), "fill": "hold"})
    p_sub(p_sub(cb, "tgtEl"), "spTgt", {"spid": str(spid)})
    p_sub(p_sub(cb, "attrNameLst"), "attrName").text = attr_name
    to = p_sub(ac, "to")
    a_sub(to, "srgbClr", {"val": hex_rgb.lstrip("#")})
    return par


def build_motion_path(
    ids: IdGen,
    spid: int,
    node_type: str,
    path_str: str,
    pts_types: str = "AA",
    dur_ms: int = 600,
    delay_ms: int = 0,
) -> etree._Element:
    par = p_el("par")
    ctn = p_sub(
        par,
        "cTn",
        {
            "id": ids.nxt(),
            "presetID": "42",
            "presetClass": "path",
            "presetSubtype": "0",
            "fill": "hold",
            "nodeType": node_type,
        },
    )
    p_sub(p_sub(ctn, "stCondLst"), "cond", {"delay": str(delay_ms)})
    child = p_sub(ctn, "childTnLst")

    am = p_sub(
        child,
        "animMotion",
        {
            "origin": "layout",
            "path": path_str,
            "pathEditMode": "relative",
            "rAng": "0",
            "ptsTypes": pts_types,
        },
    )
    cb = p_sub(am, "cBhvr")
    p_sub(cb, "cTn", {"id": ids.nxt(), "dur": str(dur_ms), "fill": "hold"})
    p_sub(p_sub(cb, "tgtEl"), "spTgt", {"spid": str(spid)})
    anl = p_sub(cb, "attrNameLst")
    p_sub(anl, "attrName").text = "ppt_x"
    p_sub(anl, "attrName").text = "ppt_y"
    p_sub(am, "rCtr", {"x": "0", "y": "0"})
    return par


EffectBuilder = Callable[[IdGen, str], etree._Element]


@dataclass
class EffectItem:
    spid: int
    is_entr: bool
    builder: EffectBuilder
    is_exit: bool = False
    delay_ms: int = 0


@dataclass
class Wave:
    delay_ms: int = 0
    items: list[EffectItem] = field(default_factory=list)


def _as_spids(spids: int | Iterable[int]) -> list[int]:
    if isinstance(spids, int):
        return [spids]
    return [int(s) for s in spids]


class SlideTimeline:
    """
    Collects click groups (each containing 1+ sequential/delayed Waves) and
    builds valid <p:transition>, <p:timing>, and <p:bldLst> XML for a slide.
    """

    def __init__(self) -> None:
        self._clicks: list[list[Wave]] = []
        self._entr_spids: list[int] = []
        self._entr_seen: set[int] = set()
        self._first_event: dict[int, str] = {}

    def register_entr(self, spid: int) -> None:
        if spid not in self._entr_seen:
            self._entr_seen.add(spid)
            self._entr_spids.append(spid)

    def add_click(self, waves: list[Wave]) -> None:
        for w in waves:
            ordered = sorted(
                enumerate(w.items),
                key=lambda pair: (pair[1].delay_ms, 0 if pair[1].is_entr else 1, pair[0]),
            )
            for _, item in ordered:
                if item.is_entr:
                    if item.spid not in self._first_event:
                        self._first_event[item.spid] = "entr"
                        self.register_entr(item.spid)
                elif item.is_exit:
                    if item.spid not in self._first_event:
                        self._first_event[item.spid] = "exit"
        self._clicks.append(waves)

    def add_step(self, *items: EffectItem | Sequence[EffectItem]) -> None:
        """Convenience shorthand for a single-wave click step (ideal for high-granularity clicks)."""
        flat: list[EffectItem] = []
        for entry in items:
            if isinstance(entry, EffectItem):
                flat.append(entry)
            else:
                flat.extend(entry)
        if flat:
            self.add_click([Wave(items=flat)])

    # Convenience EffectItem factories
    @staticmethod
    def fade_in(spid: int, dur_ms: int = 400, delay_ms: int = 0) -> EffectItem:
        return EffectItem(
            spid=spid,
            is_entr=True,
            delay_ms=delay_ms,
            builder=lambda ids, nt: build_fade_in(ids, spid, nt, dur_ms, delay_ms),
        )

    @staticmethod
    def fade_out(spid: int, dur_ms: int = 350, delay_ms: int = 0) -> EffectItem:
        return EffectItem(
            spid=spid,
            is_entr=False,
            is_exit=True,
            delay_ms=delay_ms,
            builder=lambda ids, nt: build_fade_out(ids, spid, nt, dur_ms, delay_ms),
        )

    @staticmethod
    def float_in(
        spid: int, dur_ms: int = 500, delay_ms: int = 0, offset_y: str = "#ppt_y+.04"
    ) -> EffectItem:
        return EffectItem(
            spid=spid,
            is_entr=True,
            delay_ms=delay_ms,
            builder=lambda ids, nt: build_float_in(
                ids, spid, nt, dur_ms, delay_ms, offset_y
            ),
        )

    @staticmethod
    def fly_in(
        spid: int,
        direction: str = "bottom",
        dur_ms: int = 450,
        delay_ms: int = 0,
        dist: float = 0.06,
    ) -> EffectItem:
        return EffectItem(
            spid=spid,
            is_entr=True,
            delay_ms=delay_ms,
            builder=lambda ids, nt: build_fly_in(
                ids, spid, nt, direction, dur_ms, delay_ms, dist
            ),
        )

    @staticmethod
    def wipe_in(
        spid: int, direction: str = "right", dur_ms: int = 450, delay_ms: int = 0
    ) -> EffectItem:
        return EffectItem(
            spid=spid,
            is_entr=True,
            delay_ms=delay_ms,
            builder=lambda ids, nt: build_wipe_in(
                ids, spid, nt, direction, dur_ms, delay_ms
            ),
        )

    @staticmethod
    def scale_in(
        spid: int,
        from_pct: int = 65000,
        to_pct: int = 100000,
        dur_ms: int = 650,
        delay_ms: int = 0,
    ) -> EffectItem:
        return EffectItem(
            spid=spid,
            is_entr=True,
            delay_ms=delay_ms,
            builder=lambda ids, nt: build_scale_in(
                ids, spid, nt, from_pct, to_pct, dur_ms, delay_ms
            ),
        )

    @staticmethod
    def scale_pulse(
        spid: int, peak_pct: int = 105000, dur_ms: int = 500, delay_ms: int = 0
    ) -> EffectItem:
        return EffectItem(
            spid=spid,
            is_entr=False,
            delay_ms=delay_ms,
            builder=lambda ids, nt: build_scale_pulse(
                ids, spid, nt, peak_pct, dur_ms, delay_ms
            ),
        )

    @staticmethod
    def rotate_by(
        spid: int, deg_delta: float, dur_ms: int = 800, delay_ms: int = 0
    ) -> EffectItem:
        return EffectItem(
            spid=spid,
            is_entr=False,
            delay_ms=delay_ms,
            builder=lambda ids, nt: build_rotate_by(
                ids, spid, nt, deg_delta, dur_ms, delay_ms
            ),
        )

    @staticmethod
    def color_change(
        spid: int,
        hex_rgb: str,
        attr_name: str = "fillcolor",
        dur_ms: int = 400,
        delay_ms: int = 0,
    ) -> EffectItem:
        return EffectItem(
            spid=spid,
            is_entr=False,
            delay_ms=delay_ms,
            builder=lambda ids, nt: build_color_change(
                ids, spid, nt, hex_rgb, attr_name, dur_ms, delay_ms
            ),
        )

    @staticmethod
    def motion_path(
        spid: int,
        path_str: str,
        pts_types: str = "AA",
        dur_ms: int = 600,
        delay_ms: int = 0,
    ) -> EffectItem:
        return EffectItem(
            spid=spid,
            is_entr=False,
            delay_ms=delay_ms,
            builder=lambda ids, nt: build_motion_path(
                ids, spid, nt, path_str, pts_types, dur_ms, delay_ms
            ),
        )

    @classmethod
    def packet_travel(
        cls,
        spid: int,
        path_str: str,
        pts_types: str = "AA",
        dur_ms: int = 600,
        delay_ms: int = 0,
    ) -> list[EffectItem]:
        """Reveal packet dot, animate along path_str, then hide dot cleanly."""
        fade_in_dur = min(100, max(40, dur_ms // 4))
        fade_out_dur = min(120, max(40, dur_ms // 4))
        fade_out_delay = delay_ms + max(0, dur_ms - fade_out_dur)
        return [
            cls.fade_in(spid, dur_ms=fade_in_dur, delay_ms=delay_ms),
            cls.motion_path(spid, path_str, pts_types, dur_ms=dur_ms, delay_ms=delay_ms),
            cls.fade_out(spid, dur_ms=fade_out_dur, delay_ms=fade_out_delay),
        ]

    @classmethod
    def replace_stage(
        cls,
        old_spids: int | Iterable[int],
        new_spids: int | Iterable[int],
        enter_mode: str = "fade_in",
        exit_dur_ms: int = 250,
        enter_dur_ms: int = 350,
        enter_delay_ms: int = 100,
        direction: str = "right",
    ) -> list[EffectItem]:
        """
        Fade out `old_spids` and enter `new_spids` cleanly in the same click wave
        so multi-stage content occupies the same coordinates without overlap during playback.
        """
        items: list[EffectItem] = [
            cls.fade_out(s, dur_ms=exit_dur_ms, delay_ms=0) for s in _as_spids(old_spids)
        ]
        for s in _as_spids(new_spids):
            if enter_mode == "float_in":
                items.append(cls.float_in(s, dur_ms=enter_dur_ms, delay_ms=enter_delay_ms))
            elif enter_mode == "fly_in":
                items.append(
                    cls.fly_in(s, direction=direction, dur_ms=enter_dur_ms, delay_ms=enter_delay_ms)
                )
            elif enter_mode == "wipe_in":
                items.append(
                    cls.wipe_in(s, direction=direction, dur_ms=enter_dur_ms, delay_ms=enter_delay_ms)
                )
            elif enter_mode == "scale_in":
                items.append(cls.scale_in(s, dur_ms=enter_dur_ms, delay_ms=enter_delay_ms))
            else:
                items.append(cls.fade_in(s, dur_ms=enter_dur_ms, delay_ms=enter_delay_ms))
        return items

    def finalize(
        self,
        slide: pptx.slide.Slide,
        transition_tag: str = "fade",
        spd: str = "med",
        transition_attrs: dict[str, str] | None = None,
    ) -> None:
        trans = p_el("transition", {"spd": spd})
        p_sub(trans, transition_tag, transition_attrs or {})

        ids = IdGen(1)
        timing = p_el("timing")
        tn_lst = p_sub(timing, "tnLst")
        root_par = p_sub(tn_lst, "par")
        root_ctn = p_sub(
            root_par,
            "cTn",
            {"id": ids.nxt(), "dur": "indefinite", "restart": "never", "nodeType": "tmRoot"},
        )
        root_child = p_sub(root_ctn, "childTnLst")
        seq = p_sub(root_child, "seq", {"concurrent": "1", "nextAc": "seek"})
        main_ctn = p_sub(
            seq, "cTn", {"id": ids.nxt(), "dur": "indefinite", "nodeType": "mainSeq"}
        )
        main_child = p_sub(main_ctn, "childTnLst")

        for waves in self._clicks:
            if not waves:
                continue
            outer_par = p_sub(main_child, "par")
            outer_ctn = p_sub(outer_par, "cTn", {"id": ids.nxt(), "fill": "hold"})
            p_sub(p_sub(outer_ctn, "stCondLst"), "cond", {"delay": "indefinite"})
            outer_child = p_sub(outer_ctn, "childTnLst")

            for w_idx, wave in enumerate(waves):
                if not wave.items:
                    continue
                wave_par = p_sub(outer_child, "par")
                wave_ctn = p_sub(wave_par, "cTn", {"id": ids.nxt(), "fill": "hold"})
                p_sub(p_sub(wave_ctn, "stCondLst"), "cond", {"delay": str(wave.delay_ms)})
                wave_child = p_sub(wave_ctn, "childTnLst")

                for i_idx, item in enumerate(wave.items):
                    if i_idx == 0:
                        nt = "clickEffect" if w_idx == 0 else "afterEffect"
                    else:
                        nt = "withEffect"
                    wave_child.append(item.builder(ids, nt))

        prev_c = p_sub(p_sub(seq, "prevCondLst"), "cond", {"evt": "onPrev", "delay": "0"})
        p_sub(p_sub(prev_c, "tgtEl"), "sldTgt")
        next_c = p_sub(p_sub(seq, "nextCondLst"), "cond", {"evt": "onNext", "delay": "0"})
        p_sub(p_sub(next_c, "tgtEl"), "sldTgt")

        bld_lst = p_sub(timing, "bldLst")
        for spid in self._entr_spids:
            p_sub(bld_lst, "bldP", {"spid": str(spid), "grpId": "0"})

        # Insert respecting CT_Slide._tag_seq:
        # ('p:cSld', 'p:clrMapOvr', 'p:transition', 'p:timing', 'p:extLst')
        sld = slide._element
        for old in list(sld.findall(f"{{{NS_P}}}transition")):
            sld.remove(old)
        for old in list(sld.findall(f"{{{NS_P}}}timing")):
            sld.remove(old)

        ext_lst = sld.find(f"{{{NS_P}}}extLst")
        if ext_lst is not None:
            idx = list(sld).index(ext_lst)
            sld.insert(idx, trans)
            sld.insert(idx + 1, timing)
        else:
            sld.append(trans)
            sld.append(timing)
