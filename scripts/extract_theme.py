#!/usr/bin/env python3
"""
Extract a ThemeTokens JSON palette and font pairing from a reference file:
- .pptx (inspects slides & theme1.xml)
- .html / .htm / .css (inspects :root variables, hex colors, font-family)
- .png / .jpg / .jpeg / .webp (quantizes canvas & accent colors via Pillow)

Usage:
    python extract_theme.py <input_path> [--out theme.json]
"""

from __future__ import annotations

import argparse
from collections import Counter
import colorsys
import json
from pathlib import Path
import re
import sys
import zipfile

from lxml import etree
from PIL import Image

THIS_DIR = Path(__file__).resolve().parent
if str(THIS_DIR) not in sys.path:
    sys.path.insert(0, str(THIS_DIR))

from ppt_components import ThemeTokens, relative_luminance  # noqa: E402

NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"


def _hex_to_hsv(hex_str: str) -> tuple[float, float, float]:
    h = hex_str.lstrip("#")
    r, g, b = int(h[0:2], 16) / 255.0, int(h[2:4], 16) / 255.0, int(h[4:6], 16) / 255.0
    return colorsys.rgb_to_hsv(r, g, b)


def _color_dist(c1: str, c2: str) -> float:
    h1, h2 = c1.lstrip("#"), c2.lstrip("#")
    r1, g1, b1 = int(h1[0:2], 16), int(h1[2:4], 16), int(h1[4:6], 16)
    r2, g2, b2 = int(h2[0:2], 16), int(h2[2:4], 16), int(h2[4:6], 16)
    return ((r1 - r2) ** 2 + (g1 - g2) ** 2 + (b1 - b2) ** 2) ** 0.5


def _pick_core_from_counts(
    bg_candidates: Counter[str],
    all_counts: Counter[str],
    latin_font: str = "Segoe UI",
    ea_font: str = "Microsoft YaHei",
) -> ThemeTokens:
    bg = bg_candidates.most_common(1)[0][0] if bg_candidates else "#FFFFFF"
    bg_lum = relative_luminance(bg)
    is_dark_bg = bg_lum < 0.45

    # Pick contrasting ink (darkest frequent neutral for light bg, lightest for dark bg)
    ink_candidates: list[tuple[int, str]] = []
    for hx, cnt in all_counts.items():
        if _color_dist(hx, bg) < 80:
            continue
        _, sat, _ = _hex_to_hsv(hx)
        lum = relative_luminance(hx)
        if is_dark_bg and lum > 0.65 and sat < 0.45:
            ink_candidates.append((cnt, hx))
        elif (not is_dark_bg) and lum < 0.25 and sat < 0.78:
            ink_candidates.append((cnt, hx))
    if ink_candidates:
        ink_candidates.sort(key=lambda pair: (-pair[0], relative_luminance(pair[1]) * (-1 if is_dark_bg else 1)))
        ink = ink_candidates[0][1]
    else:
        ink = "#F1F5F9" if is_dark_bg else "#132B49"

    # Pick top 2 saturated, distinct accents
    accents: list[str] = []
    scored_accents: list[tuple[float, str]] = []
    for hx, cnt in all_counts.items():
        if _color_dist(hx, bg) < 60 or _color_dist(hx, ink) < 55:
            continue
        _, sat, val = _hex_to_hsv(hx)
        if sat >= 0.35 and 0.25 <= val <= 0.96:
            scored_accents.append((cnt * (0.5 + sat), hx))
    scored_accents.sort(reverse=True)
    for _, hx in scored_accents:
        if all(_color_dist(hx, prev) >= 85 for prev in accents):
            accents.append(hx)
        if len(accents) >= 2:
            break

    accent = accents[0] if len(accents) >= 1 else ("#60A5FA" if is_dark_bg else "#2563EB")
    accent2 = accents[1] if len(accents) >= 2 else None

    return ThemeTokens.derive_from_core(
        bg=bg,
        ink=ink,
        accent=accent,
        accent2=accent2,
        latin_font=latin_font,
        ea_font=ea_font,
    )


def extract_from_pptx(path: Path) -> ThemeTokens:
    bg_counts: Counter[str] = Counter()
    all_counts: Counter[str] = Counter()
    latin_counts: Counter[str] = Counter()
    ea_counts: Counter[str] = Counter()

    with zipfile.ZipFile(path, "r") as zf:
        slide_names = sorted(n for n in zf.namelist() if re.match(r"ppt/slides/slide\d+\.xml$", n))
        for sn in slide_names:
            root = etree.fromstring(zf.read(sn))
            for srgb in root.xpath(".//p:bg//a:srgbClr/@val", namespaces={"p": NS_P, "a": NS_A}):
                bg_counts[f"#{srgb.upper()}"] += 3
            for srgb in root.xpath(".//a:srgbClr/@val", namespaces={"a": NS_A}):
                all_counts[f"#{srgb.upper()}"] += 1
            for tf in root.xpath(".//a:latin/@typeface", namespaces={"a": NS_A}):
                if tf and not tf.startswith("+"):
                    latin_counts[tf] += 1
            for tf in root.xpath(".//a:ea/@typeface", namespaces={"a": NS_A}):
                if tf and not tf.startswith("+"):
                    ea_counts[tf] += 1

        if not bg_counts and "ppt/theme/theme1.xml" in zf.namelist():
            troot = etree.fromstring(zf.read("ppt/theme/theme1.xml"))
            for srgb in troot.xpath(".//a:lt1/a:srgbClr/@val", namespaces={"a": NS_A}):
                bg_counts[f"#{srgb.upper()}"] += 1

    latin = latin_counts.most_common(1)[0][0] if latin_counts else "Segoe UI"
    ea = ea_counts.most_common(1)[0][0] if ea_counts else "Microsoft YaHei"
    return _pick_core_from_counts(bg_counts, all_counts, latin_font=latin, ea_font=ea)


def extract_from_html(path: Path) -> ThemeTokens:
    txt = path.read_text(encoding="utf-8", errors="replace")
    # Inspect <style> blocks first so embedded base64 images don't pollute counts
    style_blocks = re.findall(r"<style[^>]*>(.*?)</style>", txt, flags=re.S | re.I)
    scan_txt = "\n".join(style_blocks) if style_blocks else txt[:250_000]

    bg_counts: Counter[str] = Counter()
    all_counts: Counter[str] = Counter()

    for var_name, hx in re.findall(r"--([a-zA-Z0-9_-]+)\s*:\s*(#[0-9a-fA-F]{3,6})", scan_txt):
        norm = "#" + ("".join(c * 2 for c in hx[1:]) if len(hx) == 4 else hx[1:]).upper()
        low = var_name.lower()
        if any(k in low for k in ("bg", "paper", "cream", "canvas", "page")):
            bg_counts[norm] += 10
        all_counts[norm] += 5

    for hx in re.findall(r"(#[0-9a-fA-F]{6})\b", scan_txt):
        norm = hx.upper()
        all_counts[norm] += 1
        lum = relative_luminance(norm)
        if lum > 0.85 or lum < 0.15:
            bg_counts[norm] += 1

    latin = "Segoe UI"
    ff = re.search(r"font-family\s*:\s*([^;}{]+)", scan_txt, flags=re.I)
    if ff:
        parts = [p.strip(" '\"") for p in ff.group(1).split(",")]
        for cand in parts:
            if cand and cand.lower() not in {"sans-serif", "serif", "monospace", "system-ui", "-apple-system"}:
                latin = cand
                break

    return _pick_core_from_counts(bg_counts, all_counts, latin_font=latin)


def extract_from_image(path: Path) -> ThemeTokens:
    with Image.open(path) as im:
        rgb_im = im.convert("RGB").resize((160, 90), Image.Resampling.BILINEAR)
        pixels = list(rgb_im.getdata())

    # Quantize to 16-step buckets so subtle compression noise merges cleanly
    def q(c: int) -> int:
        return min(255, (c // 12) * 12 + 6)

    all_counts: Counter[str] = Counter()
    bg_counts: Counter[str] = Counter()
    w, h = 160, 90
    for idx, (r, g, b) in enumerate(pixels):
        hx = f"#{q(r):02X}{q(g):02X}{q(b):02X}"
        all_counts[hx] += 1
        y, x = divmod(idx, w)
        if x < 14 or x >= w - 14 or y < 10 or y >= h - 10:
            bg_counts[hx] += 2

    return _pick_core_from_counts(bg_counts, all_counts)


def extract_theme(input_path: Path) -> ThemeTokens:
    ext = input_path.suffix.lower()
    if ext == ".pptx":
        return extract_from_pptx(input_path)
    if ext in {".html", ".htm", ".css"}:
        return extract_from_html(input_path)
    if ext in {".png", ".jpg", ".jpeg", ".webp", ".bmp"}:
        return extract_from_image(input_path)
    raise ValueError(f"Unsupported reference file type: {ext} ({input_path})")


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Extract ThemeTokens JSON from .pptx, .html, or image.")
    parser.add_argument("input_path", type=Path, help="Path to reference .pptx / .html / image")
    parser.add_argument("--out", type=Path, default=None, help="Optional JSON output path")
    args = parser.parse_args(argv)

    if not args.input_path.is_file():
        print(f"Error: file not found: {args.input_path}", file=sys.stderr)
        return 1

    tokens = extract_theme(args.input_path)
    payload = json.dumps(tokens.to_dict(), ensure_ascii=False, indent=2)
    print(payload)
    if args.out is not None:
        args.out.parent.mkdir(parents=True, exist_ok=True)
        args.out.write_text(payload, encoding="utf-8")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
