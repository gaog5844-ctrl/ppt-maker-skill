#!/usr/bin/env python3
"""
PPT-Ready HTML Contract Validator & Zero-Guess Layout/Animation Spec Extractor.

Uses local Chrome / Edge / Playwright Chromium at an exact 1920x1080 unscaled
stage to validate PPT-Ready contract compliance and extract exact inch
coordinates (px / 144.0), font sizes (px * 0.5 pt), colors, SVG motion path
samples, and click-step animation directives for 1:1 native `.pptx` replication.

Usage:
    python extract_html_spec.py <html_path> [--validate] [--out deck_spec.json]
"""

from __future__ import annotations

import argparse
import json
import os
from pathlib import Path
import re
import sys
from typing import Any

from playwright.sync_api import sync_playwright

ALLOWED_ANIMS = {
    "fade-in",
    "fade-out",
    "float-in",
    "fly-in",
    "wipe-in",
    "scale-in",
    "scale-pulse",
    "rotate-by",
    "color-shift",
    "packet-travel",
    "replace-stage",
}

FORBIDDEN_PATTERNS: list[tuple[str, str]] = [
    (r"(?:-webkit-)?backdrop-filter\s*:", "backdrop-filter (not natively supported in PowerPoint)"),
    (r"\bfilter\s*:\s*[^;{}]*blur\(", "CSS filter: blur() (not natively supported in PowerPoint)"),
    (r"<canvas\b", "<canvas> element (cannot map 1:1 to editable native shapes)"),
    (r"\bperspective\s*:", "CSS 3D perspective (not natively supported in PowerPoint)"),
    (r"\brotate[XY]\s*\(", "CSS 3D rotateX/rotateY (not natively supported in PowerPoint)"),
    (r"\btranslateZ\s*\(", "CSS 3D translateZ (not natively supported in PowerPoint)"),
    (r"\bgetContext\s*\(\s*['\"]webgl", "WebGL context (not natively supported in PowerPoint)"),
]

COMMON_BROWSER_PATHS = [
    os.environ.get("PLAYWRIGHT_CHROME_PATH", ""),
    r"C:\Program Files\Google\Chrome\Application\chrome.exe",
    r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
    r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
    r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
    "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
    "/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge",
    "/usr/bin/google-chrome",
    "/usr/bin/google-chrome-stable",
    "/usr/bin/chromium",
    "/usr/bin/chromium-browser",
]

JS_EXTRACT = r"""
() => {
  document.body.dataset.extracting = "1";
  const vp = document.getElementById("stage-viewport");
  if (vp) vp.style.transform = "none";

  const measStyle = document.createElement("style");
  measStyle.textContent = `
    .slide, .slide * {
      transition: none !important;
      animation: none !important;
    }
    [data-step], [data-exit-step] {
      opacity: 1 !important;
      clip-path: none !important;
    }
    [data-anim="float-in"], [data-anim="fly-in"], [data-anim="scale-in"] {
      transform: none !important;
    }
  `;
  document.head.appendChild(measStyle);

  function rgbaToHexAndAlpha(str) {
    if (!str || str === "transparent" || str === "rgba(0, 0, 0, 0)") return { hex: null, alpha: 0 };
    const m = str.match(/rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)(?:\s*,\s*([\d.]+))?\s*\)/i);
    if (!m) return { hex: null, alpha: 1 };
    const hex = "#" + [m[1], m[2], m[3]].map(v => parseInt(v, 10).toString(16).padStart(2, "0")).join("").toUpperCase();
    const alpha = m[4] !== undefined ? parseFloat(m[4]) : 1.0;
    return { hex, alpha };
  }

  function r4(v) { return Math.round(v * 10000) / 10000; }

  const slides = Array.from(document.querySelectorAll(".slide"));
  const out = [];

  for (let idx = 0; idx < slides.length; idx++) {
    slides.forEach((s, i) => {
      s.style.display = i === idx ? "block" : "none";
      s.style.opacity = i === idx ? "1" : "0";
      s.style.transform = "none";
    });

    const sl = slides[idx];
    const sRect = sl.getBoundingClientRect();
    const sStyle = getComputedStyle(sl);
    const sBg = rgbaToHexAndAlpha(sStyle.backgroundColor);

    let maxStep = parseInt(sl.dataset.maxStep || "0", 10) || 0;
    const elements = [];
    const svgRoutes = {};
    const textMinChecks = [];
    const boundsViolations = [];
    const animViolations = [];

    sl.querySelectorAll("svg path, svg polyline, svg line").forEach((g, gi) => {
      if (typeof g.getTotalLength !== "function") return;
      const total = g.getTotalLength();
      if (!total || !isFinite(total)) return;
      const svg = g.closest("svg");
      const ctm = g.getScreenCTM();
      if (!ctm || !svg) return;
      const samples = [];
      const N = 16;
      for (let k = 0; k <= N; k++) {
        const pt = g.getPointAtLength((total * k) / N);
        const sp = svg.createSVGPoint();
        sp.x = pt.x; sp.y = pt.y;
        const scr = sp.matrixTransform(ctm);
        samples.push([r4((scr.x - sRect.left) / 144.0), r4((scr.y - sRect.top) / 144.0)]);
      }
      const rid = g.id || `svg_route_${idx + 1}_${gi + 1}`;
      const gs = getComputedStyle(g);
      const stroke = rgbaToHexAndAlpha(gs.stroke);
      svgRoutes["#" + rid] = {
        id: rid,
        stroke_hex: stroke.hex,
        stroke_width_pt: r4((parseFloat(gs.strokeWidth) || 2.0) * 0.5),
        dashed: !!(gs.strokeDasharray && gs.strokeDasharray !== "none"),
        step: parseInt(g.dataset.step || "0", 10) || 0,
        exit_step: parseInt(g.dataset.exitStep || "0", 10) || 0,
        anim: g.dataset.anim || null,
        dir: g.dataset.dir || null,
        points_in: samples,
      };
      maxStep = Math.max(maxStep, parseInt(g.dataset.step || "0", 10) || 0, parseInt(g.dataset.exitStep || "0", 10) || 0);
    });

    const candidates = sl.querySelectorAll("*");
    let elCounter = 0;
    candidates.forEach(el => {
      const tag = el.tagName.toLowerCase();
      if (["style", "script", "svg", "path", "line", "polyline", "circle", "rect", "defs", "marker", "polygon", "g", "br"].includes(tag)) {
        return;
      }
      const cs = getComputedStyle(el);
      if (cs.display === "none" || cs.visibility === "hidden") return;

      const rect = el.getBoundingClientRect();
      if (rect.width <= 0.5 || rect.height <= 0.5) return;

      const directText = Array.from(el.childNodes)
        .filter(n => n.nodeType === Node.TEXT_NODE)
        .map(n => n.textContent.trim())
        .join(" ")
        .trim();
      const fullText = (el.innerText || "").trim();

      const hasAttr = !!(el.dataset.step || el.dataset.exitStep || el.dataset.anim || el.dataset.role || el.dataset.rotateSteps);
      const bgInfo = rgbaToHexAndAlpha(cs.backgroundColor);
      const bdrInfo = rgbaToHexAndAlpha(cs.borderTopColor);
      const bdrW = parseFloat(cs.borderTopWidth) || 0;
      const isStyledBox = (bgInfo.hex && bgInfo.alpha > 0.01) || (bdrW > 0 && bdrInfo.alpha > 0.01);
      const isImg = tag === "img";

      const fontPx = parseFloat(cs.fontSize) || 0;
      if (directText.length > 0 && fontPx > 0) {
        textMinChecks.push({ text: directText.slice(0, 32), font_px: r4(fontPx), font_pt: r4(fontPx * 0.5) });
      }

      if (!hasAttr && !isImg && directText.length === 0 && !isStyledBox) return;

      const xPx = rect.left - sRect.left;
      const yPx = rect.top - sRect.top;
      const isDecor = el.dataset.decor === "true";
      if (!isDecor && (xPx < -16 || yPx < -16 || xPx + rect.width > 1936 || yPx + rect.height > 1096)) {
        boundsViolations.push({
          id: el.id || el.dataset.role || tag,
          text: fullText.slice(0, 24),
          box_px: [Math.round(xPx), Math.round(yPx), Math.round(rect.width), Math.round(rect.height)],
        });
      }

      const step = parseInt(el.dataset.step || "0", 10) || 0;
      const exitStep = parseInt(el.dataset.exitStep || "0", 10) || 0;
      const anim = el.dataset.anim || null;
      maxStep = Math.max(maxStep, step, exitStep);
      if (el.dataset.rotateSteps) {
        el.dataset.rotateSteps.split(",").forEach(p => {
          const st = parseInt(p.split(":")[0], 10) || 0;
          maxStep = Math.max(maxStep, st);
        });
      }
      if (anim) animViolations.push(anim);

      elCounter++;
      const colorInfo = rgbaToHexAndAlpha(cs.color);
      const item = {
        idx: elCounter,
        id: el.id || null,
        tag,
        role: el.dataset.role || (isImg ? "image" : (isStyledBox ? "box" : "text")),
        left_in: r4(xPx / 144.0),
        top_in: r4(yPx / 144.0),
        width_in: r4(rect.width / 144.0),
        height_in: r4(rect.height / 144.0),
        bg_hex: bgInfo.hex,
        bg_alpha: r4(bgInfo.alpha),
        border_hex: bdrW > 0 ? bdrInfo.hex : null,
        border_pt: r4(bdrW * 0.5),
        border_radius_px: r4(parseFloat(cs.borderTopLeftRadius) || 0),
        color_hex: colorInfo.hex,
        font_family: (cs.fontFamily || "").split(",")[0].replace(/['"]/g, "").trim(),
        font_size_pt: r4(fontPx * 0.5),
        font_weight: cs.fontWeight,
        text_align: cs.textAlign,
        text: directText || (hasAttr && fullText.length <= 240 ? fullText : ""),
        step,
        exit_step: exitStep,
        anim,
        dir: el.dataset.dir || null,
        dur_ms: el.dataset.dur ? parseInt(el.dataset.dur, 10) : null,
        delay_ms: el.dataset.delay ? parseInt(el.dataset.delay, 10) : null,
        rotate_deg: el.dataset.rotateDeg ? parseFloat(el.dataset.rotateDeg) : null,
        rotate_steps: el.dataset.rotateSteps || null,
        init_deg: el.dataset.initDeg ? parseFloat(el.dataset.initDeg) : null,
        color_to: el.dataset.colorTo || null,
        path_ref: el.dataset.pathRef || null,
        decor: isDecor,
      };
      if (isImg) {
        const src = el.getAttribute("src") || "";
        item.img_src = src.startsWith("data:") ? `data-uri(${src.length} chars)` : src;
      }
      elements.push(item);
    });

    out.push({
      slide: idx + 1,
      width_px: Math.round(sRect.width),
      height_px: Math.round(sRect.height),
      bg_hex: sBg.hex,
      transition: sl.dataset.transition || "fade",
      max_step: maxStep,
      elements,
      svg_routes: svgRoutes,
      text_min_checks: textMinChecks,
      bounds_violations: boundsViolations,
      used_anims: Array.from(new Set(animViolations)),
    });
  }

  return out;
}
"""


def _launch_headless_browser(pw):
    """Cross-platform browser launcher: Chrome -> Edge -> Playwright Chromium -> common binary paths."""
    errors = []
    for ch in ("chrome", "msedge"):
        try:
            return pw.chromium.launch(channel=ch, headless=True), ch
        except Exception as exc:
            errors.append(f"{ch}:{exc}")
    try:
        return pw.chromium.launch(headless=True), "playwright-chromium"
    except Exception as exc:
        errors.append(f"bundled-chromium:{exc}")
    for candidate in COMMON_BROWSER_PATHS:
        if candidate and Path(candidate).is_file():
            try:
                return pw.chromium.launch(executable_path=candidate, headless=True), f"exe:{Path(candidate).name}"
            except Exception as exc:
                errors.append(f"{candidate}:{exc}")
    raise RuntimeError(
        "No usable Chromium/Chrome/Edge found. Run `python -m playwright install chromium`. "
        "Details: " + "; ".join(errors[:3])
    )


def scan_forbidden_source(html_text: str) -> list[str]:
    cleaned = re.sub(r"data:image/[a-zA-Z0-9+.-]+;base64,[A-Za-z0-9+/=]+", "data:image/STRIPPED", html_text)
    hits: list[str] = []
    for pat, label in FORBIDDEN_PATTERNS:
        if re.search(pat, cleaned, flags=re.I):
            hits.append(label)
    return hits


def extract_and_validate(html_path: Path) -> dict[str, Any]:
    errors: list[str] = []
    warnings: list[str] = []

    if not html_path.is_file():
        return {"ok": False, "errors": [f"HTML file not found: {html_path}"], "warnings": [], "slides": []}

    raw_html = html_path.read_text(encoding="utf-8", errors="replace")
    forbidden_hits = scan_forbidden_source(raw_html)
    for hit in forbidden_hits:
        errors.append(f"Forbidden PPT-incompatible feature detected: {hit}")

    file_url = html_path.resolve().as_uri()
    slides_data: list[dict[str, Any]] = []
    browser_channel = None

    with sync_playwright() as p:
        try:
            browser, browser_channel = _launch_headless_browser(p)
        except Exception as exc:
            return {
                "ok": False,
                "errors": [str(exc)],
                "warnings": [],
                "slides": [],
            }
        try:
            page = browser.new_page(viewport={"width": 1920, "height": 1080}, device_scale_factor=1)
            page.goto(file_url, wait_until="load")
            slides_data = page.evaluate(JS_EXTRACT)
        finally:
            browser.close()

    if not slides_data:
        errors.append("No .slide elements found in HTML")

    summary_rows: list[dict[str, Any]] = []
    for s in slides_data:
        sn = s["slide"]
        if abs(s["width_px"] - 1920) > 2 or abs(s["height_px"] - 1080) > 2:
            errors.append(f"Slide {sn}: stage must be 1920x1080px, got {s['width_px']}x{s['height_px']}px")
        if s["max_step"] < 1:
            errors.append(f"Slide {sn}: max_step is 0 (every slide must have progressive data-step animations)")

        unknown_anims = [a for a in s["used_anims"] if a not in ALLOWED_ANIMS]
        if unknown_anims:
            errors.append(f"Slide {sn}: unsupported data-anim tokens {unknown_anims} (must use 1:1 PPTX whitelist)")

        for el in s["elements"]:
            pref = el.get("path_ref")
            if pref and pref not in s["svg_routes"]:
                errors.append(f"Slide {sn}: element path_ref={pref!r} not found in slide svg_routes")

        min_pt = 0.0
        tiny_texts: list[dict[str, Any]] = []
        if s["text_min_checks"]:
            min_pt = min(t["font_pt"] for t in s["text_min_checks"])
            tiny_texts = [t for t in s["text_min_checks"] if t["font_pt"] < 12.0]
        if tiny_texts:
            sample = ", ".join(f"{t['text']!r}({t['font_px']}px={t['font_pt']}pt)" for t in tiny_texts[:3])
            errors.append(f"Slide {sn}: {len(tiny_texts)} text node(s) below 24px/12pt floor: {sample}")

        if s["bounds_violations"]:
            sample = ", ".join(f"{b['id']}:{b['box_px']}" for b in s["bounds_violations"][:3])
            errors.append(f"Slide {sn}: {len(s['bounds_violations'])} element(s) outside 1920x1080 stage: {sample}")

        summary_rows.append(
            {
                "slide": sn,
                "transition": s["transition"],
                "max_step": s["max_step"],
                "elements": len(s["elements"]),
                "svg_routes": len(s["svg_routes"]),
                "min_pt": min_pt,
            }
        )

    clean_slides = []
    for s in slides_data:
        clean_slides.append(
            {
                "slide": s["slide"],
                "width_px": s["width_px"],
                "height_px": s["height_px"],
                "bg_hex": s["bg_hex"],
                "transition": s["transition"],
                "max_step": s["max_step"],
                "svg_routes": s["svg_routes"],
                "elements": s["elements"],
            }
        )

    return {
        "ok": len(errors) == 0,
        "html_path": str(html_path.resolve()),
        "browser_channel": browser_channel,
        "slide_count": len(clean_slides),
        "total_steps": sum(r["max_step"] for r in summary_rows),
        "summary": summary_rows,
        "errors": errors,
        "warnings": warnings,
        "slides": clean_slides,
    }


def main(argv: list[str] | None = None) -> int:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")

    parser = argparse.ArgumentParser(description="Validate PPT-Ready HTML contract and extract exact PPTX spec JSON.")
    parser.add_argument("html_path", type=Path)
    parser.add_argument("--validate", action="store_true", help="Exit non-zero if any contract violation exists")
    parser.add_argument("--out", type=Path, default=None, help="Optional path to write compact deck_spec.json")
    args = parser.parse_args(argv)

    result = extract_and_validate(args.html_path)
    print(f"=== PPT-Ready HTML Spec: {result.get('html_path', args.html_path)} ===")
    print(
        f"Browser={result.get('browser_channel')} | Slides={result.get('slide_count', 0)} "
        f"| TotalSteps={result.get('total_steps', 0)}"
    )
    print("-" * 82)
    print(f"{'Slide':<6} | {'Transition':<14} | {'Steps':<6} | {'Elements':<9} | {'Routes':<7} | {'MinPt':<6}")
    print("-" * 82)
    for r in result.get("summary", []):
        print(
            f"{r['slide']:<6} | {r['transition']:<14} | {r['max_step']:<6} | "
            f"{r['elements']:<9} | {r['svg_routes']:<7} | {r['min_pt']:<6}"
        )
    print("-" * 82)

    for w in result.get("warnings", []):
        print(f"[WARN] {w}")
    for e in result.get("errors", []):
        print(f"[FAIL] {e}")
    print("VERDICT:", "PASS" if result["ok"] else "FAIL")

    if args.out is not None:
        args.out.parent.mkdir(parents=True, exist_ok=True)
        args.out.write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")
        print(f"Spec JSON written to: {args.out}")

    if args.validate and not result["ok"]:
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
