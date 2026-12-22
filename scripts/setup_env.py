#!/usr/bin/env python3
"""
Cross-platform one-command environment deployer & end-to-end capability self-test
for the `ppt-maker` skill.

Verifies:
1. Skill file completeness (SKILL.md, scripts/, references/, examples/, requirements.txt)
2. Python >= 3.10 and required pip packages (auto-installs with PyPI + Tsinghua mirror fallback)
3. Headless Chromium/Chrome/Edge availability for `extract_html_spec.py`
4. Desktop slide rendering backend detection (Windows PowerPoint COM / LibreOffice / OpenXML)
5. Full round-trip self-test:
   - `extract_theme.py` on `examples/LLM原理版_动效复刻.pptx`
   - `verify_pptx.py` on `examples/LLM原理版_动效复刻.pptx` (10 slides, 34 clicks)
   - Fresh temp PPT-Ready HTML -> `extract_html_spec.py --validate --out`
     -> `ooxml_anim.py` + `ppt_components.py` -> `.pptx` -> `verify_pptx.py`

Usage:
    python scripts/setup_env.py [--check-only] [--skip-self-test] [--with-com]
"""

from __future__ import annotations

import argparse
import importlib
import json
from pathlib import Path
import platform
import shutil
import subprocess
import sys
import tempfile

SCRIPTS_DIR = Path(__file__).resolve().parent
SKILL_ROOT = SCRIPTS_DIR.parent

REQUIRED_FILES = [
    "SKILL.md",
    "requirements.txt",
    "scripts/setup_env.py",
    "scripts/ooxml_anim.py",
    "scripts/ppt_components.py",
    "scripts/extract_theme.py",
    "scripts/extract_html_spec.py",
    "scripts/verify_pptx.py",
    "scripts/verify_com.ps1",
    "references/interview_checklist.md",
    "references/html_prototype_contract.md",
    "references/animation_cookbook.md",
    "references/design_and_layout_rules.md",
    "examples/LLM原理版_动效复刻.pptx",
    "examples/reference_build_llm.py",
]

REQUIRED_IMPORTS = [
    ("pptx", "python-pptx>=1.0.0"),
    ("lxml", "lxml>=5.0.0"),
    ("PIL", "Pillow>=10.0.0"),
    ("playwright", "playwright>=1.45.0"),
    ("matplotlib", "matplotlib>=3.8.0"),
]

TSINGHUA_MIRROR = "https://pypi.tuna.tsinghua.edu.cn/simple"

SAMPLE_HTML = """<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8" />
<style>
  * { box-sizing: border-box; margin: 0; padding: 0; }
  html, body { width: 100%; height: 100%; overflow: hidden; background: #111; }
  #stage-viewport { width: 1920px; height: 1080px; position: relative; background: #FFFFFF; }
  .slide { position: absolute; inset: 0; width: 1920px; height: 1080px; background: #FFFFFF; color: #0F172A; font-family: "Segoe UI", "Microsoft YaHei", sans-serif; }
  .title { position: absolute; left: 94px; top: 120px; font-size: 60px; font-weight: 700; }
  .card { position: absolute; width: 540px; height: 260px; background: #F6F7F9; border: 2px solid #D6DCE5; border-radius: 16px; padding: 28px; font-size: 30px; }
  .pill { position: absolute; left: 94px; top: 580px; width: 320px; height: 76px; border-radius: 38px; background: #E0EBFF; border: 2px solid #2563EB; color: #2563EB; font-size: 28px; font-weight: 700; display: flex; align-items: center; justify-content: center; }
</style>
</head>
<body>
<div id="stage-viewport">
  <section class="slide active" data-slide="1" data-transition="fade" data-max-step="3">
    <div class="title">Self-Test Slide 1</div>
    <div class="card" style="left:94px; top:260px;" data-role="card" data-step="1" data-anim="float-in">Step 1: Float-In Card</div>
    <div class="card" style="left:690px; top:260px;" data-role="card" data-step="2" data-anim="fly-in" data-dir="bottom">Step 2: Fly-In Card</div>
    <div class="pill" data-role="pill" data-step="3" data-anim="scale-in">Step 3: Scale-In Pill</div>
  </section>
  <section class="slide" data-slide="2" data-transition="push(l)" data-max-step="2">
    <div class="title">Self-Test Slide 2</div>
    <svg width="1920" height="1080" style="position:absolute; left:0; top:0;">
      <path id="selftest-route" d="M 160 440 C 420 440, 520 340, 820 340" fill="none" stroke="#2563EB" stroke-width="4" data-role="route" data-step="1" data-anim="wipe-in" data-dir="right" />
    </svg>
    <div style="position:absolute; left:150px; top:430px; width:20px; height:20px; border-radius:10px; background:#EA580C;" data-role="dot" data-step="1" data-anim="packet-travel" data-path-ref="#selftest-route"></div>
    <div class="pill" style="left:900px; top:300px;" data-role="pill" data-step="2" data-anim="fade-in">Step 2: Destination</div>
  </section>
</div>
</body>
</html>
"""


def _run(cmd: list[str], cwd: Path | None = None) -> subprocess.CompletedProcess:
    return subprocess.run(cmd, cwd=str(cwd) if cwd else None, capture_output=True, text=True, encoding="utf-8", errors="replace")


def check_files() -> list[str]:
    return [rel for rel in REQUIRED_FILES if not (SKILL_ROOT / rel).is_file()]


def ensure_packages(check_only: bool) -> list[str]:
    missing: list[tuple[str, str]] = []
    for mod, spec in REQUIRED_IMPORTS:
        try:
            importlib.import_module(mod)
        except Exception:
            missing.append((mod, spec))
    if not missing:
        return []
    if check_only:
        return [spec for _, spec in missing]

    specs = [spec for _, spec in missing]
    print(f"[setup] Installing missing packages: {specs}")
    proc = _run([sys.executable, "-m", "pip", "install", "--quiet", *specs])
    if proc.returncode != 0:
        print(f"[setup] Default PyPI failed, retrying via Tsinghua mirror ({TSINGHUA_MIRROR})...")
        proc = _run([sys.executable, "-m", "pip", "install", "--quiet", "-i", TSINGHUA_MIRROR, *specs])
        if proc.returncode != 0:
            raise RuntimeError(f"pip install failed: {proc.stderr or proc.stdout}")

    still_missing = []
    for mod, spec in REQUIRED_IMPORTS:
        try:
            importlib.import_module(mod)
        except Exception:
            still_missing.append(spec)
    return still_missing


def ensure_browser(check_only: bool) -> str:
    if str(SCRIPTS_DIR) not in sys.path:
        sys.path.insert(0, str(SCRIPTS_DIR))
    from playwright.sync_api import sync_playwright  # noqa: E402
    from extract_html_spec import _launch_headless_browser  # noqa: E402

    with sync_playwright() as p:
        try:
            browser, ch = _launch_headless_browser(p)
            browser.close()
            return ch
        except Exception:
            if check_only:
                raise
    print("[setup] No system Chrome/Edge found; installing Playwright Chromium...")
    proc = _run([sys.executable, "-m", "playwright", "install", "chromium"])
    if proc.returncode != 0:
        raise RuntimeError(f"playwright install chromium failed: {proc.stderr or proc.stdout}")
    with sync_playwright() as p:
        browser, ch = _launch_headless_browser(p)
        browser.close()
        return ch


def detect_render_backend() -> str:
    if str(SCRIPTS_DIR) not in sys.path:
        sys.path.insert(0, str(SCRIPTS_DIR))
    from verify_pptx import _has_windows_powerpoint  # noqa: E402

    if _has_windows_powerpoint():
        return "windows-powerpoint-com"
    if shutil.which("soffice") or shutil.which("libreoffice"):
        return "libreoffice"
    return "openxml-only"


def run_self_test(with_com: bool = False) -> dict:
    if str(SCRIPTS_DIR) not in sys.path:
        sys.path.insert(0, str(SCRIPTS_DIR))

    example_pptx = SKILL_ROOT / "examples" / "LLM原理版_动效复刻.pptx"

    p1 = _run([sys.executable, str(SCRIPTS_DIR / "extract_theme.py"), str(example_pptx)])
    if p1.returncode != 0:
        raise RuntimeError(f"extract_theme.py failed: {p1.stderr or p1.stdout}")
    theme_data = json.loads(p1.stdout)
    if theme_data.get("bg") != "#F5F2E9":
        raise RuntimeError(f"extract_theme.py unexpected bg: {theme_data}")

    v_cmd = [
        sys.executable,
        str(SCRIPTS_DIR / "verify_pptx.py"),
        str(example_pptx),
        "--expected-slides",
        "10",
        "--expected-clicks",
        "34",
    ]
    if with_com:
        v_cmd.append("--com")
    p2 = _run(v_cmd)
    if p2.returncode != 0:
        raise RuntimeError(f"verify_pptx.py failed on example deck:\n{p2.stdout}\n{p2.stderr}")

    from ooxml_anim import SlideTimeline, Wave  # noqa: E402
    from ppt_components import (  # noqa: E402
        ThemeTokens,
        add_card,
        add_packet_dot,
        add_pill,
        add_route_polyline,
        add_text_runs,
        apply_slide_chrome,
        new_presentation_16x9,
        points_to_motion_path,
    )

    with tempfile.TemporaryDirectory(prefix="ppt_maker_selftest_") as td:
        tmp = Path(td)
        html_file = tmp / "selftest.html"
        spec_file = tmp / "selftest_spec.json"
        pptx_file = tmp / "selftest.pptx"
        html_file.write_text(SAMPLE_HTML, encoding="utf-8")

        p3 = _run(
            [
                sys.executable,
                str(SCRIPTS_DIR / "extract_html_spec.py"),
                str(html_file),
                "--validate",
                "--out",
                str(spec_file),
            ]
        )
        if p3.returncode != 0:
            raise RuntimeError(f"extract_html_spec.py failed:\n{p3.stdout}\n{p3.stderr}")

        spec = json.loads(spec_file.read_text(encoding="utf-8"))
        if spec.get("slide_count") != 2 or spec.get("total_steps") != 5:
            raise RuntimeError(f"Unexpected spec summary: {spec.get('summary')}")

        route_pts = [tuple(pt) for pt in spec["slides"][1]["svg_routes"]["#selftest-route"]["points_in"]]
        theme = ThemeTokens.derive_from_core(bg="#FFFFFF", ink="#0F172A", accent="#2563EB", accent2="#EA580C")
        prs = new_presentation_16x9()

        s1 = prs.slides.add_slide(prs.slide_layouts[6])
        apply_slide_chrome(s1, theme, "01 / 02", "SELF-TEST")
        add_text_runs(s1, theme, 0.65, 0.90, 10.0, 0.70, [{"runs": [{"text": "Self-Test Slide 1", "size": 30.0, "bold": True}]}])
        c1 = add_card(s1, theme, 0.65, 1.85, 3.75, 1.80, title="Step 1", body="Float-In Card")
        c2 = add_card(s1, theme, 4.80, 1.85, 3.75, 1.80, title="Step 2", body="Fly-In Card")
        pill1 = add_pill(s1, theme, 0.65, 4.10, 2.40, 0.55, "Step 3: Scale-In", tone="accent_pale", border_tone="accent", text_tone="accent")
        tl1 = SlideTimeline()
        tl1.add_step(tl1.float_in(c1.shape_id))
        tl1.add_step(tl1.fly_in(c2.shape_id, direction="bottom"))
        tl1.add_step(tl1.scale_in(pill1.shape_id))
        tl1.finalize(s1, transition_tag="fade")

        s2 = prs.slides.add_slide(prs.slide_layouts[6])
        apply_slide_chrome(s2, theme, "02 / 02", "SELF-TEST")
        add_text_runs(s2, theme, 0.65, 0.90, 10.0, 0.70, [{"runs": [{"text": "Self-Test Slide 2", "size": 30.0, "bold": True}]}])
        rt = add_route_polyline(s2, route_pts, color=theme.rgb("accent"), width_pt=2.0, arrow_end=True)
        dot = add_packet_dot(s2, route_pts[0][0], route_pts[0][1], color=theme.rgb("accent2"))
        pstr, ptypes = points_to_motion_path(route_pts)
        pill2 = add_pill(s2, theme, 6.25, 2.08, 2.80, 0.55, "Step 2: Destination", tone="accent2_pale", border_tone="accent2", text_tone="accent2")
        tl2 = SlideTimeline()
        tl2.add_click([
            Wave(items=[tl2.wipe_in(rt.shape_id, direction="right")]),
            Wave(delay_ms=120, items=tl2.packet_travel(dot.shape_id, pstr, ptypes)),
        ])
        tl2.add_step(tl2.fade_in(pill2.shape_id))
        tl2.finalize(s2, transition_tag="push", transition_attrs={"dir": "l"})

        prs.save(str(pptx_file))

        p4 = _run(
            [
                sys.executable,
                str(SCRIPTS_DIR / "verify_pptx.py"),
                str(pptx_file),
                "--expected-slides",
                "2",
                "--expected-clicks",
                "5",
            ]
        )
        if p4.returncode != 0:
            raise RuntimeError(f"Round-trip PPTX verify failed:\n{p4.stdout}\n{p4.stderr}")

    return {
        "theme_extract_ok": True,
        "example_verify_ok": True,
        "html_to_pptx_roundtrip_ok": True,
        "route_points_sampled": len(route_pts),
    }


def main(argv: list[str] | None = None) -> int:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")

    parser = argparse.ArgumentParser(description="Setup and self-test the ppt-maker skill environment.")
    parser.add_argument("--check-only", action="store_true", help="Do not install missing packages/browsers")
    parser.add_argument("--skip-self-test", action="store_true", help="Skip round-trip functional self-test")
    parser.add_argument("--with-com", action="store_true", help="Also run Windows PowerPoint COM verification during self-test")
    args = parser.parse_args(argv)

    print(f"=== ppt-maker Skill Setup & Audit ({SKILL_ROOT}) ===")
    print(f"OS: {platform.system()} {platform.release()} | Python: {platform.python_version()}")
    if sys.version_info < (3, 10):
        print("[FAIL] Python >= 3.10 is required.")
        return 1

    missing_files = check_files()
    if missing_files:
        print(f"[FAIL] Incomplete skill deployment! Missing required files: {missing_files}")
        print("Hint: Clone/download the ENTIRE repository (do NOT copy only SKILL.md).")
        return 1
    print(f"[OK] Skill file integrity: {len(REQUIRED_FILES)}/{len(REQUIRED_FILES)} files present.")

    try:
        missing_pkgs = ensure_packages(check_only=args.check_only)
    except Exception as exc:
        print(f"[FAIL] Dependency install error: {exc}")
        return 1
    if missing_pkgs:
        print(f"[FAIL] Missing Python packages: {missing_pkgs}")
        return 1
    print("[OK] Python dependencies verified (python-pptx, lxml, Pillow, playwright, matplotlib).")

    try:
        browser = ensure_browser(check_only=args.check_only)
    except Exception as exc:
        print(f"[FAIL] Browser verification failed: {exc}")
        return 1
    print(f"[OK] Headless browser verified: {browser}")

    render_backend = detect_render_backend()
    print(f"[OK] Slide rendering backend detected: {render_backend}")

    if not args.skip_self_test:
        try:
            st = run_self_test(with_com=args.with_com)
        except Exception as exc:
            print(f"[FAIL] End-to-end self-test failed: {exc}")
            return 1
        print(f"[OK] End-to-end self-test passed: {json.dumps(st, ensure_ascii=False)}")

    print("SETUP_OK: ALL CHECKS PASSED")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
