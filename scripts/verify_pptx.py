#!/usr/bin/env python3
"""
Universal cross-platform OpenXML, typography, anti-text-wall, click-state-machine,
and optional desktop rendering verifier for animated `.pptx` decks.

Rendering backends:
- `--com` (or `--render com`): Windows Microsoft PowerPoint 16.0 COM live SlideShow & PNG export
- `--render auto`: uses PowerPoint COM on Windows when available, falls back to LibreOffice
  `soffice` PDF/PNG export when installed, or gracefully finishes with OpenXML verification
- `--render none` (default): ultra-fast pure OpenXML verification (works on Windows/macOS/Linux)

Usage:
    python verify_pptx.py <pptx_path> [--com | --render auto|com|libreoffice|none]
                          [--export-dir DIR] [--no-slideshow]
                          [--expected-slides N] [--expected-clicks N]
                          [--strict-body-pt 14.0] [--max-chars 650] [--json-out FILE]
"""

from __future__ import annotations

import argparse
import json
import platform
from pathlib import Path
import re
import shutil
import statistics
import subprocess
import sys
import zipfile

from lxml import etree
from pptx import Presentation
from pptx.enum.text import MSO_ANCHOR

NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS = {"p": NS_P, "a": NS_A}

THIS_DIR = Path(__file__).resolve().parent


def _extract_transition_name(slide_xml: etree._Element) -> str:
    trans = slide_xml.find(f"{{{NS_P}}}transition")
    if trans is None:
        return ""
    for child in trans:
        tag = etree.QName(child.tag).localname
        if tag != "extLst":
            dir_attr = child.get("dir")
            return f"{tag}({dir_attr})" if dir_attr else tag
    return "transition"


def _collect_effects_in_click(click_par: etree._Element) -> list[str]:
    names: list[str] = []
    for ae in click_par.xpath(".//p:animEffect", namespaces=NS):
        filt = ae.get("filter", "effect")
        tr = ae.get("transition", "")
        names.append(f"{filt}:{tr}" if tr else filt)
    for tag in ("animMotion", "animRot", "animScale", "animClr", "anim"):
        if click_par.xpath(f".//p:{tag}", namespaces=NS):
            names.append(tag)
    if not names and click_par.xpath(".//p:set", namespaces=NS):
        names.append("set")
    return sorted(set(names))


def _check_visible_step_overlaps(
    slide_obj,
    slide_xml: etree._Element,
) -> list[str]:
    boxes: dict[int, tuple[float, float, float, float, str, int | None]] = {}
    for sh in slide_obj.shapes:
        if not sh.has_text_frame:
            continue
        txt = sh.text_frame.text.strip()
        if not txt or not sh.width or not sh.height:
            continue
        boxes[sh.shape_id] = (
            sh.left / 914400.0,
            sh.top / 914400.0,
            sh.width / 914400.0,
            sh.height / 914400.0,
            txt.replace("\n", " ")[:20],
            sh.text_frame.vertical_anchor,
        )

    bld = {
        int(s)
        for s in slide_xml.xpath(".//p:bldLst/p:bldP/@spid", namespaces=NS)
    }
    clicks = slide_xml.xpath(
        './/p:cTn[@nodeType="mainSeq"]/p:childTnLst/p:par', namespaces=NS
    )

    first_evt: dict[int, str] = {}
    for cpar in clicks:
        for eff in cpar.xpath(".//p:cTn[@presetClass]", namespaces=NS):
            pc = eff.get("presetClass")
            for sp in eff.xpath(".//p:spTgt/@spid", namespaces=NS):
                sid = int(sp)
                if sid not in first_evt and pc in {"entr", "exit"}:
                    first_evt[sid] = pc

    initially_hidden = bld | {s for s, pc in first_evt.items() if pc == "entr"}
    vis = {s for s in boxes if s not in initially_hidden}

    found: list[str] = []
    seen_pairs: set[tuple[int, int]] = set()

    def scan(step_idx: int) -> None:
        vlist = sorted(vis)
        for i in range(len(vlist)):
            for j in range(i + 1, len(vlist)):
                s1, s2 = vlist[i], vlist[j]
                if (s1, s2) in seen_pairs:
                    continue
                x1, y1, w1, h1, t1, va1 = boxes[s1]
                x2, y2, w2, h2, t2, va2 = boxes[s2]
                ix = max(0.0, min(x1 + w1, x2 + w2) - max(x1, x2))
                iy = max(0.0, min(y1 + h1, y2 + h2) - max(y1, y2))
                if ix > 0.08 and iy > 0.08:
                    inter = ix * iy
                    a1, a2 = w1 * h1, w2 * h2
                    min_a, max_a = min(a1, a2), max(a1, a2)
                    if min_a > 0 and (inter / min_a) >= 0.85:
                        if (max_a / min_a) >= 2.2:
                            continue
                        outer_y, outer_va, outer_t, inner_y = (
                            (y1, va1, t1, y2) if a1 >= a2 else (y2, va2, t2, y1)
                        )
                        if outer_va == MSO_ANCHOR.TOP and len(outer_t) <= 30 and (inner_y - outer_y) >= 0.35:
                            continue
                    seen_pairs.add((s1, s2))
                    found.append(f"step{step_idx}:[{t1!r}]x[{t2!r}]")

    scan(0)
    for ci, cpar in enumerate(clicks, 1):
        for eff in cpar.xpath(".//p:cTn[@presetClass]", namespaces=NS):
            pc = eff.get("presetClass")
            for sp in eff.xpath(".//p:spTgt/@spid", namespaces=NS):
                sid = int(sp)
                if sid in boxes:
                    if pc == "exit":
                        vis.discard(sid)
                    elif pc == "entr":
                        vis.add(sid)
        scan(ci)

    return found


def audit_pptx(
    pptx_path: Path,
    strict_body_pt: float = 14.0,
    max_chars: int = 650,
    expected_slides: int = 0,
    expected_clicks: int = -1,
) -> dict:
    errors: list[str] = []
    warnings: list[str] = []
    slide_rows: list[dict] = []
    all_pt: list[float] = []

    if not pptx_path.is_file():
        return {"ok": False, "errors": [f"File not found: {pptx_path}"], "warnings": [], "slides": []}

    with zipfile.ZipFile(pptx_path, "r") as zf:
        bad_zip = zf.testzip()
        if bad_zip is not None:
            errors.append(f"Corrupt ZIP entry: {bad_zip}")
        for name in zf.namelist():
            if name.endswith((".xml", ".rels")):
                try:
                    etree.fromstring(zf.read(name))
                except etree.XMLSyntaxError as exc:
                    errors.append(f"XML syntax error in {name}: {exc}")

        pres_xml = etree.fromstring(zf.read("ppt/presentation.xml"))
        sld_sz = pres_xml.find(f"{{{NS_P}}}sldSz")
        cx = int(sld_sz.get("cx", "0")) if sld_sz is not None else 0
        cy = int(sld_sz.get("cy", "0")) if sld_sz is not None else 0
        sz_type = sld_sz.get("type", "") if sld_sz is not None else ""
        if cx != 12192000 or cy != 6858000:
            errors.append(f"Stage size must be 12192000x6858000 EMU (16:9), got {cx}x{cy}")
        if sz_type != "screen16x9":
            warnings.append(f"p:sldSz/@type is {sz_type!r} instead of 'screen16x9'")

        prs = Presentation(str(pptx_path))
        slide_count = len(prs.slides)
        if slide_count == 0:
            errors.append("Presentation has 0 slides")
        if expected_slides > 0 and slide_count != expected_slides:
            errors.append(f"Expected {expected_slides} slides, got {slide_count}")

        total_clicks = 0
        zero_text_non_cover = 0

        for idx, slide_obj in enumerate(prs.slides, 1):
            sname = f"ppt/slides/slide{idx}.xml"
            sxml = etree.fromstring(zf.read(sname))

            spids = set()
            for cnv in sxml.xpath(
                ".//p:nvSpPr/p:cNvPr | .//p:nvPicPr/p:cNvPr | .//p:nvCxnSpPr/p:cNvPr | .//p:nvGrpSpPr/p:cNvPr",
                namespaces=NS,
            ):
                sid = cnv.get("id")
                if sid and sid.isdigit():
                    spids.add(int(sid))

            dangling = []
            for tgt in sxml.xpath(".//p:timing//p:spTgt/@spid", namespaces=NS):
                if not tgt.isdigit() or int(tgt) not in spids:
                    dangling.append(tgt)
            if dangling:
                errors.append(f"Slide {idx} has dangling spTgt spids: {sorted(set(dangling))}")

            trans_name = _extract_transition_name(sxml)
            if not trans_name:
                errors.append(f"Slide {idx} is missing <p:transition>")

            clicks = sxml.xpath(
                './/p:cTn[@nodeType="mainSeq"]/p:childTnLst/p:par', namespaces=NS
            )
            click_count = len(clicks)
            total_clicks += click_count
            if click_count == 0:
                errors.append(f"Slide {idx} has 0 click steps in <p:timing> mainSeq")

            effs: set[str] = set()
            for cp in clicks:
                effs.update(_collect_effects_in_click(cp))

            slide_pts: list[float] = []
            chars = 0
            for sh in slide_obj.shapes:
                if not sh.has_text_frame:
                    continue
                for p in sh.text_frame.paragraphs:
                    for r in p.runs:
                        t = r.text or ""
                        chars += len(t.strip())
                        if r.font.size is not None:
                            pt_val = round(r.font.size.pt, 2)
                            slide_pts.append(pt_val)
                            all_pt.append(pt_val)

            if idx > 1 and chars == 0:
                zero_text_non_cover += 1

            min_pt = min(slide_pts) if slide_pts else 0.0
            if slide_pts and min_pt < 12.0:
                errors.append(f"Slide {idx} violates 12pt typography floor: min_pt={min_pt}")

            if chars > max_chars and click_count < 3:
                errors.append(
                    f"Slide {idx} looks like a dense text wall ({chars} chars with only {click_count} click steps)"
                )

            overlaps = _check_visible_step_overlaps(slide_obj, sxml)
            if overlaps:
                errors.append(f"Slide {idx} has same-step text overlaps: {overlaps[:4]}")

            slide_rows.append(
                {
                    "slide": idx,
                    "transition": trans_name or "NONE",
                    "clicks": click_count,
                    "shapes": len(slide_obj.shapes),
                    "chars": chars,
                    "min_pt": min_pt,
                    "effects": sorted(effs),
                    "overlaps": len(overlaps),
                }
            )

        if slide_count >= 2 and zero_text_non_cover == slide_count - 1:
            errors.append("Raster-cheat detected: all non-cover slides have 0 editable text chars")

        if expected_clicks >= 0 and total_clicks != expected_clicks:
            errors.append(f"Expected {expected_clicks} total clicks, got {total_clicks}")

    pct_strict = (
        round(100.0 * sum(1 for p in all_pt if p >= strict_body_pt) / len(all_pt), 1)
        if all_pt
        else 0.0
    )
    med_pt = round(statistics.median(all_pt), 1) if all_pt else 0.0

    return {
        "ok": len(errors) == 0,
        "pptx_path": str(pptx_path),
        "slide_count": slide_count,
        "total_clicks": total_clicks,
        "median_pt": med_pt,
        "pct_ge_strict_pt": pct_strict,
        "strict_body_pt": strict_body_pt,
        "errors": errors,
        "warnings": warnings,
        "slides": slide_rows,
    }


def _has_windows_powerpoint() -> bool:
    if platform.system().lower() != "windows":
        return False
    ps = shutil.which("powershell") or shutil.which("pwsh")
    if not ps:
        return False
    probe = subprocess.run(
        [
            ps,
            "-NoProfile",
            "-Command",
            "try { $t = [Type]::GetTypeFromProgID('PowerPoint.Application'); if ($t) { 'YES' } else { 'NO' } } catch { 'NO' }",
        ],
        capture_output=True,
        text=True,
    )
    return "YES" in probe.stdout


def run_com_check(
    pptx_path: Path,
    export_dir: Path | None,
    no_slideshow: bool,
    expected_slides: int,
    expected_clicks: int,
) -> dict:
    ps1 = THIS_DIR / "verify_com.ps1"
    ps_exe = shutil.which("powershell") or shutil.which("pwsh") or "powershell"
    cmd = [
        ps_exe,
        "-NoProfile",
        "-ExecutionPolicy",
        "Bypass",
        "-File",
        str(ps1),
        "-PptxPath",
        str(pptx_path),
        "-ExpectedSlides",
        str(expected_slides),
        "-ExpectedClicks",
        str(expected_clicks),
    ]
    if export_dir is not None:
        cmd.extend(["-ExportDir", str(export_dir)])
    if no_slideshow:
        cmd.append("-NoSlideShow")

    proc = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", errors="replace")
    raw = proc.stdout.strip()
    m = re.search(r"\{.*\}", raw, flags=re.S)
    if not m:
        return {
            "backend": "com",
            "ok": False,
            "error": f"No JSON output from verify_com.ps1 (rc={proc.returncode}): {raw} {proc.stderr}",
        }
    data = json.loads(m.group(0))
    data["backend"] = "com"
    if proc.returncode != 0:
        data["ok"] = False
    return data


def run_libreoffice_export(pptx_path: Path, export_dir: Path | None) -> dict:
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        return {"backend": "libreoffice", "ok": False, "error": "LibreOffice (soffice) not found"}

    target_dir = export_dir if export_dir is not None else (pptx_path.parent / "_lo_verify")
    target_dir.mkdir(parents=True, exist_ok=True)
    proc = subprocess.run(
        [soffice, "--headless", "--convert-to", "pdf", "--outdir", str(target_dir), str(pptx_path)],
        capture_output=True,
        text=True,
    )
    pdf_path = target_dir / f"{pptx_path.stem}.pdf"
    if proc.returncode != 0 or not pdf_path.is_file():
        return {"backend": "libreoffice", "ok": False, "error": f"soffice PDF conversion failed: {proc.stderr}"}

    pngs: list[str] = []
    pdftoppm = shutil.which("pdftoppm")
    if pdftoppm:
        subprocess.run(
            [pdftoppm, "-png", "-r", "150", str(pdf_path), str(target_dir / "slide")],
            capture_output=True,
            text=True,
        )
        pngs = sorted(str(p) for p in target_dir.glob("slide-*.png"))

    return {
        "backend": "libreoffice",
        "ok": True,
        "pdf_path": str(pdf_path),
        "exported_pngs": pngs,
    }


def main(argv: list[str] | None = None) -> int:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")

    parser = argparse.ArgumentParser(description="Universal OpenXML & desktop verifier for animated PPTX decks.")
    parser.add_argument("pptx_path", type=Path)
    parser.add_argument("--com", action="store_true", help="Alias for --render com (Windows MS PowerPoint COM)")
    parser.add_argument(
        "--render",
        choices=["none", "auto", "com", "libreoffice"],
        default="none",
        help="Desktop render verification backend (default: none; 'auto' picks COM -> LibreOffice -> OpenXML)",
    )
    parser.add_argument("--export-dir", type=Path, default=None, help="Export slide PNGs via desktop backend")
    parser.add_argument("--no-slideshow", action="store_true", help="Skip live SlideShow stepping when COM is used")
    parser.add_argument("--expected-slides", type=int, default=0)
    parser.add_argument("--expected-clicks", type=int, default=-1)
    parser.add_argument("--strict-body-pt", type=float, default=14.0)
    parser.add_argument("--max-chars", type=int, default=650)
    parser.add_argument("--json-out", type=Path, default=None)
    args = parser.parse_args(argv)

    mode = "com" if args.com else args.render

    report = audit_pptx(
        args.pptx_path,
        strict_body_pt=args.strict_body_pt,
        max_chars=args.max_chars,
        expected_slides=args.expected_slides,
        expected_clicks=args.expected_clicks,
    )

    if mode != "none" and report["ok"]:
        chosen = mode
        if mode == "auto":
            if _has_windows_powerpoint():
                chosen = "com"
            elif shutil.which("soffice") or shutil.which("libreoffice"):
                chosen = "libreoffice"
            else:
                chosen = "none"
                report["warnings"].append(
                    "Neither Microsoft PowerPoint COM nor LibreOffice (soffice) detected; completed OpenXML verification only."
                )

        if chosen == "com":
            com_res = run_com_check(
                args.pptx_path,
                export_dir=args.export_dir,
                no_slideshow=args.no_slideshow,
                expected_slides=args.expected_slides,
                expected_clicks=args.expected_clicks,
            )
            report["com"] = com_res
            if not com_res.get("ok"):
                report["ok"] = False
                report["errors"].append(f"COM check failed: {com_res.get('error')}")
            else:
                xml_clicks = [r["clicks"] for r in report["slides"]]
                com_trigs = com_res.get("com_click_triggers", [])
                if com_trigs != xml_clicks:
                    report["ok"] = False
                    report["errors"].append(f"COM click trigger mismatch: xml={xml_clicks} vs com={com_trigs}")
        elif chosen == "libreoffice":
            lo_res = run_libreoffice_export(args.pptx_path, export_dir=args.export_dir)
            report["libreoffice"] = lo_res
            if not lo_res.get("ok"):
                report["ok"] = False
                report["errors"].append(f"LibreOffice check failed: {lo_res.get('error')}")

    print(f"=== PPTX Audit: {report['pptx_path']} ===")
    print(
        f"Slides={report.get('slide_count', 0)} | TotalClicks={report.get('total_clicks', 0)} "
        f"| MedianPt={report.get('median_pt', 0)} | >={args.strict_body_pt}pt={report.get('pct_ge_strict_pt', 0)}%"
    )
    print("-" * 108)
    print(f"{'Slide':<6} | {'Transition':<14} | {'Clicks':<6} | {'Shapes':<6} | {'Chars':<6} | {'MinPt':<6} | {'Effects'}")
    print("-" * 108)
    for r in report.get("slides", []):
        print(
            f"{r['slide']:<6} | {r['transition']:<14} | {r['clicks']:<6} | "
            f"{r['shapes']:<6} | {r['chars']:<6} | {r['min_pt']:<6} | {', '.join(r['effects'])}"
        )
    print("-" * 108)

    if "com" in report:
        c = report["com"]
        print(
            f"COM: ok={c.get('ok')} | PowerPoint={c.get('powerpoint_version')} | "
            f"SlideShowClicks={c.get('clicks_per_slide')} (total={c.get('total_clicks')})"
        )
        if c.get("exported_pngs"):
            print(f"Exported PNGs ({len(c['exported_pngs'])}): {Path(c['exported_pngs'][0]).parent}")
    elif "libreoffice" in report:
        lo = report["libreoffice"]
        print(f"LibreOffice: ok={lo.get('ok')} | PDF={lo.get('pdf_path')} | PNGs={len(lo.get('exported_pngs', []))}")

    for w in report["warnings"]:
        print(f"[WARN] {w}")
    for e in report["errors"]:
        print(f"[FAIL] {e}")
    print("VERDICT:", "PASS" if report["ok"] else "FAIL")

    if args.json_out is not None:
        args.json_out.parent.mkdir(parents=True, exist_ok=True)
        args.json_out.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")

    return 0 if report["ok"] else 1


if __name__ == "__main__":
    raise SystemExit(main())
