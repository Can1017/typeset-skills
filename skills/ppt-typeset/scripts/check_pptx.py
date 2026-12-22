#!/usr/bin/env python3
# /// script
# requires-python = ">=3.10"
# dependencies = []
# ///
"""
Static quality audit for Chinese / bilingual .pptx decks:
- OOXML font audit (catches CJK/mixed runs where a:latin != a:ea, plus forbidden fallback fonts)
- Unformatted raw underscore/caret math (e.g. F_P, C_ij, c_{2,0}, 2^-85)
- Leftover template placeholders (TODO, TBD, 点击此处输入...)
- Per-slide text density check
- Common AI-cliché phrasing warnings
- Speaker notes coverage check
"""

from __future__ import annotations

import argparse
import json
import re
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter
from pathlib import Path

NS = {
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
}

CJK_RE = re.compile(r"[\u4e00-\u9fff]")
RAW_MATH_RE = re.compile(r"(?:\b[A-Za-z]_(?:\{[A-Za-z0-9,]+\}|[A-Za-z0-9]{1,3})\b|\b[A-Za-z0-9]+\^(?:\{[^}]+\}|-?\d+))")
PLACEHOLDER_RE = re.compile(r"(?:点击此处输入|输入标题文本|\bTODO\b|\bTBD\b|\bFIXME\b|\{\{[^}]+\}\})")
AI_CLICHES = (
    "痛点直击",
    "破局之道",
    "降维打击",
    "全链路闭环",
    "无缝交棒",
    "强势赋能",
    "深度赋能",
    "重磅来袭",
    "一镜到底",
    "震撼攻击",
)


def audit_pptx(
    pptx_path: Path,
    forbid_fonts: set[str],
    max_chars_per_slide: int = 340,
    require_notes: bool = True,
) -> dict:
    issues: list[dict] = []
    slides_summary: list[dict] = []

    with zipfile.ZipFile(pptx_path) as z:
        names = set(z.namelist())
        slide_files = sorted(
            [n for n in names if n.startswith("ppt/slides/slide") and n.endswith(".xml")],
            key=lambda s: int(Path(s).stem.replace("slide", "")),
        )

        for idx, sf in enumerate(slide_files, start=1):
            root = ET.fromstring(z.read(sf))
            lat_c: Counter[str] = Counter()
            ea_c: Counter[str] = Counter()
            all_text_parts: list[str] = []
            cjk_mismatch_samples: list[str] = []
            forbidden_hits: list[str] = []

            for r in root.findall(".//a:r", NS):
                t_el = r.find("a:t", NS)
                txt = t_el.text if (t_el is not None and t_el.text) else ""
                if not txt.strip():
                    continue
                all_text_parts.append(txt)
                rPr = r.find("a:rPr", NS)
                lat = None
                ea = None
                if rPr is not None:
                    le = rPr.find("a:latin", NS)
                    ee = rPr.find("a:ea", NS)
                    lat = le.attrib.get("typeface") if le is not None else None
                    ea = ee.attrib.get("typeface") if ee is not None else None
                lat_c[lat or "<unset>"] += 1
                ea_c[ea or "<unset>"] += 1

                if lat and lat in forbid_fonts:
                    forbidden_hits.append(f"latin={lat} ('{txt[:16]}')")
                if ea and ea in forbid_fonts:
                    forbidden_hits.append(f"ea={ea} ('{txt[:16]}')")

                # Critical PowerPoint CJK rule: runs containing CJK characters should have latin == ea
                if CJK_RE.search(txt) and lat and ea and lat != ea:
                    cjk_mismatch_samples.append(f"'{txt[:18]}' (latin={lat}, ea={ea})")

            full_text = " ".join(all_text_parts)
            visible_chars = len(re.sub(r"\s+", "", full_text))

            if forbidden_hits:
                issues.append({
                    "slide": idx,
                    "severity": "error",
                    "code": "FORBIDDEN_FONT",
                    "message": f"Found forbidden font(s): {', '.join(forbidden_hits[:4])}",
                })

            if cjk_mismatch_samples:
                issues.append({
                    "slide": idx,
                    "severity": "error",
                    "code": "CJK_LATIN_MISMATCH",
                    "message": (
                        f"{len(cjk_mismatch_samples)} CJK run(s) have a:latin != a:ea "
                        f"(PowerPoint may fall back to Latin font): {cjk_mismatch_samples[0]}"
                    ),
                })

            raw_math = RAW_MATH_RE.findall(full_text)
            if raw_math:
                issues.append({
                    "slide": idx,
                    "severity": "error",
                    "code": "RAW_MATH_MARKUP",
                    "message": f"Unformatted subscript/superscript markup in visible text: {', '.join(sorted(set(raw_math))[:5])}",
                })

            ph = PLACEHOLDER_RE.findall(full_text)
            if ph:
                issues.append({
                    "slide": idx,
                    "severity": "warning",
                    "code": "PLACEHOLDER_TEXT",
                    "message": f"Leftover placeholder text detected: {', '.join(sorted(set(ph))[:4])}",
                })

            cliche_hits = [c for c in AI_CLICHES if c in full_text]
            if cliche_hits:
                issues.append({
                    "slide": idx,
                    "severity": "warning",
                    "code": "AI_CLICHE",
                    "message": f"Avoid templated buzzwords: {', '.join(cliche_hits)}",
                })

            if visible_chars > max_chars_per_slide:
                issues.append({
                    "slide": idx,
                    "severity": "warning",
                    "code": "HIGH_TEXT_DENSITY",
                    "message": f"Slide has {visible_chars} visible chars (recommended <= {max_chars_per_slide}).",
                })

            # Check speaker notes via slide rels
            has_notes = False
            rels_path = f"ppt/slides/_rels/slide{idx}.xml.rels"
            if rels_path in names:
                rroot = ET.fromstring(z.read(rels_path))
                for rel in rroot:
                    if "notesSlide" in rel.attrib.get("Type", ""):
                        target = rel.attrib["Target"].replace("../", "ppt/")
                        if target in names:
                            nroot = ET.fromstring(z.read(target))
                            ntxt = "".join(
                                el.text for el in nroot.findall(".//a:t", NS) if el.text
                            ).strip()
                            # Ignore bare slide-number placeholder in notes
                            if len(re.sub(r"\d+", "", ntxt).strip()) >= 8:
                                has_notes = True
            if require_notes and not has_notes:
                issues.append({
                    "slide": idx,
                    "severity": "warning",
                    "code": "MISSING_NOTES",
                    "message": "Slide has no speaker notes.",
                })

            slides_summary.append({
                "slide": idx,
                "visible_chars": visible_chars,
                "has_notes": has_notes,
                "latin_fonts": dict(lat_c),
                "ea_fonts": dict(ea_c),
            })

    errors = [i for i in issues if i["severity"] == "error"]
    warnings = [i for i in issues if i["severity"] == "warning"]
    return {
        "source": str(pptx_path),
        "total_slides": len(slides_summary),
        "errors": len(errors),
        "warnings": len(warnings),
        "issues": issues,
        "slides": slides_summary,
    }


def main() -> int:
    ap = argparse.ArgumentParser(description="Audit .pptx fonts, raw math, text density, and speaker notes.")
    ap.add_argument("pptx", type=Path, help="Input .pptx file")
    ap.add_argument("--forbid-fonts", default="Georgia,Calibri", help="Comma-separated forbidden fallback fonts")
    ap.add_argument("--max-chars", type=int, default=340, help="Warn if a slide exceeds this many visible chars")
    ap.add_argument("--no-notes-check", action="store_true", help="Skip speaker notes check")
    ap.add_argument("--strict", action="store_true", help="Exit non-zero if any error is found")
    ap.add_argument("--report", type=Path, default=None, help="Optional JSON report path")
    args = ap.parse_args()

    if not args.pptx.exists():
        print(f"Error: file not found: {args.pptx}", file=sys.stderr)
        return 1

    forbid = {f.strip() for f in args.forbid_fonts.split(",") if f.strip()}
    rep = audit_pptx(
        args.pptx,
        forbid_fonts=forbid,
        max_chars_per_slide=args.max_chars,
        require_notes=not args.no_notes_check,
    )

    if args.report:
        args.report.parent.mkdir(parents=True, exist_ok=True)
        args.report.write_text(json.dumps(rep, ensure_ascii=False, indent=2), encoding="utf-8")

    print(f"Audited {rep['total_slides']} slide(s): {rep['errors']} error(s), {rep['warnings']} warning(s).")
    for item in rep["issues"]:
        print(f"  [{item['severity'].upper():7s}] Slide {item['slide']:2d} ({item['code']}): {item['message']}")

    if args.strict and rep["errors"] > 0:
        return 2
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
