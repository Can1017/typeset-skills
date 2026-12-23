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
import math
from hashlib import sha256
import re
import sys
import unicodedata
import xml.etree.ElementTree as ET
import zipfile
from collections import Counter
from pathlib import Path

from chart_review import check_tables
from deck import NS, PRES, index, notes, relationships, text_of, write_json
from inspect_style import inspect_slides
from office_check import issues as package_issues

CJK_RE = re.compile(r"[\u3400-\u9fff\uf900-\ufaff]")
RAW_MATH_RE = re.compile(
    r"(?<![A-Za-z0-9_])(?:[A-Za-z]_(?:\{[^}\n]+\}|[A-Za-z0-9]{1,3}(?![A-Za-z_0-9]))|[A-Za-z0-9]+\^(?:\{[^}\n]+\}|-?\d+))"
)
PLACEHOLDER_RE = re.compile(
    r"点击此处输入|输入标题文本|(?<![A-Za-z0-9_])(?:TODO|TBD|FIXME)(?![A-Za-z0-9_])|\{\{[^}]+\}\}"
)
DURATION = re.compile(r"(?:\d+|[一二三四五六七八九十百两]+)\s*(?:秒|分钟|min\b|s\b)|\d+:\d{2}")


def layout_checks(items, size, issue):
    boxes = []
    for obj in items:
        box = obj["bbox_in"]
        if not box:
            continue
        x, y, w, h = (box[k] for k in "xywh")
        name = obj["group"] + obj["name"]
        if min(x, y, size[0] - x - w, size[1] - y - h) < -0.01:
            # Ignore only clipping of explicitly copied, non-text background artwork.
            if (
                obj["text"]
                or obj["kind"] not in ("sp", "pic")
                or not re.fullmatch(r"Template art \d+", obj["name"])
                or min(x + w, y + h, size[0] - x, size[1] - y) <= 0
            ):
                issue("OUT_OF_BOUNDS", name, "error")
        if not obj["text"] and re.fullmatch(r"Template art \d+", obj["name"]):
            continue
        if obj["kind"] == "cxnSp" or (obj["kind"] == "sp" and not obj["text"]):
            continue
        is_full_bg = obj["kind"] == "pic" and (w * h) >= 0.80 * (size[0] * size[1])
        if not is_full_bg:
            for left, top, width, height, other in boxes:
                ix = min(x + w, left + width) - max(x, left)
                iy = min(y + h, top + height) - max(y, top)
                if min(ix, iy) > 0.04 and ix * iy > 0.12 * min(w * h, width * height):
                    issue("POSSIBLE_OVERLAP", f"{other} / {name}")
            boxes.append((x, y, w, h, name))
        pts = [r["size_pt"] for r in obj["runs"] if r["size_pt"]]
        if not pts:
            continue
        if min(pts) < (7 if y > size[1] * 0.9 else 10):
            issue("SMALL_TEXT", name)
        if obj["kind"] != "sp" or not obj["text"]:
            continue
        font = max(pts)
        capacity = max(1, w * 72 / font)
        lines = 0
        orphan = False
        for line in obj["text"].splitlines():
            length = sum(1 if unicodedata.east_asian_width(t) in "WF" else 0.52 for t in line)
            lines += max(1, math.ceil(length / capacity))
            if (length > capacity and 0 < length % capacity <= 1 and CJK_RE.search(line)) or (
                len(line.strip()) == 1 and len(obj["text"]) >= 4
            ):
                orphan = True
        if orphan:
            issue("POSSIBLE_ORPHAN", name)
        if lines * font > h * 72 * 1.05:
            issue("POSSIBLE_OVERFLOW", name)


def unused_media(z):
    pending = [PRES]
    seen = set()
    while pending:
        part = pending.pop()
        if part in seen:
            continue
        seen.add(part)
        rels = relationships(z, part)
        if not rels:
            continue
        live = None
        if part.endswith(".xml"):
            live = {
                v
                for el in ET.fromstring(z.read(part)).iter()
                for k, v in el.attrib.items()
                if k.startswith("{%s}" % NS["r"])
            }
        for rid, (kind, target) in rels.items():
            if live is not None and target.startswith("ppt/media/") and rid not in live:
                continue
            pending.append(target)
    return sorted(
        n for n in z.namelist() if n.startswith("ppt/media/") and n not in seen and not n.endswith("/")
    )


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
    template_path: Path | None = None,
) -> dict:
    issues: list[dict] = []
    slides_summary: list[dict] = []

    with zipfile.ZipFile(pptx_path) as z:
        wh, pages = index(z)
        for msg in package_issues(z):
            issues.append(dict(slide=0, code="INVALID_PACKAGE", severity="error", message=msg))
        style = inspect_slides(pptx_path)
        unused = unused_media(z)
        if unused:
            issues.append(
                dict(slide=0, code="UNUSED_MEDIA", severity="warning", message=", ".join(unused))
            )
        last_images = {}
        media_hashes = {}
        title_fonts_by_slide: list[tuple[int, str]] = []
        for page in pages:
            idx, sf = page["slide"], page["part"]

            def issue(code, message, severity="warning", slide_idx=idx):
                issues.append(dict(slide=slide_idx, code=code, message=message, severity=severity))

            items = style["slides"][str(idx)]
            layout_checks(items, wh, issue)
            check_tables(items, issue)
            links = relationships(z, sf)
            seen = set()
            for obj in items:
                bounds = obj["bbox_in"]
                if not bounds:
                    continue
                x, y, w, h = (bounds[k] for k in "xywh")
                text = obj["text"].strip()
                if (
                    obj["name"] == "Credit"
                    or re.match(
                        r"^(?:来源|资料来源|图片来源|图源|数据来源|source[s]?)[：:　 ]", text, re.I
                    )
                ) and (y + h > wh[1] - 0.065 or x < 0.07 or x + w > wh[0] - 0.07):
                    issue("SOURCE_AT_EDGE", obj["name"])
                if obj["kind"] != "pic" or not obj.get("picture_id"):
                    continue
                area = w * h / (wh[0] * wh[1])
                if (
                    y + h < wh[1] * 0.2
                    or y > wh[1] * 0.85
                    or area >= 0.8
                    or re.fullmatch(r"Template art \d+", obj["name"])
                ):
                    continue
                if area < 0.055 and (obj["placeholder"] or obj.get("alt") or obj["name"] == "Figure"):
                    issue(
                        "SMALL_FIGURE",
                        f"{obj['name']} uses {area:.1%} of slide. Check at projection size.",
                    )
                kind, media = links.get(obj["picture_id"], (None, None))
                if kind != "image" or media not in z.NameToInfo:
                    continue
                if media not in media_hashes:
                    media_hashes[media] = sha256(z.read(media)).digest()
                digest = media_hashes[media]
                if digest in seen:
                    continue
                seen.add(digest)
                previous, streak = last_images.get(digest, (0, 0))
                streak = streak + 1 if previous == idx - 1 else 1
                last_images[digest] = (idx, streak)
                if streak == 3:
                    issue(
                        "REPEATED_FIGURE",
                        f"{obj['name']} on slides {idx - 2}–{idx}. Confirm intentional reuse.",
                    )
            root = ET.fromstring(z.read(sf))
            lat_c, ea_c = Counter(), Counter()
            cjk_mismatch_samples = []
            forbidden_hits = []
            missing = []
            inherited = 0
            top_title = None
            for obj in items:
                box = obj["bbox_in"]
                if (
                    idx > 1
                    and box
                    and box["y"] < wh[1] * 0.14
                    and obj["runs"]
                    and any((r["size_pt"] or 0) >= 20 for r in obj["runs"])
                ):
                    t_runs = [
                        r
                        for r in obj["runs"]
                        if (r["text"] or "").strip()
                        and (r["size_pt"] or 0) >= 20
                        and (r["ea"] or r["latin"])
                    ]
                    joined = "".join(r["text"] for r in t_runs).strip()
                    if t_runs and (CJK_RE.search(joined) or sum(ch.isalpha() for ch in joined) >= 4):
                        face = Counter(r["ea"] or r["latin"] for r in t_runs).most_common(1)[0][0]
                        if top_title is None or box["y"] < top_title[0]:
                            top_title = (box["y"], face)
                for r in obj["runs"]:
                    txt, lat, ea = r["text"], r["latin"], r["ea"]
                    if not txt.strip():
                        continue
                    lat_c[lat or "<unset>"] += 1
                    ea_c[ea or "<unset>"] += 1
                    forbidden_hits.extend(f for f in (lat, ea) if f in forbid_fonts)
                    if CJK_RE.search(txt):
                        if lat and ea and not lat.startswith("+") and not ea.startswith("+"):
                            if lat != ea:
                                cjk_mismatch_samples.append(f"{txt[:18]} ({lat} / {ea})")
                        elif (
                            obj["placeholder"]
                            and obj["placeholder"]["theme"]
                            and (not lat or lat.startswith("+"))
                            and (not ea or ea.startswith("+"))
                        ):
                            inherited += 1
                        else:
                            missing.append(txt[:16])
            if top_title is not None:
                title_fonts_by_slide.append((idx, top_title[1]))
            if missing:
                issue("CJK_FONT_UNRESOLVED", f"Verify inherited or incomplete CJK fonts: {missing[:3]}")
            full_text = text_of(root)
            visible_chars = len(re.sub(r"\s+", "", full_text))

            if forbidden_hits:
                issues.append(
                    {
                        "slide": idx,
                        "severity": "error",
                        "code": "FORBIDDEN_FONT",
                        "message": f"Found forbidden font(s): {', '.join(forbidden_hits[:4])}",
                    }
                )

            if cjk_mismatch_samples:
                issues.append(
                    {
                        "slide": idx,
                        "severity": "error",
                        "code": "CJK_LATIN_MISMATCH",
                        "message": (
                            f"{len(cjk_mismatch_samples)} CJK run(s) have a:latin != a:ea "
                            f"(PowerPoint may fall back to Latin font): {cjk_mismatch_samples[0]}"
                        ),
                    }
                )

            raw_math = RAW_MATH_RE.findall(
                "\n".join(obj["text"] for obj in items if obj["name"] != "Source Code")
            )
            if raw_math:
                issues.append(
                    {
                        "slide": idx,
                        "severity": "error",
                        "code": "RAW_MATH_MARKUP",
                        "message": f"Unformatted subscript/superscript markup in visible text: {', '.join(sorted(set(raw_math))[:5])}",
                    }
                )

            ph = PLACEHOLDER_RE.findall(full_text)
            if ph:
                issues.append(
                    {
                        "slide": idx,
                        "severity": "warning",
                        "code": "PLACEHOLDER_TEXT",
                        "message": f"Leftover placeholder text detected: {', '.join(sorted(set(ph))[:4])}",
                    }
                )

            cliche_hits = [c for c in AI_CLICHES if c in full_text]
            if cliche_hits:
                issues.append(
                    {
                        "slide": idx,
                        "severity": "warning",
                        "code": "AI_CLICHE",
                        "message": f"Avoid templated buzzwords: {', '.join(cliche_hits)}",
                    }
                )

            if visible_chars > max_chars_per_slide:
                issues.append(
                    {
                        "slide": idx,
                        "severity": "warning",
                        "code": "HIGH_TEXT_DENSITY",
                        "message": f"Slide has {visible_chars} visible chars (recommended <= {max_chars_per_slide}).",
                    }
                )

            body = notes(z, sf)
            has_notes = bool(body)
            timed = bool(DURATION.search(body))
            if require_notes:
                if not body:
                    issue("MISSING_NOTES", "Slide has no speaker notes.")
                else:
                    if len(re.sub(r"\s+", "", body)) < 5:
                        issue("SHORT_NOTES", "Review brief speaker notes.")
                    if not timed:
                        issue("MISSING_DURATION", "Add suggested speaking time.")
            slides_summary.append(
                {
                    **page,
                    "timed": timed,
                    "notes_chars": len(body),
                    "inherited_cjk_runs": inherited,
                    "visible_chars": visible_chars,
                    "has_notes": has_notes,
                    "latin_fonts": dict(lat_c),
                    "ea_fonts": dict(ea_c),
                }
            )

    if len(title_fonts_by_slide) >= 3:
        dominant_face, dom_count = Counter(f for _, f in title_fonts_by_slide).most_common(1)[0]
        if dom_count >= 2:
            for s_idx, face in title_fonts_by_slide:
                if face != dominant_face:
                    issues.append(
                        {
                            "slide": s_idx,
                            "severity": "warning",
                            "code": "TITLE_FONT_INCONSISTENT",
                            "message": f"Slide title uses '{face}' while majority of slides use '{dominant_face}'.",
                        }
                    )

    if template_path and template_path.is_file():
        from example_slides import candidates

        with zipfile.ZipFile(template_path) as tz:
            t_wh, t_pages = index(tz, allow_empty=True)
            t_inv = candidates(tz, t_pages, t_wh)
        has_cover_art = any(r.get("cover_suggested") for rows in t_inv.values() for r in rows)
        has_edge_art = any(r.get("suggested") for rows in t_inv.values() for r in rows)
        if has_cover_art or has_edge_art:
            slide1_items = style["slides"].get("1", [])
            has_art_s1 = any(
                re.fullmatch(r"Template art \d+", obj["name"]) or obj["kind"] == "pic"
                for obj in slide1_items
            )
            if has_cover_art and not has_art_s1:
                issues.append(
                    {
                        "slide": 1,
                        "severity": "warning",
                        "code": "MISSING_TEMPLATE_ART",
                        "message": "Template sample slide 1 contains cover/brand artwork not present on slide 1.",
                    }
                )
            elif has_edge_art and len(pages) >= 2:
                has_edge_any = any(
                    re.fullmatch(r"Template art \d+", obj["name"])
                    for idx_k in range(2, len(pages) + 1)
                    for obj in style["slides"].get(str(idx_k), [])
                )
                if not has_edge_any:
                    issues.append(
                        {
                            "slide": 2,
                            "severity": "warning",
                            "code": "MISSING_TEMPLATE_ART",
                            "message": "Template contains recurring edge branding artwork absent from content slides.",
                        }
                    )

    errors = [i for i in issues if i["severity"] == "error"]
    warnings = [i for i in issues if i["severity"] == "warning"]
    return {
        "source": str(pptx_path),
        "unused_media": unused,
        "total_slides": len(slides_summary),
        "errors": len(errors),
        "warnings": len(warnings),
        "issues": issues,
        "slides": slides_summary,
    }


def main() -> int:
    ap = argparse.ArgumentParser(
        description="Audit .pptx fonts, raw math, text density, and speaker notes."
    )
    ap.add_argument("pptx", type=Path, help="Input .pptx file")
    ap.add_argument(
        "--forbid-fonts", default="Georgia,Calibri", help="Comma-separated forbidden fallback fonts"
    )
    ap.add_argument(
        "--max-chars", type=int, default=340, help="Warn if a slide exceeds this many visible chars"
    )
    ap.add_argument("--no-notes-check", action="store_true", help="Skip speaker notes check")
    ap.add_argument(
        "--template",
        type=Path,
        default=None,
        help="Optional source template to verify branding/cover artwork preservation",
    )
    ap.add_argument("--delivery", action="store_true", help="Fail on errors and review warnings")
    ap.add_argument("--strict", action="store_true", help="Exit non-zero if any error is found")
    ap.add_argument("--report", type=Path, default=None, help="Optional JSON report path")
    args = ap.parse_args()

    if not args.pptx.exists():
        print(f"Error: file not found: {args.pptx}", file=sys.stderr)
        return 1

    forbid = {f.strip() for f in args.forbid_fonts.split(",") if f.strip()}
    try:
        rep = audit_pptx(
            args.pptx, forbid, args.max_chars, not args.no_notes_check, template_path=args.template
        )
        if args.report:
            write_json(args.report, rep, args.pptx)
    except (ValueError, KeyError, OSError, ET.ParseError, zipfile.BadZipFile) as exc:
        ap.error(str(exc))

    print(
        f"Audited {rep['total_slides']} slide(s): {rep['errors']} error(s), {rep['warnings']} warning(s)."
    )
    for item in rep["issues"]:
        print(
            f"  [{item['severity'].upper():7s}] Slide {item['slide']:2d} ({item['code']}): {item['message']}"
        )

    if (args.delivery and (rep["errors"] or rep["warnings"])) or (args.strict and rep["errors"]):
        return 2
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
