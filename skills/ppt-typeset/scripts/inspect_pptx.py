#!/usr/bin/env python3
# /// script
# requires-python = ">=3.10"
# dependencies = ["pymupdf>=1.24", "pillow"]
# ///
"""
Render a .pptx deck to PDF via Microsoft PowerPoint (macOS) or LibreOffice,
then export per-slide PNGs and/or a compact thumbnail contact sheet for visual QA.
"""

from __future__ import annotations

import argparse
import math
import os
import platform
import re
import shutil
import subprocess
import tempfile
import uuid
import zipfile
from contextlib import contextmanager
from pathlib import Path
from xml.etree import ElementTree as ET

import pymupdf
from deck import NS, atomic, index, parse_slide_list, text_of, write_json, related
from design_review import overview,review_page
from PIL import Image, ImageChops, ImageDraw


@contextmanager
def staging(chosen):
    if chosen != "powerpoint":
        with tempfile.TemporaryDirectory() as td:
            yield Path(td).resolve()
        return
    # A stable private directory lets Office remember a folder grant. Files are
    # unique, so parallel jobs never replace an open copy or reuse stale output.
    folder = Path(os.getenv("PPT_TYPESET_STAGE", "~/Library/Caches/ppt-typeset/PowerPoint")).expanduser()
    folder.mkdir(mode=0o700, parents=True, exist_ok=True)
    if (
        not folder.is_dir()
        or folder.is_symlink()
        or folder.stat().st_uid != os.getuid()
        or folder.stat().st_mode & 0o077
    ):
        raise ValueError(f"Choose a private directory (0700): {folder}")
    yield folder.resolve()


def export_to_pdf(pptx_path: Path, pdf_path: Path, engine="auto"):
    with zipfile.ZipFile(pptx_path) as z:
        _, pages = index(z)
    mac = platform.system() == "Darwin"
    ppt = mac and Path("/Applications/Microsoft PowerPoint.app").exists()
    chosen = ("powerpoint" if ppt else "libreoffice") if engine == "auto" else engine
    with atomic(pdf_path, ".pdf", pptx_path) as output, staging(chosen) as work:
        staged = work / f"typeset-preview-{uuid.uuid4().hex}.pptx"
        pdf = staged.with_suffix(".pdf")
        if pdf.exists() or pdf.is_symlink():
            raise FileExistsError(pdf)
        with staged.open("xb") as dest:
            try:
                with pptx_path.open("rb") as src:
                    shutil.copyfileobj(src, dest)
            except BaseException:
                staged.unlink(missing_ok=True)
                raise
        try:
            env = os.environ.copy()
            if chosen == "powerpoint" and ppt:
                pdf.touch(exist_ok=False)
                cmd = [
                    "osascript",
                    str(Path(__file__).with_name("render_ppt.applescript")),
                    str(staged),
                    str(pdf),
                    staged.name,
                    str(len(pages)),
                ]
            elif chosen == "libreoffice":
                from doctor import libreoffice_bin
                office = libreoffice_bin()
                if not office:
                    raise RuntimeError("Install LibreOffice or specify --engine powerpoint on macOS")
                if mac and not env.get("FONTCONFIG_FILE"):
                    fc = ET.Element("fontconfig")
                    for folder in (
                        "/Library/Fonts",
                        "/System/Library/Fonts",
                        Path.home() / "Library/Fonts",
                    ):
                        ET.SubElement(fc, "dir").text = str(folder)
                    ET.SubElement(fc, "cachedir").text = str(work / "cache")
                    ET.ElementTree(fc).write(work / "fonts.conf", encoding="utf-8")
                    env["FONTCONFIG_FILE"] = str(work / "fonts.conf")
                cmd = [
                    office,
                    "-env:UserInstallation=" + (work / "profile").as_uri(),
                    "--headless",
                    "--convert-to",
                    "pdf",
                    "--outdir",
                    str(work),
                    str(staged),
                ]
            else:
                raise RuntimeError(f"Unavailable engine: {chosen}")
            r = subprocess.run(cmd, check=False, capture_output=True, text=True, timeout=150, env=env)
            if r.returncode or not pdf.is_file() or not pdf.stat().st_size:
                raise RuntimeError(f"{chosen} export failed: {r.stderr} {r.stdout}")
            with pymupdf.open(pdf) as doc:
                map_pages(pages, len(doc))
            shutil.copyfile(pdf, output)
        finally:
            staged.unlink(missing_ok=True)
            pdf.unlink(missing_ok=True)
    return chosen


def map_pages(pages, count):
    visible = [p for p in pages if not p["hidden"]]
    if count == len(pages) and count:
        return pages
    if count == len(visible) and count:
        return visible
    raise ValueError(f"Cannot map {count} PDF pages to {len(pages)} slides ({len(visible)} visible)")


FALLBACK_FONT_TOKENS = (
    "dejavu",
    "liberation",
    "droidsansfallback",
    "lastresort",
    "notosansfallback",
)


def _norm_font(name: str) -> str:
    """Normalize a PDF or OOXML font name for declared-vs-rendered comparison."""
    s = re.sub(r"^[A-Z]{6}\+", "", name or "")
    s = re.sub(
        r"[-_\s]*(?:Bold|Regular|Italic|Oblique|Medium|Light|Heavy|SemiBold|ExtraLight|Normal|MT|PS)+$",
        "",
        s,
        flags=re.IGNORECASE,
    )
    return re.sub(r"[\s\-_]+", "", s).casefold()


def declared_slide_fonts(root) -> set[str]:
    """Collect explicit non-theme font families declared on visible runs of a slide XML."""
    ns = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
    declared = set()
    for r in root.findall(".//a:r", ns):
        txt = (r.findtext("a:t", "", ns) or "").strip()
        if not txt:
            continue
        rPr = r.find("a:rPr", ns)
        if rPr is None:
            continue
        for tag in ("a:latin", "a:ea"):
            el = rPr.find(tag, ns)
            if el is not None:
                face = (el.get("typeface") or "").strip()
                if face and not face.startswith("+"):
                    declared.add(face)
    return declared


def font_substitution_warnings(declared: set[str], rendered: list[str], slide_num: int) -> list[dict]:
    """Flag silent font substitutions by comparing declared PPTX fonts against rendered PDF fonts."""
    if not declared or not rendered:
        return []
    decl_norm = {_norm_font(f): f for f in declared if _norm_font(f)}
    rend_norm = {_norm_font(f): f for f in rendered if _norm_font(f)}
    hits = []
    # 1. Explicit fallback font family appeared in PDF without being declared
    for rn, orig in rend_norm.items():
        if any(tok in rn for tok in FALLBACK_FONT_TOKENS) and rn not in decl_norm:
            hits.append(
                dict(
                    slide=slide_num,
                    code="FONT_SUBSTITUTION",
                    sample=f"Unexpected fallback font rendered: {orig}",
                )
            )
    # 2. Declared custom/CJK font family completely absent from rendered PDF fonts
    for dn, orig in decl_norm.items():
        if dn in ("arial", "helvetica", "timesnewroman", "couriernew"):
            continue
        if not any(dn in rn or rn in dn for rn in rend_norm):
            hits.append(
                dict(
                    slide=slide_num,
                    code="FONT_SUBSTITUTION",
                    sample=f"Declared font '{orig}' not found in rendered PDF ({', '.join(rendered[:4])})",
                )
            )
    return hits


_CLOSING_CJK_PUNCT = set("，。！？；：、）】》」』”’")
_OPENING_CJK_PUNCT = set("（【《「『“‘")


def cjk_line_punct_warnings(page, slide_num: int) -> list[dict]:
    """Detect rendered lines starting with CJK closing punctuation (even standalone) or ending with opening punctuation."""
    hits = []
    blocks = page.get_text("dict").get("blocks", [])
    for block in blocks:
        block_lines = block.get("lines", [])
        for idx, line in enumerate(block_lines):
            spans = line.get("spans", [])
            if not spans:
                continue
            text = "".join(s.get("text", "") for s in spans).strip()
            if not text:
                continue
            if any(re.search(r"math|mono|courier|menlo|consolas", s.get("font", ""), re.I) for s in spans):
                continue
            starts_closing = text[0] in _CLOSING_CJK_PUNCT
            ends_opening = text[-1] in _OPENING_CJK_PUNCT and (
                idx + 1 < len(block_lines) or re.search(r"[\u3400-\u9fff]", text)
            )
            if starts_closing or ends_opening:
                hits.append(dict(slide=slide_num, code="CJK_LINE_PUNCT", sample=text[:24]))
    return hits


def split_unit_warnings(page, slide_num: int) -> list[dict]:
    from unit_breaks import split_units

    return [dict(slide=slide_num, code="SPLIT_NUMBER_UNIT", sample=v)
            for v in split_units(page.get_text("dict").get("blocks", []))]


def _plain_text(s):
    from unicodedata import normalize

    return re.sub(r"\s+", "", normalize("NFKC", s))


def _text_frames(root, size):
    """Unrotated top-level frames in slide fractions. Group coordinates need a transform."""
    if len(size) != 2 or min(size) <= 0:
        return
    for shape in root.findall("./p:cSld/p:spTree/p:sp", NS):
        transform = shape.find("p:spPr/a:xfrm", NS)
        if transform is None or transform.get("rot", "0") != "0":
            continue
        if any(el.get("hidden") in ("1", "true") for el in shape.findall(".//p:cNvPr", NS)):
            continue
        text = _plain_text(text_of(shape))
        offset, extent = transform.find("a:off", NS), transform.find("a:ext", NS)
        if len(text) < 3 or offset is None or extent is None:
            continue
        x, y = (int(offset.get(k, 0)) / (914400 * val) for k, val in zip(("x", "y"), size))
        w, h = (int(extent.get(k, 0)) / (914400 * val) for k, val in zip(("cx", "cy"), size))
        if min(w, h) > 0:
            yield text, (x, y, x + w, y + h)


def _frame_intrusions(lines, frames, rect, number):
    # A line can cover the neighbouring filled box even with disjoint text bboxes.
    # Require unique text attribution, disjoint frames and real text in the target.
    if len(frames) < 2:
        return
    boxes = [pymupdf.Rect(coords) * pymupdf.Rect(0, 0, 1, 1).torect(rect) for _, coords in frames]
    owned = []
    occupied = set()
    for _, x0, y0, x1, y1, text in lines:
        key = _plain_text(text)
        if len(key) < 3:
            continue
        ids = [i for i, (full, _) in enumerate(frames) if key in full]
        if len(ids) != 1:
            continue
        i = ids[0]
        line = pymupdf.Rect(x0, y0, x1, y1)
        if (boxes[i] & line).get_area() > 0.55 * line.get_area():
            occupied.add(i)
        owned.append((i, text, line))
    reported = set()
    for i, text, line in owned:
        for j in occupied:
            if i == j or (i, j) in reported or boxes[i].intersects(boxes[j]):
                continue
            overlap = boxes[j] & line
            if (
                not overlap.is_empty
                and overlap.height > line.height * 0.30
                and overlap.width > min(12, line.width * 0.4)
            ):
                reported.add((i, j))
                yield dict(slide=number, code="RENDERED_TEXT_OVERLAP", sample=f"{text[:18]} → {frames[j][0][:18]}")


def rendered_overlap_warnings(page, slide_num: int, frames=()) -> list[dict]:
    """Detect actual glyph bounding-box collisions between distinct rendered text lines."""
    hits = []
    items = []
    # PDF extractors can collapse two overprinted digits into a single line.
    for block in page.get_text("rawdict", flags=0).get("blocks", []):
        for line in block.get("lines", []):
            chars = [ch for span in line.get("spans",[]) for ch in span.get("chars",[])]
            for a,b in zip(chars,chars[1:]):
                if not a["c"].isdigit() or not b["c"].isdigit():
                    continue
                ra,rb = pymupdf.Rect(a["bbox"]), pymupdf.Rect(b["bbox"])
                if min(ra.height,rb.height)>8 and (ra & rb).get_area() > .50*min(ra.get_area(),rb.get_area()):
                    hits.append(dict(slide=slide_num, code="RENDERED_TEXT_OVERLAP", sample=a["c"]+" × "+b["c"]))
    blocks = page.get_text("dict",flags=0).get("blocks", [])
    for b_idx, block in enumerate(blocks):
        for line in block.get("lines", []):
            spans = [s for s in line.get("spans", []) if s.get("text", "").strip()]
            if not spans:
                continue
            text = "".join(s["text"] for s in spans).strip()
            if len(text) < 2 and not text.isdigit():
                continue
            max_sz = max(s.get("size", 0) for s in spans)
            if max_sz < 8:
                continue
            x0, y0, x1, y1 = line["bbox"]
            if x1 - x0 < 6 or y1 - y0 < 6:
                continue
            items.append((b_idx, x0, y0, x1, y1, text))
    reported = set()
    for i in range(len(items)):
        bi, ax0, ay0, ax1, ay1, ta = items[i]
        ha = ay1 - ay0
        for j in range(i + 1, len(items)):
            bj, bx0, by0, bx1, by1, tb = items[j]
            hb = by1 - by0
            ix = min(ax1, bx1) - max(ax0, bx0)
            iy = min(ay1, by1) - max(ay0, by0)
            min_h = min(ha, hb)
            # Tight cross-block collisions (or severe same-block overlaps > 55%)
            thresh = 0.32 if bi != bj else 0.58
            if ix > min(8.0, 0.6 * min(ax1-ax0, bx1-bx0)) and iy > min_h * thresh:
                key = (ta[:16], tb[:16])
                if key not in reported:
                    reported.add(key)
                    hits.append(
                        dict(
                            slide=slide_num,
                            code="RENDERED_TEXT_OVERLAP",
                            sample=f"{ta[:18]} × {tb[:18]}",
                        )
                    )
    if frames:
        hits.extend(_frame_intrusions(items, frames, page.rect, slide_num))
    return hits


def missing_text_warnings(expected, rendered, number):
    """Look for missing CJK fragments despite changes in PDF reading order."""
    from unicodedata import normalize

    # PowerPoint can encode visual CJK glyphs as supplemental radicals.
    flat = re.sub(r"\s+", "", normalize("NFKC", rendered)).translate(
        str.maketrans("⻅⻆⻉⻋⻜⻓⻔⻢⻩⻦⻚⻛⻨⻥⻰⻮", "见角贝车飞长门马黄鸟页风麦鱼龙齿")
    )
    warnings = []
    for paragraph in expected:
        for segment in re.findall(r"[\u3400-\u9fff]{5,}", normalize("NFKC",paragraph)):
            if segment not in flat and any(segment[i:i+5] not in flat for i in range(len(segment)-4)):
                warnings.append(dict(slide=number,code="MISSING_RENDERED_TEXT", sample=segment[:40]))
                break
    return warnings


def render_pdf_previews(pdf_path, out_dir, dpi=110, make_sheet=True, cols=0, *, source=None, strict=False):
    out_dir.mkdir(parents=True, exist_ok=True)
    summary = dict(slide_images=[], sheet=None, issues=[], warnings=[], pages_detail=[])
    expected = {}
    prose = {}
    declared_fonts = {}
    layout_paths={}
    frames = {}
    if source:
        with zipfile.ZipFile(source) as z:
            size, slides = index(z)
            for s in slides:
                layout_paths[s["slide"]]=related(z,s["part"],"slideLayout")
                sroot = ET.fromstring(z.read(s["part"]))
                frames[s["slide"]] = list(_text_frames(sroot, size))
                expected[s["slide"]] = text_of(sroot)
                prose[s["slide"]] = [
                    text_of(shape) for shape in sroot.findall(".//p:sp",NS)
                    if shape.find(".//a:fld",NS) is None and shape.find(".//{*}oMath",NS) is None
                    and not any(nv.get("hidden") in ("1","true") for nv in shape.findall(".//p:cNvPr",NS))
                ]
                declared_fonts[s["slide"]] = declared_slide_fonts(sroot)
    with pymupdf.open(pdf_path) as doc:
        n = len(doc)
        summary["pages"] = n
        mapped = map_pages(slides, n) if source else [dict(slide=i + 1) for i in range(n)]
        c = min(cols, n) if cols > 0 else (3 if n >= 7 else min(2, n))
        cw, ch = (640, 390) if c >= 3 else (800, 480)
        if make_sheet:
            sheet = Image.new("RGB", (cw * c, ch * math.ceil(n / c)), "#e6e7e9")
            draw = ImageDraw.Draw(sheet)
        for i, page in enumerate(doc):
            num = mapped[i]["slide"]
            pix = page.get_pixmap(dpi=dpi)
            im = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
            path = out_dir / f"slide_{num:02d}.png"
            with atomic(path, ".png", source, pdf_path) as tmp:
                im.save(tmp)
            summary["slide_images"].append(str(path))
            traces = page.get_texttrace()
            missing = sum(
                gid == 0 and not chr(cp).isspace()
                for span in traces
                for cp, gid, *_ in span["chars"]
                if 0 <= cp <= 0x10FFFF
            )
            ink = 1 - sum(im.convert("L").histogram()[248:]) / (im.width * im.height)
            fonts = sorted({s["font"] for s in traces})
            summary["pages_detail"].append(
                dict(**mapped[i], pdf_page=i + 1, fonts=fonts, missing=missing, ink=round(ink, 6),layout=layout_paths.get(num),design=review_page(page,im))
            )

            def issue(code, slide_num=num):
                summary["issues"].append(dict(slide=slide_num, code=code))

            if missing or "\ufffd" in page.get_text():
                issue("MISSING_GLYPH")
            if ink < 0.00025:
                issue("NEAR_BLANK")
            if expected.get(num) and all(high - low < 5 for low, high in im.getextrema()):
                issue("UNIFORM_PAGE")
            cjk = r"[\u4e00-\u9fff]"
            if re.search(cjk, expected.get(num, "")) and not re.search(cjk, page.get_text()):
                issue("NO_CJK_TEXT")
            summary["issues" if strict else "warnings"].extend(missing_text_warnings(prose.get(num,[]),page.get_text(),num))
            summary["warnings"].extend(cjk_line_punct_warnings(page, num))
            summary["warnings"].extend(split_unit_warnings(page, num))
            overlaps = rendered_overlap_warnings(page, num, frames.get(num, ()))
            summary["warnings"].extend(overlaps)
            if overlaps and "RENDERED_TEXT_OVERLAP" not in summary["pages_detail"][-1]["design"]["review"]:
                summary["pages_detail"][-1]["design"]["review"].append("RENDERED_TEXT_OVERLAP")
            summary["warnings"].extend(
                font_substitution_warnings(declared_fonts.get(num, set()), fonts, num)
            )
            for risk in summary["pages_detail"][-1]["design"]["review"]:
                if risk == "LOW_CONTRAST":
                    summary["warnings"].append(dict(slide=num, code=risk, sample="Review rendered foreground and background"))
            if make_sheet:
                im.thumbnail((cw - 18, ch - 30))
                x, y = i % c * cw + 9, i // c * ch + 24
                sheet.paste(im, (x, y))
                draw.text((x, y - 18), f"Slide {num}", "black")
        if make_sheet:
            path = out_dir / "slides_sheet.jpg"
            with atomic(path, ".jpg", source, pdf_path) as tmp:
                sheet.save(tmp, quality=90)
            summary["sheet"] = str(path)
    summary["design"]=overview(summary["pages_detail"])
    return summary


def compare(before, after, out_dir, allowed=(), threshold=0.0001):
    """Compare logical slide IDs and rasterized pages under the same renderer."""

    def images(report):
        return {
            p["slide"]: (p.get("id"), path)
            for p, path in zip(report["pages_detail"], report["slide_images"])
        }

    a, b = images(before), images(after)
    changes = []
    for n in sorted(a.keys() | b.keys()):
        fraction = 1.0
        if n in a and n in b:
            with Image.open(a[n][1]) as old, Image.open(b[n][1]) as new:
                if old.size == new.size and a[n][0] == b[n][0]:
                    diff = ImageChops.difference(old, new)
                    mask = ImageChops.lighter(
                        ImageChops.lighter(diff.getchannel(0), diff.getchannel(1)), diff.getchannel(2)
                    ).point(lambda v: 255 if v > 12 else 0)
                    fraction = mask.histogram()[255] / (old.width * old.height)
                if fraction > threshold:
                    panel = Image.new(
                        "RGB", (old.width + new.width, max(old.height, new.height)), "white"
                    )
                    panel.paste(old)
                    panel.paste(new, (old.width, 0))
                    with atomic(out_dir / f"change_{n:02d}.png", ".png") as tmp:
                        panel.save(tmp)
        if fraction > threshold:
            changes.append(dict(slide=n, changed=fraction, unexpected=n not in allowed))
    return changes


def inspect(
    source, out, engine="auto", dpi=110, sheet=True, cols=0, baseline=None, allow="", threshold=0.0001, *, strict=False
):
    if not 20 <= dpi <= 600 or not 0 <= threshold < 1:
        raise ValueError("Check DPI and threshold")
    if source.suffix.lower() != ".pptx" or (baseline and baseline.suffix.lower() != ".pptx"):
        raise ValueError("Preview expects PPTX. Convert templates to a new deck first.")
    pdf = out / (source.stem + ".pdf")
    used = export_to_pdf(source, pdf, engine)
    result = render_pdf_previews(pdf, out, dpi, sheet, cols, source=source, strict=strict)
    result.update(engine=used, source=str(source), changes=[])
    if baseline:
        before = inspect(baseline, out / "baseline", used, dpi, sheet, cols, strict=strict)
        total = max([p["slide"] for p in result["pages_detail"] + before["pages_detail"]])
        allowed = parse_slide_list(allow, total) if allow else []
        result["changes"] = compare(before, result, out, allowed, threshold)
        if before["issues"]:
            result["issues"].append(dict(code="BASELINE_ISSUES", details=before["issues"]))
    write_json(out / "render.json", result, source, baseline)
    return result


def main() -> int:
    ap = argparse.ArgumentParser(description="Export .pptx to PDF and render preview contact sheet.")
    ap.add_argument("pptx", type=Path, help="Input .pptx file")
    ap.add_argument(
        "--out-dir", type=Path, required=True, help="Output directory for PDF and preview PNGs"
    )
    ap.add_argument("--engine", choices=["auto", "powerpoint", "libreoffice"], default="auto")
    ap.add_argument("--dpi", type=int, default=110, help="Preview rendering DPI (default 110)")
    ap.add_argument("--strict", action="store_true", help="Fail on rendered review warnings as well")
    ap.add_argument("--sheet", action="store_true", help="Generate slides_sheet.jpg contact sheet")
    ap.add_argument("--cols", type=int, default=0, help="Contact sheet columns (0 = auto)")
    ap.add_argument("--baseline", type=Path, help="Original PPTX for visual regression")
    ap.add_argument("--allow-changes", default="", help="Expected changed slide numbers, e.g. 2,4-5")
    ap.add_argument("--threshold", type=float, default=0.0001, help="Changed pixel fraction per page")
    args = ap.parse_args()
    try:
        res = inspect(
            args.pptx,
            args.out_dir,
            args.engine,
            args.dpi,
            args.sheet,
            args.cols,
            args.baseline,
            args.allow_changes,
            args.threshold,
            strict=args.strict,
        )
    except (
        OSError,
        RuntimeError,
        KeyError,
        ValueError,
        zipfile.BadZipFile,
        ET.ParseError,
        subprocess.TimeoutExpired,
    ) as exc:
        ap.error(str(exc))
    print(f"Rendered {res['pages']} slide(s) via {res['engine']} -> {args.out_dir}")
    for warn in res.get("warnings", []):
        print(f"  [WARNING] Slide {warn['slide']:2d} ({warn['code']}): {warn['sample']}")
    for issue in res["issues"] + res["changes"]:
        print(issue)
    return 2 if res["issues"] or (args.strict and res["warnings"]) or any(c["unexpected"] for c in res["changes"]) else 0


if __name__ == "__main__":
    raise SystemExit(main())
