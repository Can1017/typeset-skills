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
from deck import atomic, index, parse_slide_list, text_of, write_json, related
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
                office = shutil.which("soffice") or shutil.which("libreoffice")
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
            r = subprocess.run(cmd, capture_output=True, text=True, timeout=150, env=env)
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


def cjk_line_punct_warnings(page, slide_num: int) -> list[dict]:
    """Detect rendered lines starting with CJK closing punctuation or ending with opening punctuation."""
    hits = []
    blocks = page.get_text("dict").get("blocks", [])
    for block in blocks:
        for line in block.get("lines", []):
            spans = line.get("spans", [])
            if not spans:
                continue
            text = "".join(s.get("text", "") for s in spans).strip()
            if len(text) < 2 or not re.search(r"[\u3400-\u9fff]", text):
                continue
            if any(re.search(r"math|mono|courier|menlo|consolas", s.get("font", ""), re.I) for s in spans):
                continue
            if text[0] in "，。！？；：、）】》」』”’" or text[-1] in "（【《「『“‘":
                hits.append(dict(slide=slide_num, code="CJK_LINE_PUNCT", sample=text[:24]))
    return hits


def render_pdf_previews(pdf_path, out_dir, dpi=110, make_sheet=True, cols=0, *, source=None):
    out_dir.mkdir(parents=True, exist_ok=True)
    summary = dict(slide_images=[], sheet=None, issues=[], warnings=[], pages_detail=[])
    expected = {}
    declared_fonts = {}
    layout_paths={}
    if source:
        with zipfile.ZipFile(source) as z:
            _, slides = index(z)
            for s in slides:
                layout_paths[s["slide"]]=related(z,s["part"],"slideLayout")
                sroot = ET.fromstring(z.read(s["part"]))
                expected[s["slide"]] = text_of(sroot)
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

            def issue(code):
                summary["issues"].append(dict(slide=num, code=code))

            if missing or "\ufffd" in page.get_text():
                issue("MISSING_GLYPH")
            if ink < 0.00025:
                issue("NEAR_BLANK")
            if expected.get(num) and all(high - low < 5 for low, high in im.getextrema()):
                issue("UNIFORM_PAGE")
            cjk = r"[\u4e00-\u9fff]"
            if re.search(cjk, expected.get(num, "")) and not re.search(cjk, page.get_text()):
                issue("NO_CJK_TEXT")
            summary["warnings"].extend(cjk_line_punct_warnings(page, num))
            summary["warnings"].extend(
                font_substitution_warnings(declared_fonts.get(num, set()), fonts, num)
            )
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
    source, out, engine="auto", dpi=110, sheet=True, cols=0, baseline=None, allow="", threshold=0.0001
):
    if not 20 <= dpi <= 600 or not 0 <= threshold < 1:
        raise ValueError("Check DPI and threshold")
    if source.suffix.lower() != ".pptx" or (baseline and baseline.suffix.lower() != ".pptx"):
        raise ValueError("Preview expects PPTX. Convert templates to a new deck first.")
    pdf = out / (source.stem + ".pdf")
    used = export_to_pdf(source, pdf, engine)
    result = render_pdf_previews(pdf, out, dpi, sheet, cols, source=source)
    result.update(engine=used, source=str(source), changes=[])
    if baseline:
        before = inspect(baseline, out / "baseline", used, dpi, sheet, cols)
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
    return 2 if res["issues"] or any(c["unexpected"] for c in res["changes"]) else 0


if __name__ == "__main__":
    raise SystemExit(main())
