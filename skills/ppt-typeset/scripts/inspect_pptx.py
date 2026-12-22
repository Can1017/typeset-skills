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
import platform
import shutil
import subprocess
import sys
from pathlib import Path
from PIL import Image, ImageDraw
import pymupdf


def export_to_pdf(pptx_path: Path, pdf_path: Path, engine: str = "auto") -> str:
    pdf_path.parent.mkdir(parents=True, exist_ok=True)
    is_mac = platform.system() == "Darwin"
    has_ppt_app = is_mac and Path("/Applications/Microsoft PowerPoint.app").exists()
    soffice = shutil.which("soffice") or shutil.which("libreoffice")

    chosen = engine
    if engine == "auto":
        if has_ppt_app:
            chosen = "powerpoint"
        elif soffice:
            chosen = "libreoffice"
        else:
            raise RuntimeError("Neither Microsoft PowerPoint (macOS) nor LibreOffice (soffice) was found.")

    if chosen == "powerpoint":
        if not has_ppt_app:
            raise RuntimeError("Microsoft PowerPoint.app not found in /Applications.")
        script = Path(__file__).resolve().parent / "render_ppt.applescript"
        res = subprocess.run(
            ["osascript", str(script), str(pptx_path.resolve()), str(pdf_path.resolve())],
            capture_output=True,
            text=True,
            timeout=120,
        )
        if res.returncode != 0 or not pdf_path.exists():
            raise RuntimeError(f"PowerPoint PDF export failed: {res.stderr.strip()}")
        return "powerpoint"

    if chosen == "libreoffice":
        if not soffice:
            raise RuntimeError("LibreOffice (soffice) not found in PATH.")
        res = subprocess.run(
            [soffice, "--headless", "--convert-to", "pdf", "--outdir", str(pdf_path.parent.resolve()), str(pptx_path.resolve())],
            capture_output=True,
            text=True,
            timeout=120,
        )
        converted = pdf_path.parent / f"{pptx_path.stem}.pdf"
        if res.returncode != 0 or not converted.exists():
            raise RuntimeError(f"LibreOffice PDF export failed: {res.stderr.strip()}")
        if converted.resolve() != pdf_path.resolve():
            converted.replace(pdf_path)
        return "libreoffice"

    raise ValueError(f"Unknown engine: {engine}")


def render_pdf_previews(pdf_path: Path, out_dir: Path, dpi: int = 110, make_sheet: bool = True, cols: int = 0) -> dict:
    out_dir.mkdir(parents=True, exist_ok=True)
    doc = pymupdf.open(str(pdf_path))
    n = len(doc)
    slide_imgs: list[Path] = []
    pil_imgs: list[Image.Image] = []

    for i, page in enumerate(doc, start=1):
        pix = page.get_pixmap(dpi=dpi)
        im = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
        p_out = out_dir / f"slide_{i:02d}.png"
        im.save(p_out)
        slide_imgs.append(p_out)
        pil_imgs.append(im)

    sheet_path = None
    if make_sheet and pil_imgs:
        c = cols if cols > 0 else (3 if n >= 7 else min(2, n))
        r = math.ceil(n / c)
        cw, ch = (640, 390) if c >= 3 else (800, 480)
        canvas = Image.new("RGB", (c * cw, r * ch), (225, 225, 225))
        draw = ImageDraw.Draw(canvas)
        for i, im in enumerate(pil_imgs):
            thumb = im.copy()
            thumb.thumbnail((cw - 18, ch - 30))
            x = (i % c) * cw + 9
            y = (i // c) * ch + 24
            canvas.paste(thumb, (x, y))
            draw.text((x, y - 18), f"Slide {i + 1}", fill=(20, 20, 20))
        sheet_path = out_dir / "slides_sheet.jpg"
        canvas.save(sheet_path, quality=86)

    return {"pages": n, "slide_images": [str(p) for p in slide_imgs], "sheet": str(sheet_path) if sheet_path else None}


def main() -> int:
    ap = argparse.ArgumentParser(description="Export .pptx to PDF and render preview contact sheet.")
    ap.add_argument("pptx", type=Path, help="Input .pptx file")
    ap.add_argument("--out-dir", type=Path, required=True, help="Output directory for PDF and preview PNGs")
    ap.add_argument("--engine", choices=["auto", "powerpoint", "libreoffice"], default="auto")
    ap.add_argument("--dpi", type=int, default=110, help="Preview rendering DPI (default 110)")
    ap.add_argument("--sheet", action="store_true", help="Generate slides_sheet.jpg contact sheet")
    ap.add_argument("--cols", type=int, default=0, help="Contact sheet columns (0 = auto)")
    args = ap.parse_args()

    if not args.pptx.exists():
        print(f"Error: file not found: {args.pptx}", file=sys.stderr)
        return 1

    pdf_path = args.out_dir / f"{args.pptx.stem}.pdf"
    used = export_to_pdf(args.pptx, pdf_path, engine=args.engine)
    res = render_pdf_previews(pdf_path, args.out_dir, dpi=args.dpi, make_sheet=args.sheet, cols=args.cols)
    print(f"Rendered {res['pages']} slide(s) via {used} -> {args.out_dir}")
    if res["sheet"]:
        print(f"Contact sheet: {res['sheet']}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
