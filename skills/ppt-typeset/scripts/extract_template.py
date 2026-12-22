#!/usr/bin/env python3
# /// script
# requires-python = ">=3.10"
# dependencies = ["pillow"]
# ///
"""Extract media assets, slide dimensions, and theme metadata from an existing .pptx template."""

from __future__ import annotations

import argparse
import json
import sys
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path
from PIL import Image, ImageDraw

NS = {
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
}


def extract_template(pptx_path: Path, out_dir: Path, make_sheet: bool = False, max_sheet: int = 30) -> dict:
    out_dir.mkdir(parents=True, exist_ok=True)
    media_dir = out_dir / "media"
    media_dir.mkdir(exist_ok=True)

    info: dict = {"source": str(pptx_path), "slides": 0, "size_inches": None, "media": [], "slide_media_map": {}}

    with zipfile.ZipFile(pptx_path) as z:
        names = z.namelist()
        pres = ET.fromstring(z.read("ppt/presentation.xml"))
        sldSz = pres.find("p:sldSz", NS)
        if sldSz is not None:
            cx = round(int(sldSz.attrib["cx"]) / 914400, 3)
            cy = round(int(sldSz.attrib["cy"]) / 914400, 3)
            info["size_inches"] = [cx, cy]

        slides = sorted(
            [n for n in names if n.startswith("ppt/slides/slide") and n.endswith(".xml")],
            key=lambda s: int(Path(s).stem.replace("slide", "")),
        )
        info["slides"] = len(slides)

        for s in slides:
            snum = Path(s).stem
            rels_p = f"ppt/slides/_rels/{snum}.xml.rels"
            rels = {}
            if rels_p in names:
                rroot = ET.fromstring(z.read(rels_p))
                for rel in rroot:
                    rels[rel.attrib["Id"]] = rel.attrib["Target"]
            sroot = ET.fromstring(z.read(s))
            blips = []
            for el in sroot.findall(".//a:blip", NS):
                rid = el.attrib.get(f"{{{NS['r']}}}embed")
                if rid and rid in rels:
                    blips.append(Path(rels[rid]).name)
            if blips:
                info["slide_media_map"][snum] = blips

        media_files = sorted([n for n in names if n.startswith("ppt/media/")])
        for m in media_files:
            fn = Path(m).name
            data = z.read(m)
            dest = media_dir / fn
            dest.write_bytes(data)
            dims = None
            if dest.suffix.lower() in (".png", ".jpg", ".jpeg", ".bmp", ".webp") and len(data) > 0:
                try:
                    with Image.open(dest) as im:
                        dims = list(im.size)
                except Exception:
                    dims = None
            info["media"].append({"name": fn, "bytes": len(data), "size": dims})

    if make_sheet:
        imgs = [m for m in info["media"] if m["size"] and m["bytes"] > 500][:max_sheet]
        if imgs:
            cols = min(5, len(imgs))
            rows = (len(imgs) + cols - 1) // cols
            cw, ch = 280, 190
            canvas = Image.new("RGB", (cols * cw, rows * ch), (222, 222, 222))
            draw = ImageDraw.Draw(canvas)
            for idx, m in enumerate(imgs):
                try:
                    im = Image.open(media_dir / m["name"]).convert("RGBA")
                    bg = Image.new("RGBA", im.size, (205, 205, 205, 255))
                    bg.paste(im, (0, 0), im)
                    rgb = bg.convert("RGB")
                    rgb.thumbnail((cw - 16, ch - 32))
                    x = (idx % cols) * cw + 8
                    y = (idx // cols) * ch + 24
                    canvas.paste(rgb, (x, y))
                    draw.text((x, y - 18), f"{m['name']} ({m['size'][0]}x{m['size'][1]})", fill=(15, 15, 15))
                except Exception:
                    continue
            sheet_path = out_dir / "contact_sheet.jpg"
            canvas.save(sheet_path, quality=82)
            info["contact_sheet"] = str(sheet_path)

    (out_dir / "template_manifest.json").write_text(json.dumps(info, ensure_ascii=False, indent=2), encoding="utf-8")
    return info


def main() -> int:
    ap = argparse.ArgumentParser(description="Extract media assets and layout metadata from a .pptx template.")
    ap.add_argument("pptx", type=Path, help="Input .pptx template path")
    ap.add_argument("--out-dir", type=Path, required=True, help="Output directory for extracted assets")
    ap.add_argument("--sheet", action="store_true", help="Also build a compact contact_sheet.jpg preview")
    args = ap.parse_args()

    if not args.pptx.exists():
        print(f"Error: file not found: {args.pptx}", file=sys.stderr)
        return 1
    info = extract_template(args.pptx, args.out_dir, make_sheet=args.sheet)
    print(f"Extracted {len(info['media'])} media files from {info['slides']} slides -> {args.out_dir}")
    if "contact_sheet" in info:
        print(f"Contact sheet: {info['contact_sheet']}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
