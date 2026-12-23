#!/usr/bin/env python3
# /// script
# requires-python = ">=3.10"
# dependencies = ["pillow"]
# ///
"""Extract media assets, slide dimensions, and theme metadata from an existing .pptx template."""

from __future__ import annotations

import argparse
import sys
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

from deck import NS, atomic, catalog, index, related, relationships, write_json
from PIL import Image, ImageDraw
from template_text import fixed_text


def extract_template(
    pptx_path: Path, out_dir: Path, make_sheet: bool = False, max_sheet: int = 30
) -> dict:
    out_dir.mkdir(parents=True, exist_ok=True)
    media_dir = out_dir / "media"
    media_dir.mkdir(exist_ok=True)

    info: dict = {
        "source": str(pptx_path),
        "slides": 0,
        "size_inches": None,
        "media": [],
        "slide_media_map": {},
    }

    with zipfile.ZipFile(pptx_path) as z:
        names = z.namelist()
        wh, pages = index(z, allow_empty=True)
        info.update(size_inches=list(wh), slides=len(pages), order=pages, masters=catalog(z))
        from example_slides import candidates
        info["example_art"]=candidates(z,pages,wh)
        for master in info["masters"]:
            for item in (master,*master["layouts"]):
                item["fixed_text"]=[dict(text=label,shape=name) for label,_,name in fixed_text(ET.fromstring(z.read(item["part"])))]
        for page in pages:
            part = page["part"]
            page["layout"] = related(z, part, "slideLayout")
            rels = relationships(z, part)
            blips = []
            for el in ET.fromstring(z.read(part)).findall(".//a:blip", NS):
                rid = el.get("{%s}embed" % NS["r"])
                if rid in rels:
                    blips.append(Path(rels[rid][1]).name)
            if blips:
                info["slide_media_map"][f"slide{page['slide']}"] = blips

        media_files = sorted([n for n in names if n.startswith("ppt/media/") and not n.endswith("/")])
        for m in media_files:
            fn = Path(m).name
            data = z.read(m)
            dest = media_dir / fn
            with atomic(dest, dest.suffix, pptx_path) as tmp:
                tmp.write_bytes(data)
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
                    draw.text(
                        (x, y - 18), f"{m['name']} ({m['size'][0]}x{m['size'][1]})", fill=(15, 15, 15)
                    )
                except Exception:
                    continue
            sheet_path = out_dir / "contact_sheet.jpg"
            with atomic(sheet_path, ".jpg", pptx_path) as tmp:
                canvas.save(tmp, quality=82)
            info["contact_sheet"] = str(sheet_path)

    write_json(out_dir / "template_manifest.json", info, pptx_path)
    return info


def main() -> int:
    ap = argparse.ArgumentParser(
        description="Extract media assets and layout metadata from a .pptx template."
    )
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
