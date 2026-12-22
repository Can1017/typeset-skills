#!/usr/bin/env python3
# /// script
# requires-python = ">=3.10"
# dependencies = []
# ///
"""Inspect exact XML typography, colors, and coordinates of selected slides in a .pptx file."""

from __future__ import annotations

import argparse
import json
import sys
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

NS = {
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
}


def parse_slide_list(spec: str, total: int) -> list[int]:
    if spec.strip().lower() == "all":
        return list(range(1, total + 1))
    out: list[int] = []
    for tok in spec.split(","):
        tok = tok.strip()
        if "-" in tok:
            a, b = tok.split("-", 1)
            out.extend(range(max(1, int(a)), min(total, int(b)) + 1))
        elif tok.isdigit():
            n = int(tok)
            if 1 <= n <= total:
                out.append(n)
    return sorted(set(out))


def inspect_slides(pptx_path: Path, slide_spec: str = "all") -> dict:
    with zipfile.ZipFile(pptx_path) as z:
        slide_files = sorted(
            [n for n in z.namelist() if n.startswith("ppt/slides/slide") and n.endswith(".xml")],
            key=lambda s: int(Path(s).stem.replace("slide", "")),
        )
        total = len(slide_files)
        selected = parse_slide_list(slide_spec, total)
        report: dict = {"source": str(pptx_path), "total_slides": total, "slides": {}}

        for snum in selected:
            root = ET.fromstring(z.read(f"ppt/slides/slide{snum}.xml"))
            spTree = root.find(".//p:spTree", NS)
            elements = []
            for idx, el in enumerate(spTree):
                tag = el.tag.split("}")[-1]
                if tag not in ("sp", "pic", "graphicFrame"):
                    continue
                xfrm = el.find(".//a:xfrm", NS)
                bbox = None
                if xfrm is not None:
                    off = xfrm.find("a:off", NS)
                    ext = xfrm.find("a:ext", NS)
                    if off is not None and ext is not None:
                        bbox = {
                            "x": round(int(off.attrib["x"]) / 914400, 3),
                            "y": round(int(off.attrib["y"]) / 914400, 3),
                            "w": round(int(ext.attrib["cx"]) / 914400, 3),
                            "h": round(int(ext.attrib["cy"]) / 914400, 3),
                        }
                nv = el.find(".//p:cNvPr", NS)
                name = nv.attrib.get("name", "") if nv is not None else ""
                item: dict = {"index": idx, "kind": tag, "name": name, "bbox_in": bbox}
                if tag == "sp":
                    runs = []
                    for r in el.findall(".//a:r", NS):
                        t_el = r.find("a:t", NS)
                        txt = t_el.text if (t_el is not None and t_el.text is not None) else ""
                        rPr = r.find("a:rPr", NS)
                        sz = round(int(rPr.attrib["sz"]) / 100, 1) if (rPr is not None and "sz" in rPr.attrib) else None
                        bold = (rPr.attrib.get("b") == "1") if (rPr is not None and "b" in rPr.attrib) else None
                        lat_el = rPr.find("a:latin", NS) if rPr is not None else None
                        ea_el = rPr.find("a:ea", NS) if rPr is not None else None
                        srgb = rPr.find(".//a:srgbClr", NS) if rPr is not None else None
                        runs.append({
                            "text": txt,
                            "size_pt": sz,
                            "bold": bold,
                            "latin": lat_el.attrib.get("typeface") if lat_el is not None else None,
                            "ea": ea_el.attrib.get("typeface") if ea_el is not None else None,
                            "color": srgb.attrib.get("val") if srgb is not None else None,
                        })
                    item["runs"] = runs
                elements.append(item)
            report["slides"][str(snum)] = elements
    return report


def main() -> int:
    ap = argparse.ArgumentParser(description="Inspect exact typography and coordinates from .pptx slides.")
    ap.add_argument("pptx", type=Path, help="Input .pptx file")
    ap.add_argument("--slides", default="1,2", help="Slide numbers, e.g. '1,2', '1-3', or 'all'")
    ap.add_argument("--json", type=Path, default=None, help="Optional output JSON path")
    args = ap.parse_args()

    if not args.pptx.exists():
        print(f"Error: file not found: {args.pptx}", file=sys.stderr)
        return 1

    rep = inspect_slides(args.pptx, args.slides)
    if args.json:
        args.json.parent.mkdir(parents=True, exist_ok=True)
        args.json.write_text(json.dumps(rep, ensure_ascii=False, indent=2), encoding="utf-8")
        print(f"Wrote style inspection JSON: {args.json}")
    else:
        for snum, elems in rep["slides"].items():
            print(f"=== Slide {snum} ===")
            for el in elems:
                b = el["bbox_in"]
                bstr = f"x={b['x']} y={b['y']} w={b['w']} h={b['h']}" if b else ""
                if el["kind"] == "sp" and el.get("runs"):
                    print(f"  [{el['kind']} #{el['index']}] {bstr}")
                    for r in el["runs"]:
                        print(f"    \"{r['text']}\"  sz={r['size_pt']} b={r['bold']} lat={r['latin']} ea={r['ea']} clr={r['color']}")
                else:
                    print(f"  [{el['kind']} #{el['index']}] {el['name']} {bstr}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
