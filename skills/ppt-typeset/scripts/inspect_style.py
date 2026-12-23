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
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

from chart_review import read_chart
from deck import (
    NS,
    RID,
    box,
    catalog,
    index,
    notes,
    parse_slide_list,
    related,
    relationships,
    text_of,
    write_json,
)


def elements(tree, transform=(1, 1, 0, 0), group="", placeholders=None):
    for idx, el in enumerate(tree):
        tag = el.tag.split("}")[-1]
        if tag not in ("sp", "pic", "graphicFrame", "grpSp", "cxnSp"):
            continue
        nv = el.find("./*/p:cNvPr", NS)
        name = nv.get("name", "") if nv is not None else ""
        rect = box(el, transform)
        if tag == "grpSp":
            xf = el.find("p:grpSpPr/a:xfrm", NS)
            tr = transform
            if xf is not None and rect:
                off, ext = xf.find("a:chOff", NS), xf.find("a:chExt", NS)
                if off is not None and ext is not None and int(ext.get("cx")) and int(ext.get("cy")):
                    sx, sy = (
                        rect["w"] * 914400 / int(ext.get("cx")),
                        rect["h"] * 914400 / int(ext.get("cy")),
                    )
                    tr = (
                        sx,
                        sy,
                        rect["x"] * 914400 - sx * int(off.get("x")),
                        rect["y"] * 914400 - sy * int(off.get("y")),
                    )
            yield from elements(el, tr, group + name + "/", placeholders)
            continue
        ph = el.find("./*/p:nvPr/p:ph", NS)
        ref = (placeholders or {}).get(int(ph.get("idx", "0")), {}) if ph is not None else {}
        item = dict(
            index=idx,
            shape_id=int(nv.get("id")) if nv is not None and nv.get("id","").isdigit() else None,
            kind=tag,
            name=name,
            group=group,
            bbox_in=rect or ref.get("bbox_in"),
            text=text_of(el),
            placeholder=ref or None,
            alt=nv.get("descr", "") if nv is not None else "",
        )
        blip=el.find("./p:blipFill/a:blip",NS)
        if blip is not None:item["picture_id"]=blip.get("{%s}embed"%NS["r"])
        chart = el.find(".//{http://schemas.openxmlformats.org/drawingml/2006/chart}chart")
        if chart is not None:
            item["chart_id"] = chart.get(RID)
        runs = []
        for para in el.findall(".//a:p", NS):
            default = para.find("a:pPr/a:defRPr", NS)
            for r in para:
                if r.tag.split("}")[-1] not in ("r", "fld"):
                    continue
                props = [v for v in (r.find("a:rPr", NS), default) if v is not None]

                def attr(k, p=props):
                    return next((v.get(k) for v in p if v.get(k) is not None), None)

                def field(k, a="typeface", p=props):
                    return next((x.get(a) for v in p for x in v.findall(k, NS)), None)

                runs.append(
                    dict(
                        text=r.findtext("a:t", "", NS),
                        size_pt=int(attr("sz")) / 100 if attr("sz") else None,
                        bold=attr("b") in ("1", "true") if attr("b") else None,
                        latin=field("a:latin"),
                        ea=field("a:ea"),
                        color=field(".//a:srgbClr", "val"),
                        scheme=field(".//a:schemeClr", "val"),
                    )
                )
        item["runs"] = runs
        item["native_equations"] = len(
            el.findall(".//{http://schemas.openxmlformats.org/officeDocument/2006/math}oMath")
        )
        if el.find(".//a:tbl", NS) is not None:
            item["rows"] = [
                [text_of(cell) for cell in row.findall("a:tc", NS)] for row in el.findall(".//a:tr", NS)
            ]
        yield item


def layout_refs(masters, layout_path):
    for master in masters:
        for layout in master["layouts"]:
            if layout["part"] != layout_path:
                continue
            by_type = {p["type"]: p for p in master["placeholders"]}
            refs = {}
            for p in layout["placeholders"]:
                typ = p["type"]
                parent = by_type.get(
                    {"ctrTitle": "title", "subTitle": "body", "obj": "body"}.get(typ, typ), {}
                )
                refs[p["idx"]] = dict(
                    p, bbox_in=p["bbox_in"] or parent.get("bbox_in"), theme=master["theme"]
                )
            return refs
    return {}


def inspect_slides(pptx_path: Path, slide_spec="all", *, include_notes=False):
    with zipfile.ZipFile(pptx_path) as z:
        wh, pages = index(z)
        masters = catalog(z)
        report = dict(
            source=str(pptx_path),
            total_slides=len(pages),
            size_inches=wh,
            order=pages,
            masters=masters,
            slides={},
        )
        for n in parse_slide_list(slide_spec, len(pages)):
            page = pages[n - 1]
            part = page["part"]
            page["layout"] = related(z, part, "slideLayout")
            if include_notes:
                page["notes"] = notes(z, part)
            tree = ET.fromstring(z.read(part)).find("p:cSld/p:spTree", NS)
            report["slides"][str(n)] = list(
                elements(tree, placeholders=layout_refs(masters, page["layout"]))
            )
            links = relationships(z, part)
            for obj in report["slides"][str(n)]:
                if "chart_id" in obj:
                    target = links.get(obj["chart_id"], (None, ""))[1]
                    obj["chart"] = read_chart(z, target)
        return report


def main() -> int:
    ap = argparse.ArgumentParser(
        description="Inspect exact typography and coordinates from .pptx slides."
    )
    ap.add_argument("pptx", type=Path, help="Input .pptx file")
    ap.add_argument("--slides", default="all", help="Slide numbers, e.g. '1,2', '1-3', or 'all'")
    ap.add_argument(
        "--json",
        nargs="?",
        const="-",
        default=None,
        help="Output JSON to stdout (bare --json / --json -) or write to a .json file path",
    )
    ap.add_argument("--include-notes", action="store_true", help="Include private notes in JSON")
    args = ap.parse_args()

    if not args.pptx.exists():
        print(f"Error: file not found: {args.pptx}", file=sys.stderr)
        return 1

    from deck import guard

    try:
        json_out = None if args.json in (None, "-") else Path(args.json)
        if json_out is not None:
            guard(json_out, ".json", args.pptx)
        rep = inspect_slides(args.pptx, args.slides, include_notes=args.include_notes)
    except (ValueError, KeyError, ET.ParseError, zipfile.BadZipFile, OSError) as exc:
        ap.error(str(exc))
    if args.json == "-":
        print(json.dumps(rep, ensure_ascii=False, indent=2))
    elif json_out is not None:
        write_json(json_out, rep, args.pptx)
        print(f"Wrote style inspection JSON: {json_out}")
    else:
        for snum, elems in rep["slides"].items():
            print(f"=== Slide {snum} ===")
            for el in elems:
                b = el["bbox_in"]
                bstr = f"x={b['x']} y={b['y']} w={b['w']} h={b['h']}" if b else ""
                if el.get("runs"):
                    print(f"  [{el['kind']} id={el['shape_id']}] {bstr}")
                    for r in el["runs"]:
                        print(
                            f'    "{r["text"]}"  sz={r["size_pt"]} b={r["bold"]} lat={r["latin"]} ea={r["ea"]} clr={r["color"]}'
                        )
                else:
                    print(f"  [{el['kind']} id={el['shape_id']}] {el['name']} {bstr}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
