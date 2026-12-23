"""Presentation order, package relationships and checked output for all CLIs."""

from __future__ import annotations

import json
import os
import posixpath
import tempfile
from contextlib import contextmanager
from pathlib import Path
from urllib.parse import unquote
from xml.etree import ElementTree as ET
from zipfile import ZipFile

NS = {
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
}
RID = "{%s}id" % NS["r"]
PRES = "ppt/presentation.xml"


def relationships(z, part):
    folder, name = posixpath.split(part)
    path = posixpath.join(folder, "_rels", name + ".rels")
    if path not in z.NameToInfo:
        return {}
    result = {}
    for rel in ET.fromstring(z.read(path)):
        if rel.get("TargetMode") == "External":
            continue
        target = posixpath.normpath(posixpath.join(folder, rel.attrib["Target"])).lstrip("/")
        if target not in z.NameToInfo:
            target = unquote(target)
        result[rel.attrib["Id"]] = (rel.attrib["Type"].split("/")[-1], target)
    return result


def related(z, part, kind):
    return next((p for k, p in relationships(z, part).values() if k == kind), None)


def index(z, *, allow_empty=False):
    if "[Content_Types].xml" not in z.namelist() or related(z, "", "officeDocument") != PRES:
        raise ValueError("Invalid PowerPoint package")
    if len(z.namelist()) != len(set(z.namelist())):
        raise ValueError("Duplicate package parts")
    pres = ET.fromstring(z.read(PRES))
    size = pres.find("p:sldSz", NS)
    wh = tuple(int(size.attrib[k]) / 914400 for k in ("cx", "cy")) if size is not None else ()
    if not wh or min(wh) <= 0:
        raise ValueError("Invalid slide dimensions")
    rels = relationships(z, PRES)
    slides = []
    ids = set()
    paths = set()
    for item in pres.findall("p:sldIdLst/p:sldId", NS):
        kind, part = rels[item.attrib[RID]]
        sid = int(item.attrib["id"])
        root = ET.fromstring(z.read(part))
        if (
            kind != "slide"
            or root.tag != "{%s}sld" % NS["p"]
            or root.find("p:cSld/p:spTree", NS) is None
            or sid in ids
            or part in paths
        ):
            raise ValueError(f"Invalid or duplicate slide {part}")
        ids.add(sid)
        paths.add(part)
        slides.append(
            dict(
                slide=len(slides) + 1,
                id=sid,
                part=part,
                hidden=root.get("show", "1").lower() in ("0", "false", "off"),
            )
        )
    if not slides and not allow_empty:
        raise ValueError("Presentation contains no slides")
    return wh, slides


def parse_slide_list(spec, total):
    if spec.strip().lower() == "all":
        return list(range(1, total + 1))
    result = set()
    for token in spec.split(","):
        lo, sep, hi = token.partition("-")
        a, b = int(lo), int(hi if sep else lo)
        if not 1 <= a <= b <= total:
            raise ValueError(f"Invalid slide range {token} for {total} slides")
        result.update(range(a, b + 1))
    return sorted(result)


def guard(dest, suffix, *sources, fresh=False):
    dest = Path(dest)
    if dest.suffix.lower() != suffix.lower() or dest.is_symlink():
        raise ValueError(f"Expected a regular {suffix} output: {dest}")
    for src in filter(None, sources):
        if dest.resolve() == Path(src).resolve() or (
            dest.exists() and Path(src).exists() and dest.samefile(src)
        ):
            raise ValueError(f"Output would overwrite input: {dest}")
    if fresh and dest.exists():
        raise FileExistsError(f"Choose a new output path: {dest}")
    dest.parent.mkdir(parents=True, exist_ok=True)


@contextmanager
def atomic(dest, suffix, *sources, fresh=False):
    dest = Path(dest)
    guard(dest, suffix, *sources, fresh=fresh)
    with tempfile.TemporaryDirectory(dir=dest.parent) as td:
        tmp = Path(td) / dest.name
        yield tmp
        if fresh:
            os.link(tmp, dest)
        else:
            tmp.replace(dest)


def write_json(path, data, *sources):
    with atomic(path, ".json", *sources) as temp:
        temp.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")


def save_deck(prs, path, *sources):
    with atomic(path, ".pptx", *sources, fresh=True) as temp:
        prs.save(str(temp))
        with ZipFile(temp) as z:
            index(z)
            if z.testzip():
                raise ValueError("Corrupt PPTX output")


def text_of(node):
    return "\n".join(
        "".join(t.text or "" for t in p.findall(".//a:t", NS)) for p in node.findall(".//a:p", NS)
    ).strip()


def notes(z, part):
    path = related(z, part, "notesSlide")
    if not path:
        return ""
    root = ET.fromstring(z.read(path))
    return "\n".join(
        text_of(sp)
        for sp in root.findall(".//p:sp", NS)
        if sp.find(".//p:ph[@type='body']", NS) is not None
    ).strip()


def catalog(z):
    """Keep each layout tied to its own master and theme."""
    result = []
    for typ, master in relationships(z, PRES).values():
        if typ != "slideMaster":
            continue
        theme = related(z, master, "theme")
        colors, fonts = {}, {}
        if theme:
            tree = ET.fromstring(z.read(theme))
            for row in tree.findall(".//a:clrScheme/*", NS):
                if len(row):
                    colors[row.tag.split("}")[-1]] = row[0].get("lastClr", row[0].get("val"))
            for family in ("majorFont", "minorFont"):
                fonts[family] = {
                    el.get("script", el.tag.split("}")[-1]): el.get("typeface")
                    for el in tree.findall(f".//a:{family}/*", NS)
                    if el.get("typeface")
                }

        def describe(part):
            xml = ET.fromstring(z.read(part))
            shapes = []
            for shape in xml.findall("p:cSld/p:spTree/*", NS):
                ph = shape.find("./*/p:nvPr/p:ph", NS)
                if ph is None:
                    continue
                props=shape.find("./*/p:cNvPr",NS)
                shapes.append(
                    dict(
                        name=props.get("name","") if props is not None else "",
                        idx=int(ph.get("idx", "0")),
                        type=ph.get("type", "obj"),
                        bbox_in=box(shape),
                        text=text_of(shape) if ph.get("type") in ("ftr", "hdr", "dt", "sldNum") else "",
                    )
                )
            return dict(
                part=part,
                name=xml.find("p:cSld", NS).get("name", ""),
                type=xml.get("type"),
                placeholders=shapes,
            )

        layouts = []
        links = relationships(z, master)
        for item in ET.fromstring(z.read(master)).findall("p:sldLayoutIdLst/p:sldLayoutId", NS):
            layouts.append(describe(links[item.attrib[RID]][1]))
        result.append(dict(**describe(master), theme=theme, colors=colors, fonts=fonts, layouts=layouts))
    return result


def box(el, transform=(1, 1, 0, 0)):
    xf = el.find("p:xfrm", NS)
    if xf is None:
        xf = el.find("./*/a:xfrm", NS)
    if xf is None:
        return None
    off, ext = xf.find("a:off", NS), xf.find("a:ext", NS)
    if off is None or ext is None:
        return None
    sx, sy, dx, dy = transform
    coords = (
        sx * int(off.get("x")) + dx,
        sy * int(off.get("y")) + dy,
        sx * int(ext.get("cx")),
        sy * int(ext.get("cy")),
    )
    return {k: round(v / 914400, 4) for k, v in zip("xywh", coords)}
