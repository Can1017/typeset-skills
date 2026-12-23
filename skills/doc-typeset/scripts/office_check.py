#!/usr/bin/env python3
"""Offline Office package checks. Keep both independently installable skill copies identical."""

import argparse
import posixpath
from collections import Counter
from pathlib import Path
from urllib.parse import unquote
from xml.etree import ElementTree as ET
from zipfile import BadZipFile, ZipFile

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
ORDERS = {
    "pPr": "pStyle keepNext keepLines pageBreakBefore framePr widowControl numPr suppressLineNumbers pBdr shd tabs suppressAutoHyphens kinsoku wordWrap overflowPunct topLinePunct autoSpaceDE autoSpaceDN bidi adjustRightInd snapToGrid spacing ind contextualSpacing mirrorIndents suppressOverlap jc textDirection textAlignment textboxTightWrap outlineLvl divId cnfStyle rPr sectPr pPrChange",
    "tcPr": "cnfStyle tcW gridSpan hMerge vMerge tcBorders shd noWrap tcMar textDirection tcFitText vAlign hideMark headers cellIns cellDel cellMerge tcPrChange",
    "tblPr": "tblStyle tblpPr tblOverlap bidiVisual tblStyleRowBandSize tblStyleColBandSize tblW jc tblCellSpacing tblInd tblBorders shd tblLayout tblCellMar tblLook tblCaption tblDescription tblPrChange",
    "pBdr": "top left bottom right between bar",
}
for tag in ("tcBorders", "tblBorders", "tcMar", "tblCellMar"):
    ORDERS[tag] = "top start left bottom end right insideH insideV tl2br tr2bl"
RANK = {tag: {W + key: n for n, key in enumerate(order.split())} for tag, order in ORDERS.items()}


def word_issues(root, part):
    for el in root.iter():
        if el.tag == W + "pgMar" and W + "gutter" not in el.attrib:
            yield f"{part}: missing pgMar/gutter"
        if el.tag.startswith(W) and el.tag[len(W) :] in RANK:
            rank = RANK[el.tag[len(W) :]]
            positions = [rank[c.tag] for c in el if c.tag in rank]
            if positions != sorted(positions):
                yield f"{part}: out-of-order {el.tag[len(W) :]} children"


def word_reference_issues(z, files):
    if "word/document.xml" not in files:
        return
    doc = ET.fromstring(z.read("word/document.xml"))
    if "word/styles.xml" in files:
        styles = ET.fromstring(z.read("word/styles.xml"))
        for sid, count in Counter(s.get(W + "styleId") for s in styles.findall(W + "style")).items():
            if sid and count > 1:
                yield f"word/styles.xml: duplicate style id {sid}"
    for kind in ("footnote", "endnote"):
        part = "word/" + kind + "s.xml"
        valid = set()
        seen = set()
        if part in files:
            for row in ET.fromstring(z.read(part)).findall(W + kind):
                key = row.get(W + "id")
                if key in seen:
                    yield f"{part}: duplicate {kind} id {key}"
                seen.add(key)
                if key is not None and row.get(W + "type", "normal") == "normal":
                    valid.add(key)
        for ref in doc.iter(W + kind + "Reference"):
            if ref.get(W + "id") not in valid:
                yield f"word/document.xml: undefined {kind} id {ref.get(W + 'id')}"
    starts = [el.get(W + "id") for el in doc.iter(W + "commentRangeStart")]
    ends = [el.get(W + "id") for el in doc.iter(W + "commentRangeEnd")]
    refs = [el.get(W + "id") for el in doc.iter(W + "commentReference")]
    if Counter(starts) != Counter(ends):
        yield "word/document.xml: mismatched commentRangeStart/commentRangeEnd"
    defined = set()
    if "word/comments.xml" in files:
        croot = ET.fromstring(z.read("word/comments.xml"))
        ids = [el.get(W + "id") for el in croot.iter(W + "comment")]
        if len(ids) != len(set(ids)):
            yield "word/comments.xml: duplicate comment id"
        defined = set(ids)
    for cid in sorted(set(starts) | set(ends) | set(refs)):
        if cid is not None and cid not in defined:
            yield f"word/document.xml: undefined comment id {cid}"


def ppt_slide_issues(root, part):
    tree = root.find(f"{P}cSld/{P}spTree")
    if tree is None:
        return
    seen = set()
    for el in tree.iter(P + "cNvPr"):
        sid = el.get("id")
        if sid is None:
            continue
        if sid in seen:
            yield f"{part}: duplicate shape id {sid}"
        seen.add(sid)


def issues(z):
    files = {name for name in z.namelist() if not name.endswith("/")}
    if len(z.namelist()) != len(set(z.namelist())):
        yield "Duplicate package part"
    bad = z.testzip()
    if bad:
        yield f"CRC error: {bad}"
    types = ET.fromstring(z.read("[Content_Types].xml"))
    extensions = {n.get("Extension", "").lower() for n in types if n.get("ContentType")}
    declared = {n.get("PartName", "").lstrip("/") for n in types if n.get("ContentType")}
    rels = {}
    for name in sorted(files):
        if name == "[Content_Types].xml":
            continue
        if name not in declared and name.rsplit(".", 1)[-1].lower() not in extensions:
            yield f"Missing content type: {name}"
        if not name.endswith(".rels"):
            continue
        folder, filename = posixpath.split(name)
        owner = posixpath.join(posixpath.dirname(folder), filename[:-5])
        ids = rels.setdefault(owner, set())
        for rel in ET.fromstring(z.read(name)):
            key = rel.attrib["Id"]
            if key in ids:
                yield f"{name}: duplicate {key}"
            ids.add(key)
            if rel.get("TargetMode") == "External":
                continue
            path = rel.attrib["Target"].partition("#")[0]
            target = (
                posixpath.normpath(posixpath.join(posixpath.dirname(owner), path)).lstrip("/")
                if path
                else owner
            )
            if target not in files and unquote(target) not in files:
                yield f"{name}: missing {target}"
    if not ({"word/document.xml", "ppt/presentation.xml"} & files) or "" not in rels:
        yield "Missing Office root"
    for name in sorted(files):
        if not name.endswith(".xml") or not name.startswith(("word/", "ppt/")):
            continue
        root = ET.fromstring(z.read(name))
        for el in root.iter():
            for k, v in el.attrib.items():
                if k in (R + "id", R + "embed", R + "link") and v and v not in rels.get(name, ()):
                    yield f"{name}: missing relationship {v}"
        if name.startswith("word/"):
            yield from word_issues(root, name)
        elif name.startswith(("ppt/slides/", "ppt/slideLayouts/", "ppt/slideMasters/")):
            yield from ppt_slide_issues(root, name)
    yield from word_reference_issues(z, files)


def check(path):
    with ZipFile(path) as z:
        return list(issues(z))


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("file", type=Path)
    parser.add_argument("--baseline", type=Path)
    args = parser.parse_args()
    try:
        findings = Counter(check(args.file))
        if args.baseline:
            findings -= Counter(check(args.baseline))
    except (OSError, KeyError, BadZipFile, ET.ParseError) as exc:
        parser.error(str(exc))
    for item, num in findings.items():
        print(num, item)
    print(f"{findings.total()} issue(s)")
    raise SystemExit(2 if findings else 0)
