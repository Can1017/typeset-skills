#!/usr/bin/env python3
# /// script
# requires-python = ">=3.10"
# dependencies = ["lxml"]
# ///
"""Add reviewable Word revisions and comments to uniquely matched body text."""

import argparse
import copy
import json
import os
import tempfile
from collections import Counter
from datetime import datetime, timezone
from pathlib import Path
from zipfile import ZIP_DEFLATED, BadZipFile, ZipFile

from lxml import etree as ET
from office_check import R, W, issues

DOCUMENT = "word/document.xml"
RELS = "word/_rels/document.xml.rels"
COMMENTS = "word/comments.xml"
CT = "[Content_Types].xml"
ID = W + "id"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"


def read_xml(z, name):
    return ET.fromstring(z.read(name), ET.XMLParser(resolve_entities=False, no_network=True))


def next_id(root):
    return max([int(el.get(ID)) for el in root.iter() if (el.get(ID) or "").isdigit()], default=-1) + 1


def run_like(run, text, deleted=False):
    result = ET.Element(W + "r")
    props = run.find(W + "rPr")
    if props is not None:
        result.append(copy.deepcopy(props))
    el = ET.SubElement(result, W + ("delText" if deleted else "t"))
    el.set(XML_SPACE, "preserve")
    el.text = text
    return result


def locate(doc, old):
    matches = []
    for para in doc.iter(W + "p"):
        text = "".join(e.text or "" for e in para.iter(W + "t"))
        i = text.find(old)
        while i >= 0:
            matches.append((para, i))
            i = text.find(old, i + 1)
    if len(matches) != 1:
        raise ValueError(f"Expected one body match for {old!r}, found {len(matches)}")
    para, start = matches[0]
    if any(
        p.tag in (W + "ins", W + "del", W + "sdt", W + "txbxContent") for p in para.iterancestors()
    ) or any(
        e.tag
        in (
            W + "fldChar",
            W + "instrText",
            W + "fldSimple",
            W + "commentRangeStart",
            W + "commentRangeEnd",
        )
        for e in para.iter()
    ):
        raise ValueError("Fields, text boxes, controls or existing comments require manual editing")
    offset = 0
    runs = []
    for el in para.iter(W + "t"):
        value = el.text or ""
        end = offset + len(value)
        if offset < start + len(old) and end > start:
            r = el.getparent()
            if (
                r.getparent() is not para
                or r.tag != W + "r"
                or [c.tag for c in r if c.tag != W + "rPr"] != [W + "t"]
            ):
                raise ValueError("Select ordinary body text outside revisions, links and other fields")
            if runs and runs[-1][0].getnext() is not r:
                raise ValueError("Match crosses a bookmark or field")
            lo, hi = max(0, start - offset), min(len(value), start + len(old) - offset)
            runs.append((r, value[:lo], value[lo:hi], value[hi:]))
        offset = end
    return para, runs


def revise(source, output, edits, author):
    if not author.strip() or not isinstance(edits, list) or not edits:
        raise ValueError("Provide a reviewer name and a nonempty list")
    if source.suffix.lower() != ".docx" or output.suffix.lower() != ".docx":
        raise ValueError("Expected .docx files")
    if output.exists() or output.is_symlink():
        raise FileExistsError(output)
    output.parent.mkdir(parents=True, exist_ok=True)
    with ZipFile(source) as z:
        if any(n.startswith("_xmlsignatures/") for n in z.namelist()):
            raise ValueError("Signed documents are not supported")
        doc = read_xml(z, DOCUMENT)
        comments = (
            read_xml(z, COMMENTS)
            if COMMENTS in z.namelist()
            else ET.Element(W + "comments", nsmap={"w": W[1:-1]})
        )
        rid = next_id(doc)
        cid = next_id(comments)
        metadata = {
            W + "author": author,
            W + "date": datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ"),
        }
        updates = {}
        for change in edits:
            if (
                not isinstance(change, dict)
                or set(change) - {"old", "new", "comment"}
                or not all(
                    isinstance(v, str) and not any(c in v for c in "\r\n\t") for v in change.values()
                )
            ):
                raise ValueError("Single-line old, new and comment strings required")
            old = change.get("old", "")
            new = change.get("new", old)
            note = change.get("comment", "")
            if not old.strip() or (new == old and not note.strip()) or (note and not new.strip()):
                raise ValueError("Select text for revision or comment. Annotate surviving text only.")
            para, runs = locate(doc, old)
            first, prefix, *_ = runs[0]
            last, _, _, suffix = runs[-1]
            nodes = []
            if prefix:
                nodes.append(run_like(first, prefix))
            if old != new:
                deleted = ET.Element(W + "del", {ID: str(rid), **metadata})
                rid += 1
                for r, _, text, _ in runs:
                    deleted.append(run_like(r, text, True))
                nodes.append(deleted)
            if note:
                nodes.append(ET.Element(W + "commentRangeStart", {ID: str(cid)}))
            if old == new:
                nodes.extend(run_like(r, text) for r, _, text, _ in runs)
            elif new:
                added = ET.Element(W + "ins", {ID: str(rid), **metadata})
                rid += 1
                added.append(run_like(first, new))
                nodes.append(added)
            if note:
                nodes.append(ET.Element(W + "commentRangeEnd", {ID: str(cid)}))
                ref = ET.Element(W + "r")
                ET.SubElement(ref, W + "commentReference", {ID: str(cid)})
                nodes.append(ref)
                comment = ET.SubElement(comments, W + "comment", {ID: str(cid), **metadata})
                ET.SubElement(
                    ET.SubElement(ET.SubElement(comment, W + "p"), W + "r"), W + "t"
                ).text = note
                cid += 1
            if suffix:
                nodes.append(run_like(last, suffix))
            offset = para.index(first)
            for r, *_ in runs:
                para.remove(r)
            for i, n in enumerate(nodes):
                para.insert(offset + i, n)
        updates[DOCUMENT] = doc
        if any(c.get("comment") for c in edits):
            updates[COMMENTS] = comments
            if COMMENTS not in z.namelist():
                rels = read_xml(z, RELS)
                if any(el.get("Type", "").endswith("/comments") for el in rels):
                    raise ValueError("Nonstandard comment target")
                used = {r.get("Id") for r in rels}
                key = next("rId" + str(i) for i in range(1, len(used) + 2) if "rId" + str(i) not in used)
                ET.SubElement(
                    rels,
                    rels.tag.removesuffix("Relationships") + "Relationship",
                    Id=key,
                    Type=R[1:-1] + "/comments",
                    Target="comments.xml",
                )
                types = read_xml(z, CT)
                ET.SubElement(
                    types,
                    types.tag.removesuffix("Types") + "Override",
                    PartName="/word/comments.xml",
                    ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml",
                )
                updates.update({RELS: rels, CT: types})
        with tempfile.TemporaryDirectory(dir=output.parent) as td:
            tmp = Path(td) / "review.docx"
            with ZipFile(tmp, "w", compression=ZIP_DEFLATED) as dest:
                for name in z.namelist():
                    if name not in updates:
                        dest.writestr(name, z.read(name))
                for name, root in updates.items():
                    dest.writestr(
                        name, ET.tostring(root, encoding="UTF-8", xml_declaration=True, standalone=True)
                    )
            with ZipFile(tmp) as dest:
                if Counter(issues(dest)) - Counter(issues(z)):
                    raise ValueError("New package errors")
            os.link(tmp, output)


def inspect_revisions(source: Path) -> dict:
    """Read existing Word tracked changes (<w:ins>/<w:del>) and comments with anchor text."""
    if source.suffix.lower() != ".docx":
        raise ValueError("Expected a .docx file")
    with ZipFile(source) as z:
        if DOCUMENT not in z.namelist():
            raise ValueError("Invalid DOCX: missing word/document.xml")
        doc = read_xml(z, DOCUMENT)
        comments_meta: dict[str, dict] = {}
        if COMMENTS in z.namelist():
            croot = read_xml(z, COMMENTS)
            for c in croot.findall(f".//{W}comment"):
                cid = c.get(ID, "")
                ctext = "\n".join(
                    "".join(t.text or "" for t in p.iter(W + "t"))
                    for p in c.findall(f".//{W}p")
                ).strip()
                comments_meta[cid] = {
                    "id": cid,
                    "author": c.get(W + "author", ""),
                    "date": c.get(W + "date", ""),
                    "text": ctext,
                }

        revisions: list[dict] = []
        active_anchors: dict[str, list[str]] = {}
        comment_anchors: dict[str, tuple[int, str]] = {}

        for p_idx, para in enumerate(doc.iter(W + "p"), 1):
            p_text = "".join(t.text or "" for t in para.iter(W + "t")).strip()
            for el in para.iter():
                if el.tag == W + "commentRangeStart":
                    cid = el.get(ID, "")
                    active_anchors[cid] = []
                elif el.tag == W + "commentRangeEnd":
                    cid = el.get(ID, "")
                    if cid in active_anchors:
                        anchor = "".join(active_anchors.pop(cid)).strip()
                        comment_anchors[cid] = (p_idx, anchor)
                elif el.tag == W + "t" and active_anchors:
                    val = el.text or ""
                    for buf in active_anchors.values():
                        buf.append(val)
                elif el.tag in (W + "ins", W + "del"):
                    kind = "ins" if el.tag == W + "ins" else "del"
                    t_tag = W + ("t" if kind == "ins" else "delText")
                    rtext = "".join(n.text or "" for n in el.iter(t_tag))
                    revisions.append(
                        {
                            "id": el.get(ID, ""),
                            "kind": kind,
                            "author": el.get(W + "author", ""),
                            "date": el.get(W + "date", ""),
                            "text": rtext,
                            "paragraph_index": p_idx,
                            "paragraph_preview": p_text[:80],
                        }
                    )

        comments_list: list[dict] = []
        for cid, meta in comments_meta.items():
            p_idx, anchor = comment_anchors.get(cid, (None, ""))
            comments_list.append(
                {
                    **meta,
                    "paragraph_index": p_idx,
                    "anchor_text": anchor,
                }
            )

    return {
        "source": str(source),
        "revision_count": len(revisions),
        "comment_count": len(comments_list),
        "revisions": revisions,
        "comments": comments_list,
    }


if __name__ == "__main__":
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("source", type=Path)
    ap.add_argument("--inspect", action="store_true", help="Read existing tracked changes and comments")
    ap.add_argument(
        "--json",
        nargs="?",
        const="-",
        default=None,
        help="With --inspect: print JSON to stdout (--json / --json -) or write to a .json file",
    )
    ap.add_argument("--author")
    ap.add_argument("--edits", type=Path)
    ap.add_argument("-o", "--output", type=Path)
    args = ap.parse_args()
    try:
        if args.inspect:
            report = inspect_revisions(args.source)
            if args.json == "-":
                print(json.dumps(report, ensure_ascii=False, indent=2))
            elif args.json:
                out_json = Path(args.json)
                if out_json.suffix.lower() != ".json" or out_json.resolve() == args.source.resolve():
                    raise ValueError("Choose a separate .json output path")
                out_json.parent.mkdir(parents=True, exist_ok=True)
                out_json.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
            else:
                print(
                    f"{report['source']}  修订 {report['revision_count']} 条  批注 {report['comment_count']} 条"
                )
                for r in report["revisions"]:
                    tag = "插入" if r["kind"] == "ins" else "删除"
                    print(f"  [修订 #{r['id']} · {tag}] P{r['paragraph_index']} ({r['author']}): {r['text']!r}")
                for c in report["comments"]:
                    loc = f"P{c['paragraph_index']}" if c["paragraph_index"] else "未锚定"
                    print(f"  [批注 #{c['id']}] {loc} ({c['author']}) 锚点={c['anchor_text']!r} -> {c['text']}")
        else:
            if not (args.author and args.edits and args.output):
                ap.error("Editing mode requires --author, --edits, and -o/--output (or use --inspect)")
            revise(
                args.source,
                args.output,
                json.loads(args.edits.read_text(encoding="utf-8-sig")),
                args.author,
            )
    except (ValueError, OSError, BadZipFile, KeyError, ET.XMLSyntaxError) as exc:
        ap.error(str(exc))
