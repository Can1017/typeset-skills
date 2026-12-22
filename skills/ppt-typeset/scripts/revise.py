#!/usr/bin/env python3
# /// script
# requires-python = ">=3.10"
# dependencies = ["lxml", "pymupdf>=1.24", "pillow"]
# ///
"""Exact, scoped paragraph replacements. Only write selected slide XML parts."""

from __future__ import annotations

import argparse
import copy
import json
import shutil
from pathlib import Path
from zipfile import ZipFile

from deck import NS, atomic, guard, index, parse_slide_list, write_json
from inspect_pptx import inspect
from lxml import etree as ET


def replace(root, old, new):
    """Locate an unambiguous span before changing any of its text runs."""
    if (
        not isinstance(old, str)
        or not old
        or not isinstance(new, str)
        or any(c in old + new for c in "\r\n")
    ):
        raise ValueError("Expected single-line text and nonempty search string")
    hits = []
    for para in root.findall(".//a:p", NS):
        text = ""
        runs = []
        for child in para:
            node = child.find("a:t", NS)
            if child.tag == "{%s}r" % NS["a"] and node is not None:
                runs.append((len(text), node))
                text += node.text or ""
            elif child.tag.split("}")[-1] in ("br", "fld"):
                text += "\n"
        start = text.find(old)
        while start >= 0:
            hits.append((start, runs))
            start = text.find(old, start + 1)
    if len(hits) != 1:
        raise ValueError(f"{old!r} matched {len(hits)} times on selected page, expected one")
    start, runs = hits[0]
    end = start + len(old)
    for offset, node in runs:
        value = node.text or ""
        if offset >= end or offset + len(value) <= start:
            continue
        node.text = value[: max(0, start - offset)] + new + value[end - offset :]
        new = ""


def revise(source, output, edits, keep="", engine="auto", *, visual=True, plan=None):
    guard(output, ".pptx", source, plan, fresh=True)
    if source.suffix.lower() != ".pptx":
        raise ValueError("Only PPTX revisions are supported")
    backup = output.with_suffix(".original.pptx")
    report = output.with_suffix(".changes.json")
    for path in (backup, report):
        guard(path, path.suffix, source, plan, fresh=True)
    if not edits or not isinstance(edits, dict):
        raise ValueError("Provide a slide to replacement mapping")
    with ZipFile(source) as z:
        _, pages = index(z)
        locked = set(parse_slide_list(keep, len(pages))) if keep else set()
        changed = []
        updates = {}
        for number, changes in edits.items():
            n = int(number)
            if (
                n in locked
                or n in changed
                or not 1 <= n <= len(pages)
                or not changes
                or not isinstance(changes, dict)
            ):
                raise ValueError(f"Protected, duplicate, out-of-range or empty slide edit: {n}")
            part = pages[n - 1]["part"]
            root = ET.fromstring(z.read(part), parser=ET.XMLParser(resolve_entities=False))
            for old, new in changes.items():
                replace(root, old, new)
            updates[part] = ET.tostring(root, encoding="UTF-8", xml_declaration=True, standalone=True)
            changed.append(n)
        with atomic(backup, ".pptx", source, fresh=True) as dest:
            shutil.copyfile(source, dest)
        with atomic(output, ".pptx", source, fresh=True) as temp:
            with ZipFile(temp, "w") as dst:
                for entry in z.infolist():
                    name = entry.filename
                    dst.writestr(copy.copy(entry), updates[name] if name in updates else z.read(name))
            with ZipFile(temp) as result:
                if (
                    index(result)[1] != pages
                    or result.testzip()
                    or any(
                        result.read(name) != z.read(name) for name in z.namelist() if name not in updates
                    )
                ):
                    raise ValueError("Preserved package parts changed")
            summary = dict(
                changed=changed,
                preserved=[p["slide"] for p in pages if p["slide"] not in changed],
                backup=str(backup),
                edits=edits,
                visual=False,
            )
            if visual:
                folder = output.with_suffix(".comparison")
                folder.mkdir()
                res = inspect(temp, folder, engine, baseline=backup, allow=",".join(map(str, changed)))
                res["source"] = str(output)
                write_json(folder / "render.json", res)
                summary.update(
                    visual=True, comparison=str(folder), issues=res["issues"], diff=res["changes"]
                )
                shown = {p["slide"] for p in res["pages_detail"]}
                summary["unrendered"] = [p["slide"] for p in pages if p["slide"] not in shown]
                if res["issues"] or any(c["unexpected"] for c in res["changes"]):
                    write_json(report, summary, source, plan)
                    raise ValueError(f"Review visual differences before publishing: {report}")
            write_json(report, summary, source, plan)
    return summary


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("source", type=Path)
    ap.add_argument("--edits", type=Path, required=True, help='JSON, e.g. {"2":{"old":"new"}}')
    ap.add_argument("--keep", default="", help="Additional explicit locks, e.g. 1,3-4")
    ap.add_argument("--engine", choices=["auto", "powerpoint", "libreoffice"], default="auto")
    ap.add_argument("--no-render", action="store_true", help="Structural check only")
    ap.add_argument("-o", "--output", type=Path, required=True)
    args = ap.parse_args()
    try:
        print(
            revise(
                args.source,
                args.output,
                json.loads(args.edits.read_text(encoding="utf8")),
                args.keep,
                args.engine,
                visual=not args.no_render,
                plan=args.edits,
            )
        )
    except (OSError, ValueError, RuntimeError, KeyError) as exc:
        ap.error(str(exc))


if __name__ == "__main__":
    main()
