"""Use the document skill's Pandoc cross-reference convention, entirely offline."""

from __future__ import annotations

import json
import os
import re
import shutil
import subprocess
from functools import lru_cache
from io import BytesIO
from pathlib import Path
from zipfile import ZipFile

from lxml import etree as ET

M = "{http://schemas.openxmlformats.org/officeDocument/2006/math}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
A14 = "http://schemas.microsoft.com/office/drawing/2010/main"
TOKEN = re.compile("\ue000([0-9]+)\ue001")


def pandoc(data, *args):
    binary = os.environ.get("PANDOC_BIN") or shutil.which("pandoc")
    if not binary:
        raise ValueError("Install Pandoc or set PANDOC_BIN for structured Markdown")
    result = subprocess.run([binary, *args], check=False, input=data, capture_output=True, timeout=60)
    if result.returncode:
        raise ValueError(result.stderr.decode(errors="replace"))
    return result.stdout


@lru_cache(maxsize=1)
def empty_document():
    return json.loads(pandoc(b"", "-f", "markdown", "-t", "json"))


@lru_cache(maxsize=256)
def math_xml(tex):
    # Feed a single Math node, never interpret formula strings as Markdown links or images.
    ast = empty_document().copy()
    ast["blocks"] = [{"t": "Para", "c": [{"t": "Math", "c": [{"t": "InlineMath"}, tex]}]}]
    blob = pandoc(json.dumps(ast).encode(), "-f", "json", "-t", "docx")
    with ZipFile(BytesIO(blob)) as z:
        math = ET.fromstring(z.read("word/document.xml")).find(".//" + M + "oMath")
    if math is None:
        raise ValueError(f"Pandoc could not typeset formula {tex!r}")
    return ET.tostring(math, encoding="unicode")


def formula(chunk, xml, label):
    entries = chunk.setdefault("equations", [])
    entries.append(dict(xml=xml, label=label))
    return "\ue000" + str(len(entries) - 1) + "\ue001"


def readable(text, equations):
    return TOKEN.sub(lambda m: equations[int(m[1])]["label"], text)


def materialize(slide, equations):
    """Replace marked runs without changing other runs or inheriting Word relationships."""
    if not equations:
        return
    from copy import deepcopy

    for r in slide._element.xpath(".//a:r"):
        node = r.find(A + "t")
        if node is None or not TOKEN.search(node.text or ""):
            continue
        text = node.text
        pos = 0

        def add_literal(value, base_run=r):
            if value:
                run = deepcopy(base_run)
                run.find(A + "t").text = value
                base_run.addprevious(run)

        for match in TOKEN.finditer(text):
            add_literal(text[pos : match.start()])
            math = ET.fromstring(
                equations[int(match[1])]["xml"].encode(), parser=ET.XMLParser(resolve_entities=False)
            )
            # Word run markup cannot be copied as-is into a DrawingML equation.
            for e in list(math.iter()):
                if e.tag.startswith("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"):
                    e.getparent().remove(e)
            size = r.find(A + "rPr")
            for mr in math.iter(M + "r"):
                t = mr.find(M + "t")
                if t is not None and mr.find(A + "rPr") is None:
                    prop = ET.Element(
                        A + "rPr", sz=size.get("sz", "1800") if size is not None else "1800"
                    )
                    ET.SubElement(prop, A + "latin", typeface="Cambria Math")
                    t.addprevious(prop)
            wrapper = ET.Element("{" + A14 + "}m", nsmap={"a14": A14, "m": M[1:-1]})
            wrapper.append(math)
            r.addprevious(wrapper)
            pos = match.end()
        add_literal(text[pos:])
        r.getparent().remove(r)


def from_markdown(path, section, figure):
    """Read headings, link targets, callouts, figures, simple tables and equations."""
    from urllib.parse import unquote

    data = path.read_text(encoding="utf-8-sig")
    if "\ue000" in data or "\ue001" in data:
        raise ValueError("Reserved formula marker in input")
    doc = json.loads(
        pandoc(
            data.encode(),
            "-f",
            "markdown",
            "-t",
            "json",
            "--lua-filter",
            str(Path(__file__).with_name("crossrefs.lua")),
        )
    )
    sections = []
    current = section(path.stem, path.name)
    heading_lines = iter(i for i, t in enumerate(data.splitlines(), 1) if re.match(r"^#{1,6}\s", t))

    def visible(o):
        if isinstance(o, list):
            return "".join(map(visible, o))
        if not isinstance(o, dict):
            return ""
        k, c = o.get("t"), o.get("c")
        if k == "Str":
            return c
        if k in ("SoftBreak", "Space", "LineBreak"):
            return " "
        if k == "Code":
            return c[1]
        if k == "Math":
            return formula(current, math_xml(c[1]), c[1])
        if k == "Link":
            if not c[2][0].startswith("#"):
                current["refs"].append(c[2][0])
            return visible(c[1])
        if k == "Cite":
            keys = [ref["citationId"] for ref in c[0]]
            current["refs"].extend("@" + key for key in keys)
            return "〔" + "、".join(keys) + "〕"
        if k == "Image":
            dest = unquote(c[2][0])
            f = (path.parent / dest).resolve()
            if f.is_relative_to(path.parent.resolve()) and f.is_file():
                figure(current, f.read_bytes(), visible(c[1]) or f.name)
            else:
                current["refs"].append(dest)
                current.setdefault("unresolved_images",[]).append(dest)
            return ""
        if k in ("Span", "Quoted"):
            return visible(c[1])
        if k == "Note":
            current["refs"].append(visible(c))
            return ""
        return visible(c)

    def blocks(seq):
        nonlocal current
        for obj in seq:
            kind, c = obj["t"], obj.get("c")
            if kind == "Header":
                sections.append(current)
                line = next(heading_lines, None)
                current = section("", f"{path.name} L{line}" if line else path.name)
                current["title"] = visible(c[2])
            elif kind == "Figure":
                blocks(c[2])
                caption = visible(c[1][1])
                if caption:
                    current["body"].append(caption)
            elif kind == "Table":
                rows = list(c[3][1])
                for group in c[4]:
                    rows.extend(group[2] + group[3])
                rows.extend(c[5][1])
                if any(cell[2:4] != [1, 1] for row in rows for cell in row[1]):
                    raise ValueError("Merged Markdown table needs layout review")
                current["tables"].append([[visible(cell[-1]) for cell in row[1]] for row in rows])
            elif kind == "BlockQuote":
                blocks(c)
            elif kind == "Div":
                blocks(c[1])
            elif kind in ("OrderedList", "BulletList"):
                for item in c[1] if kind == "OrderedList" else c:
                    blocks(item)
            elif kind == "CodeBlock":
                current.setdefault("supplement", []).append(c[1])
            else:
                text = visible(obj).strip()
                text = re.sub(r"^\[!(?:NOTE|TIP|IMPORTANT|WARNING|CAUTION)\]\s*", "", text)
                if text:
                    if re.fullmatch(r"式（\d+）", text) and current["body"]:
                        current["body"][-1] += "　" + text
                    else:
                        current["body"].append(text)

    if "title" in doc["meta"]:
        current["title"] = visible(doc["meta"]["title"]) or path.stem
    blocks(doc["blocks"])
    return sections + [current]


def bind_citations(entries, bib):
    """Local rendering only. Metadata and claims are not authenticated."""
    sources = json.loads(pandoc(bib.read_bytes(), "-f", "bibtex", "-t", "csljson"))
    by_key = {str(item["id"]): item for item in sources}
    if len(by_key) != len(sources):
        raise ValueError("Ambiguous duplicate citation keys")
    for entry in entries:
        refs = []
        for ref in entry["refs"]:
            if not ref.startswith("@"):
                refs.append(ref)
                continue
            key = ref[1:]
            if key not in by_key:
                raise ValueError(f"Missing local citation {key}")
            item = by_key[key]
            author = (item.get("author") or [{}])[0]
            dates = item.get("issued", {}).get("date-parts")
            year = dates[0][0] if dates and dates[0] else ""
            label = (
                " ".join(str(v) for v in [author.get("family") or author.get("literal"), year] if v)
                or key
            )
            refs.append(f"{ref} {label} {item.get('title', '')}".strip())
            for field in ("body", "omitted"):
                entry[field] = [
                    re.sub(
                        r"〔[^〕]+〕",
                        lambda m, lbl=label, k_ref=key: (
                            "〔"
                            + "、".join(lbl if k == k_ref else k for k in m[0][1:-1].split("、"))
                            + "〕"
                        ),
                        s,
                    )
                    for s in entry[field]
                ]
        entry["refs"] = refs
