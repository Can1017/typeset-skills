"""Local-only, extractive drafts. Keep locators and avoid fabricating missing text."""

from __future__ import annotations

import re
from io import BytesIO

from lxml import etree as ET
from PIL import Image


def section(title, origin):
    return dict(title=title, source=origin, body=[], refs=[], figures=[], tables=[], charts=[])


def figure(item, blob, caption):
    with Image.open(BytesIO(blob)) as image:
        out = BytesIO()
        image.convert("RGBA").save(out, format="PNG")
        item["figures"].append((out.getvalue(), caption))


def markdown(path):
    rows = []
    current = section(path.stem, path.name)
    lines = path.read_text(encoding="utf-8-sig").splitlines()
    if lines and lines[0].strip() == "---" and "---" in lines[1:]:
        end = lines.index("---", 1)
        for line in lines[1:end]:
            if line.startswith("title:"):
                current["title"] = line[6:].strip(" '\"")
        lines[: end + 1] = [""] * (end + 1)
    fenced = False
    table = None
    for n, line in enumerate(lines, 1):
        line = line.strip()
        if line.startswith(("```", "~~~")):
            fenced = not fenced
            continue
        if fenced or not line:
            table = None
            continue
        if line.startswith("|") and line.endswith("|"):
            if table is None:
                table = []
                current["tables"].append(table)
            if not re.fullmatch(r"[ |:-]+", line):
                table.append([c.strip() for c in line[1:-1].split("|")])
            continue
        table = None
        if re.match(r"^#{1,6}\s+", line):
            rows.append(current)
            current = section(line.lstrip("# "), f"{path.name} L{n}")
            continue
        for alt, target in re.findall(r"!\[([^\]]*)\]\(([^)]+)\)", line):
            f = (path.parent / target).resolve()
            if f.is_relative_to(path.resolve().parent) and f.is_file():
                figure(current, f.read_bytes(), alt or f.name)
            else:
                current["refs"].append(target)
        line = re.sub(r"!\[[^\]]*\]\([^)]+\)", "", line)
        current["refs"].extend(re.findall(r"\]\(([^)]+)\)", line))
        line = re.sub(r"\[([^\]]+)\]\([^)]+\)", r"\1", line)
        if line.strip():
            current["body"].append(re.sub(r"^[-*+]\s+", "", line).replace("**", ""))
    rows.append(current)
    return rows


def read_chart(blob):
    root = ET.fromstring(blob, parser=ET.XMLParser(resolve_entities=False))
    series = {}
    categories = []
    line = root.find(".//{*}lineChart") is not None
    bar = root.find(".//{*}barChart")
    if line == (bar is not None):
        raise ValueError("Only single-type category bar and line charts can be imported.")
    direction = bar.find("{*}barDir") if bar is not None else None
    kind = (
        "line" if line else "bar" if direction is not None and direction.get("val") == "bar" else "column"
    )
    if any(el.get("val") not in ("standard", "clustered") for el in root.findall(".//{*}grouping")):
        raise ValueError("Review stacked chart manually before conversion.")
    for i, s in enumerate(root.findall(".//{*}ser"), 1):

        def values(tag):
            return [v.text for v in s.findall("./{*}" + tag + "/{*}*/{*}pt/{*}v")] + [
                v.text for v in s.findall("./{*}" + tag + "/{*}*/{*}*/{*}pt/{*}v")
            ]

        names = values("tx")
        label = names[0] if names else s.findtext("./{*}tx/{*}v", f"系列 {i}")
        cat = values("cat")
        if not cat or (categories and cat != categories) or label in series:
            raise ValueError("Review unsupported Word chart series")
        categories = cat
        series[label] = [float(v) for v in values("val")]
    return dict(categories=categories, series=series, kind=kind)


def word(path):
    from docx import Document
    from docx.oxml.ns import qn
    from docx.table import Table

    doc = Document(path)
    current = section(path.stem, path.name)
    rows = []
    for i, obj in enumerate(doc.iter_inner_content(), 1):
        if isinstance(obj, Table):
            current["tables"].append([[c.text for c in row.cells] for row in obj.rows])
            continue
        if obj.style and obj.style.name.startswith(("Heading", "Title", "标题")) and obj.text.strip():
            rows.append(current)
            current = section(obj.text.strip(), f"{path.name} §{i}")
        elif obj.text.strip():
            current["body"].append(obj.text.strip())
        for link in obj.hyperlinks:
            if link.url:
                current["refs"].append(link.url)
        for img in obj._p.xpath(".//a:blip"):
            rid = img.get(qn("r:embed"))
            if rid:
                figure(current, doc.part.related_parts[rid].blob, f"{path.name} §{i}")
        for chart in obj._p.xpath(".//c:chart"):
            current["charts"].append(read_chart(doc.part.related_parts[chart.get(qn("r:id"))].blob))
    rows.append(current)
    return rows


def pdf(path):
    import pymupdf

    rows = []
    with pymupdf.open(path) as doc:
        for page in doc:
            loc = f"{path.name} p.{page.number + 1}"
            blocks = page.get_text("blocks", sort=True)
            strings = [b[4].strip() for b in blocks if b[6] == 0 and b[4].strip()]
            title = strings[0].splitlines()[0] if strings else ""
            current = section(title if 0 < len(title) <= 36 else loc, loc)
            if strings and current["title"] == title:
                strings[0] = strings[0][len(title) :].strip()
            current["body"] = [v.replace("\n", " ") for v in strings if v]
            current["refs"] = [a["uri"] for a in page.get_links() if a.get("uri")]
            # Preserve vector exhibits, scans and figure captions in a page facsimile.
            if page.get_image_info() or page.get_drawings() or not strings:
                current["figures"].append((page.get_pixmap(dpi=144).tobytes("png"), loc))
            rows.append(current)
    return rows


def drafts(path):
    parse = {".md": markdown, ".markdown": markdown, ".pdf": pdf, ".docx": word}.get(path.suffix.lower())
    if not parse:
        raise ValueError("Expected .md, .docx or .pdf")
    result = []
    for chunk in parse(path):
        body = chunk["body"]
        sentences = [s.strip() for t in body for s in re.split(r"(?<=[。！？])|(?<=\. )", t) if s.strip()]
        # Select complete sentences, reserving space for evidence and footnotes.
        chosen = []
        for sentence in sentences:
            if sum(map(len, chosen)) + len(sentence) <= 125 and len(chosen) < 3:
                chosen.append(sentence)
        items = [("figure", f) for f in chunk["figures"]]
        for table in chunk["tables"]:
            if not table:
                continue
            # Repeat the heading on each continuation page.
            for start in range(1, max(len(table), 2), 6):
                items.append(("table", table[:1] + table[start : start + 6]))
        items.extend(("chart", c) for c in chunk["charts"])
        if not items and not body:
            if path.suffix.lower() == ".pdf":
                chosen = [chunk["title"]]
            else:
                continue
        if not chosen and body:
            chosen = [body[0][:100] + "…"]
        for i, (kind, asset) in enumerate(items or [(None, None)]):
            entry = dict(
                title=chunk["title"],
                source=chunk["source"],
                body=chosen,
                refs=chunk["refs"],
                excerpt="\n".join(body),
            )
            if len(items) > 1:
                entry["title"] += f" ({i + 1}/{len(items)})"
            if kind:
                entry[kind] = asset
            result.append(entry)
    if not result:
        raise ValueError("No source content found")
    return result
