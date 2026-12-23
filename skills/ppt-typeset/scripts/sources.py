"""Local-only, extractive drafts. Keep locators and avoid fabricating missing text."""

from __future__ import annotations

import re
from io import BytesIO

from lxml import etree as ET
from PIL import Image, ImageOps
from structured import TOKEN, M, formula, from_markdown


def section(title, origin):
    return dict(title=title, source=origin, body=[], refs=[], figures=[], tables=[], charts=[])


def figure(item, blob, caption):
    with Image.open(BytesIO(blob)) as image:
        if (
            image.format in ("PNG", "JPEG")
            and not getattr(image, "is_animated", False)
            and image.getexif().get(274, 1) == 1
        ):
            image.load()
            item["figures"].append((blob, caption))
            return
        out = BytesIO()
        ImageOps.exif_transpose(image).convert("RGBA").save(out, format="PNG")
        item["figures"].append((out.getvalue(), caption))


def markdown(path):
    rows = []
    current = section(path.stem, path.name)
    lines = path.read_text(encoding="utf-8-sig").splitlines()
    if re.search(
        r"\{\{(?:ref:|eq:|fig:|tab:)|\[!(?:NOTE|TIP|WARNING|CAUTION|IMPORTANT)\]|\[@|\$[^$]+\$|^ *(?:```|~~~)",
        "\n".join(lines),
        re.M,
    ):
        return from_markdown(path, section, figure)
    if lines and lines[0].strip() == "---" and "---" in lines[1:]:
        end = lines.index("---", 1)
        for line in lines[1:end]:
            if line.startswith("title:"):
                current["title"] = line[6:].strip(" '\"")
        lines[: end + 1] = [""] * (end + 1)
    table = None
    for n, line in enumerate(lines, 1):
        line = line.strip()
        if not line:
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
                current.setdefault("unresolved_images", []).append(target)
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
        "line"
        if line
        else "bar"
        if direction is not None and direction.get("val") == "bar"
        else "column"
    )
    if any(el.get("val") not in ("standard", "clustered") for el in root.findall(".//{*}grouping")):
        raise ValueError("Review stacked chart manually before conversion.")
    for i, s in enumerate(root.findall(".//{*}ser"), 1):

        def values(tag, ser=s):
            return [v.text for v in ser.findall("./{*}" + tag + "/{*}*/{*}pt/{*}v")] + [
                v.text for v in ser.findall("./{*}" + tag + "/{*}*/{*}*/{*}pt/{*}v")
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
            if obj._tbl.xpath(".//m:oMath"):
                raise ValueError("Review equations in Word table cells before importing")

            current["tables"].append([[c.text for c in row.cells] for row in obj.rows])
            continue
        if obj.style and obj.style.name.startswith(("Heading", "Title", "标题")) and obj.text.strip():
            rows.append(current)
            current = section(obj.text.strip(), f"{path.name} §{i}")
        elif obj._p.xpath(".//m:oMath"):
            from copy import deepcopy

            from docx.oxml import OxmlElement
            from docx.text.paragraph import Paragraph

            node = deepcopy(obj._p)
            for m in node.xpath(".//m:oMath"):
                if m.getparent().tag == M + "oMathPara" and len(m.getparent().findall(M + "oMath")) > 1:
                    raise ValueError("Split the Word equation array before importing")
                label = "〔原生公式，见原文第 %d 块〕" % i
                token = formula(current, ET.tostring(m, encoding="unicode"), label)
                r = OxmlElement("w:r")
                ET.SubElement(r, qn("w:t")).text = token
                parent = m.getparent()
                target = parent if parent.tag == M + "oMathPara" else m
                target.getparent().replace(target, r)
            current["body"].append(Paragraph(node, obj._parent).text)
        elif obj.text.strip():
            if obj.style and obj.style.name == "Source Code":
                current.setdefault("supplement", []).append(obj.text)
            elif (
                re.fullmatch(r"式（\d+）", obj.text.strip())
                and current["body"]
                and TOKEN.search(current["body"][-1])
            ):
                current["body"][-1] += "　" + obj.text.strip()
            else:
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


LIMITS = re.compile(
    r"仅|只(?:有|能|观察|覆盖|适用)|不得|不(?:能|代表|适用|可|足)|尚未|未验证|局限|例外|前提|样本|单位|限制|除非|\b(?:only|unless|cannot|limited|except)\b",
    re.I,
)


def groups(sentences, limit, count):
    part = []
    for sentence in sentences:
        if part and (sum(map(len, part)) + len(sentence) > limit or len(part) >= count):
            yield part
            part = []
        part.append(sentence)
    if part:
        yield part


def drafts(path, mode="talk", image_group="auto"):
    if image_group not in ("auto", "single", "pair", "triple"):
        raise ValueError("Unknown image grouping")
    parse = {".md": markdown, ".markdown": markdown, ".pdf": pdf, ".docx": word}.get(path.suffix.lower())
    if not parse:
        raise ValueError("Expected .md, .docx or .pdf")
    if mode not in ("talk", "reading"):
        raise ValueError("Invalid presentation mode")
    result = []
    for chunk in parse(path):
        body = chunk["body"]
        sentences = [
            s.strip()
            for t in body
            for s in re.findall(r".+?(?:[。！？][”’」』】）]*|\. +|$)", t, re.S)
            if s.strip()
        ]
        pics = chunk["figures"]
        width = {"auto": 3 if len(pics) == 3 else 2, "single": 1, "pair": 2, "triple": 3}[image_group]
        items = []
        for start in range(0, len(pics), width):
            group = pics[start : start + width]
            items.append(("gallery", group) if len(group) > 1 else ("figure", group[0]))
        for table in chunk["tables"]:
            if not table:
                continue
            for start in range(1, max(len(table), 2), 6):
                items.append(("table", table[:1] + table[start : start + 6]))
        items.extend(("chart", c) for c in chunk["charts"])
        for code in chunk.get("supplement", []):
            lines = code.splitlines()
            for n in range(0, len(lines), 12):
                items.append(("code", "\n".join(lines[n : n + 12])))
        if not items and not sentences:
            if chunk.get("unresolved_images"):
                raise ValueError("No readable local image or text in " + chunk["source"])
            if path.suffix.lower() == ".pdf" or chunk.get("supplement"):
                sentences = [chunk["title"]]
            else:
                continue
        # Preserve all scope statements and equations. The model checks meaning and context.
        keep = set(range(3))
        for i, s in enumerate(sentences):
            if (
                LIMITS.search(s)
                or TOKEN.search(s)
                or re.match(r"^(?:[表图]\s*\d+|(?:图源|来源|资料来源|图片来源|source)[：:　 ])", s, re.I)
            ):
                keep.update([i - 1, i])
        chosen = [s for i, s in enumerate(sentences) if mode == "reading" or i in keep]
        omitted = [s for i, s in enumerate(sentences) if mode == "talk" and i not in keep]
        # Combine consecutive prose only. Keep equation labels and captions in order.
        if (
            len(chosen) > 3
            and len("".join(chosen)) < 100
            and not any(TOKEN.search(t) or re.match(r"^[表图]\s*\d+", t) for t in chosen)
        ):
            chosen = ["".join(chosen[:2]), *chosen[2:]]
        if items and len(chosen) > 3 and len("".join(chosen)) < 110:
            merged = []
            for sentence in chosen:
                if (
                    merged
                    and not TOKEN.search(merged[-1] + sentence)
                    and not re.match(r"^[表图]\s*\d+", sentence)
                ):
                    merged[-1] += sentence
                else:
                    merged.append(sentence)
            chosen = merged
        # Split long Chinese prose at natural punctuation when possible.
        limit = 100 if items else (130 if mode == "talk" else 175)
        pieces = []
        for sentence in chosen:
            while len(sentence) > limit:
                split = max(sentence.rfind(mark, 0, limit) for mark in ("，", "；", ",", ";", " ")) + 1
                if split < limit // 2:
                    split = limit
                for m in TOKEN.finditer(sentence):
                    if m.start() < split < m.end():
                        split = m.start()
                pieces.append(sentence[:split])
                sentence = sentence[split:]
            if sentence:
                pieces.append(sentence)
        parts = list(groups(pieces, limit, 3 if mode == "talk" else 4)) or [[]]
        count = max(len(items), len(parts))
        for i in range(count):
            entry = dict(
                title=chunk["title"],
                source=chunk["source"],
                body=parts[i] if i < len(parts) else [],
                refs=list(dict.fromkeys(chunk["refs"])),
                unresolved_images=chunk.get("unresolved_images", []),
                excerpt="\n".join(body),
                mode=mode,
                omitted=omitted,
                equations=chunk.get("equations", []),
                supplement=[],
            )
            if count > 1:
                entry["title"] += f" ({i + 1}/{count})"
            if i < len(items):
                kind, asset = items[i]
                entry[kind] = asset
                if kind == "table":
                    caption = next(
                        (line for line in entry["body"] if re.match(r"^表\s*\d+\s+", line)), None
                    )
                    if caption:
                        entry["caption"] = caption
                        entry["body"] = [t for t in entry["body"] if t != caption]
            result.append(entry)
    if not result:
        raise ValueError("No source content found")
    return result
