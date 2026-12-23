"""Address truly empty Word table cells by 1-based table, row and grid column."""

import re
import os
import tempfile
from pathlib import Path
from zipfile import ZipFile
from lxml import etree as ET

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
SPACE = "{http://www.w3.org/XML/1998/namespace}space"


def text_of(tc):
    return "".join(t.text or "" for t in tc.iter(W + "t")).strip()


def attr(node, tag, default):
    part = node.find(W + tag) if node is not None else None
    return part.get(W + "val", default) if part is not None else default


def empty(cell):
    # Skip controls, fields, hidden revisions, anchors, drawings and nested tables.
    if text_of(cell) or not cell.findall(W + "p"):
        return False
    for p in cell:
        if p.tag == W + "tcPr":
            continue
        if p.tag != W + "p" or p.find(W + "pPr/" + W + "sectPr") is not None:
            return False
        for r in p:
            if r.tag == W + "pPr":
                continue
            if r.tag != W + "r" or any(c.tag not in {W + "rPr", W + "t"} for c in r):
                return False
    return True


def inventory(root):
    for i, table in enumerate(root.findall(W + "body/" + W + "tbl"), 1):
        for j, row in enumerate(table.findall(W + "tr"), 1):
            label = ""
            column = 1 + int(attr(row.find(W + "trPr"), "gridBefore", "0"))
            for tc in row.findall(W + "tc"):
                props = tc.find(W + "tcPr")
                span = int(attr(props, "gridSpan", "1"))
                if span < 1:
                    raise ValueError("模板存在无效合并列")
                merged = props is not None and any(
                    props.find(W + kind) is not None and attr(props, kind, "continue") != "restart"
                    for kind in ("vMerge", "hMerge")
                )
                if not merged:
                    if empty(tc):
                        yield f"{i}.{j}.{column}", tc, label
                    elif text_of(tc):
                        label = text_of(tc)
                column += span


def load(source):
    if source.suffix.lower() != ".docx":
        raise ValueError("表格需要 DOCX")
    with ZipFile(source) as z:
        if any(n.lower().endswith("vbaproject.bin") for n in z.namelist()):
            raise ValueError("请使用无宏表单")
        if z.getinfo("word/document.xml").file_size > 32 * 1024**2:
            raise ValueError("模板 XML 过大")
        return ET.fromstring(
            z.read("word/document.xml"), ET.XMLParser(resolve_entities=False, no_network=True)
        )


def scan(source):
    return {key: {"label": label, "text": ""} for key, _, label in inventory(load(source))}


def normalize(s):
    return re.sub(r"\s+", "", s)


def populate(source, mapping, output):
    if not isinstance(mapping, dict) or not mapping:
        raise ValueError("需要非空的坐标映射")
    if output and (output.exists() or output.suffix.lower() != ".docx"):
        raise ValueError("请指定新的 DOCX 输出")
    root = load(source)
    if root.tag != W + "document":
        raise ValueError("缺少主文档")
    cells = {key: (cell, label) for key, cell, label in inventory(root)}
    changes = []
    for key, entry in mapping.items():
        if key not in cells or not isinstance(entry, dict) or set(entry) != {"label", "text"}:
            raise ValueError(f"无效字段或目标含内容、控件、合并续格 {key}")
        cell, label = cells[key]
        if not isinstance(entry["label"], str) or normalize(label) != normalize(entry["label"]):
            raise ValueError(f"单元格左侧标签不符 {key}")
        text = entry["text"]
        if not isinstance(text, str) or re.search(r"[\x00-\x09\x0b-\x1f]|{{|}}", text):
            raise ValueError(f"字段不是有效文字 {key}")
        if not text.strip():
            continue
        # Keep cell properties, paragraph formatting and blank lines, including vMerge starts.
        p = cell.find(W + "p")
        run = p.find(W + "r")
        if run is None:
            run = ET.SubElement(p, W + "r")
        for r in cell.findall(W + "p/" + W + "r"):
            for t in r.findall(W + "t"):
                r.remove(t)
        for i, line in enumerate(text.split("\n")):
            if i:
                ET.SubElement(run, W + "br")
            t = ET.SubElement(run, W + "t")
            t.set(SPACE, "preserve")
            t.text = line
        changes.append(key)
    if output:
        if not changes:
            raise ValueError("没有非空填充值")
        data = ET.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
        with tempfile.TemporaryDirectory(dir=output.parent) as tmp:
            destfile = Path(tmp) / "filled.docx"
            with ZipFile(source) as src, ZipFile(destfile, "x") as dest:
                if len(src.namelist()) != len(set(src.namelist())):
                    raise ValueError("重复的 Office 部件")
                for part in src.infolist():
                    dest.writestr(
                        part, data if part.filename == "word/document.xml" else src.read(part.filename)
                    )
            os.link(destfile, output)
    return changes
