"""Insert a self-contained Markdown fragment into a trusted Word master."""

import json
import re
import subprocess
from io import BytesIO
from zipfile import ZipFile

from doc_config import find_pandoc
from lxml import etree

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"


def fragment(path):
    # Reject unsupported input before the writer can fetch any linked resources.
    pandoc = find_pandoc()

    def convert(text, source, target):
        proc = subprocess.run(
            [pandoc, "-f", source, "-t", target, "--fail-if-warnings"],
            input=text,
            capture_output=True,
            check=False,
        )
        if proc.returncode:
            raise ValueError(proc.stderr.decode(errors="replace").strip())
        return proc.stdout

    text = path.read_text(encoding="utf-8-sig")
    if re.search(r"{{\s*[\w.:-]+\s*}}", text):
        raise ValueError("正文不接受未解析的模板字段")
    tree = convert(text.encode(), "markdown", "json")
    ast = json.loads(tree)
    if ast["meta"] or not ast["blocks"]:
        raise ValueError("正文应是非空 Markdown 片段，标题、作者等元数据请用模板字段")

    def validate(node):
        if isinstance(node, list):
            for child in node:
                validate(child)
        elif isinstance(node, dict):
            kind = node.get("t")
            if kind in {
                "RawInline",
                "RawBlock",
                "Link",
                "Image",
                "Note",
                "Cite",
                "BulletList",
                "OrderedList",
                "DefinitionList",
                "CodeBlock",
                "Div",
                "Figure",
                "BlockQuote",
                "LineBlock",
                "HorizontalRule",
                "Span",
            }:
                raise ValueError(f"保留模板时暂不支持 {kind}，请改用 --deep-template")
            for child in node.values():
                validate(child)

    validate(ast["blocks"])
    with ZipFile(BytesIO(convert(tree, "json", "docx"))) as z:
        body = etree.fromstring(z.read("word/document.xml")).find(W + "body")
    for el in list(body.iter()):
        if el.tag in {W + "bookmarkStart", W + "bookmarkEnd", W + "sectPr"}:
            el.getparent().remove(el)
        elif any(k.startswith(R) for k in el.attrib) or el.tag in {
            W + "numPr",
            W + "fldChar",
            W + "hyperlink",
        }:
            raise ValueError("正文含不能独立移植的 Word 关系或域")
    return list(body)


def insert_body(root, styles, source):
    body = root.find(W + "body")
    markers = [
        p
        for p in body.findall(W + "p")
        if re.fullmatch(
            r"\s*{{\s*正文\s*}}\s*", "".join(n.text or "" for n in p.iter(W + "t"))
        )
    ]
    if len(markers) != 1:
        raise ValueError("请在主文档放置一个独立成段的 {{正文}}")
    marker = markers[0]
    if (
        any(n.tag not in (W + "pPr", W + "r") for n in marker)
        or any(
            n.tag not in (W + "rPr", W + "t")
            for r in marker.findall(W + "r")
            for n in r
        )
        or marker.find(W + "pPr/" + W + "numPr") is not None
    ):
        raise ValueError("正文占位段不能带有对象、修订、书签或编号")
    available = {}
    for s in styles.findall(W + "style"):
        ident = s.get(W + "styleId")
        name = s.find(W + "name")
        if ident and name is not None:
            key = re.sub(r"\s+", "", name.get(W + "val", "")).lower()
            available[s.get(W + "type"), key] = ident
            available[s.get(W + "type"), ident.lower()] = ident
    pr = marker.find(W + "pPr")
    default = pr.find(W + "pStyle") if pr is not None else None
    base = default.get(W + "val") if default is not None else None
    blocks = fragment(source)
    for block in blocks:
        if block.tag not in (W + "p", W + "tbl"):
            raise ValueError("正文只支持标题、段落、公式和表格")
        if block.tag == W + "tbl":
            width = block.find(W + "tblPr/" + W + "tblW")
            if width is not None and width.get(W + "type") == "auto":
                width.set(W + "type", "pct")
                width.set(W + "w", "5000")
        for tag, kind in (
            ("pStyle", "paragraph"),
            ("tblStyle", "table"),
            ("rStyle", "character"),
        ):
            for node in list(block.iter(W + tag)):
                name = node.get(W + "val", "").lower()
                dest = available.get((kind, name))
                if (
                    name in ("bodytext", "firstparagraph", "normal")
                    and base
                    and block.tag == W + "p"
                ):
                    dest = base
                if name.startswith("heading"):
                    dest = dest or available.get(
                        (kind, name.replace("heading", "标题"))
                    )
                    if not dest:
                        raise ValueError(f"模板缺少 {name} 对应标题样式")
                if kind == "table" and not dest:
                    dest = available.get(("table", "tablegrid"))
                if dest:
                    node.set(W + "val", dest)
                else:
                    node.getparent().remove(node)
        marker.addprevious(block)
    # Keep a section boundary and its header/footer references exactly once.
    if pr is not None and pr.find(W + "sectPr") is not None:
        for run in marker.findall(W + "r"):
            marker.remove(run)
    else:
        body.remove(marker)
