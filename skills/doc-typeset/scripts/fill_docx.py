#!/usr/bin/env python3
# /// script
# requires-python = ">=3.10"
# dependencies = ["lxml"]
# ///
"""Fill explicit {{fields}} in trusted DOCX forms, preserving the package."""

import argparse
import json
import re
from pathlib import Path
from zipfile import BadZipFile, ZipFile

from lxml import etree

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
PART = re.compile(r"word/(?:document|header\d+|footer\d+|endnotes|footnotes)\.xml")
TOKEN = re.compile(r"{{\s*([\w.-]+)\s*}}")


def groups(paragraph):
    # Never join across a line break, field, embedded drawing or nested text box.
    nodes = []
    for node in paragraph.iter():
        if node.tag in (W + "tab", W + "br", W + "fldChar", W + "drawing", W + "pict"):
            if nodes:
                yield nodes
            nodes = []
        if node.tag == W + "t" and next(node.iterancestors(W + "p")) is paragraph:
            nodes.append(node)
    if nodes:
        yield nodes


def substitute(nodes, values, found):
    text = "".join(n.text or "" for n in nodes)
    matches = list(TOKEN.finditer(text))
    residue = TOKEN.sub("", text)
    if "{{" in residue or "}}" in residue:
        raise ValueError("发现无效或跨行的占位符")
    for match in reversed(matches):
        key = match[1]
        found.add(key)
        if values is None or key not in values:
            continue
        value = values[key]
        if not isinstance(value, (str, int, float)) or isinstance(value, bool):
            raise TypeError(f"字段 {key} 只接受字符串或数字")
        value = str(value)
        if any(x in value for x in ("{{", "}}", "\r", "\n", "\t")):
            raise ValueError(f"字段 {key} 请使用单行纯文本")
        offset = 0
        for node in nodes:
            raw = node.text or ""
            start, end = match.start() - offset, match.end() - offset
            offset += len(raw)
            if end <= 0:
                break
            if start < len(raw):
                node.text = (
                    raw[: max(start, 0)] + (value if start >= 0 else "") + raw[end:]
                )
                node.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")


def fill(template, values=None, output=None, body=None):
    if template.suffix.lower() != ".docx":
        raise ValueError("固定表单需要 .docx")
    if output and (output.suffix.lower() != ".docx" or output.exists()):
        raise ValueError("请指定新的 .docx 输出路径")
    if values is not None and not isinstance(values, dict):
        raise ValueError("填写数据需为 JSON 对象")
    if body and (not output or values is None or "正文" in values):
        raise ValueError("--body 与数据中的正文字段不能同时使用")
    found = set()
    inserted = False
    changed = {}
    parser = etree.XMLParser(resolve_entities=False, no_network=True)
    with ZipFile(template) as src:
        for name in src.namelist():
            if not PART.fullmatch(name):
                continue
            root = etree.fromstring(src.read(name), parser)
            if body and name == "word/document.xml":
                from template_body import insert_body

                styles = etree.fromstring(src.read("word/styles.xml"), parser)
                insert_body(root, styles, body)
                inserted = True
            for p in root.iter(W + "p"):
                for nodes in groups(p):
                    substitute(nodes, values, found)
            if output:
                changed[name] = etree.tostring(
                    root, xml_declaration=True, encoding="UTF-8", standalone=True
                )
        if body and not inserted:
            raise ValueError("主文档缺失，无法填充正文")
        if not found and not body:
            raise ValueError("未找到 {{字段名}} 占位符")
        if output:
            missing = found - values.keys()
            extra = values.keys() - found
            if missing or extra:
                raise ValueError(
                    f"缺少字段 {sorted(missing)}，未使用字段 {sorted(extra)}"
                )
            with ZipFile(output, "x") as dest:
                for item in src.infolist():
                    dest.writestr(
                        item,
                        changed[item.filename]
                        if item.filename in changed
                        else src.read(item),
                    )
    return sorted(found)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("template", type=Path)
    parser.add_argument("--data", type=Path, help="单行字段 JSON，不提供则列出所需字段")
    parser.add_argument("-o", "--output", type=Path)
    parser.add_argument("--body", type=Path, help="用 Markdown 片段替换主文档独立的 {{正文}} 段")
    parser.add_argument(
        "--scan-cells", action="store_true", help="列出空单元格的表号、行、网格列和左侧标签"
    )
    parser.add_argument("--cells", type=Path, help="用坐标映射填空表，不带 -o 时仅预览")
    args = parser.parse_args()
    if args.cells or args.scan_cells:
        from form_cells import scan, populate

        if args.data or args.body or (args.scan_cells and (args.cells or args.output)):
            parser.error("坐标填表和模板占位符分别使用")
        try:
            if args.scan_cells:
                print(json.dumps(scan(args.template), ensure_ascii=False, indent=2))
            else:
                mapping = json.loads(args.cells.read_text(encoding="utf-8-sig"))
                changed = populate(args.template, mapping, args.output)
                print("已填写" if args.output else "拟填写", *changed)
                if args.output: print("请复核行高、分页和模板原有信息")
        except (KeyError,TypeError,ValueError,OSError,BadZipFile,etree.XMLSyntaxError) as exc:
            parser.error(str(exc))
        return
    if bool(args.data or args.body) != bool(args.output):
        parser.error("填写时请指定 --data 或 --body 和 --output")
    try:
        values = (
            json.loads(args.data.read_text(encoding="utf-8"))
            if args.data
            else ({} if args.body else None)
        )
        if args.data and not isinstance(values, dict):
            parser.error("需要 JSON 对象")
        keys = fill(args.template, values, args.output, args.body)
        print("字段", *keys)
        if args.output:
            print("保留了模板的其他内容和元数据，请检查旧姓名、批注及外部链接")
    except (
        TypeError,
        ValueError,
        OSError,
        BadZipFile,
        KeyError,
        etree.XMLSyntaxError,
    ) as exc:
        parser.error(str(exc))


if __name__ == "__main__":
    main()
