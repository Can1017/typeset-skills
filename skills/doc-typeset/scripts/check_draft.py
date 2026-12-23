#!/usr/bin/env python3
"""Read-only checks for common Chinese and bilingual Markdown drafting mistakes."""

import argparse
import json
import re
import subprocess
from pathlib import Path
from urllib.parse import unquote, urlsplit

FENCE = re.compile(r"^\s*(`{3,}|~{3,})")
CITATION = re.compile(
    r"(?<![!A-Za-z0-9_])\[(\d{1,6}(?:\s*[,，–−-]\s*\d{1,6})*)\](?![(:])"
)
IMAGE = re.compile(
    r"!\[([^\]]*)\]\(\s*(?:<([^>]+)>|([^\s)]+))(?:\s+[\"'][^\"']*[\"'])?\s*\)"
)
PLACEHOLDER = re.compile(
    r"\b(?:TODO|TBD|FIXME)\b|\{\{[\w.-]+\}\}|[【\[]待(?:补充|核对|填写|确认|引用)[】\]]",
    re.IGNORECASE,
)


KEY = re.compile(r"(?:\[|;)\s*-?@([\w][\w:./-]*)", re.UNICODE)


def inspect(path, library_keys=None):
    lines = path.read_text(encoding="utf-8-sig").splitlines()
    issues = []
    refs = {}
    notes = {}
    citations = []
    calls = []
    images = 0
    headings = 0
    level = 0
    fence = None
    front = bool(
        lines
        and lines[0].strip() == "---"
        and any(s.strip() == "---" for s in lines[1:])
    )
    in_refs = False
    comment = False
    display = False

    def flag(line, code, detail):
        issues.append({"line": line, "code": code, "detail": detail})

    for line, raw in enumerate(lines, 1):
        if front:
            if line > 1 and raw.strip() == "---":
                front = False
            elif PLACEHOLDER.search(raw):
                flag(line, "unfinished", "元数据含未完成标记")
            continue
        if fence:
            if re.fullmatch(
                r"\s*" + fence[0][0] + "{" + str(len(fence[0])) + r",}\s*", raw
            ):
                fence = None
            continue
        if comment:
            if "-->" not in raw:
                continue
            raw = raw.split("-->", 1)[1]
            comment = False
        mark = FENCE.match(raw)
        if mark:
            fence = (mark[1], line)
            lang = raw[mark.end() :].strip().split(None, 1)[0].lower() if raw[mark.end() :].strip() else ""
            if lang == "mermaid":
                flag(line, "mermaid-raw", "检测到未渲染的 Mermaid 源码块；交付 PDF/Word 前请先渲染为 SVG/PNG 图片")
            continue
        text = re.sub(r"(`+).*?\1", " ", raw)
        text = re.sub(r"<!--.*?-->", " ", text)
        if "<!--" in text:
            text = text.split("<!--", 1)[0]
            comment = True
        if text.count("$$") % 2:
            display = not display
            if display:
                math_line = line
            continue
        if display:
            continue
        text = re.sub(r"\$\$.*?\$\$|(?<!\\)\$[^$]+\$", " ", text)
        for match in KEY.finditer(text):
            if library_keys is None:
                flag(
                    line,
                    "library-missing",
                    "检测到文献键，请用 --bibliography 指定本地文献库",
                )
            elif match[1] not in library_keys:
                flag(line, "key-missing", f"文献库没有 @{match[1]}")
        if PLACEHOLDER.search(text):
            flag(line, "unfinished", "正文含未完成标记")
        heading = re.match(r"^(#{1,6})\s+(.+)", text)
        if heading:
            depth = len(heading[1])
            if depth > level + 1:
                flag(line, "heading-jump", f"标题从 {level} 级跳到 {depth} 级")
            headings += 1
            level = depth
            in_refs=False
        label=(heading[2] if heading else text).strip().rstrip("：:").strip()
        if label.lower() in ("参考文献","references","bibliography") or re.fullmatch(r"参\s*考\s*文\s*献",label):
            in_refs=True
        elif label.lower() in ("附录","appendix"):
            in_refs=False
        for image in IMAGE.finditer(text):
            images += 1
            file = image[2] or image[3]
            if not image[1].strip():
                flag(line, "image-label", "图片缺说明文字")
            if not urlsplit(file).scheme and not file.startswith("//"):
                local = path.parent / unquote(file.split("#")[0])
                if not local.is_file():
                    flag(line, "image-missing", f"找不到本地图片 {file}")
        text = IMAGE.sub("", text)
        definition = re.match(r"^\s{0,3}\[\^([^\]]+)\]:", text)
        if definition:
            key = definition[1]
            if key in notes:
                flag(line, "note-duplicate", f"脚注 {key} 已在第 {notes[key]} 行定义")
            notes[key] = line
            text = text[definition.end() :]
        calls.extend((line, key) for key in re.findall(r"\[\^([^\]]+)\]", text))
        if in_refs and not definition:
            item = re.match(r"^\s*\[(\d+)\](?=\s|[A-Za-z\u3400-\u9fff])", text)
            if item:
                no = int(item[1])
                if no in refs:
                    flag(line, "ref-duplicate", f"文献 [{no}] 已在第 {refs[no]} 行定义")
                refs[no] = line
            continue
        for cite in CITATION.finditer(text):
            for group in re.split("[,，]", cite[1]):
                bounds = [int(x) for x in re.split("[–−-]", group)]
                if not 0 <= bounds[-1] - bounds[0] <= 100:
                    flag(line, "ref-range", "请检查引用区间")
                    continue
                citations.extend((line, n) for n in range(bounds[0], bounds[-1] + 1))
    if fence:
        flag(fence[1], "fence-open", "代码围栏没有闭合")
    if display:
        flag(math_line, "math-open", "显示公式没有闭合")
    for line, key in calls:
        if key not in notes:
            flag(line, "note-missing", f"脚注 {key} 缺定义")
    for key in notes.keys() - {k for _, k in calls}:
        flag(notes[key], "note-unused", f"脚注 {key} 未引用")
    for line, no in citations:
        if no not in refs:
            flag(line, "ref-missing", f"找不到文献 [{no}]，请检查参考文献列表")
    for no in refs.keys() - {k for _, k in citations}:
        flag(refs[no], "ref-unused", f"文献 [{no}] 未在正文中引用")
    return {
        "file": str(path),
        "headings": headings,
        "images": images,
        "references": len(refs),
        "footnotes": len(notes),
        "issues": sorted(issues, key=lambda x: (x["line"], x["code"])),
    }


def main():
    parser = argparse.ArgumentParser(
        description="只读检查 Markdown 稿件，定位需人工核对的原稿行"
    )
    parser.add_argument("input", nargs="+", type=Path)
    parser.add_argument(
        "--bibliography", type=Path, help="待核对的本地 BibTeX 或 CSL JSON 文献库"
    )
    parser.add_argument("--json", action="store_true", help="将结果数组写到标准输出")
    parser.add_argument("--strict", action="store_true", help="有提示时返回退出码 2")
    args = parser.parse_args()
    try:
        keys = None
        if args.bibliography:
            from doc_config import find_pandoc

            library = args.bibliography.expanduser().resolve()
            if not library.is_file():
                parser.error(f"未找到文献库 {library}")
            fmt = {".bib": "biblatex", ".bibtex": "bibtex", ".json": "csljson"}.get(
                library.suffix.lower()
            )
            if not fmt:
                parser.error("请使用 .bib、.bibtex 或 .json 文献库")
            result = subprocess.run(
                [find_pandoc(), str(library), "-f", fmt, "-t", "csljson"],
                capture_output=True,
                text=True,
                check=False,
            )
            if result.returncode:
                parser.error(result.stderr)
            keys = {
                str(entry["id"]) for entry in json.loads(result.stdout) if "id" in entry
            }
        reports = [inspect(path, keys) for path in args.input]
    except (OSError, ValueError) as e:
        parser.error(str(e))
    if args.json:
        print(json.dumps(reports, ensure_ascii=False, indent=2))
    else:
        for report in reports:
            print(
                f"{report['file']}  标题 {report['headings']}  图片 {report['images']}  编号文献 {report['references']}  脚注 {report['footnotes']}  待检查 {len(report['issues'])}"
            )
            for issue in report["issues"]:
                print(f"  第 {issue['line']} 行  {issue['code']}  {issue['detail']}")
    if args.strict and any(r["issues"] for r in reports):
        raise SystemExit(2)


if __name__ == "__main__":
    main()
