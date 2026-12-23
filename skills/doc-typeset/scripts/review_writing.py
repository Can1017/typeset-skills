#!/usr/bin/env python3
# /// script
# requires-python = ">=3.10"
# dependencies = ["pymupdf>=1.24", "lxml"]
# ///
"""Read-only assignment, evidence and revision checks. No remote calls."""

import argparse
import json
import re
import subprocess
import unicodedata
from collections import Counter
from pathlib import Path
from statistics import median
from zipfile import BadZipFile, ZipFile

import pymupdf
from doc_config import find_pandoc
from lxml import etree

NUM = re.compile(
    r"(?<![0-9.,\-+−])[-+−]?\d+(?:,\d{3})*(?:\.\d+)?(?:[ \t]*(?:%|‰|个百分点|万元|亿元|元|人次|人|小时|分钟|毫秒|秒|年|月|日|毫米|厘米|分米|千米|公里|平方米|平方厘米|米|毫克|千克|公斤|克|毫升|升|次|份|个|(?:mm|cm|km|m|ms|kg|g|GHz|[KMG]B)(?![a-zA-Z])))?(?![0-9.%‰])"
)
QUAL = re.compile(
    r"不一定|不得|不能|不超过|不少于|至多|至少|可能|预计|必须|仅限|尚未|未能|无法|不应|禁止|建议|尚无|未(?!来)|没有|并非|无须|不(?:是|会|可|能|宜|足以|再|属于|支持|通过|代表|适用)|仅(?:有|在|适用|观察|为)"
)


def _norm_num(token):
    return token.replace("−", "-").replace(",", "")


def quote_matches_source(quote_compact, source_compact):
    """Match quote in source while enforcing numeric boundaries (e.g. '12人' must not match '112人')."""
    if not quote_compact:
        return False, False
    plain_hit = False
    start = 0
    starts_num = quote_compact[0] in "0123456789-+−"
    ends_num = quote_compact[-1].isdigit()
    while True:
        idx = source_compact.find(quote_compact, start)
        if idx < 0:
            return False, plain_hit
        plain_hit = True
        end = idx + len(quote_compact)
        prefix = source_compact[max(0, idx - 2) : idx]
        left_ok = not (starts_num and re.search(r"(?:[\d+−-]|\d[.,])$", prefix))
        right_ok = not (ends_num and re.match(r"(?:[\d%‰]|[.,]\d)", source_compact[end : end + 2]))
        if left_ok and right_ok:
            return True, True
        start = idx + 1


def normalize(text):
    return unicodedata.normalize("NFKC", text)


def compact(text):
    return re.sub(r"\s+", "", normalize(text))


def manuscript(path):
    proc = subprocess.run(
        [find_pandoc(), "-f", "markdown", "-t", "json"],
        input=path.read_bytes(),
        capture_output=True,
        check=False,
    )
    if proc.returncode:
        raise ValueError(proc.stderr.decode(errors="replace"))
    headings = []
    cites = []
    formulas = []

    def visible(node):
        if isinstance(node, list):
            return "".join(visible(n) for n in node)
        if not isinstance(node, dict):
            return ""
        kind, content = node.get("t"), node.get("c")
        if kind == "Str":
            return content
        if kind in ("Space", "SoftBreak", "LineBreak"):
            return " "
        if kind == "Cite":
            cites.extend(t["citationId"] for t in content[0])
            return ""
        if kind == "Math":
            formulas.append(content[1])
            return " "
        if kind in ("Code", "CodeBlock", "RawBlock", "RawInline", "Image", "Note"):
            return " "
        if kind in ("Link", "Span", "Quoted"):
            return visible(content[1])
        if kind == "Header":
            headings.append(visible(content[-1]))
            return "\n"
        text = visible(content)
        return text + "\n" if kind in ("Plain", "Para", "LineBlock") else text

    chunks = []
    skip = 0
    for block in json.loads(proc.stdout)["blocks"]:
        if block["t"] == "Header":
            level = block["c"][0]
            if skip and level <= skip:
                skip = 0
            if not skip:
                visible(block)
                if headings[-1].strip().lower() in ("参考文献", "references"):
                    skip = level
            continue
        if not skip:
            chunks.append(visible(block))
    prose = "".join(chunks)
    prose = re.sub(
        r"{{(?:ref:)?(?:eq|tab|fig):[\w-]+}}|\[!(?:NOTE|IMPORTANT|WARNING|CAUTION|TIP)\]",
        "",
        prose,
    )
    numbers = [compact(x) for x in NUM.findall(normalize(prose))]
    return {
        "prose": prose,
        "headings": headings,
        "numbers": numbers,
        "qualifiers": QUAL.findall(prose),
        "citations": cites,
        "formulas": formulas,
    }


def source_text(path, page):
    suffix = path.suffix.lower()
    if suffix == ".pdf":
        with pymupdf.open(path) as doc:
            if not doc.is_pdf or doc.needs_pass or not page or page > len(doc):
                raise ValueError("PDF 不可读或物理页码超出范围")
            return doc[page - 1].get_text()
    if suffix in (".docx", ".pptx"):
        with ZipFile(path) as z:

            def read(name):
                if z.getinfo(name).file_size > 32 * 1024**2:
                    raise ValueError("XML 超过 32 MiB")
                return etree.fromstring(
                    z.read(name),
                    etree.XMLParser(no_network=True, resolve_entities=False),
                )

            if suffix == ".pptx":
                if not page:
                    raise ValueError("PPTX 需要幻灯片序号")
                slides = read("ppt/presentation.xml").findall("{*}sldIdLst/{*}sldId")
                if page > len(slides):
                    raise ValueError("幻灯片序号超出范围")
                rid = slides[page - 1].get(
                    "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
                )
                links = {
                    rel.get("Id"): rel.get("Target", "")
                    for rel in read("ppt/_rels/presentation.xml.rels")
                    if rel.get("TargetMode") != "External"
                }
                target = links.get(rid, "").removeprefix("/ppt/")
                if not re.fullmatch(r"slides/slide\d+\.xml", target):
                    raise ValueError("无法解析幻灯片顺序")
                xml = read("ppt/" + target)
            else:
                if page:
                    raise ValueError("DOCX 没有可靠固定页码，请改用 PDF 或省略 page")
                xml = read("word/document.xml")
            return "\n".join("".join(t.text or "" for t in p.iter("{*}t")) for p in xml.iter("{*}p"))
    if suffix in (".md", ".txt") and not page:
        return path.read_text(encoding="utf-8-sig")
    raise ValueError("仅支持带 page 的 PDF、PPTX 或无 page 的 DOCX、MD、TXT")


def verify_evidence(rows, folder, prose, flag):
    if not isinstance(rows, list):
        raise ValueError("evidence 需要数组")
    matches = 0
    cache = {}
    for i, row in enumerate(rows, 1):
        if (
            not isinstance(row, dict)
            or set(row) - {"claim", "source", "quote", "page"}
            or not all(
                isinstance(row.get(k), str) and row[k].strip() for k in ("claim", "source", "quote")
            )
        ):
            raise ValueError(f"证据 {i} 需提供 claim、source、quote，可选 page")
        page = row.get("page")
        if "page" in row and (type(page) != int or page < 1):
            raise ValueError("page 需要从 1 开始的整数")
        path = (folder / row["source"]).resolve()
        if not path.is_relative_to(folder.resolve()) or not path.is_file():
            flag("source-missing", f"证据 {i} 请使用清单目录内的本地材料")
            continue
        label = f"证据 {i} · {path.name}" + (f" 第 {page} 页" if page else "")
        located, partial = quote_matches_source(compact(row["claim"]), compact(prose))
        if not located and partial:
            flag("claim-number-boundary", label + " 对应说法与正文中的完整数值不同")
            continue
        if not located:
            flag("claim-missing", label + " 对应说法已变化或在正文中找不到")
            continue
        try:
            if (path, page) not in cache:
                cache[path, page] = compact(source_text(path, page))
            source = cache[path, page]
        except (
            OSError,
            ValueError,
            KeyError,
            BadZipFile,
            etree.XMLSyntaxError,
            pymupdf.FileDataError,
        ) as e:
            flag("source-unreadable", f"{label} 无法核对 {e}")
            continue
        if not source:
            flag("source-empty", label + " 无可提取文字，请人工查看原页")
        else:
            q_compact = compact(row["quote"])
            matched, plain_hit = quote_matches_source(q_compact, source)
            if not matched:
                if plain_hit:
                    flag(
                        "quote-number-boundary",
                        label
                        + " 摘录中的数值边界与原件不一致（如 12 与 112 或 2% 与 12%），请核对原件完整数值",
                    )
                else:
                    flag("quote-missing", label + " 未找到所列摘录，请核对版本、页码和措辞")
            else:
                matches += 1
                claim_nums = Counter(_norm_num(x) for x in NUM.findall(compact(row["claim"])))
                quote_nums = Counter(_norm_num(x) for x in NUM.findall(q_compact))
                source_nums = Counter(_norm_num(x) for x in NUM.findall(source))
                if (claim_nums - quote_nums) or (claim_nums - source_nums):
                    flag(
                        "number-review",
                        label + " 原句有摘录或原件未完整覆盖的数值/单位，请核对推算依据",
                    )
    return matches


def associations(prose):
    """Check reassignment of comparable clause labels without interpreting the claim."""
    labels = {}
    for part in re.split(r"[，。！？；、\n,;!?](?!\d)", normalize(prose)):
        match = NUM.search(part)
        if not match:
            continue
        subject = compact(part[: match.start()]).strip(" :")
        if subject and len(subject) <= 32:
            labels.setdefault(subject, []).append(_norm_num(compact(match.group())))
    return labels


def style_profile(prose):
    """Descriptive measurements only. Never infer authorship."""
    sentences = [compact(s) for s in re.split(r"[。！？!?]|(?<=\w)\.\s", prose) if compact(s)]
    lengths = sorted(map(len, sentences))
    return {
        "sentences": len(lengths),
        "median_chars": median(lengths) if lengths else 0,
        "questions": len(re.findall(r"[？?]", prose)),
        "first_person": len(re.findall("我(?:们)?", prose)),
    }


def review(path, brief=None, against=None, sample=None):
    doc = manuscript(path)
    issues = []

    def flag(code, detail):
        issues.append(dict(code=code, detail=detail))

    prose = doc["prose"]
    count = len(re.sub(r"\s+", "", prose))
    result = dict(chars=count, headings=doc["headings"], issues=issues)
    if brief:
        rules = json.loads(brief.read_text(encoding="utf-8-sig"))
        if not isinstance(rules, dict) or set(rules) - {
            "min_chars",
            "max_chars",
            "headings",
            "required",
            "avoid",
            "evidence",
        }:
            raise ValueError("写作要求中存在未知字段或格式错误")
        lo, hi = rules.get("min_chars", 0), rules.get("max_chars", 10**10)
        if type(lo) != int or type(hi) != int or not 0 <= lo <= hi:
            raise ValueError("字数范围无效")
        if count < lo or count > hi:
            flag("length", f"正文约 {count} 个非空白字符，请核对字数范围")
        for key in ("headings", "required", "avoid"):
            items = rules.get(key, [])
            if not isinstance(items, list) or not all(isinstance(t, str) and t.strip() for t in items):
                raise ValueError(key + " 需要非空字符串列表")
            for term in items:
                if key == "headings" and term not in doc["headings"]:
                    flag("heading-missing", "缺少标题 " + term)
                if key == "required" and term not in prose:
                    flag("term-missing", "正文缺少 " + term)
                if key == "avoid" and term in prose:
                    flag("term-review", "请按要求核对用语 " + term)
        if "evidence" in rules:
            result["excerpts_found"] = verify_evidence(rules["evidence"], brief.parent, prose, flag)
            result["excerpts_total"] = len(rules["evidence"])
    if sample:
        result["style"] = {
            "sample": style_profile(manuscript(sample)["prose"]),
            "draft": style_profile(prose),
        }
    if against:
        old = manuscript(against)
        before, after = associations(old["prose"]), associations(prose)
        same_numbers = Counter(old["numbers"]) == Counter(doc["numbers"])
        for subject in sorted(before.keys() & after.keys()):
            if same_numbers and Counter(before[subject]) != Counter(after[subject]):
                flag(
                    "attribution-changed",
                    f"请核对「{subject}」的对应值 {before[subject]} → {after[subject]}",
                )
        for key, label in (
            ("numbers", "数字与单位"),
            ("qualifiers", "限定词"),
            ("citations", "文献键"),
            ("formulas", "公式"),
        ):
            a, b = old[key], doc[key]
            if a == b:
                continue
            removed = list((Counter(a) - Counter(b)).elements())
            added = list((Counter(b) - Counter(a)).elements())
            changes = f"减少 {removed[:6]}，新增 {added[:6]}" if removed or added else "顺序发生变化"
            flag(key + "-changed", label + "变动，" + changes)
    return result


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("draft", type=Path)
    parser.add_argument("--brief", type=Path, help="本地要求及证据 JSON")
    parser.add_argument("--style-sample", type=Path, help="对比文样的句长、人称和问句频次")
    parser.add_argument("--against", type=Path, help="修改前的 Markdown")
    parser.add_argument("--strict", action="store_true")
    parser.add_argument("--json", action="store_true")
    args = parser.parse_args()
    try:
        result = review(args.draft, args.brief, args.against, args.style_sample)
    except (ValueError, OSError) as exc:
        parser.error(str(exc))
    if args.json:
        print(json.dumps(result, ensure_ascii=False, indent=2))
    else:
        print("正文非空白字符", result["chars"], "待复核", len(result["issues"]))
        if "excerpts_found" in result:
            print(
                f"摘录匹配 {result['excerpts_found']}/{result['excerpts_total']}，仍需判断来源能否支持结论"
            )
        if "style" in result:
            print("文样与成稿", result["style"])
        for issue in result["issues"]:
            print(issue["code"], issue["detail"])
    if args.strict and result["issues"]:
        raise SystemExit(2)


if __name__ == "__main__":
    main()
