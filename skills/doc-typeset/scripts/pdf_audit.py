"""Inspect every PDF page before selecting previews. Findings are review hints."""

from collections import Counter
import re


def ink_ratio(page, dpi=36):
    """Return fraction of non-white rendered pixels on a low-res grayscale rasterization."""
    import pymupdf as fitz

    pix = page.get_pixmap(dpi=dpi, colorspace=fitz.csGRAY, alpha=False)
    samples = pix.samples
    total = len(samples)
    if not total:
        return 0.0
    hist = Counter(samples)
    near_white = sum(hist[v] for v in range(245, 256))
    return 1.0 - near_white / total


def visible_links(page):
    # A page break inside a linked block can leave an extra zero-height
    # annotation. It has a destination but no clickable area.
    return [
        link for link in page.get_links() if not (link["from"] & page.rect).is_empty
    ]


def internal_page(link, names, total):
    """Resolve only local page jumps. Never open a URL or another file."""
    import pymupdf as fitz

    if link["kind"] == fitz.LINK_GOTO:
        target = link.get("page")
    elif link["kind"] == fitz.LINK_NAMED and link.get("nameddest"):
        name = link["nameddest"]
        if name not in names:
            # Some readers expose UTF-8 destination names as Latin-1 bytes.
            try:
                name = name.encode("latin1").decode("utf8")
            except UnicodeError:
                return None
        target = names.get(name, {}).get("page")
    else:
        return None
    if isinstance(target, int) and 0 <= target < total:
        return target + 1
    return None


_CLOSING_PUNCT = set("，。！？；：、）】》」』”’")
_OPENING_PUNCT = set("（【《「『“‘")
_SPLIT_UNIT_HEAD_RE = re.compile(
    r"^(?:m|cm|mm|km|kg|g|ms|s|min|h|Hz|kHz|MHz|GHz|KB|MB|GB|TB|px|pt|%|‰|"
    r"米|厘米|毫米|千米|公里|克|千克|秒|分|时|天|年|月|日|倍|人|个|次|元)(?=$|[\s，。！？；：、）】》」』”’.,;:])"
)


def chinese_line_issues(blocks):
    for block in blocks:
        lines = block.get("lines", [])
        for idx, line in enumerate(lines):
            spans = line["spans"]
            text = "".join(s["text"] for s in spans).strip()
            if not text or any(
                re.search("math|mono|courier|menlo|consolas", s["font"], re.I) for s in spans
            ):
                continue
            starts_closing = text[0] in _CLOSING_PUNCT
            ends_opening = text[-1] in _OPENING_PUNCT and (
                idx + 1 < len(lines) or re.search(r"[一-鿿]", text)
            )
            if starts_closing or ends_opening:
                yield f"检查行首行尾标点（距页顶约 {round(line['bbox'][1])} 磅：{text[:12]}）"


def split_number_unit_issues(blocks):
    for block in blocks:
        lines = block.get("lines", [])
        for a, b in zip(lines, lines[1:]):
            spans_ab = a.get("spans", []) + b.get("spans", [])
            if any(re.search("math|mono|courier|menlo|consolas", s["font"], re.I) for s in spans_ab):
                continue
            ta = "".join(s["text"] for s in a.get("spans", [])).strip()
            tb = "".join(s["text"] for s in b.get("spans", [])).strip()
            if ta and tb and re.search(r"\d$", ta) and _SPLIT_UNIT_HEAD_RE.match(tb):
                yield f"数字与单位跨行（{ta[-8:]} / {tb[:8]}）"


def table_collision(page, blocks):
    """Find independent text runs crossing into a repeated column in a ruled table."""
    bars = sorted({round(d["rect"].y0, 1) for d in page.get_drawings()
                   if d["rect"].width > page.rect.width * .45 and d["rect"].height < 2})
    for top, header, end in zip(bars, bars[1:], bars[2:]):
        if not 8 <= header - top <= 55 or end - header < 10:
            continue
        rows = {}
        for block in blocks:
            for line in block.get("lines", []):
                if line["dir"] != (1, 0) or not line["spans"]:
                    continue
                spans = line["spans"]
                if any("math" in sp["font"].lower() for sp in spans):
                    continue
                y = spans[0]["origin"][1]
                if top < y < end:
                    key = next((k for k in rows if abs(y - k) <= 1), y)
                    rows.setdefault(key, []).append(line["bbox"])
        starts = Counter(round(box[0]) for row in rows.values() for box in row)
        for row in rows.values():
            row.sort()
            for left, right in zip(row, row[1:]):
                if (right[0] - left[0] > 12 and left[2] - right[0] > 1.25
                        and starts[round(right[0])] >= 2):
                    return True
    return False


def audit(path, zh_lines=False):
    import pymupdf as fitz

    pages = []
    with fitz.open(path) as doc:
        n = len(doc)
        if not n or doc.needs_pass:
            raise ValueError("没有可供检查的页面")
        names = doc.resolve_names()
        for i, page in enumerate(doc):
            links = visible_links(page)
            targets = [
                dest
                for link in links
                if (dest := internal_page(link, names, n)) is not None
            ]
            reasons = set()
            warnings = set()
            w, h = page.rect.width, page.rect.height
            if i < 3 or i == n - 1:
                reasons.add("首尾页")
            blocks = page.get_text(
                "dict",
                flags=fitz.TEXTFLAGS_DICT & ~fitz.TEXT_PRESERVE_IMAGES,
                clip=fitz.INFINITE_RECT(),
            )["blocks"]
            if table_collision(page, blocks):
                warnings.add("表格相邻列文字疑似重叠")
            if any(link["kind"] == fitz.LINK_GOTO and internal_page(link, names, n) is None
                   for link in links):
                warnings.add("文内链接目标无效")
            if zh_lines:
                warnings.update(chinese_line_issues(blocks))
            warnings.update(split_number_unit_issues(blocks))
            spans = [
                s
                for b in blocks
                for line in b.get("lines", [])
                for s in line["spans"]
                if s["text"].strip()
            ]
            text = "".join(s["text"] for s in spans)
            images = page.get_image_info()
            if images or re.search(r"(?:图|表|Figure|Table)\s*\d", text, re.IGNORECASE):
                reasons.add("图表")
            if any("math" in s["font"].lower() for s in spans):
                reasons.add("公式")
            if re.search(r"(?:Algorithm\s+\w+|伪代码|伪码)", text) or any(
                re.search(r"mono|menlo|consolas|courier", s["font"], re.IGNORECASE)
                for s in spans
            ):
                reasons.add("代码")
            if any(
                marker in text
                for marker in ("ADMONITIONTAG", "CNDOCPAGEBREAKTOKEN", "\ufffd", "\x00")
            ):
                warnings.add("异常字符或占位符残留")
            if any(
                g[1] == 0 and g[0] > 32
                for span in page.get_texttrace()
                for g in span["chars"]
            ):
                warnings.add("可能缺字")
            body = [s for s in spans if 0.08 * h < s["origin"][1] < 0.92 * h]
            if not body and not images and not page.get_drawings():
                warnings.add("疑似空页")
            rendered_ink = ink_ratio(page)
            if (len(text.strip()) >= 10 or images) and rendered_ink < 0.001:
                warnings.add("页面渲染近乎全白（文字或图片疑似被遮挡）")
            if (
                body
                and n > 1
                and i > 0
                and max(s["bbox"][3] for s in body) < 0.42 * h
                and not images
            ):
                warnings.add("正文较短，检查分页")
            for obj in spans + images:
                rect = fitz.Rect(obj["bbox"]) * page.rotation_matrix
                if rect.x0 < -1 or rect.y0 < -1 or rect.x1 > w + 1 or rect.y1 > h + 1:
                    warnings.add("内容可能超出纸面")
                    break
            if (
                body
                and body[-1]["size"] >= 14
                and "math" not in body[-1]["font"].lower()
                and body[-1]["origin"][1] > 0.76 * h
                and i < n - 1
            ):
                warnings.add("页末可能有孤立标题")
            elif body and i < n - 1:
                last_y = body[-1]["origin"][1]
                last_line = [s for s in body if abs(s["origin"][1] - last_y) <= 2.5]
                last_txt = "".join(s["text"] for s in last_line).strip()
                non_punct = [
                    s for s in last_line if re.search(r"[\w\u4e00-\u9fff]", s["text"])
                ]
                is_all_bold = bool(non_punct) and all(
                    (s.get("flags", 0) & 16)
                    or re.search(r"bold|semibold|heavy|heiti|simhei|medium", s["font"], re.I)
                    for s in non_punct
                )
                if (
                    last_y > 0.78 * h
                    and 2 <= len(last_txt) <= 28
                    and is_all_bold
                    and not last_txt.endswith(("。", ".", "；", ";"))
                ):
                    warnings.add("页末可能有孤立小标题（加粗短行）")
            if (
                i
                and body
                and "代码" in pages[-1]["reasons"]
                and re.search(
                    r"^\s*(?:\d+\.\s*(?:for|if|while)|[a-z]+\s*<-)",
                    "".join(s["text"] for s in body[:5]),
                    re.IGNORECASE,
                )
            ):
                warnings.add("检查伪代码是否跨页")
            pages.append(
                {
                    "page": i + 1,
                    "links": len(links),
                    "internal_targets": targets,
                    "ink_ratio": round(rendered_ink, 5),
                    "reasons": sorted(reasons),
                    "warnings": sorted(warnings),
                }
            )
    selected = {row["page"] for row in pages if row["reasons"] or row["warnings"]}
    for row in pages:
        if row["warnings"] and row["page"] > 1:
            selected.add(row["page"] - 1)
    return {
        "total": n,
        "preview": sorted(selected),
        "links": sum(row["links"] for row in pages),
        "internal_links": sum(len(row["internal_targets"]) for row in pages),
        "pages": pages,
    }
