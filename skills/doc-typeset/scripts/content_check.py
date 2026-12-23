"""Compare a delivered DOCX with a fresh build of the same manuscript."""

import re
from hashlib import sha256
from zipfile import BadZipFile

from docx import Document
from docx.oxml.ns import qn
from lxml import etree


def _para_text(para):
    """Extract paragraph text preserving explicit line breaks (<w:br/>, <w:cr/>) and tabs (<w:tab/>)."""
    parts = []
    for n in para.xpath(".//w:t | .//m:t | .//w:br | .//w:cr | .//w:tab"):
        local = n.tag.rsplit("}", 1)[-1]
        if local in ("br", "cr"):
            parts.append("\n")
        elif local == "tab":
            parts.append("\t")
        else:
            parts.append(n.text or "")
    return "".join(parts)


def table_structure(doc):
    # Physical cells preserve empty positions, nested rows and distinct merge anchors.
    def attr(parent, query, default):
        node = parent.xpath(query)
        return node[0].get(qn("w:val"), default) if node else None

    def cell_data(cell):
        return (attr(cell, "./w:tcPr/w:gridSpan", "1"),
                attr(cell, "./w:tcPr/w:vMerge", "continue"),
                attr(cell, "./w:tcPr/w:hMerge", "continue"),
                tuple(_para_text(p) for p in cell.xpath(".//w:p")))
    return [tuple((attr(row, "./w:trPr/w:gridBefore", "0"),
                   attr(row, "./w:trPr/w:gridAfter", "0"),
                   row.xpath("./w:trPr/w:tblHeader") != [],
                   tuple(cell_data(cell) for cell in row.xpath("./w:tc")))
                  for row in table.xpath("./w:tr"))
            for table in doc.element.body.xpath(".//w:tbl")]


def snapshot(path):
    from docx.opc.constants import RELATIONSHIP_TYPE as RT

    doc = Document(path)
    records = []
    formulas = []
    urls = []
    images = []
    # Include cells and bibliography entries, but not generated page references.
    for para in doc.element.body.xpath(".//w:p"):
        if para.xpath('.//w:instrText[contains(.,"PAGEREF")]'):
            continue
        text = _para_text(para)
        if text.strip():
            records.append(text)
        for math in para.xpath(".//m:oMath"):
            formulas.append(etree.tostring(math, method="c14n", exclusive=True))
        for link in para.xpath(".//w:hyperlink"):
            rid = link.get(qn("r:id"))
            urls.append(
                doc.part.rels[rid].target_ref if rid else link.get(qn("w:anchor"))
            )
        for pic in para.xpath(".//a:blip/@r:embed"):
            images.append(sha256(doc.part.related_parts[pic].blob).digest())
    notes = []
    for rel in doc.part.rels.values():
        if rel.reltype in (RT.FOOTNOTES, RT.ENDNOTES):
            root = etree.fromstring(
                rel.target_part.blob, etree.XMLParser(resolve_entities=False)
            )
            notes.extend(t.text for t in root.iter(qn("w:t")))
    return {
        "正文与文献": records,
        "数字": re.findall(r"\d+(?:\.\d+)?", "\n".join(records)),
        "公式": formulas,
        "链接": urls,
        "脚注与尾注": notes,
        "图片": images,
        "表格": table_structure(doc),
    }


def compare(expected, delivered):
    from docx.opc.exceptions import PackageNotFoundError

    try:
        source, result = snapshot(expected), snapshot(delivered)
    except (
        BadZipFile,
        PackageNotFoundError,
        OSError,
        KeyError,
        ValueError,
        etree.XMLSyntaxError,
    ) as exc:
        raise ValueError(f"无法核对 DOCX {exc}") from exc
    issues = []
    for label, values in source.items():
        actual = result[label]
        if values != actual:
            first = next(
                (i for i, (a, b) in enumerate(zip(values, actual), 1) if a != b),
                min(len(values), len(actual)) + 1,
            )
            issues.append(
                f"{label}第 {first} 项不同（预期 {len(values)}，实际 {len(actual)}）"
            )
    if issues:
        raise ValueError("内容核对未通过，" + "，".join(issues))
    print("内容核对通过  " + "  ".join(f"{k} {len(v)}" for k, v in source.items()))


def compare_pdf(expected, delivered):
    """Check same-engine builds, including link destinations, embedded images, and rendered visual ink."""
    import pymupdf
    from pdf_audit import ink_ratio, internal_page, visible_links

    def pages(doc):
        if not doc.is_pdf or doc.needs_pass:
            raise ValueError("请使用可读取的 PDF")
        names = doc.resolve_names()
        for page in doc:
            text = page.get_text()
            links = [
                (link["kind"], internal_page(link, names, len(doc)), link.get("uri"))
                for link in visible_links(page)
            ]
            images = [img["digest"] for img in page.get_image_info(hashes=True)]
            ink = ink_ratio(page)
            yield text, links, images, ink

    try:
        received = pymupdf.open(delivered)
    except pymupdf.FileDataError as exc:
        raise ValueError("无法读取待核对的 PDF") from exc
    with received as b, pymupdf.open(expected) as a:
        if len(a) != len(b):
            raise ValueError(f"页数不同，预期 {len(a)} 页，实际 {len(b)} 页")
        for i, (source, actual) in enumerate(zip(pages(a), pages(b)), 1):
            for key, x, y in zip(("文字与数字", "链接", "图片"), source[:3], actual[:3]):
                if x != y:
                    raise ValueError(f"第 {i} 页{key}与重建结果不同")
            ink_a, ink_b = source[3], actual[3]
            if (source[0].strip() and ink_a >= 0.002 and ink_b < 0.001) or abs(ink_a - ink_b) > 0.02:
                raise ValueError(
                    f"第 {i} 页视觉渲染墨迹差异显著（预期 {ink_a:.4f}，实际 {ink_b:.4f}，疑似遮挡或空白）"
                )
        if a.get_toc() != b.get_toc():
            raise ValueError("书签大纲与重建结果不同")
        print(f"PDF 内容与视觉核对通过，共 {len(a)} 页")


def track_text(doc):
    """Hold original paragraph identities across the layout pass, including cells."""
    return [
        (p, "".join(p.xpath(".//w:t/text()"))) for p in doc.element.body.xpath(".//w:p")
    ]


def check_tracked(doc, original, callout_prefix):
    current = dict(track_text(doc))
    for i, (node, before) in enumerate(original, 1):
        after = current.get(node)
        if before == after:
            continue
        if after is not None and before.replace("\u00A0", " ") == after.replace("\u00A0", " "):
            continue
        expected = re.sub(
            r"^\s*ADMONITIONTAG(NOTE|TIP|IMPORTANT|WARNING|CAUTION)\s*",
            lambda m: callout_prefix(m[1]),
            before,
        )
        if before.strip() == "CNDOCPAGEBREAKTOKEN":
            expected = ""
        elif expected == before:
            expected = re.sub(r"^\s*摘[\s　]*要[：:]\s*", "", before)
        if after is None or after.replace("\u00A0", " ") != expected.replace("\u00A0", " "):
            raise ValueError(f"原稿转换后的第 {i} 段在 Word 排版时发生变化")
