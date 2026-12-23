"""Opt-in Word details. Only project known layout properties into the profile."""

import posixpath
import re

from docx.enum.text import WD_ALIGN_PARAGRAPH as Align
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor
from layout_template import W, props, value
from word_layout import element, insert_property

R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
PARTS = {
    "header",
    "footer",
    "cover_title",
    "cover_subtitle",
    "author",
    "date",
    "head_cell",
    "cell",
}
PATTERN = r"(?:第)?%[123](?:[.．-]%[123]){0,2}[.．、)）章节]?"
ALIGN = {
    "left": Align.LEFT,
    "center": Align.CENTER,
    "right": Align.RIGHT,
    "both": Align.JUSTIFY,
}


def extract_details(read, names, body, sections, resolve, roles, styles):
    details = {}
    if len(sections) > 1:
        details["sections"] = []
        for section in sections:
            page = {}
            for key in ("width", "height", "left", "right", "top", "bottom", "header", "footer"):
                size = key in ("width", "height")
                raw = value(section, "pgSz" if size else "pgMar", key[0] if size else key)
                if raw is not None:
                    page[key] = int(raw)
            page["start"] = value(section, "type") or "nextPage"
            page["columns"] = int(value(section, "cols", "num") or 1)
            gap = value(section, "cols", "space")
            if gap:
                page["gap"] = int(gap)
            details["sections"].append(page)

    def sample(key, para):
        if para is None or (key == "header" and para.find(".//" + W + "r") is None):
            return
        style = value(para.find(W + "pPr"), "pStyle")
        info = resolve(style)
        info.update(props(para))
        run = para.find(W + "r")
        if run is not None:
            info.update(props(run))
        clean = {
            k: v
            for k, v in info.items()
            if k in ("font", "latin_font", "pt", "align", "bold", "color", "before", "after")
        }
        if clean:
            details[key] = clean

    if sections and "word/_rels/document.xml.rels" in names:
        rels = {
            r.get("Id"): r.get("Target", "")
            for r in read("word/_rels/document.xml.rels")
            if r.get("TargetMode") != "External"
        }
        for key in ("header", "footer"):
            distance = value(sections[-1], "pgMar", key)
            if distance:
                details[key + "_pt"] = int(distance) / 20
            for section in reversed(sections):
                ref = section.find(W + key + "Reference[@" + W + 'type="default"]')
                if ref is None:
                    continue
                target = rels.get(ref.get(R + "id"), "")
                path = posixpath.normpath(posixpath.join("word", target)).lstrip("/")
                if path in names and re.fullmatch(r"word/" + key + r"\d*\.xml", path):
                    sample(key, read(path).find(W + "p"))
                break
    paras = body.findall(W + "p")
    for index, p in enumerate(paras[:8]):
        style = value(p.find(W + "pPr"), "pStyle")
        role = roles.get(style)
        if role in ("title", "subtitle"):
            sample("cover_" + role, p)
        elif style in ("Author", "Date"):
            sample(style.lower(), p)
        if (
            p.find(W + "pPr/" + W + "sectPr") is not None
            or p.find(".//" + W + "br[@" + W + 'type="page"]') is not None
        ):
            if "cover_title" in details:
                details["cover"] = True
            break
        if role in ("h1", "h2", "h3"):
            break
    table = body.find(W + "tbl")
    if table is not None:
        style = value(table.find(W + "tblPr"), "tblStyle")
        if style == "TableGrid":
            details["grid"] = True
        for row, key in zip(table.findall(W + "tr"), ("head_cell", "cell")):
            cell = row.find(W + "tc")
            if cell is None:
                continue
            sample(key, cell.find(W + "p"))
            fill = value(cell.find(W + "tcPr"), "shd", "fill")
            if fill and re.fullmatch("[0-9a-fA-F]{6}", fill):
                details[key + "_fill"] = fill
    if "word/numbering.xml" in names:
        nums = read("word/numbering.xml")
        ids = {n.get(W + "numId"): value(n, "abstractNumId") for n in nums.findall(W + "num")}
        heading_ids = {s for s, r in roles.items() if r in ("h1", "h2", "h3")}
        linked = set()
        for p in paras + [styles[k] for k in heading_ids]:
            pr = p.find(W + "pPr")
            if pr is None or (p.tag == W + "p" and value(pr, "pStyle") not in heading_ids):
                continue
            linked.add(ids.get(value(pr.find(W + "numPr"), "numId")))
        for abstract in nums.findall(W + "abstractNum"):
            levels = abstract.findall(W + "lvl")[:3]
            if abstract.get(W + "abstractNumId") not in linked and not any(
                value(l, "pStyle") in heading_ids for l in levels
            ):
                continue
            patterns = []
            for i, lvl in enumerate(levels, 1):
                pattern = value(lvl, "lvlText") or ""
                if (
                    value(lvl, "numFmt") != "decimal"
                    or not valid_pattern(pattern, i)
                    or lvl.get(W + "ilvl") != str(i - 1)
                ):
                    break
                patterns.append(pattern)
            if patterns:
                details["numbering"] = patterns
                break
    return details


def valid_pattern(s, level):
    return (
        isinstance(s, str)
        and bool(re.fullmatch(PATTERN, s))
        and re.findall(r"%([123])", s) in ([str(level)], list(map(str, range(1, level + 1))))
    )


def validate_details(data):
    from layout_template import validate

    if not isinstance(data, dict):
        raise ValueError("Word 样式必须为对象")
    for key, v in data.items():
        valid = False
        if key == "sections":
            valid = isinstance(v, list) and 1 < len(v) <= 256 and all(valid_section(sec) for sec in v)
        elif key in PARTS:
            validate({"body": v})
            valid = True
        elif key in ("grid", "cover"):
            valid = type(v) is bool
        elif key in ("head_cell_fill", "cell_fill"):
            valid = isinstance(v, str) and re.fullmatch("[0-9A-Fa-f]{6}", v)
        elif key in ("header_pt", "footer_pt"):
            valid = type(v) in (int, float) and 0 <= v <= 144
        elif key == "numbering":
            valid = (
                isinstance(v, list)
                and 1 <= len(v) <= 3
                and all(valid_pattern(s, i) for i, s in enumerate(v, 1))
            )
        if not valid:
            raise ValueError("不支持的 Word 格式 " + key)


def apply_details(doc, data, cover):
    def style(p, key):
        info = data.get(key, {})
        if "align" in info:
            p.alignment = ALIGN[info["align"]]
        for attr in ("before", "after"):
            if attr in info:
                setattr(p.paragraph_format, "space_" + attr, Pt(info[attr]))
        for r in p.runs:
            if "font" in info:
                r.font.name = info.get("latin_font", info["font"])
                r._r.get_or_add_rPr().rFonts.set(qn("w:eastAsia"), info["font"])
            if "pt" in info:
                r.font.size = Pt(info["pt"])
            if "color" in info:
                r.font.color.rgb = RGBColor.from_string(info["color"])
            if "bold" in info:
                r.bold = info["bold"]

    if cover:
        for p in doc.paragraphs:
            key = {
                "Title": "cover_title",
                "Subtitle": "cover_subtitle",
                "Author": "author",
                "Date": "date",
            }.get(p.style.name)
            if key:
                style(p, key)
            if p._p.xpath("./w:pPr/w:sectPr"):
                break
    for sec in list(doc.sections)[int(cover) :]:
        for key in ("header", "footer"):
            if key + "_pt" in data:
                setattr(sec, key + "_distance", Pt(data[key + "_pt"]))
            for attr in (key, "first_page_" + key):
                part = getattr(sec, attr)
                if not part.is_linked_to_previous:
                    for p in part.paragraphs:
                        style(p, key)
    for table in doc.tables:
        if data.get("grid"):
            borders = table._tbl.tblPr.find(qn("w:tblBorders"))
            for edge in borders:
                edge.set(qn("w:val"), "single")
                edge.set(qn("w:sz"), "4")
        for i, row in enumerate(table.rows):
            key = "head_cell" if not i else "cell"
            for cell in row.cells:
                pr = cell._tc.get_or_add_tcPr()
                if data.get("grid"):
                    for b in pr.findall(qn("w:tcBorders")):
                        pr.remove(b)
                if key + "_fill" in data:
                    for old in pr.findall(qn("w:shd")):
                        pr.remove(old)
                    insert_property(pr, element("shd", fill=data[key + "_fill"], val="clear"))
                for para in cell.paragraphs:
                    style(para, key)


def valid_section(spec):
    if not isinstance(spec, dict) or spec.get("start") not in (
        "nextPage",
        "continuous",
        "evenPage",
        "oddPage",
        "nextColumn",
    ):
        return False
    for key, v in spec.items():
        if key == "start":
            continue
        if (
            key
            not in (
                "width",
                "height",
                "left",
                "right",
                "top",
                "bottom",
                "header",
                "footer",
                "columns",
                "gap",
            )
            or type(v) != int
        ):
            return False
        if key == "columns":
            if not 1 <= v <= 45:
                return False
        elif not 0 <= v <= 113386:
            return False
    return all(
        dim not in spec or spec[dim] - spec.get(left, 0) - spec.get(right, 0) >= 2267
        for dim, left, right in [("width", "left", "right"), ("height", "top", "bottom")]
    )


def map_sections(doc, details, starts):
    """Use only generated section properties. Never copy reference content or relationships."""
    from copy import deepcopy
    from docx.enum.section import WD_SECTION, WD_ORIENT
    from docx.shared import Twips

    pages = details.get("sections", [])
    if len(doc.sections) != 1 or len(pages) != len(starts) + 1:
        raise ValueError("分节映射需从单节生成稿开始，不能同时使用独立封面或多节原稿")
    paras = doc.paragraphs
    boundaries = []
    for label in starts:
        matches = [i for i, p in enumerate(paras) if p.text.strip() == label.strip()]
        if (
            not label.strip()
            or len(matches) != 1
            or matches[0] < 1
            or (boundaries and matches[0] <= boundaries[-1])
        ):
            raise ValueError("请按正文顺序给出唯一且非首段的分节标题")
        boundaries.append(matches[0])
    for i in boundaries:
        before = paras[i]._p.getprevious()
        if before is None or before.tag != qn("w:p"):
            raise ValueError("分节标题前应为普通段落")
        before.get_or_add_pPr().append(deepcopy(doc.sections[-1]._sectPr))
    for i, (sec, part) in enumerate(zip(doc.sections, pages)):
        spec = part.copy()
        if i:
            sec.different_first_page_header_footer = False
            for numbering in sec._sectPr.xpath("./w:pgNumType"):
                numbering.attrib.pop(qn("w:start"), None)
            # OOXML start type describes how *this* section begins.
            sec.start_type = {
                "nextPage": WD_SECTION.NEW_PAGE,
                "continuous": WD_SECTION.CONTINUOUS,
                "evenPage": WD_SECTION.EVEN_PAGE,
                "oddPage": WD_SECTION.ODD_PAGE,
                "nextColumn": WD_SECTION.NEW_COLUMN,
            }[spec["start"]]
            if spec["start"] == "continuous":
                for dim in ("width", "height"):
                    prev = getattr(doc.sections[i - 1], "page_" + dim)
                    if prev is not None and dim in spec and abs(spec[dim] - prev.twips) <= 2:
                        spec[dim] = prev.twips
        for key in ("width", "height", "left", "right", "top", "bottom", "header", "footer"):
            if key in spec:
                attr = (
                    "page_" + key
                    if key in ("width", "height")
                    else key + ("_distance" if key in ("header", "footer") else "_margin")
                )
                setattr(sec, attr, Twips(spec[key]))
        if sec.page_width and sec.page_height:
            sec.orientation = (
                WD_ORIENT.LANDSCAPE if sec.page_width > sec.page_height else WD_ORIENT.PORTRAIT
            )
        cols = sec._sectPr.find(qn("w:cols"))
        if cols is not None:
            cols.set(qn("w:num"), str(spec.get("columns", 1)))
            if "gap" in spec:
                cols.set(qn("w:space"), str(spec["gap"]))
        if sec.page_width is not None:
            usable = sec.page_width.twips - sec.left_margin.twips - sec.right_margin.twips
            if usable - (spec.get("columns", 1) - 1) * spec.get("gap", 720) < 567 * spec.get(
                "columns", 1
            ):
                raise ValueError("分栏后版心不足，请检查栏数和间距")
