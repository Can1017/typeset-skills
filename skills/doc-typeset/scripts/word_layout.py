"""Word-specific pagination, numbering, content checks and optional PDF rendering."""

import os
import shutil
import subprocess
import sys
import tempfile
from copy import deepcopy
from pathlib import Path

from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt


def element(tag, **attrs):
    e = OxmlElement("w:" + tag)
    for k, v in attrs.items():
        e.set(qn("w:" + k), str(v))
    return e


def heading_list(doc, patterns):
    """Create a real three-level Word list, separate from Pandoc lists."""
    root = doc.part.numbering_part.element
    aid = 1 + max(
        (int(n.get(qn("w:abstractNumId"))) for n in root.findall(qn("w:abstractNum"))),
        default=-1,
    )
    nid = 1 + max(
        (int(n.get(qn("w:numId"))) for n in root.findall(qn("w:num"))), default=0
    )
    abstract = element("abstractNum", abstractNumId=aid)
    abstract.append(element("multiLevelType", val="multilevel"))
    for i in range(3):
        lvl = element("lvl", ilvl=i)
        for name, val in [
            ("start", 1),
            ("numFmt", "decimal"),
            ("suff", "space"),
            (
                "lvlText",
                patterns[i]
                if i < len(patterns)
                else ".".join("%" + str(j + 1) for j in range(i + 1)),
            ),
            ("lvlJc", "left"),
        ]:
            lvl.append(element(name, val=val))
        abstract.append(lvl)
    first_num = root.find(qn("w:num"))
    if first_num is None:
        root.append(abstract)
    else:
        first_num.addprevious(abstract)
    num = element("num", numId=nid)
    num.append(element("abstractNumId", val=aid))
    root.append(num)
    return nid


def headings(doc, numbering, patterns=()):
    list_id = heading_list(doc, patterns) if numbering else None
    counters = [0] * 3
    styles = {f"Heading {i}": i for i in (1, 2, 3)}
    for p in doc.paragraphs:
        lvl = styles.get(p.style.name)
        if not lvl:
            continue
        text = "".join(n.text or "" for n in p._p.xpath(".//w:t | .//m:t")).strip()
        if lvl == 1 and text in ("附录", "Appendix"):
            list_id = None
        if text.rstrip("：:").lower() in ("参考文献", "references", "bibliography", "附录", "appendix"):
            yield p, lvl, text
            continue
        if list_id is not None:
            seq = p._p.get_or_add_pPr().get_or_add_numPr()
            seq.get_or_add_ilvl().val = lvl - 1
            seq.get_or_add_numId().val = list_id
            counters[lvl - 1] += 1
            counters[lvl:] = [0] * (3 - lvl)
            number = ".".join(map(str, counters[:lvl]))
            if lvl <= len(patterns):
                number = patterns[lvl - 1]
                for i, n in enumerate(counters, 1):
                    number = number.replace("%" + str(i), str(n))
            text = number + "　" + text
        yield p, lvl, text


def cover(doc, title, org):
    # Attach the section boundary to the last metadata paragraph, never to
    # the first body paragraph (which may be a table or a display equation).
    from docx.enum.text import WD_ALIGN_PARAGRAPH as A
    from docx.text.paragraph import Paragraph

    items = []
    for child in doc.element.body:
        if child.tag != qn("w:p"):
            break
        p = Paragraph(child, doc)
        if p.style.name not in ("Title", "Subtitle", "Author", "Date"):
            break
        items.append(p)
    if not items or items[0].style.name != "Title":
        title_node = element("p")
        doc.element.body.insert(0, title_node)
        p = Paragraph(title_node, doc)
        p.style = "Title"
        p.add_run(title)
        items.insert(0, p)
    if org:
        idx = next(
            (i for i, p in enumerate(items) if p.style.name in ("Author", "Date")),
            len(items),
        )
        node = element("p")
        items[idx - 1]._p.addnext(node)
        p = Paragraph(node, doc)
        p.style = "Normal"
        p.add_run(org)
        items.insert(idx, p)
    for i, p in enumerate(items):
        p.alignment = A.CENTER
        pf = p.paragraph_format
        pf.first_line_indent = Pt(0)
        pf.space_before = Pt(80 if not i else (48 if p.style.name == "Normal" else 8))
        pf.keep_with_next = i < len(items) - 1
    section = deepcopy(doc.sections[0]._sectPr)
    for child in list(section):
        if child.tag in (
            qn("w:headerReference"),
            qn("w:footerReference"),
            qn("w:pgNumType"),
        ):
            section.remove(child)
    items[-1]._p.get_or_add_pPr().append(section)


def modern_word_layout(doc):
    """Pandoc may omit the layout version, putting Word into compatibility mode."""
    settings = doc.settings.element
    compat = settings.find(qn("w:compat"))
    if compat is None:
        compat = element("compat")
        settings.insert_element_before(
            compat, "w:docVars", "w:rsids", "m:mathPr", "w:themeFontLang"
        )
    for old in compat.findall(qn("w:compatSetting")):
        if old.get(qn("w:name")) == "compatibilityMode":
            compat.remove(old)
    compat.append(
        element(
            "compatSetting",
            name="compatibilityMode",
            uri="http://schemas.microsoft.com/office/word",
            val=15,
        )
    )


def refresh_on_open(doc):
    settings = doc.settings.element
    update = settings.find(qn("w:updateFields"))
    if update is None:
        update = element("updateFields")
        settings.insert_element_before(
            update, "w:compat", "w:docVars", "w:rsids", "m:mathPr"
        )
    update.set(qn("w:val"), "true")


def inventory(doc):
    """Inspect the main document including text in tables and callouts."""
    from lxml import etree

    root = doc.element
    return {
        "math": [
            etree.tostring(m, method="c14n", exclusive=True)
            for m in root.xpath("//m:oMath")
        ],
        "pictures": len(root.xpath("//w:drawing")),
        "tables": len(root.xpath("//w:tbl")),
        "notes": len(root.xpath("//w:footnoteReference")),
        "links": len(root.xpath("//w:hyperlink[@r:id]")),
    }


def converter_env(folder):
    """Some macOS headless builds ship fontconfig without system font paths."""
    env = os.environ.copy()
    if sys.platform == "darwin" and not env.get("FONTCONFIG_FILE"):
        from xml.etree import ElementTree as ET

        root = ET.Element("fontconfig")
        ET.SubElement(
            root, "include", ignore_missing="yes"
        ).text = "/etc/fonts/fonts.conf"
        folders = [
            Path("/System/Library/Fonts"),
            Path("/Library/Fonts"),
            Path.home() / "Library/Fonts",
        ]
        assets = Path("/System/Library/AssetsV2")
        folders.extend(
            p.parent
            for p in assets.glob("com_apple_MobileAsset_Font*/*/AssetData/Kaiti.ttc")
        )
        for path in folders:
            if path.is_dir():
                ET.SubElement(root, "dir").text = str(path)
        ET.SubElement(root, "cachedir").text = str(folder / "fontcache")
        for face, repl in (
            ("楷体_GB2312", "Kaiti SC"),
            ("宋体", "Songti SC"),
            ("黑体", "Heiti SC"),
        ):
            alias = ET.SubElement(root, "alias")
            ET.SubElement(alias, "family").text = face
            ET.SubElement(ET.SubElement(alias, "prefer"), "family").text = repl
        config = folder / "fonts.conf"
        ET.ElementTree(root).write(config, encoding="utf-8", xml_declaration=True)
        env["FONTCONFIG_FILE"] = str(config)
    return env


def export_pdf(docx, pdf):
    from doctor import libreoffice_bin
    binary = libreoffice_bin()
    if not binary:
        raise SystemExit(
            "按 Word 版式导出 PDF 需要在 PATH 中提供 LibreOffice (soffice)"
        )
    with tempfile.TemporaryDirectory() as tmp:
        folder = Path(tmp)
        subprocess.run(
            [
                binary,
                "-env:UserInstallation=" + (folder / "profile").as_uri(),
                "--headless",
                "--convert-to",
                "pdf",
                "--outdir",
                tmp,
                str(docx),
            ],
            check=True,
            timeout=120,
            env=converter_env(folder),
        )
        result = folder / (Path(docx).stem + ".pdf")
        if not result.exists() or not result.stat().st_size:
            raise SystemExit("LibreOffice 没有生成 PDF，请检查字体和转换器")
        shutil.copyfile(result, pdf)


def render_with_toc(docx, pdf):
    """Render from the Word document and prime PAGEREF caches by outline order."""
    from docx import Document

    doc = Document(docx)
    rows = [
        p
        for p in doc.paragraphs
        if p._p.xpath('.//w:instrText[contains(., "PAGEREF _Toc_")]')
    ]
    for attempt in range(3):
        export_pdf(docx, pdf)
        if not rows:
            return
        import pymupdf

        with pymupdf.open(pdf) as rendered:
            outline = [(lvl, n) for lvl, _, n in rendered.get_toc() if lvl <= 3]
        if [level for level, _ in outline] != [
            int(p.style.name[-1]) for p in rows
        ] or any(n < 1 for _, n in outline):
            raise ValueError("Word 目录与导出大纲不匹配，无法可靠回填页码")
        start = outline[0][1]
        changed = False
        for p, (_, page) in zip(rows, outline):
            cache = p._p.xpath("./w:r/w:t")[-1]
            number = str(page - start + 1)
            if cache.text != number:
                cache.text = number
                changed = True
        if not changed:
            return
        if attempt < 2:
            doc.save(docx)
    raise ValueError("回填目录后分页仍有变化，请检查目录换行")


def insert_property(parent, child):
    """Insert only our own property, leaving template extensions untouched."""
    from office_check import RANK

    order = RANK[parent.tag.split("}")[-1]]
    for old in list(parent):
        if old.tag == child.tag:
            parent.remove(old)
    for sibling in parent:
        if sibling.tag in order and order[sibling.tag] > order[child.tag]:
            sibling.addprevious(child)
            return
    parent.append(child)
