"""Small, public-data-free stand-ins for institutional templates."""

import sys
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile
from copy import deepcopy

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, Mm, RGBColor
from docx.enum.section import WD_SECTION

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
from layout_template import extract, apply_word
from office_check import check


def test_journal(root):
    d = Document()
    d.styles["Normal"].font.size = Pt(10.5)
    d.add_paragraph("WORD 模板")
    d.add_paragraph("文章编号")
    t = d.add_paragraph("文章题名")
    t.alignment = 1
    t.runs[0].font.size = Pt(22)
    for i in range(4):
        r = d.add_paragraph("请使用小五号字，投稿时删除本段说明").runs[0]
        r.font.size = Pt(9)
        r.font.color.rgb = RGBColor.from_string("FF6600")
    r = d.add_paragraph("Abstract  A clear description of our findings.").runs[0]
    r.font.size = Pt(9)
    d.add_section(WD_SECTION.CONTINUOUS).left_margin = Mm(25)
    p = d.add_paragraph("该段给出了研究所用的数据和主要方法，并保留结果适用的条件。")
    sp = OxmlElement("w:spacing")
    sp.set(qn("w:line"), "0")
    sp.set(qn("w:lineRule"), "atLeast")
    p._p.get_or_add_pPr().append(sp)
    src = root / "ref.docx"
    d.save(src)
    layout = extract(src, deep=True)
    assert "color" not in layout["body"] and layout["body"]["pt"] == 10.5
    assert layout["title"]["pt"] == 22 and layout["abstract_en"]["pt"] == 9
    assert "line" not in layout["body"] and len(layout["word"]["sections"]) == 2
    assert "删除本段" not in str(layout)
    fresh = Document()
    fresh.add_paragraph("Abstract  New text.")
    fresh.add_heading("正文", 1)
    apply_word(fresh, layout, layout["page"])
    assert fresh.paragraphs[0].style.font.size.pt == 9
    from word_template import map_sections

    map_sections(fresh, layout["word"], ["正文"])
    assert len(fresh.sections) == 2 and abs(fresh.sections[1].left_margin.mm - 25) < 0.1
    assert not fresh.element.xpath("//w:footnoteReference")
    fresh.save(root / "mapped.docx")
    assert not check(root / "mapped.docx")
    assert fresh.sections[1]._sectPr.xpath("./w:pgNumType/@w:start") == []
    try:
        map_sections(Document(), layout["word"], ["不存在"])
    except ValueError:
        pass
    else:
        raise AssertionError("unknown section")
    import json, subprocess

    build = Path(__file__).resolve().parents[1] / "scripts/build_doc.py"
    raw = subprocess.check_output(
        [sys.executable, str(build), "--template", str(src), "--inspect-template", "--deep-template"]
    )
    assert json.loads(raw)["title"]["pt"] == 22
    md = root / "article.md"
    md.write_text("# 试验\n\n表 1　标题\n\nTable 1 Results\n\n| x | y |\n|---|---|\n| 1 | 2 |")
    subprocess.run(
        [sys.executable, str(build), str(md), "--format", "docx", "-o", str(root / "out")], check=True
    )
    assert not check(root / "out.docx")
    artifact = Document(root / "out.docx")
    assert len([st for st in artifact.styles if st.style_id == "Caption"]) == 1
    assert len([p for p in artifact.paragraphs if p.style.name == "Caption"]) == 2


def test_package(root):
    d = Document()
    style = d.styles["Normal"].element
    style.addnext(deepcopy(style))
    for name in ("footnote", "endnote"):
        n = OxmlElement("w:" + name + "Reference")
        n.set(qn("w:id"), "81")
        d.add_paragraph().add_run()._r.append(n)
    bad = root / "bad.docx"
    d.save(bad)
    msgs = " ".join(check(bad))
    for token in ("duplicate style id", "undefined footnote", "undefined endnote"):
        assert token in msgs


def test_cells(root):
    from form_cells import scan, populate

    d = Document()
    t = d.add_table(rows=3, cols=3)
    t.cell(0, 0).text = "课 程"
    t.cell(0, 1).merge(t.cell(0, 2))
    t.cell(1, 0).text = "教师"
    t.cell(1, 1).merge(t.cell(2, 1))
    t.cell(2, 0).text = "签名"
    t.cell(2, 2).text = "已签"
    src = root / "form.docx"
    d.save(src)
    old = src.read_bytes()
    fields = scan(src)
    assert "1.1.2" in fields and "1.1.3" not in fields and "1.3.2" not in fields
    data = {"1.1.2": {"label": "课程", "text": "卫星\n判读"}}
    assert populate(src, data, None) == ["1.1.2"]
    output = root / "filled.docx"
    populate(src, data, output)
    assert Document(output).tables[0].cell(0, 2).text == "卫星\n判读"
    assert not check(output) and old == src.read_bytes()
    with ZipFile(output) as z, ZipFile(src) as base:
        assert all(z.read(n) == base.read(n) for n in z.namelist() if n != "word/document.xml")
    for loc, label in [("1.1.2", "教师"), ("1.3.3", "签名"), ("1.1.3", "课程"), ("1.3.2", "签名")]:
        try:
            populate(src, {loc: {"text": "替换", "label": label}}, root / "unexpected.docx")
        except ValueError:
            pass
        else:
            raise AssertionError(loc)
        assert not (root / "unexpected.docx").exists()


if __name__ == "__main__":
    with TemporaryDirectory() as tmp:
        for test in (test_journal, test_package, test_cells):
            test(Path(tmp))
