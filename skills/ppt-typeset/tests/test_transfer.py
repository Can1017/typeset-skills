"""Fidelity of imports, charts, local citation formatting and layout selection."""

import sys
from pathlib import Path
from zipfile import ZipFile

import pytest
from docx import Document
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
from pptx import Presentation

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))
import ppt_kit as kit
from build_slides import build
from check_pptx import audit_pptx
from inspect_style import inspect_slides
from sources import drafts
from structured import bind_citations


def test_modes_and_scoping(tmp_path):
    src = tmp_path / "brief.md"
    src.write_text("# 试点\n甲。乙。丙。补充记录。继续记录。仅观察 2 次，不能推广。")
    talk = drafts(src)
    read = drafts(src, "reading")
    assert "仅观察 2 次" in "".join(t for s in talk for t in s["body"])
    assert "补充记录。" in talk[0]["omitted"]
    assert "补充记录。" in "".join(t for s in read for t in s["body"])
    assert not any(s["omitted"] for s in read)
    out = tmp_path / "deck.pptx"
    build(talk, out, source=src, seconds=100)
    assert "notes" not in inspect_slides(out)["order"][0]
    assert "补充记录" in inspect_slides(out, include_notes=True)["order"][0]["notes"]


def test_native_math_and_cite(tmp_path):
    src = tmp_path / "math.md"
    src.write_text(
        "# 样例\n见{{ref:eq:ratio}}。\n\n$$x=1/2$$\n\n{{eq:ratio}}\n\n> [!NOTE]\n> 仅供演示 [@note]。"
    )
    bib = tmp_path / "ref.bib"
    bib.write_text("@book{note, title={Test}, author={Lin, Wei}, year={2025}}")
    entries = drafts(src)
    bind_citations(entries, bib)
    out = tmp_path / "math.pptx"
    plan = build(entries, out, source=src)
    assert "Lin 2025" in plan[0]["notes"] and "式（1）" in plan[0]["notes"]
    with ZipFile(out) as z:
        xml = z.read("ppt/slides/slide1.xml")
        assert b"<m:oMath" in xml and b"{{ref" not in xml and b"[!NOTE]" not in xml
    src.write_text("# 提示\n见{{ref:tab:missing}}。")
    with pytest.raises(ValueError):
        drafts(src)


def test_word_equations(tmp_path):
    word = Document()
    word.add_paragraph("示例")._p.append(
        parse_xml(f"<m:oMath {nsdecls('m')}><m:r><m:t>x</m:t></m:r></m:oMath>")
    )
    src = tmp_path / "math.docx"
    word.save(src)
    out = tmp_path / "copy.pptx"
    build(drafts(src), out, source=src)
    with ZipFile(out) as z:
        assert b"<m:oMath" in z.read("ppt/slides/slide1.xml")


def test_charts(tmp_path):
    prs = Presentation()
    for kind in ("area", "stacked", "doughnut", "pie"):
        s = prs.slides.add_slide(prs.slide_layouts[6])
        kit.add_chart(s, 1, 1, 5, 4, ["A", "B"], {"Seats": [40, 60]}, kind=kind)
        kit.add_notes(s, "Suggested 30s.")
    path = tmp_path / "charts.pptx"
    prs.save(path)
    assert not audit_pptx(path, set())["errors"]
    for shapes in inspect_slides(path)["slides"].values():
        assert shapes[0]["chart"]["series"][0]["points"] == [["A", "40"], ["B", "60"]]
    with pytest.raises(ValueError):
        kit.add_chart(s, 1, 1, 5, 4, ["A", "B"], {"Seats": [1, -2]}, kind="pie")
    with ZipFile(path) as z, ZipFile(tmp_path / "changed.pptx", "w") as out:
        for n in z.namelist():
            data = z.read(n)
            if n == "ppt/charts/chart1.xml":
                data = data.replace(b"<c:v>40</c:v>", b"<c:v>12</c:v>")
            out.writestr(n, data)
    assert "CHART_WORKBOOK" in [i["code"] for i in audit_pptx(tmp_path / "changed.pptx", set())["issues"]]


def test_choose_layout_per_slide(tmp_path):
    template = tmp_path / "ref.pptx"
    prs = Presentation()
    prs.slides.add_slide(prs.slide_layouts[6])
    prs.save(template)
    src = ROOT / "examples/brief.md"
    plan = build(drafts(src), tmp_path / "deck.pptx", source=src, template=template)
    assert plan[0]["layout"] != plan[1]["layout"]
    override = build(
        drafts(src), tmp_path / "new.pptx", source=src, template=template, layouts={"1": "1:2"}
    )
    assert override[0]["layout"] == override[1]["layout"]


def test_same_slide_picture_isolation(tmp_path):
    from PIL import Image
    from revise import revise

    src = tmp_path / "shared.pptx"
    old = tmp_path / "old.png"
    new = tmp_path / "new.png"
    other = tmp_path / "other.jpg"
    for path, color in [(old, "red"), (new, "blue"), (other, "black")]:
        Image.new("RGB", (50, 50), color).save(path)
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    for i in range(2):
        slide.shapes.add_picture(str(old), i * 1000000, 0)
    prs.save(src)
    out = tmp_path / "one.pptx"
    revise(src, out, images={"1": {"1": str(new)}}, visual=False)
    assert [s.image.blob for s in Presentation(out).slides[0].shapes] == [
        new.read_bytes(),
        old.read_bytes(),
    ]
    out2 = tmp_path / "two.pptx"
    revise(out, out2, images={"1": {"2": str(other)}}, visual=False)
    assert not audit_pptx(out2, set())["unused_media"]
    with ZipFile(out2) as z:
        assert all(z.read(n) != old.read_bytes() for n in z.namelist())
