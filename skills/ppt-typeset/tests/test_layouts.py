"""Semantic layouts, private reference text, image slots and visual review."""

import json
import sys
from copy import deepcopy
from pathlib import Path
from zipfile import ZipFile

import pymupdf
import pytest
from PIL import Image
from pptx import Presentation
from pptx.enum.shapes import PP_PLACEHOLDER as PH
from pptx.util import Inches

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))
from build_slides import build
from design_review import overview
from extract_template import extract_template
from inspect_pptx import render_pdf_previews
from office_check import check
from ppt_kit import add_chrome, get_palette
from slide_layouts import NAMES, match_layout, new_layout
from sources import drafts
from story import configure


def test_builtin_and_priority(tmp_path):
    src = ROOT / "examples/decision.md"
    items = drafts(src)
    items[0]["metrics"] = json.loads((ROOT / "examples/metrics.json").read_text())["1"]
    configure(items, json.loads((ROOT / "examples/decision-plan.json").read_text()))
    dest = tmp_path / "new.pptx"
    plan = build(items, dest, source=src, seconds=120)
    assert [entry["layout"] for entry in plan] == ["关键指标", "数据对照", "结论"]
    assert [entry["seconds"] for entry in plan] == [35, 45, 40]
    assert all(entry["design"] == "business" for entry in plan)
    assert not check(dest)
    deck = Presentation(dest)
    assert set(NAMES.values()) <= {layout.name for layout in deck.slide_layouts}
    assert all(slide.shapes.title is not None for slide in deck.slides)
    assert all(sh.is_placeholder for sh in deck.slides[0].shapes)
    assert next(s.chart for s in deck.slides[1].shapes if s.has_chart).series[1].values[1] == 5.4
    again = build(items, tmp_path / "reuse.pptx", template=dest, source=src)
    assert [entry["layout"] for entry in plan] == [entry["layout"] for entry in again]
    with pytest.raises(ValueError):
        build(items, tmp_path / "bad.pptx", source=src, seconds=30)
    items[0]["metrics"] *= 2
    with pytest.raises(ValueError):
        build(items, tmp_path / "overload.pptx", source=src)
    assert not (tmp_path / "overload.pptx").exists()


def test_bind_slots_and_master_text(tmp_path):
    prs = Presentation()
    layout = prs.slide_layouts[3]
    layout.name = "部门双栏"
    src = ROOT / "examples/brief.md"
    item = drafts(src)[0]
    fake = prs.slides.add_slide(prs.slide_layouts[6])
    sh = fake.shapes.add_textbox(0, 0, Inches(4), Inches(0.4))
    sh.text = "旧项目名"
    layout.shapes._spTree.append(deepcopy(sh._element))
    layout.shapes._spTree[-1].xpath(".//p:cNvPr")[0].set("id", "300")
    original = tmp_path / "ref.pptx"
    prs.save(original)
    before = original.read_bytes()
    inv = extract_template(original, tmp_path / "catalog")
    assert inv["masters"][0]["layouts"][3]["fixed_text"][0]["text"] == "旧项目名"
    assert match_layout(prs, "1:4").name == "部门双栏"
    out = tmp_path / "branded.pptx"
    build(
        [item],
        out,
        source=src,
        template=original,
        layout="部门双栏",
        slots={"default": {"title": 0, "body": 2, "media": 1}},
        template_text={"旧项目名": "新项目名"},
    )
    assert before == original.read_bytes()
    s = Presentation(out).slides[0]
    assert s.placeholders[2].text.startswith("下午两点")
    assert next(sh for sh in s.shapes if sh.has_table).left == layout.placeholders.get(1).left
    with ZipFile(out) as z:
        data = z.read("ppt/slideLayouts/slideLayout4.xml").decode()
        assert "新项目名" in data and "旧项目名" not in data
    for opts in [
        dict(layout="missing"),
        dict(template_text={"不匹配": "X"}),
        dict(slots={"1": {"body": 1, "media": 1}}),
    ]:
        with pytest.raises(ValueError):
            build([item], tmp_path / "bad.pptx", source=src, template=original, **opts)
        assert not (tmp_path / "bad.pptx").exists()


def test_image_fit_and_chrome(tmp_path):
    prs = Presentation()
    s = prs.slides.add_slide(prs.slide_layouts[6])
    add_chrome(s, "分节", "示例", "01")
    assert not any(sh.left == 0 and sh.top == 0 and sh.width == prs.slide_width for sh in s.shapes)
    source = tmp_path / "img.md"
    Image.new("RGB", (48, 120), "green").save(tmp_path / "img.png")
    source.write_text("# 图文示例\n![完整图](img.png)\n保留全部边缘。")
    for mode in ("contain", "cover"):
        item = drafts(source)[0]
        item["fit"] = mode
        out = tmp_path / (mode + ".pptx")
        build([item], out, source=source)
        shape = Presentation(out).slides[0].placeholders[2]
        assert shape.is_placeholder
        if mode == "contain":
            assert shape.width / shape.height == pytest.approx(0.4)
            assert not shape.crop_top
        else:
            assert shape.crop_top > 0


def test_visual_review_advisory(tmp_path):
    doc = pymupdf.open()
    page = doc.new_page(width=960, height=540)
    page.insert_text((60, 200), "Hard to read", fontsize=21, color=(0.88, 0.88, 0.88))
    path = tmp_path / "contrast.pdf"
    doc.save(path)
    doc.close()
    rep = render_pdf_previews(path, tmp_path, make_sheet=False)
    assert "LOW_CONTRAST" in rep["pages_detail"][0]["design"]["review"]
    assert "REPEATED_LAYOUT" in overview([dict(layout="same")] * 4)["review"]


def test_plan_refuses_ambiguous_data():
    for table in [[["A", "B"], ["one", "20%"]], [["A", "B"], ["x", "1"], ["x", "3"]]]:
        with pytest.raises(ValueError):
            configure([{"table": table}], {"1": {"chart": "column"}})
    with pytest.raises(ValueError):
        configure([{}, {}], {"1": {"seconds": 25}})


def test_generated_template_native_fields(tmp_path):
    prs = Presentation()
    native = new_layout(prs, "会务版", get_palette("warm_paper")["canvas"])
    from pptx.enum.shapes import PP_PLACEHOLDER as PH
    from slide_layouts import slot

    slot(native, 0, "标题", PH.TITLE, (0.8, 1.2, 11.5, 0.8), 30, "292524", True)
    slot(native, 1, "正文", PH.BODY, (0.8, 2.3, 11.5, 3), 18, "44403C")
    path = tmp_path / "generated-template.pptx"
    prs.save(path)
    source = ROOT / "examples/brief.md"
    plan = build(
        drafts(source),
        tmp_path / "from-generated-template.pptx",
        source=source,
        template=path,
        layout="会务版",
    )
    assert all(row["layout"] == "会务版" for row in plan)
    assert not check(tmp_path / "from-generated-template.pptx")


def test_incorrect_bindings_fail_closed(tmp_path):
    prs = Presentation()
    src = ROOT / "examples/brief.md"
    bad_layout = prs.slide_layouts[6]
    bad = tmp_path / "not-text.pptx"
    prs.slides.add_slide(bad_layout)
    prs.save(bad)
    with pytest.raises(ValueError):
        build(
            drafts(src),
            tmp_path / "out.pptx",
            source=src,
            template=bad,
            layouts={"1": "6"},
            slots={"1": {"title": 0, "body": 0}},
        )


def test_generated_picture_placeholder_and_focus(tmp_path):
    src = tmp_path / "figure.md"
    img = tmp_path / "portrait.png"
    Image.new("RGB", (48, 120), "navy").save(img)
    src.write_text("# 校园入口试点\n![入口平面图](portrait.png)\n图示为教学演示。")
    built = drafts(src)
    out = tmp_path / "portrait.pptx"
    build(built, out, source=src)
    slide = Presentation(out).slides[0]
    pic = next(x for x in slide.placeholders if x.placeholder_format.type == PH.PICTURE)
    frame = slide.slide_layout.placeholders.get(pic.placeholder_format.idx)
    assert pic.width <= frame.width and pic.height <= frame.height
    assert pic.width / pic.height == pytest.approx(0.4)
    assert pic.image.size == (48, 120)
    assert pic._element.xpath(".//p:ph[@type='pic']")
    fit = tmp_path / "focus.md"
    fit.write_text("# 决策\n满足两个条件。")
    item = drafts(fit)
    item[0]["metrics"] = [["8", "观测周数"], ["12%", "变化"]]
    focus = tmp_path / "focus.pptx"
    build(item, focus, source=fit)
    slide = Presentation(focus).slides[0]
    assert [slide.placeholders[n].text for n in (3, 4, 5, 6)] == ["8", "12%", "观测周数", "变化"]
    assert {"数字1", "数字2", "指标1", "指标2"} <= {s.name for s in slide.slide_layout.placeholders}
