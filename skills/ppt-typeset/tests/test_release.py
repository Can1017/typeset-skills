"""Public CLI and Office regressions reproduced during the RC.1 audit."""

import sys
from pathlib import Path
from zipfile import ZipFile

import pymupdf
import pytest
from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.util import Inches

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
import build_slides
import ppt_kit as kit
from chart_review import check_indicator_chart_consistency, same_number
from check_pptx import audit_pptx
from inspect_pptx import missing_text_warnings, rendered_overlap_warnings, split_unit_warnings
from new_outputs import new_outputs
from revise import revise
from slide_layouts import choose, vertical
from sources import drafts
from story import configure


def revised(root, before, after, text, *, note=False, cell=False):
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    if not note:
        kit.add_textbox(slide, 0, 0, 8, 1, text)
    kit.add_notes(slide, "建议 30 秒。" + (text if note else "核对实际业务口径。"))
    if cell:
        table = slide.shapes.add_table(2, 2, 0, Inches(2), Inches(4), Inches(2))
        table.table.cell(1, 1).text = before
        edit = dict(id=table.shape_id, cell=[2, 2], old=before, new=after)
    else:
        kit.add_chart(slide, 1, 2, 6, 4, ["周一", "周二"], {"人数": before})
        edit = dict(id=slide.shapes[-1].shape_id, series=1, expected=before, values=after)
    src = root / "initial.pptx"
    prs.save(src)
    result = revise(
        src,
        root / "next.pptx",
        objects={"1": [edit]},
        visual=False,
        notes={"1": "建议 30 秒。核对说明。" + text} if note else None,
    )
    return result["impact_review"]


@pytest.mark.parametrize(
    "old,new,text,kind",
    [
        ([5, 2], [5, 3], "图 2、表 2、第 2 组、版本 2.0 与 v2.1。", None),
        ([5, 2], [5, 3], "表 2 中周二还有 2 人", "direct_old_value"),
        ([128, 126], [126, 130], "周一 126 人，周二 130 人", None),
        ([128, 126], [126, 128], "周一 126 人 周二 128 人", None),
        ([128, 126], [126, 128], "剩余 126 个", "derived_complement"),
        ([128, 126], [126, 128], "周二 126 人 周一 126 人", "direct_old_value"),
        ([128, 126], [126, 130], "周一 126 人，周二 126 人", "direct_old_value"),
        ([2, 1280], [2, 1260], "周二到场 1280 人", "direct_old_value"),
        ([2, 1280], [2, 1260], "周二到场 1,280 人", "direct_old_value"),
        ([2, -12.5], [2, -11.5], "净额 −12.5", "direct_old_value"),
        ([2, -12.5], [2, -11.5], "净额 -12.5", "direct_old_value"),
        ([0.1, 0.2], [0.1, 0.3], "合计 0.3", "derived_total"),
        ([115, 128], [120, 126], "两者差值为 13", "derived_diff"),
        ([7, 25], [7, 25.0625], "总数 200，使用率 12.50%", "derived_percentage"),
        ([7, -25], [7, -27], "基数 200，变化率 -12.5%", "derived_percentage"),
        ([7, 12.7], [7, 12.9], "容量 100，使用率 13%", None),
        ([89, 28], [89, 20], "会议定于 6 月 28 日。", None),
        ([1, 20], [1, 20.04], "周二到场 20.0 人", None),
        ([1, 71.1], [1, 72.1], "周二到场 71.1 人", "direct_old_value"),
    ],
)
def test_numeric_boundaries(tmp_path, old, new, text, kind):
    hits = revised(tmp_path, old, new, text)
    if kind:
        assert kind in {h["kind"] for h in hits}
    else:
        assert not hits


def test_dynamic_denominator(tmp_path):
    hits = revised(tmp_path, [60, 40], [60, 60], "周二占本周 40%")
    assert any("50%" in h["reason"] and "60/120" in h["reason"] for h in hits)


def test_cell_units_and_edited_notes(tmp_path):
    hits = revised(tmp_path, "128 人", "126 人", "讲稿仍有 128 人。", note=True, cell=True)
    assert any(h["location"] == "notes" and h["found"] == "128" for h in hits)


def test_strict_and_delivery(tmp_path):
    src = tmp_path / "case.md"
    src.write_text(
        "# 观测记录\n周二确认到场 1280 人。\n\n| 星期 | 人数 |\n|---|---|\n|周一|980|\n|周二|1280|\n", encoding="utf-8"
    )
    entries = drafts(src)
    configure(entries, {"1": {"chart": "column", "notes": "周二确认报到的人数为 1280 人。"}})
    deck = tmp_path / "initial.pptx"
    build_slides.build(entries, deck, source=src)
    num = next(s.shape_id for s in Presentation(deck).slides[0].shapes if s.has_chart)
    ops = {"1": [dict(id=num, series=1, expected=[980, 1280], values=[980, 1260])]}
    with pytest.raises(ValueError, match="stale"):
        revise(deck, tmp_path / "blocked.pptx", objects=ops, strict_impact=True, visual=False)
    assert not list(tmp_path.glob("blocked.*"))
    for path in ("blocked.pptx", "blocked.original.pptx", "blocked.comparison", "blocked.changes.json"):
        with pytest.raises(ValueError, match="diagnostic path"):
            revise(
                deck,
                tmp_path / "blocked.pptx",
                objects=ops,
                strict_impact=True,
                impact_report=tmp_path / path / "blocked.json",
            )
    assert not list(tmp_path.glob("blocked.*"))
    diagnostic = tmp_path / "diagnostic.json"
    with pytest.raises(ValueError, match="stale"):
        revise(deck, tmp_path / "blocked.pptx", objects=ops, strict_impact=True, impact_report=diagnostic)
    assert "direct_old_value" in diagnostic.read_text(encoding="utf8")
    assert not list(tmp_path.glob("blocked.*"))
    out = tmp_path / "blocked.pptx"
    revise(deck, out, objects=ops, visual=False)
    assert any(i["code"] == "CHART_INDICATOR_MISMATCH" for i in audit_pptx(out, set())["issues"])


def test_rounding_and_category_boundaries():
    assert same_number("71.09999999999999", "71.1") and not same_number("71.1000001", "71.1")

    def check(labels, value):
        issues = []
        check_indicator_chart_consistency(
            [
                {"chart": {"series": [{"label": "人数", "points": labels}], "title": ""}},
                {"name": "Indicator 1 value", "text": value},
                {"name": "Indicator 1 label", "text": "11 月到场"},
            ],
            lambda *args: issues.append(args),
        )
        return issues

    assert not check([("1月", "88"), ("2月", "128")], "128 人")
    assert check([("1月", "88"), ("11月", "126")], "128 人")
    assert not check([("11月", "11.5")], "12 人")


def test_foreign_trial_and_partial_publish(tmp_path, monkeypatch):
    source = tmp_path / "src.md"
    source.write_text("# 任务\n本页用来核对临时文件。", encoding="utf-8")
    sentinel = tmp_path / "out.autofit.pptx"
    sentinel.write_bytes(b"unrelated")

    def broken(*args):
        raise RuntimeError("test abort")

    monkeypatch.setattr(build_slides, "_auto_fit_pass", broken)
    dest = tmp_path / "out.pptx"
    with pytest.raises(RuntimeError, match="test abort"):
        build_slides.build(drafts(source), dest, source=source, auto_fit=True)
    assert not dest.exists() and not dest.with_suffix(".script.json").exists()
    assert sentinel.read_bytes() == b"unrelated"
    first, second = tmp_path / "a.docx", tmp_path / "b.pdf"
    with pytest.raises(FileExistsError):
        with new_outputs(first, second) as (a, b):
            a.write_bytes(b"new")
            b.write_bytes(b"new")
            second.write_bytes(b"concurrent")
    assert not first.exists() and second.read_bytes() == b"concurrent"


def test_auto_fit_real_overlap_does_not_delete(tmp_path):
    prs = Presentation()
    s = prs.slides.add_slide(prs.slide_layouts[6])
    kit.add_textbox(s, 1, 1, 5, 1, "标题")
    kit.add_textbox(s, 1, 1.6, 5, 1, "正文")
    dst = tmp_path / "demo.pptx"
    prs.save(dst)
    foreign = tmp_path / "demo.autofit.pptx"
    foreign.write_bytes(b"manual")
    assert build_slides._auto_fit_pass(dst, None, None) == 1
    assert foreign.read_bytes() == b"manual"


def test_template_brand_per_slide(tmp_path):
    tpl = Presentation()
    photo = tmp_path / "photo.png"
    Image.new("RGB", (50, 50), "#934251").save(photo)
    cover = tpl.slides.add_slide(tpl.slide_layouts[0])
    cover.shapes.add_picture(str(photo), 0, 0, width=Inches(5.5), height=tpl.slide_height)
    part = cover.shapes.add_shape(1, Inches(5.5), 0, Inches(4.5), tpl.slide_height)
    part.fill.solid()
    part.fill.fore_color.rgb = RGBColor.from_string("102955")
    for i in range(2):
        slide = tpl.slides.add_slide(tpl.slide_layouts[1])
        slide.shapes.add_picture(str(photo), Inches(9), 0, Inches(0.5), Inches(0.5))
    path = tmp_path / "school.pptx"
    tpl.save(path)
    source = tmp_path / "s.md"
    source.write_text("# 汇报\n演示材料\n# 核对\n一段文字。\n# 讨论\n第二个问题。", encoding="utf-8")
    out = tmp_path / "new.pptx"
    plan = build_slides.build(drafts(source), out, source=source, template=path)
    assert plan[0]["region"][0] > 5.5 and plan[0]["ink"] == "FFFFFF"
    d = Presentation(out)
    for sh in list(d.slides[2].shapes):
        if sh.name.startswith("Template art "):
            sh._element.getparent().remove(sh._element)
    d.save(out)
    issues = audit_pptx(out, set(), template_path=path)["issues"]
    assert [i["slide"] for i in issues if i["code"] == "MISSING_TEMPLATE_ART"] == [3]
    with pytest.raises(FileNotFoundError):
        audit_pptx(out, set(), template_path=tmp_path / "none.pptx")


def test_no_automatic_vertical_layout():
    prs = Presentation()
    for layout in prs.slide_layouts:
        for ph in layout.placeholders:
            if ph.placeholder_format.idx == 1:
                ph._element.xpath(".//a:bodyPr")[0].set("vert", "eaVert")
                break
    try:
        picked = choose(prs, {"body": ["横排"]}, "content", None)
    except ValueError as exc:
        assert "no usable" in str(exc)
    else:
        assert not vertical(picked)


def test_six_step_connections_and_dense_layers(tmp_path):
    prs = Presentation()
    s = prs.slides.add_slide(prs.slide_layouts[6])
    kit.add_flow_diagram(s, 0.5, 0.8, 9, 5, [{"title": "阶段" + str(n)} for n in range(6)])
    kit.add_timeline_diagram(
        prs.slides.add_slide(prs.slide_layouts[6]),
        0.5,
        0.5,
        9,
        5,
        [{"date": f"2026 年 {n} 月 23 日", "title": "交付日"} for n in range(6, 12)],
    )
    layer = prs.slides.add_slide(prs.slide_layouts[6])
    kit.add_layers_diagram(
        layer, 0.5, 1, 9, 5, [{"name": str(n), "items": ["DocumentProcessingQueue"] + ["复核"] * 5} for n in range(5)]
    )
    out = tmp_path / "flow.pptx"
    prs.save(out)
    with ZipFile(out) as z:
        xml = z.read("ppt/slides/slide1.xml")
        assert all(xml.count(t) == 5 for t in (b"<p:cxnSp>", b"<a:stCxn ", b"<a:endCxn "))
        assert xml.count(b"<p:grpSp>") == 6
    assert sum("DocumentProcessingQueue" in sh.text for sh in layer.shapes if sh.has_text_frame) == 5
    assert not any(i["code"] == "CJK_LATIN_MISMATCH" for i in audit_pptx(out, set())["issues"])


def test_pdf_text_loss_radicals_and_digits():
    assert missing_text_warnings(["只看岸线，算不出水量"], "只看岸线，算", 1)
    assert not missing_text_warnings(["先找同一处岬角"], "先找同⼀处岬⻆", 1)
    with pymupdf.open() as d:
        page = d.new_page()
        page.insert_text((60, 100), "9", fontsize=40)
        page.insert_text((66, 105), "8", fontsize=40)
        page.insert_text((50, 155), "128", fontsize=16)
        page.insert_text((50, 176), "人参加", fontsize=16, fontname="china-ss")
        assert rendered_overlap_warnings(page, 1)
        assert split_unit_warnings(page, 1)


def test_explicit_cross_page_review_does_not_change_other_slides(tmp_path):
    deck = Presentation()
    chart_page = deck.slides.add_slide(deck.slide_layouts[6])
    chart = kit.add_chart(chart_page, 1, 2, 6, 4, ["A", "B"], {"数量": [1, 1280]})
    assert list(chart.series[0].values) == [1, 1280]
    other = deck.slides.add_slide(deck.slide_layouts[6])
    kit.add_textbox(other, 0, 0, 7, 1, "保留页 1280 人")
    src = tmp_path / "src.pptx"
    out = tmp_path / "out.pptx"
    deck.save(src)
    stats = revise(
        src,
        out,
        objects={
            "1": [{"id": chart_page.shapes[-1].shape_id, "series": 1, "expected": [1, 1280], "values": [1, 1260]}]
        },
        visual=False,
        impact_pages="2",
        keep="2",
    )
    assert [x["slide"] for x in stats["impact_review"]] == [2]
    with ZipFile(src) as a, ZipFile(out) as b:
        assert a.read("ppt/slides/slide2.xml") == b.read("ppt/slides/slide2.xml")


def test_verify_render_rejects_loss_before_publication(tmp_path, monkeypatch):
    import inspect_pptx

    src = tmp_path / "test.md"
    src.write_text("# 样稿\n原文末尾不可丢失。", encoding="utf8")
    monkeypatch.setattr(
        inspect_pptx, "inspect", lambda *a, **kw: dict(issues=[], warnings=[{"code": "MISSING_RENDERED_TEXT"}])
    )
    dest = tmp_path / "test.pptx"
    with pytest.raises(ValueError, match="MISSING_RENDERED_TEXT"):
        build_slides.build(drafts(src), dest, source=src, verify_engine="auto")
    assert not dest.exists() and not dest.with_suffix(".script.json").exists()


def test_explicit_template_not_found(tmp_path):
    prs = Presentation()
    prs.slides.add_slide(prs.slide_layouts[6])
    path = tmp_path / "input.pptx"
    prs.save(path)
    with pytest.raises(FileNotFoundError):
        audit_pptx(path, set(), template_path=tmp_path / "absent.pptx")


def test_dark_template_and_chinese_milestones(tmp_path):
    from ppt_theme import extract_template_brand_color

    prs = Presentation()
    for layout in prs.slide_layouts:
        fill = layout.background.fill
        fill.solid()
        fill.fore_color.rgb = RGBColor.from_string("10192B")
    prs.slides.add_slide(prs.slide_layouts[0])
    template = tmp_path / "night.pptx"
    prs.save(template)
    src = tmp_path / "notes.md"
    src.write_text("# 预告\n进度信息\n# 时间\n接下来两个阶段。", encoding="utf8")
    entries = drafts(src)
    configure(
        entries,
        {
            "2": {
                "diagram": {
                    "kind": "timeline",
                    "events": [
                        {"date": "2026 年 12 月 23 日", "title": "记录"},
                        {"date": "2027 年 1 月 3 日", "title": "复核"},
                    ],
                }
            }
        },
    )
    out = tmp_path / "result.pptx"
    build_slides.build(entries, out, template=template, source=src)
    assert not audit_pptx(out, set())["errors"]
    assert next(
        s for s in Presentation(out).slides[1].shapes if getattr(s, "text", "") == "记录"
    ).text_frame.paragraphs[0].runs[0].font.color.rgb == RGBColor.from_string("FFFFFF")
    img = tmp_path / "banner.png"
    Image.new("RGB", (160, 90), "#591195").save(img)
    from copy import deepcopy

    picture = prs.slides[0].shapes.add_picture(str(img), 0, 0, prs.slide_width, prs.slide_height)
    layout = prs.slide_layouts[0]
    _, rid = layout.part.get_or_add_image_part(str(img))
    el = deepcopy(picture._element)
    from pptx.oxml.ns import qn

    el.xpath(".//a:blip")[0].set(qn("r:embed"), rid)
    layout.shapes._spTree.append(el)
    prs.save(template)
    assert extract_template_brand_color(template) == "591195"


def test_decimals_dont_hide_a_stale_difference(tmp_path):
    hits = revised(tmp_path, [62, 71.1], [62, 71], "两个时间点相差 9.1 秒。")
    assert [h["kind"] for h in hits] == ["derived_diff"]
    assert "变更后为 9" in hits[0]["reason"]


def test_dangerously_dense_layout_rejected(tmp_path):
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    with pytest.raises(ValueError, match="dense|exceeds"):
        kit.add_compare_diagram(slide, 0, 0, 9, 5, [dict(title="试验", points=["不可容纳的描述" * 60] * 6)] * 4)
    with pytest.raises(ValueError, match="exceeds"):
        kit.add_flow_diagram(slide, 0, 0, 9, 4, [dict(title="特别长" * 50), dict(title="终点")])


@pytest.mark.parametrize("symbol", ["¥", "￥", "$", "€", "£"])
def test_currency_cell_prefix(tmp_path, symbol):
    hits = revised(tmp_path, symbol + "1,280", symbol + "1,260", "金额 1,280 元", cell=True)
    assert any(h["kind"] == "direct_old_value" for h in hits)


@pytest.mark.parametrize(
    "label,old,new,shown",
    [
        ("上座率(%)", 0.711, 0.7, "71.1%"),
        ("上座率（％）", 0.7114, 0.7, "71.1％"),
        ("变化率(%)", -0.125, -0.1, "−12.5%"),
        ("变化率(‰)", 0.0125, 0.01, "12.5‰"),
    ],
)
def test_fractional_series_stale_notes(tmp_path, label, old, new, shown):
    deck = Presentation()
    slide = deck.slides.add_slide(deck.slide_layouts[6])
    kit.add_chart(slide, 1, 2, 6, 4, ["周二", "周三"], {label: [old, 0.6]})
    op = {"1": [dict(id=slide.shapes[-1].shape_id, series=1, expected=[old, 0.6], values=[new, 0.6])]}
    kit.add_notes(slide, "周二上座率 " + shown)
    kit.add_textbox(slide, 0, 0, 3, 1, shown).name = "Indicator 1 value"
    kit.add_textbox(slide, 0, 1, 3, 1, "周二").name = "Indicator 1 label"
    src, dst = tmp_path / "src.pptx", tmp_path / "dst.pptx"
    deck.save(src)
    with pytest.raises(ValueError, match="stale"):
        revise(src, dst, objects=op, strict_impact=True)
    assert not list(tmp_path.glob("dst.*"))
    result = revise(src, dst, objects=op, visual=False)
    assert {h["location"] for h in result["impact_review"]} == {"notes", "shape:Indicator 1 value"}
    assert any(i["code"] == "CHART_INDICATOR_MISMATCH" for i in audit_pptx(dst, set())["issues"])


def test_inherit_denominator_from_edited_page(tmp_path):
    deck = Presentation()
    summary = deck.slides.add_slide(deck.slide_layouts[6])
    kit.add_textbox(summary, 1, 1, 7, 1, "周二使用率 32.0%，空余 2,720 席")
    slide = deck.slides.add_slide(deck.slide_layouts[6])
    kit.add_textbox(slide, 0, 0, 7, 1, "合计 4,000 席")
    kit.add_chart(slide, 1, 2, 6, 4, ["周一", "周二"], {"使用量": [1100, 1280]})
    ops = {"2": [dict(id=slide.shapes[-1].shape_id, series=1, expected=[1100, 1280], values=[1100, 1260])]}
    src, out = tmp_path / "src.pptx", tmp_path / "out.pptx"
    deck.save(src)
    report = revise(src, out, objects=ops, visual=False, keep="1", impact_pages="1")
    assert {(r["slide"], r["kind"]) for r in report["impact_review"]} == {
        (1, "derived_percentage"),
        (1, "derived_complement"),
    }


@pytest.mark.parametrize(
    "label,values,statement,mismatch",
    [
        ("飞行距离(m)", ["200", "250"], "F2 飞行距离为 266 米", True),
        ("飞行距离(m)", ["200", "250"], "最大航程 266 m", True),
        ("飞行距离(m)", ["200", "250"], "最大航程 250 m", False),
        ("飞行距离(m)", ["200", "250"], "F2 高度 266 m", False),
        ("飞行距离(m)", ["200", "250"], "F2 航程 266 m/s", False),
        ("温度变化(°C)", ["-5", "-10"], "F2 温度变化 −12.5 ℃", True),
        ("延迟(ms)", ["10", "25"], "F2 实测延迟 30 毫秒", True),
        ("耗时(秒)", ["10", "25"], "F2 耗时 30 ms", False),
        ("上座率(%)", ["0.6", "0.711"], "F2 上座率 71.1%", False),
        ("上座率(%)", ["0.6", "0.700"], "F2 上座率 71.1%", True),
        ("上座率(%)", ["0.6", "0.700"], "F2 同比 71.1%", False),
    ],
)
def test_measured_statements(label, values, statement, mismatch):
    from chart_review import check_chart_statements

    issues = []
    series = dict(label=label, points=list(zip(["F1", "F2"], values)))
    check_chart_statements([dict(chart=dict(series=[series]))], statement, lambda *args: issues.append(args))
    assert bool(issues) == mismatch
    if issues:
        assert issues[0][0] == "CHART_INDICATOR_MISMATCH"


def test_publish_tree_race(tmp_path):
    folder = tmp_path / "result.comparison"
    output = tmp_path / "result.pptx"
    with pytest.raises(FileExistsError):
        with new_outputs(output, directories=[folder]) as (file, tree):
            file.write_bytes(b"mine")
            tree.mkdir()
            (tree / "preview.png").write_bytes(b"preview")
            folder.mkdir()
            (folder / "other").write_bytes(b"other")
    assert (folder / "other").read_bytes() == b"other"
    assert not output.exists() and not (folder / "preview.png").exists()


def test_interframe_collision_and_strict_clipping(tmp_path):
    from inspect_pptx import render_pdf_previews

    deck = Presentation()
    slide = deck.slides.add_slide(deck.slide_layouts[6])
    kit.add_textbox(slide, 0.8, 1.0, 3.0, 0.8, "First row\nClosing ABC777")
    kit.add_textbox(slide, 0.8, 1.9, 3.0, 0.8, "Next rectangle")
    kit.add_textbox(slide, 0.8, 7.45, 3.0, 0.8, "超出页面裁切内容")
    src = tmp_path / "src.pptx"
    deck.save(src)
    for i, last_y in enumerate([120, 147]):
        pdf = tmp_path / f"test{i}.pdf"
        with pymupdf.open() as doc:
            page = doc.new_page(width=720, height=540)
            for y, value in [(96, "First row"), (last_y, "Closing ABC777"), (174, "Next rectangle")]:
                page.insert_text((78, y), value, fontsize=18)
            doc.save(pdf)
        report = render_pdf_previews(pdf, tmp_path / str(i), source=src, strict=True, make_sheet=False)
        assert report["design"]["overlap_slides"] == ([1] if i else [])
        assert any(r["code"] == "MISSING_RENDERED_TEXT" for r in report["issues"])


def test_wide_template_reflows_only_automatic_slots(tmp_path):
    tpl = Presentation()
    tpl.slide_width = Inches(13.33)
    tpl.slides.add_slide(tpl.slide_layouts[1])
    src, template = tmp_path / "case.md", tmp_path / "tpl.pptx"
    tpl.save(template)
    src.write_text(
        "# 试飞\n介绍。\n\n# 航程最长的一次，终点仍在原场地\n结论。\n\n|次序|航程|\n|---|---|\n|A|10|\n",
        encoding="utf8",
    )
    for mode, layout in [("auto", None), ("fixed", "1:4")]:
        path = tmp_path / f"{mode}.pptx"
        build_slides.build(drafts(src), path, source=src, template=template, layout=layout)
        slide = Presentation(path).slides[1]
        assert (slide.shapes.title.width > Inches(10)) == (layout is None)
        assert any(s.has_table for s in slide.shapes)


def test_dark_table_and_cjk_headings():
    from diagrams import _heading

    deck = Presentation()
    page = deck.slides.add_slide(deck.slide_layouts[6])
    build_slides.evidence(
        page, {"canvas_color": "121D30", "table": [["项目"], ["甲"], ["乙"], ["丙"]], "emphasize": "丙"}, (1, 1, 7, 4)
    )
    table = page.shapes[-1].table
    colors = [str(row.cells[0].fill.fore_color.rgb) for row in table.rows]
    assert "FFFFFF" not in colors and len(set(colors)) == 4
    assert str(table.cell(2, 0).text_frame.paragraphs[0].runs[0].font.color.rgb) == "DFEAF3"
    for label in ("统一受理与资源排期确认", "登记补充材料的预计返回时间", "多团队复核并组织跨区域评审"):
        text, size = _heading(label, 1.72, 0.46, 12.5)
        assert size >= 10 and text.replace("\n", "") == label
        assert min(map(len, text.splitlines())) >= 2
