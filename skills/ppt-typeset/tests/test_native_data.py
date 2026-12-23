"""Native object-level edits, chart isolation and visual preferences."""

from pathlib import Path
import sys
from zipfile import ZipFile

from pptx import Presentation
from pptx.util import Inches
import pytest

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
import ppt_kit as kit
from build_slides import build
from chart_review import read_chart
from check_pptx import audit_pptx
from inspect_style import inspect_slides
from office_check import check
from manage_slides import manage
from revise import revise
from sources import drafts
from story import configure


def fixture(root):
    d = Presentation()
    s = d.slides.add_slide(d.slide_layouts[6])
    group = s.shapes.add_group_shape()
    a = group.shapes.add_textbox(0, 0, Inches(2), Inches(0.45))
    a.text = "统计"
    b = s.shapes.add_textbox(Inches(4), 0, Inches(2), Inches(0.45))
    b.text = "统计"
    table = s.shapes.add_table(2, 2, 0, Inches(1), Inches(3), Inches(2))
    table.table.cell(1, 1).text = "10"
    kit.add_chart(s, 4, 1, 5, 4, ["甲", "乙"], {"记录": [10, 20]})
    kit.add_notes(s, "建议 20 秒。原有讲稿。")
    file = root / "input.pptx"
    d.save(file)
    return file, [
        {"id": a.shape_id, "old": "统计", "new": "对比"},
        {"id": table.shape_id, "cell": [2, 2], "old": "10", "new": "14"},
        {"id": s.shapes[-1].shape_id, "series": 1, "expected": [10, 20], "values": [14, 20]},
    ]


def test_copy_edit_isolated(tmp_path):
    src, edits = fixture(tmp_path)
    repeated = tmp_path / "repeated.pptx"
    manage(src, repeated, order="1,1")
    result = tmp_path / "new.pptx"
    revise(repeated, result, objects={"2": edits}, keep="1", visual=False)
    before = inspect_slides(repeated)["slides"]
    after = inspect_slides(result)["slides"]
    assert before["1"] == after["1"]
    first, second = after["1"], after["2"]
    assert first[-1]["chart"]["workbook"] != second[-1]["chart"]["workbook"]
    assert second[0]["shape_id"] == edits[0]["id"]
    assert [x["text"] for x in second[:2]] == ["对比", "统计"]
    assert second[2]["rows"][1][1] == "14"
    with ZipFile(result) as z, ZipFile(repeated) as orig:
        assert z.read("ppt/slides/slide1.xml") == orig.read("ppt/slides/slide1.xml")
        assert z.read(first[-1]["chart"]["workbook"]) == orig.read(first[-1]["chart"]["workbook"])
        chart = read_chart(z, second[-1]["chart"]["part"])
        assert not chart["problems"] and float(chart["series"][0]["points"][0][1]) == 14


def test_reject_stale_ambiguous_or_protected(tmp_path):
    src, edits = fixture(tmp_path)
    out = tmp_path / "bad.pptx"
    for row in [
        dict(edits[2], expected=[9, 20]),
        dict(edits[2], values=[1]),
        dict(edits[2], values=[True, 20]),
        dict(edits[1], cell=[0, 1]),
        dict(edits[0], id=1234),
        dict(edits[0], old="不同"),
    ]:
        with pytest.raises(ValueError):
            revise(src, out, objects={"1": [row]}, visual=False)
        assert not out.exists()
    with pytest.raises(ValueError):
        revise(src, out, objects={"1": edits}, keep="1", visual=False)


def test_indicators_and_tones(tmp_path):
    src = tmp_path / "metrics.md"
    src.write_text("# 站点比较\n两次记录。\n\n| 地点 | 人数 |\n|---|---|\n| 甲 | 12 |\n| 乙 | 18 |")
    entries = drafts(src)
    points = [
        {"value": "12 人", "label": "甲站"},
        {"value": "18 人", "label": "乙站", "detail": "仅上午"},
        {"value": "6 人", "label": "差额"},
    ]
    configure(entries, {"1": {"chart": "column", "indicators": points, "primary": 2, "emphasize": "乙"}})
    for tone in ("plain", "vivid"):
        dest = tmp_path / (tone + ".pptx")
        r = build(entries, dest, source=src, tone=tone)
        assert r[0]["tone"] == tone and "仅上午" in r[0]["notes"]
        s = Presentation(dest).slides[0]
        assert any(x.has_chart for x in s.shapes)
        assert all(any(x.has_text_frame and x.text == v["value"] for x in s.shapes) for v in points)
        assert not audit_pptx(dest, set())["errors"]
    assert (tmp_path / "plain.pptx").read_bytes() != (tmp_path / "vivid.pptx").read_bytes()
    for bad in [
        {"primary": 3},
        {"indicators": points, "primary": 4},
        {"indicators": points * 2},
        {"indicators": [{"value": 1}]},
    ]:
        with pytest.raises(ValueError):
            configure(drafts(src), {"1": bad})


def test_surface_is_an_explicit_local_choice(tmp_path):
    src = tmp_path / "story.md"
    src.write_text("# 观察\n第一次试飞。\n# 证据\n第二次试飞。\n# 结论\n只比较本次结果。")
    rows = drafts(src)
    configure(
        rows,
        {
            "1": {"highlight": ["1 米", "高度"]},
            "2": {"highlight": ["2 米", "高度"], "surface": "band"},
            "3": {"indicators": [{"label": "高度", "value": "3 米"}]},
        },
    )
    out = tmp_path / "data.pptx"
    build(rows, out, source=src, tone="vivid")
    assert [sum(x.name == "Metric background" for x in s.shapes) for s in Presentation(out).slides] == [
        0,
        1,
        0,
    ]
    with pytest.raises(ValueError):
        configure(drafts(src), {"1": {"surface": "band"}})


def test_group_art_and_picture_replacement(tmp_path):
    from PIL import Image

    src = tmp_path / "layout.md"
    src.write_text("# 说明\n模板原图。")
    d = Presentation()
    s = d.slides.add_slide(d.slide_layouts[6])
    p = tmp_path / "p.png"
    Image.new("RGB", (100, 100), "red").save(p)
    q = tmp_path / "q.png"
    Image.new("RGB", (200, 100), "blue").save(q)
    group = s.shapes.add_group_shape()
    for x in (4, 6):
        group.shapes.add_picture(str(p), Inches(x), Inches(2), Inches(1))
    template = tmp_path / "template.pptx"
    d.save(template)
    deck = tmp_path / "deck.pptx"
    item = drafts(src)[0]
    item.update(example=1, keep_shapes=[group.shape_id], region=[0.5, 1, 3, 4])
    build([item], deck, source=src, template=template)
    original = Presentation(deck).slides[0].shapes[0].shapes
    assert len(original) == 2 and not check(deck)
    ident = original[0].shape_id
    result = tmp_path / "retouched.pptx"
    revise(
        deck,
        result,
        images={"1": {f"#{ident}": {"path": str(q), "alt": "替代图", "fit": "cover", "point": [1, 0]}}},
        visual=False,
    )
    obj = Presentation(result).slides[0].shapes[0].shapes
    assert obj[0].crop_left == 0.5 and obj[0].crop_right == 0
    assert obj[0].width == original[0].width and obj[1].image.blob == p.read_bytes()
    assert obj[0].image.blob == q.read_bytes()
    assert obj[0]._element.xpath(".//p:cNvPr/@descr") == ["替代图"]


def test_edit_formula_cell_fails(tmp_path):
    from io import BytesIO
    from lxml import etree as E

    src, edits = fixture(tmp_path)
    bad = tmp_path / "formula.pptx"
    with ZipFile(src) as z, ZipFile(bad, "w") as dst:
        for name in z.namelist():
            b = z.read(name)
            if name.endswith(".xlsx"):
                buf = BytesIO()
                with ZipFile(BytesIO(b)) as wb, ZipFile(buf, "w") as out:
                    for part in wb.namelist():
                        blob = wb.read(part)
                        if part == "xl/worksheets/sheet1.xml":
                            t = E.fromstring(blob)
                            c = t.find(".//{*}c[@r='B2']")
                            e = E.Element("{http://schemas.openxmlformats.org/spreadsheetml/2006/main}f")
                            e.text = "5+5"
                            c.insert(0, e)
                            blob = E.tostring(t)
                        out.writestr(part, blob)
                b = buf.getvalue()
            dst.writestr(name, b)
    with pytest.raises(ValueError, match="Formula"):
        revise(bad, tmp_path / "wrong.pptx", objects={"1": [edits[2]]}, visual=False)
    assert not (tmp_path / "wrong.pptx").exists()


def test_native_empty_cell_and_shortcut_checks(tmp_path):
    src, edits = fixture(tmp_path)
    out = tmp_path / "cell.pptx"
    spec = dict(edits[1], cell=[1, 1], old="", new="地点")
    revise(src, out, objects={"1": [spec]}, visual=False)
    assert (
        next(t for t in Presentation(out).slides[0].shapes if t.has_table).table.cell(0, 0).text
        == "地点"
    )
    with pytest.raises(ValueError):
        configure([{}], {"1": {"indicator_layout": "rail"}})


def test_vivid_uses_height_without_band(tmp_path):
    src = tmp_path / "sample.md"
    src.write_text("# 现场\n分时记录。\n\n| 时间 | 人数 |\n|---|---|\n| 上午 | 5 |\n| 下午 | 7 |")
    entries = drafts(src)
    configure(
        entries,
        {
            "1": {
                "indicators": [{"value": "5 人", "label": "上午"}, {"value": "7 人", "label": "下午"}],
                "chart": "column",
                "primary": 2,
            }
        },
    )
    heights = []
    for tone in ("plain", "vivid"):
        dest = tmp_path / (tone + ".pptx")
        plan = build(entries, dest, source=src, tone=tone)
        assert plan[0]["indicator_layout"] == ("rail" if tone == "vivid" else "row")
        page = Presentation(dest).slides[0]
        heights.append(next(s.height for s in page.shapes if s.has_chart))
        assert all(s.name != "Metric background" for s in page.shapes)
    assert heights[1] > heights[0]


def test_shared_chart_guard_and_consistency(tmp_path):
    src, edits = fixture(tmp_path)
    # Make the existing category table unambiguously match the chart.
    d = Presentation(src)
    t = next(obj.table for obj in d.slides[0].shapes if obj.has_table)
    t.cell(0, 0).text = "类别"
    t.cell(0, 1).text = "记录"
    t.cell(1, 0).text = "甲"
    from copy import deepcopy

    t._tbl.append(deepcopy(t._tbl.tr_lst[1]))
    t.cell(2, 0).text = "乙"
    t.cell(2, 1).text = "20"
    d.save(src)
    out = tmp_path / "bad.pptx"
    with pytest.raises(ValueError, match="table and chart"):
        revise(src, out, objects={"1": [edits[2]]}, visual=False)
    assert not out.exists()
    good = tmp_path / "good.pptx"
    revise(src, good, objects={"1": edits[1:]}, visual=False)
    assert not check(good)


@pytest.mark.parametrize(
    "palette, accent, expected",
    [(None, None, "165B45"), ("swiss_slate", None, "1E3A5F"), ("forest_jade", "65205A", "65205A")],
)
def test_auto_uses_one_accent_for_metrics_chart_and_table(tmp_path, palette, accent, expected):
    import json

    examples = Path(__file__).resolve().parents[1] / "examples"
    src = examples / "metrics.md"
    entries = drafts(src)
    directions = json.loads((examples / "indicators.json").read_text(encoding="utf-8"))
    if accent:
        for n in ("2", "3"):
            directions[n]["accent"] = accent
    configure(entries, directions)
    dest = tmp_path / "single.pptx"
    plan = build(entries, dest, source=src, style="business", palette=palette)
    assert all(entry["tone"] == "auto" for entry in plan)
    slides = Presentation(dest).slides
    metric = next(s for s in slides[1].shapes if s.name == "Indicator 1 value")
    chart = next(s.chart for s in slides[1].shapes if s.has_chart)
    table = next(s.table for s in slides[2].shapes if s.has_table)
    assert str(metric.text_frame.paragraphs[0].runs[0].font.color.rgb) == expected
    assert str(chart.series[0].points[1].format.fill.fore_color.rgb) == expected
    assert str(table.cell(3, 0).text_frame.paragraphs[0].runs[0].font.color.rgb) == expected
