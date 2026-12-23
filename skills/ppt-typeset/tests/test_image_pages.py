from pathlib import Path
import sys
from zipfile import ZipFile
from PIL import Image
from pptx import Presentation
from pptx.util import Inches
import pytest

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
from build_slides import build
from sources import drafts
from check_pptx import audit_pptx
from office_check import check


def source(root):
    for i, col in enumerate(["red", "green", "blue"]):
        Image.new("RGB", (120, 100), col).save(root / f"{i}.jpg")
    path = root / "a.md"
    path.write_text("# 对比\n看同一地标。\n![早](0.jpg)\n![晚](1.jpg)\n来源 NASA")
    return path


def test_pair(tmp_path):
    src = source(tmp_path)
    for spec in (None, "compare"):
        dest = tmp_path / f"{spec}.pptx"
        entries = drafts(src)
        assert len(entries) == 1
        if spec:
            entries[0]["visual"] = spec
        plan = build(entries, dest, source=src)
        assert len(plan[0]["pictures"]) == 2 and "NASA" in plan[0]["notes"]
        prs = Presentation(dest)
        imgs = [s for s in prs.slides[0].shapes if s._element.xpath(".//a:blip")]
        assert len(imgs) == 2 and imgs[0].width == imgs[1].width
        assert all(x.width > Inches(3) and x.crop_left == 0 for x in imgs)
        assert imgs[0].image.blob == (tmp_path / "0.jpg").read_bytes()
        assert not check(dest)
    assert len(drafts(src, image_group="single")) == 2


def test_continuations(tmp_path):
    src = source(tmp_path)
    src.write_text("# 现场\n![现场](0.jpg)\n" + "仅限现场样本，结果不能推广。" * 24)
    items = drafts(src, "reading")
    assert len(items) >= 3 and sum("figure" in e for e in items) == 1
    assert "".join("".join(e["body"]) for e in items) == "仅限现场样本，结果不能推广。" * 24


def test_audit(tmp_path):
    source(tmp_path)
    prs = Presentation()
    for i in range(3):
        s = prs.slides.add_slide(prs.slide_layouts[6])
        pic = s.shapes.add_picture(str(tmp_path / "0.jpg"), Inches(0.7), Inches(2), Inches(1.3))
        pic._element.xpath(".//p:cNvPr")[0].set("descr", "测量图")
        s.shapes.add_textbox(Inches(0.5), Inches(7.3), Inches(7), Inches(0.2)).text = "图源 NASA"
    dest = tmp_path / "bad.pptx"
    prs.save(dest)
    codes = {x["code"] for x in audit_pptx(dest, set(), require_notes=False)["issues"]}
    assert {"SMALL_FIGURE", "REPEATED_FIGURE", "SOURCE_AT_EDGE"} <= codes


def test_decor(tmp_path):
    src = source(tmp_path)
    d = Presentation()
    for i in range(3):
        s = d.slides.add_slide(d.slide_layouts[6])
        s.shapes.add_picture(str(tmp_path / "2.jpg"), Inches(9), Inches(0.1), Inches(0.6))
        s.shapes.add_textbox(Inches(1), Inches(3), Inches(4), Inches(1)).text = "DO NOT COPY"
        s.notes_slide.notes_text_frame.text = "PRIVATE"
    tpl = tmp_path / "ref.pptx"
    d.save(tpl)
    ref = tpl.read_bytes()
    dest = tmp_path / "out.pptx"
    build(drafts(src), dest, source=src, template=tpl, example=2)
    with ZipFile(dest) as z:
        assert not any(
            b"PRIVATE" in z.read(p) or b"DO NOT COPY" in z.read(p)
            for p in z.namelist()
            if p.endswith(".xml")
        )
    assert len([s for s in Presentation(dest).slides[0].shapes if s._element.xpath(".//a:blip")]) == 3
    assert tpl.read_bytes() == ref and not check(dest)
    with pytest.raises(ValueError):
        build(drafts(src), tmp_path / "bad.pptx", source=src, template=tpl, example=99)


def test_triple_and_focus(tmp_path):
    from story import configure

    src = source(tmp_path)
    src.write_text("# 证据\n![一](0.jpg)\n![二](1.jpg)\n![三](2.jpg)\n请核对。")
    entries = drafts(src)
    assert len(entries[0]["gallery"]) == 3
    configure(entries, {"1": {"point": [1, 0], "visual": "top", "highlight": ["4 米", "航程"]}})
    entries[0]["fit"] = "cover"
    plan = build(entries, tmp_path / "triple.pptx", source=src)
    assert "4 米" in plan[0]["notes"]
    slide = Presentation(tmp_path / "triple.pptx").slides[0]
    pics = [x for x in slide.shapes if x.name == "Figure"]
    assert len(pics) == 3 and all(p.crop_right == 0 and p.crop_top == 0 for p in pics)
    assert all(p.crop_left > 0 or p.crop_bottom > 0 for p in pics)
    for k, v in [
        ("point", [-1, 0.1]),
        ("keep_shapes", [1, 1]),
        ("highlight", ["缺项"]),
        ("region", [1, 2, 3, -1]),
        ("accent", "white"),
    ]:
        with pytest.raises(ValueError):
            configure(drafts(src), {"1": {k: v}})


def test_example_layer_order_and_opt_in(tmp_path):
    from pptx.enum.shapes import MSO_SHAPE

    src = source(tmp_path)
    d = Presentation()
    s = d.slides.add_slide(d.slide_layouts[0])
    cover = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, d.slide_width, d.slide_height)
    old = s.shapes.add_textbox(0, 0, Inches(3), Inches(1))
    old.text = "Private"
    tpl = tmp_path / "cover.pptx"
    d.save(tpl)
    entries = drafts(src)
    entries[0].update(example=1, keep_shapes=[cover.shape_id])
    dest = tmp_path / "composed.pptx"
    build(entries, dest, source=src, template=tpl)
    finished = Presentation(dest).slides[0]
    assert finished.shapes[0].name.startswith("Template art ")
    assert finished.shapes.title.text == "对比"
    entries[0]["keep_shapes"] = [old.shape_id]
    with pytest.raises(ValueError):
        build(entries, tmp_path / "bad.pptx", source=src, template=tpl)
    assert not (tmp_path / "bad.pptx").exists()


def test_source_quote_and_unavailable_image(tmp_path):
    src = source(tmp_path)
    src.write_text(
        "# 读图\n“水面减半，水量也减半。”\n写出资料名称。\n每项计 1 分。\n![缺图](missing.jpg)"
    )
    item = drafts(src)[0]
    assert item["unresolved_images"] == ["missing.jpg"]
    assert item["body"] == ["“水面减半，水量也减半。”", "写出资料名称。", "每项计 1 分。"]


def test_briefing_keeps_explicit_cover_and_speaker_notes(tmp_path):
    import subprocess, json

    src = source(tmp_path)
    src.write_text("# 题目\n导言。\n# 来历\n事实。\n# 证据\n![早](0.jpg)\n观察。")
    plan = tmp_path / "plan.json"
    plan.write_text(
        json.dumps({"1": {"role": "cover"}, "3": {"highlight": ["4 米", "航程"], "notes": "朗读数据。"}})
    )
    out = tmp_path / "out.pptx"
    subprocess.run(
        [
            sys.executable,
            str(Path(__file__).resolve().parents[1] / "scripts/build_slides.py"),
            str(src),
            "--plan",
            str(plan),
            "--scenario",
            "briefing",
            "-o",
            str(out),
        ],
        check=True,
    )
    rows = json.loads(out.with_suffix(".script.json").read_text())
    assert [r["original_page"] for r in rows] == [1, 3, 2]
    assert "朗读数据" in rows[1]["notes"]
