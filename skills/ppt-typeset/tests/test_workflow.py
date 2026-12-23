"""Regression cases from the macOS review, exercised in disposable directories."""

import os
import subprocess
import sys
from pathlib import Path
from unittest.mock import patch
from zipfile import ZipFile

import pymupdf
import pytest
from docx import Document
from lxml import etree as ET
from PIL import Image
from pptx import Presentation
from pptx.util import Inches

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))
import check_pptx as checker
import deck
import inspect_pptx as render
import inspect_style
import ppt_kit as kit
from build_slides import STYLES, build, times
from extract_template import extract_template
from revise import revise
from sources import drafts, read_chart


@pytest.fixture
def original(tmp_path):
    path = tmp_path / "input.pptx"
    p = Presentation()
    for i in range(3):
        slide = p.slides.add_slide(p.slide_layouts[6])
        kit.add_textbox(slide, 1, 2, 6, 1, ["第一页", "第二页", "TODO"][i])
        kit.add_notes(slide, f"讲解第 {i + 1} 页，建议 15 秒")
    p.save(path)
    return path


def rewrite(source, output, changes):
    with ZipFile(source) as old, ZipFile(output, "w") as new:
        for name in old.namelist():
            data = old.read(name)
            for key, fn in changes.items():
                if key == name:
                    data = fn(data)
            new.writestr(
                name.replace("slides/slide3.", "slides/slide4.").replace(
                    "_rels/slide3.", "_rels/slide4."
                ),
                data,
            )


def test_order_hidden_gaps_and_notes(original, tmp_path):
    path = tmp_path / "moved.pptx"

    def reorder(blob):
        root = ET.fromstring(blob)
        ids = root.find("{*}sldIdLst")
        ids.insert(0, ids[-1])
        return ET.tostring(root)

    def rename(b):
        return b.replace(b"slides/slide3.", b"slides/slide4.")

    rewrite(
        original,
        path,
        {
            "ppt/presentation.xml": reorder,
            "ppt/_rels/presentation.xml.rels": rename,
            "[Content_Types].xml": rename,
            "ppt/notesSlides/_rels/notesSlide3.xml.rels": rename,
            "ppt/slides/slide2.xml": lambda b: b.replace(b"<p:sld ", b'<p:sld show="0" '),
        },
    )
    style = inspect_style.inspect_slides(path)
    assert style["slides"]["1"][0]["text"] == "TODO"
    pages = style["order"]
    assert pages[2]["hidden"] and pages[0]["part"].endswith("slide4.xml")
    assert [p["slide"] for p in render.map_pages(pages, 2)] == [1, 2]
    with pytest.raises(ValueError):
        render.map_pages(pages, 1)
    info = checker.audit_pptx(path, set())
    assert [(i["code"], i["slide"]) for i in info["issues"]] == [("PLACEHOLDER_TEXT", 1)]
    assert extract_template(path, tmp_path / "assets")["order"] == pages


@pytest.mark.parametrize("kind", ["direct", "symlink", "hardlink"])
def test_refuse_alias(original, tmp_path, kind):
    dest = original if kind == "direct" else tmp_path / "out.json"
    if kind == "symlink":
        dest.symlink_to(original)
    if kind == "hardlink":
        os.link(original, dest)
    data = original.read_bytes()
    for name, flag in [("check_pptx.py", "--report"), ("inspect_style.py", "--json")]:
        result = subprocess.run(
            [sys.executable, str(ROOT / "scripts" / name), original, flag, dest],
            check=False,
            capture_output=True,
        )
        assert result.returncode != 0 and original.read_bytes() == data


def test_empty(tmp_path):
    path = tmp_path / "empty.pptx"
    Presentation().save(path)
    with pytest.raises(ValueError):
        checker.audit_pptx(path, set())


def test_delivery_and_geometry(tmp_path):
    p = Presentation()
    s = p.slides.add_slide(p.slide_layouts[6])
    kit.add_chrome(s, "首节", "4 比 3 版式", "1 / 1")
    assert all(
        sh.left + sh.width <= p.slide_width and sh.top + sh.height <= p.slide_height for sh in s.shapes
    )
    par = s.shapes.add_textbox(Inches(1), Inches(2), Inches(3), Inches(1)).text_frame.paragraphs[0]
    for chunk in ("TO", "DO", "函数C_ij取值 c_{2,0}"):
        par.add_run().text = chunk
    kit.add_textbox(s, 1, 2, 1, 0.1, "标题\n字", size_pt=9)
    kit.add_textbox(s, 9, 2, 5, 1, "outside")
    kit.add_notes(s, "本页讲 15 秒")
    out = tmp_path / "x.pptx"
    p.save(out)
    rep = checker.audit_pptx(out, set())
    codes = {i["code"] for i in rep["issues"]}
    assert {
        "PLACEHOLDER_TEXT",
        "CJK_FONT_UNRESOLVED",
        "OUT_OF_BOUNDS",
        "RAW_MATH_MARKUP",
        "POSSIBLE_OVERLAP",
        "SMALL_TEXT",
        "POSSIBLE_ORPHAN",
        "POSSIBLE_OVERFLOW",
    } <= codes
    assert "MISSING_NOTES" not in codes and "MISSING_DURATION" not in codes
    assert checker.RAW_MATH_RE.findall("函数C_ij取值 c_{2,0} user_id my_file") == ["C_ij", "c_{2,0}"]


def test_group_and_table(tmp_path):
    p = Presentation()
    s = p.slides.add_slide(p.slide_layouts[6])
    a = kit.add_textbox(s, 1, 1, 2, 1, "group")
    group = s.shapes.add_group_shape([a])
    group.left = Inches(3)
    group.width = Inches(4)
    t = kit.add_three_line_table(s, 1, 3, 4, 2, [["a"], ["b"], ["c"]])
    assert [ET.QName(el).localname for el in t.cell(0, 0)._tc.tcPr][:5] == [
        "lnL",
        "lnR",
        "lnT",
        "lnB",
        "solidFill",
    ]
    assert t.cell(1, 0)._tc.tcPr.xpath("a:lnB/a:noFill")
    path = tmp_path / "table.pptx"
    p.save(path)
    group, frame = inspect_style.inspect_slides(path)["slides"]["1"]
    assert group["bbox_in"]["x"] == 3 and group["bbox_in"]["w"] == 4
    assert frame["bbox_in"]["y"] == 3 and frame["rows"] == [["a"], ["b"], ["c"]]


def test_clear_shared_media_and_notes(tmp_path):
    path = tmp_path / "media.pptx"
    p = Presentation()
    img = tmp_path / "red.png"
    Image.new("RGB", (20, 10), "red").save(img)
    for _ in range(2):
        s = p.slides.add_slide(p.slide_layouts[6])
        kit.add_notes(s, "private")
        s.shapes.add_picture(str(img), 0, 0)
    kit.clear_slide_shapes(p.slides[0])
    kit.add_notes(p.slides[0], "new")
    p.save(path)
    with ZipFile(path) as z:
        assert deck.notes(z, "ppt/slides/slide1.xml") == "new"
        assert any("ppt/media/" in n for n in z.namelist())
    kit.clear_slide_shapes(p.slides[1], keep_notes=True)
    p.save(path)
    with ZipFile(path) as z:
        assert not any("ppt/media/" in n for n in z.namelist())
        assert deck.notes(z, "ppt/slides/slide2.xml") == "private"


def test_lock_and_package(original, tmp_path):
    target = tmp_path / "new.pptx"
    before = original.read_bytes()
    change = {"2": {"第二页": "修改页"}}
    with pytest.raises(ValueError):
        revise(original, target, change, keep="1-2", visual=False)
    with pytest.raises(ValueError):
        revise(original, target, {"2": {"unknown": "abc"}}, visual=False)
    assert not target.exists()
    rep = revise(original, target, change, keep="1,3", visual=False)
    assert rep["preserved"] == [1, 3]
    assert original.read_bytes() == before == Path(rep["backup"]).read_bytes()
    with ZipFile(original) as z, ZipFile(target) as other:
        assert [n for n in z.namelist() if z.read(n) != other.read(n)] == ["ppt/slides/slide2.xml"]
    with pytest.raises(FileExistsError):
        revise(original, target, change, visual=False)


def test_stale_pdf_and_private_stage(original, tmp_path, monkeypatch):
    path = tmp_path / "stale.pdf"
    path.write_bytes(b"old")
    monkeypatch.setenv("PPT_TYPESET_STAGE", str(tmp_path / "cache"))

    def fake(cmd, **kwargs):
        assert Path(cmd[2]).read_bytes() == original.read_bytes()
        assert Path(cmd[3]).read_bytes() == b""
        return subprocess.CompletedProcess(cmd, 0, "", "")

    exists = Path.exists
    with (
        patch("inspect_pptx.platform.system", return_value="Darwin"),
        patch.object(Path, "exists", lambda p: p.name == "Microsoft PowerPoint.app" or exists(p)),
        patch("inspect_pptx.subprocess.run", side_effect=fake),
    ):
        with pytest.raises(RuntimeError):
            render.export_to_pdf(original, path, "powerpoint")
    assert path.read_bytes() == b"old"
    assert not list((tmp_path / "cache").glob("*"))


def test_blank_preview_and_change(tmp_path):
    reports = []
    for i in (0, 1):
        folder = tmp_path / str(i)
        folder.mkdir()
        path = folder / "page.pdf"
        with pymupdf.open() as pdf:
            page = pdf.new_page()
            if i:
                page.insert_text((40, 50), "visible text", fontsize=36)
            pdf.save(path)
        reports.append(render.render_pdf_previews(path, folder, 72))
    assert reports[0]["issues"][0]["code"] == "NEAR_BLANK"
    assert render.compare(*reports, tmp_path)[0]["unexpected"]
    assert not render.compare(*reports, tmp_path, [1])[0]["unexpected"]
    assert not render.compare(reports[0], reports[0], tmp_path)


def test_styles_and_template(tmp_path, original):
    src = ROOT / "examples/brief.md"
    entries = drafts(src)
    assert sum(times(entries, 91)) == 91
    with pytest.raises(ValueError):
        times(entries, 1)
    for mode in (*STYLES, "template"):
        path = tmp_path / (mode + ".pptx")
        build(
            entries,
            path,
            source=src,
            style=mode,
            template=original if mode == "template" else None,
            seconds=91,
        )
        assert not checker.audit_pptx(path, set())["issues"]
        assert len(Presentation(path).slides) == 2
        with ZipFile(path) as z:
            assert "备选提问" in deck.notes(z, "ppt/slides/slide1.xml")
            if mode == "template":
                tree = ET.fromstring(z.read("ppt/slides/slide1.xml"))
                assert tree.find(".//{*}xfrm/{*}off") is not None
                assert not any(b"TODO" in z.read(n) for n in z.namelist())
                assert "docProps/thumbnail.jpeg" not in z.namelist()
                with ZipFile(original) as old:
                    assert old.read("ppt/theme/theme1.xml") == z.read("ppt/theme/theme1.xml")


def test_sources(tmp_path):
    word = tmp_path / "sample.docx"
    doc = Document()
    doc.add_heading("内容", 1)
    doc.add_paragraph("第一段文字。")
    table = doc.add_table(2, 2)
    table.cell(1, 0).text = "数值"
    image = tmp_path / "sample.png"
    Image.new("RGB", (100, 90), "blue").save(image)
    doc.add_picture(str(image))
    doc.save(word)
    entries = drafts(word)
    assert len(entries) == 2 and entries[1]["table"][1][0] == "数值"
    build(entries, tmp_path / "word.pptx", source=word)
    md = tmp_path / "img.md"
    md.write_text("# 标题\n图文 [出处](https://example.org)\n![图片](sample.png)")
    assert drafts(md)[0]["figure"][1] == "图片" and drafts(md)[0]["refs"] == ["https://example.org"]
    pdf = tmp_path / "test.pdf"
    with pymupdf.open() as doc:
        page = doc.new_page()
        page.insert_text((20, 30), "Sample title")
        page.insert_image(pymupdf.Rect(20, 50, 120, 140), filename=str(image))
        doc.save(pdf)
    items = drafts(pdf)
    assert items[0]["source"].endswith("p.1") and items[0]["figure"]
    build(items, tmp_path / "pdf.pptx", source=pdf)


def test_chart_data(tmp_path):
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    kit.add_chart(slide, 1, 1, 4, 3, ["A", "B"], {"Value": [1, 3]}, kind="line")
    path = tmp_path / "test.pptx"
    prs.save(path)
    with ZipFile(path) as z:
        data = read_chart(z.read("ppt/charts/chart1.xml"))
        assert data == dict(categories=["A", "B"], series={"Value": [1, 3]}, kind="line")


def test_native_template_and_table_continuation(original, tmp_path):
    path = tmp_path / "theme.potx"
    with ZipFile(original) as z, ZipFile(path, "w") as out:
        for name in z.namelist():
            blob = z.read(name)
            if name == "[Content_Types].xml":
                blob = blob.replace(
                    b"presentationml.presentation.main+xml", b"presentationml.template.main+xml"
                )
            out.writestr(name, blob)
    source = tmp_path / "many.md"
    source.write_text("## Test\n| A | B |\n|---|---|\n" + "".join(f"|{i}|{i}|\n" for i in range(9)))
    rows = drafts(source)
    assert len(rows) == 2 and rows[1]["table"][0] == ["A", "B"]
    out = tmp_path / "copy.pptx"
    build(rows, out, source=source, template=path, layout="1:2")
    assert len(Presentation(out).slides) == 2


def test_delivery_mode(original):
    command = [sys.executable, str(ROOT / "scripts/check_pptx.py"), original]
    assert subprocess.run(command + ["--strict"], check=False).returncode == 0
    assert subprocess.run(command + ["--delivery"], check=False).returncode == 2


def test_no_window_targeting():
    script = (ROOT / "scripts/render_ppt.applescript").read_text().lower()
    assert "active presentation" not in script
    assert "full name of targetdoc" in script
    assert "close presentation docname" in script


def test_visual_guard_preserves_input(original, tmp_path, monkeypatch):
    data = original.read_bytes()
    output = tmp_path / "candidate.pptx"

    def preview(*args, **kwargs):
        return dict(issues=[], changes=[dict(slide=1, unexpected=True)], pages_detail=[])

    monkeypatch.setattr("revise.inspect", preview)
    with pytest.raises(ValueError, match="visual differences"):
        revise(original, output, {"2": {"第二页": "后来"}})
    assert not output.exists()
    assert original.read_bytes() == data
    assert not list(tmp_path.glob("candidate.*"))
    revise(original, output, {"2": {"第二页": "后来"}}, visual=False)
    assert output.with_suffix(".original.pptx").read_bytes() == data


def test_missing_glyph_report(tmp_path, monkeypatch):
    pdf = tmp_path / "broken.pdf"
    with pymupdf.open() as doc:
        doc.new_page().insert_text((30, 50), "A")
        doc.save(pdf)
    monkeypatch.setattr(
        pymupdf.Page, "get_texttrace", lambda page: [{"font": "Missing", "chars": [(0x4E2D, 0)]}]
    )
    report = render.render_pdf_previews(pdf, tmp_path)
    assert any(i["code"] == "MISSING_GLYPH" for i in report["issues"])


def test_rebuild_drops_stale_media(tmp_path):
    deckpath = tmp_path / "clean.pptx"
    img = tmp_path / "only.png"
    Image.new("RGB", (40, 60), "orange").save(img)
    prs = Presentation()
    s = prs.slides.add_slide(prs.slide_layouts[6])
    s.shapes.add_picture(str(img), 0, 0)
    kit.add_notes(s, "old")
    kit.clear_slide_shapes(s)
    kit.add_textbox(s, 1, 1, 2, 1, "new")
    prs.save(deckpath)
    with ZipFile(deckpath) as z:
        assert not any(n.startswith(("ppt/media/", "ppt/notesSlides/")) for n in z.namelist())
        assert not deck.notes(z, "ppt/slides/slide1.xml")


def test_revise_images_and_notes_preserve_fonts_and_shared_media(tmp_path):
    src = tmp_path / "live.pptx"
    shared_png = tmp_path / "shared.png"
    chart_old = tmp_path / "chart_old.png"
    chart_new = tmp_path / "chart_new.png"
    logo_new_jpg = tmp_path / "logo_new.jpg"
    Image.new("RGB", (60, 60), "red").save(shared_png)
    Image.new("RGB", (120, 80), "blue").save(chart_old)
    Image.new("RGB", (160, 80), "green").save(chart_new)
    Image.new("RGB", (80, 40), "purple").save(logo_new_jpg)

    prs = Presentation()
    s1 = prs.slides.add_slide(prs.slide_layouts[6])
    s1.shapes.add_picture(str(shared_png), Inches(0.5), Inches(0.5), width=Inches(1.0))
    kit.add_textbox(s1, 1, 2, 4, 1, "第一页标题", size_pt=20, bold=True, font_mode="serif")
    kit.add_notes(s1, "旧备注一")

    s2 = prs.slides.add_slide(prs.slide_layouts[6])
    s2.shapes.add_picture(str(shared_png), Inches(0.5), Inches(0.5), width=Inches(1.0))
    s2.shapes.add_picture(str(chart_old), Inches(1.0), Inches(2.0), width=Inches(4.0))
    kit.add_textbox(s2, 1, 1, 5, 0.8, "旧文案内容", size_pt=18, bold=True, font_mode="sans")
    kit.add_notes(s2, "旧备注二")
    prs.save(src)

    out = tmp_path / "revised.pptx"
    summary = revise(
        src,
        out,
        edits={"2": {"旧文案内容": "新文案内容"}},
        images={"2": {"1": str(logo_new_jpg), "2": str(chart_new)}},
        notes={"1": "新备注一", "2": "新备注二\n第二行"},
        visual=False,
    )
    assert summary["changed"] == [1, 2]
    assert summary["visual_changed"] == [2]
    assert out.with_suffix(".original.pptx").read_bytes() == src.read_bytes()

    with ZipFile(src) as z_old, ZipFile(out) as z_new:
        # Slide 1 XML must be byte-for-byte untouched (only notesSlide1 changed)
        assert z_new.read("ppt/slides/slide1.xml") == z_old.read("ppt/slides/slide1.xml")
        assert deck.notes(z_new, "ppt/slides/slide1.xml") == "新备注一"
        assert deck.notes(z_new, "ppt/slides/slide2.xml") == "新备注二\n第二行"
        # Shared PNG on slide 1 must stay red (unchanged)
        s1_media = [t for _, t in deck.relationships(z_new, "ppt/slides/slide1.xml").values() if t.startswith("ppt/media/")]
        assert len(s1_media) == 1
        assert z_new.read(s1_media[0]) == shared_png.read_bytes()
        # Slide 2 text preserved exact Source Han Sans SC latin+ea and bold
        s2_root = ET.fromstring(z_new.read("ppt/slides/slide2.xml"))
        runs = s2_root.findall(".//a:r", deck.NS)
        assert any(r.find("a:t", deck.NS).text == "新文案内容" for r in runs)
        for r in runs:
            if r.find("a:t", deck.NS).text == "新文案内容":
                rPr = r.find("a:rPr", deck.NS)
                assert rPr.find("a:latin", deck.NS).get("typeface") == kit.DEFAULT_SANS
                assert rPr.find("a:ea", deck.NS).get("typeface") == kit.DEFAULT_SANS
                assert rPr.get("b") == "1"


def test_open_for_incremental_edit_creates_unique_timestamped_backups(original, tmp_path):
    prs1, bak1 = kit.open_for_incremental_edit(original)
    prs2, bak2 = kit.open_for_incremental_edit(original)
    assert bak1.exists() and bak2.exists() and bak1 != bak2
    assert bak1.parent == original.parent / ".backups"
    assert bak1.read_bytes() == original.read_bytes() == bak2.read_bytes()
    assert len(prs1.slides) == len(prs2.slides) == 3
