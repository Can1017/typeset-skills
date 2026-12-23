#!/usr/bin/env python3
"""Automated regression tests for the standalone ppt-typeset skill."""

from __future__ import annotations

import json
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path
from zipfile import ZipFile

from PIL import Image
from pptx import Presentation
from pptx.util import Inches, Pt

SKILL_ROOT = Path(__file__).resolve().parent.parent
SCRIPTS_DIR = SKILL_ROOT / "scripts"
sys.path.insert(0, str(SCRIPTS_DIR))

import check_pptx  # noqa: E402
import extract_template  # noqa: E402
import ppt_kit as kit  # noqa: E402


def test_demo_deck_passes_strict_audit():
    with tempfile.TemporaryDirectory() as td:
        out_pptx = Path(td) / "demo.pptx"
        res = subprocess.run(
            [sys.executable, str(SKILL_ROOT / "examples" / "demo_deck.py"), "-o", str(out_pptx)],
            capture_output=True,
            text=True,
            check=True,
        )
        assert out_pptx.exists(), res.stdout
        rep = check_pptx.audit_pptx(
            out_pptx, forbid_fonts={"Georgia", "Calibri"}, max_chars_per_slide=340, require_notes=True
        )
        assert rep["total_slides"] == 3
        assert rep["errors"] == 0, f"Unexpected errors: {rep['issues']}"
        assert rep["warnings"] == 0, f"Unexpected warnings: {rep['issues']}"


def test_audit_catches_font_math_cliche_and_missing_notes():
    with tempfile.TemporaryDirectory() as td:
        bad_pptx = Path(td) / "bad.pptx"
        prs = Presentation()
        prs.slide_width = Inches(13.333)
        prs.slide_height = Inches(7.5)
        s = prs.slides.add_slide(prs.slide_layouts[6])
        tb = s.shapes.add_textbox(Inches(1), Inches(1), Inches(8), Inches(2))
        p = tb.text_frame.paragraphs[0]
        r = p.add_run()
        r.text = "痛点直击：验证 y = F_P(x) 且误差 < 2^-85，点击此处输入"
        r.font.size = Pt(14)
        # Deliberately set mismatched latin vs ea + forbidden Georgia
        kit.set_run_fonts(r, latin="Georgia", ea="Source Han Sans SC")
        prs.save(str(bad_pptx))

        rep = check_pptx.audit_pptx(
            bad_pptx, forbid_fonts={"Georgia"}, max_chars_per_slide=340, require_notes=True
        )
        codes = {i["code"] for i in rep["issues"]}
        assert "FORBIDDEN_FONT" in codes
        assert "CJK_LATIN_MISMATCH" in codes
        assert "RAW_MATH_MARKUP" in codes
        assert "PLACEHOLDER_TEXT" in codes
        assert "AI_CLICHE" in codes
        assert "MISSING_NOTES" in codes


def test_inspect_style_and_extract_template():
    with tempfile.TemporaryDirectory() as td:
        td_p = Path(td)
        demo_pptx = td_p / "demo.pptx"
        subprocess.run(
            [sys.executable, str(SKILL_ROOT / "examples" / "demo_deck.py"), "-o", str(demo_pptx)],
            check=True,
            capture_output=True,
        )

        # Test inspect_style
        style_json = td_p / "style.json"
        subprocess.run(
            [
                sys.executable,
                str(SCRIPTS_DIR / "inspect_style.py"),
                str(demo_pptx),
                "--slides",
                "2",
                "--json",
                str(style_json),
            ],
            check=True,
            capture_output=True,
            text=True,
        )
        data = json.loads(style_json.read_text(encoding="utf-8"))
        assert "2" in data["slides"]
        assert len(data["slides"]["2"]) >= 5

        # The sample now includes a native chart and workbook.
        with ZipFile(demo_pptx) as z:
            assert "ppt/charts/chart1.xml" in z.namelist()
            assert any(k.endswith(".xlsx") for k in z.namelist())
        prs = Presentation(demo_pptx)
        chart = next(s.chart for s in prs.slides[2].shapes if s.has_chart)
        assert tuple(chart.series[0].values) == (100.0, 42.5, 18.2)
        img = td_p / "fixture.bmp"
        Image.new("RGB", (128, 64), "red").save(img)
        prs.slides[0].shapes.add_picture(str(img), 0, 0)
        prs.save(demo_pptx)
        ext_dir = td_p / "extracted"
        info = extract_template.extract_template(demo_pptx, ext_dir, make_sheet=True)
        assert info["slides"] == 3
        assert len(info["media"]) >= 1
        assert (ext_dir / "contact_sheet.jpg").exists()


def test_render_preview_if_engine_available():
    has_lo = bool(shutil.which("soffice") or shutil.which("libreoffice"))
    if not has_lo:
        # Avoid popping up PowerPoint UI in headless unit tests unless explicitly invoked
        return
    with tempfile.TemporaryDirectory() as td:
        td_p = Path(td)
        demo_pptx = td_p / "demo.pptx"
        subprocess.run(
            [sys.executable, str(SKILL_ROOT / "examples" / "demo_deck.py"), "-o", str(demo_pptx)],
            check=True,
            capture_output=True,
        )
        prev_dir = td_p / "prev"
        subprocess.run(
            [
                sys.executable,
                str(SCRIPTS_DIR / "inspect_pptx.py"),
                str(demo_pptx),
                "--out-dir",
                str(prev_dir),
                "--engine",
                "libreoffice",
                "--sheet",
            ],
            check=True,
            capture_output=True,
            text=True,
        )
        assert (prev_dir / "slides_sheet.jpg").exists()
        assert (prev_dir / "slide_03.png").exists()
        report = json.loads((prev_dir / "render.json").read_text())
        assert not report["issues"] and len(report["pages_detail"]) == 3
        assert all(p["ink"] > 0.001 and p["missing"] == 0 for p in report["pages_detail"])
        import pymupdf

        with pymupdf.open(prev_dir / "demo.pdf") as pdf:
            assert "设计原则" in "".join(pdf[1].get_text().split())


def test_editorial_defaults_bg_overlap_and_json_stdout():
    import xml.etree.ElementTree as ET

    with tempfile.TemporaryDirectory() as td:
        td_p = Path(td)
        out_pptx = td_p / "editorial.pptx"
        bg_img = td_p / "cover_bg.png"
        Image.new("RGB", (1920, 1080), (120, 10, 14)).save(bg_img)

        prs = Presentation()
        prs.slide_width = Inches(13.333)
        prs.slide_height = Inches(7.5)
        s1 = prs.slides.add_slide(prs.slide_layouts[6])
        # Full-bleed cover background photo should not trigger POSSIBLE_OVERLAP with foreground text
        s1.shapes.add_picture(str(bg_img), Inches(0), Inches(0), width=Inches(13.333), height=Inches(7.5))
        kit.add_textbox(s1, 0.8, 2.0, 9.0, 1.0, "封面主标题", size_pt=36, bold=True, font_mode="serif")
        kit.add_notes(s1, "封面讲 10 秒。")

        s2 = prs.slides.add_slide(prs.slide_layouts[6])
        kit.add_chrome(s2, "01 · 章节", "衬线主标题测试", "02")
        rule = kit.add_rule(s2, 0.65, 2.0, 5.0)
        tbl = kit.add_three_line_table(s2, 0.65, 2.4, 5.0, 1.5, [["列一", "列二"], ["甲", "乙"]])
        kit.add_notes(s2, "正文讲 20 秒。")

        # Verify rule shadow suppressed & table uses No Style, No Grid
        eff_refs = rule._element.xpath("./p:style/a:effectRef")
        assert all(ref.get("idx") == "0" for ref in eff_refs)
        sid = tbl._tbl.tblPr.xpath("./a:tableStyleId")
        assert sid and sid[0].text == "{2D5ABB26-0587-4C30-8999-92F81FD0307C}"

        prs.save(str(out_pptx))

        # Check XML: add_chrome title uses serif (latin == ea == Source Han Serif SC) & eaLnBrk="1"
        with ZipFile(out_pptx) as z:
            s2_xml = z.read("ppt/slides/slide2.xml").decode("utf-8")
            assert 'eaLnBrk="1"' in s2_xml
            root = ET.fromstring(s2_xml)
            ns = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
            title_runs = [
                r for r in root.findall(".//a:r", ns) if (r.findtext("a:t", "", ns) or "") == "衬线主标题测试"
            ]
            assert len(title_runs) == 1
            rPr = title_runs[0].find("a:rPr", ns)
            assert rPr.find("a:latin", ns).get("typeface") == kit.DEFAULT_SERIF
            assert rPr.find("a:ea", ns).get("typeface") == kit.DEFAULT_SERIF

        # Audit should report 0 errors and 0 warnings (no full-bleed cover overlap false positive)
        rep = check_pptx.audit_pptx(out_pptx, forbid_fonts={"Georgia", "Calibri"})
        assert rep["errors"] == 0, rep["issues"]
        assert rep["warnings"] == 0, rep["issues"]

        # inspect_style.py --include-notes --json (bare flag) outputs valid JSON to stdout
        res = subprocess.run(
            [sys.executable, str(SCRIPTS_DIR / "inspect_style.py"), str(out_pptx), "--include-notes", "--json"],
            check=True,
            capture_output=True,
            text=True,
        )
        parsed = json.loads(res.stdout)
        assert parsed["total_slides"] == 2
        assert "封面讲 10 秒" in parsed["order"][0]["notes"]


def test_theme_fonts_raster_font_audit_and_manage_slides():
    import inspect_pptx
    import manage_slides
    import office_check

    with tempfile.TemporaryDirectory() as td:
        td_p = Path(td)
        # 1. set_theme_fonts updates theme1.xml majorFont & minorFont (latin/ea/Hans)
        d1 = td_p / "part1.pptx"
        subprocess.run(
            [sys.executable, str(SKILL_ROOT / "examples" / "demo_deck.py"), "-o", str(d1)],
            check=True,
            capture_output=True,
        )
        with ZipFile(d1) as z:
            theme_xml = z.read("ppt/theme/theme1.xml").decode("utf-8")
            assert kit.DEFAULT_SERIF in theme_xml
            assert kit.DEFAULT_SANS in theme_xml
            assert not office_check.check(d1)

        # 2. ensure_raster_image converts SVG cleanly to 300 DPI PNG and embeds via add_image_fit
        svg_path = td_p / "diagram.svg"
        svg_path.write_text(
            '<svg xmlns="http://www.w3.org/2000/svg" width="200" height="100">'
            '<rect width="200" height="100" fill="#94070A"/></svg>',
            encoding="utf-8",
        )
        png_out = kit.ensure_raster_image(svg_path, out_dir=td_p / "raster")
        assert png_out.exists() and png_out.suffix == ".png"
        with Image.open(png_out) as im:
            assert im.width > 200 and im.height > 100

        # 3. Build a second deck with an SVG figure + an orphan media file to test merge, reorder, duplicate, clean
        d2 = td_p / "part2.pptx"
        prs2 = Presentation()
        prs2.slide_width = Inches(13.333)
        prs2.slide_height = Inches(7.5)
        kit.set_theme_fonts(prs2)
        s_a = prs2.slides.add_slide(prs2.slide_layouts[6])
        kit.add_chrome(s_a, "05 · 后半部分", "合稿测试页 A", "10")
        kit.add_image_fit(s_a, svg_path, 1.0, 2.0, 4.0, 2.0)
        kit.add_notes(s_a, "后半部分第 1 页讲 30 秒。")
        s_b = prs2.slides.add_slide(prs2.slide_layouts[6])
        kit.add_chrome(s_b, "06 · 后半部分", "合稿测试页 B", "11")
        kit.add_notes(s_b, "后半部分第 2 页讲 20 秒。")
        prs2.save(str(d2))

        # Merge part1 (3 slides) + part2 (2 slides) -> 5 slides, 0 package issues!
        merged = td_p / "merged.pptx"
        mrep = manage_slides.manage(d1, merged, merge=[d2])
        assert mrep["final_slides"] == 5
        assert not office_check.check(merged), office_check.check(merged)
        m_prs = Presentation(str(merged))
        assert len(m_prs.slides) == 5
        assert "合稿测试页 A" in "".join(sh.text for sh in m_prs.slides[3].shapes if sh.has_text_frame)
        assert "后半部分第 1 页" in m_prs.slides[3].notes_slide.notes_text_frame.text

        # Reorder + duplicate + drop + clean in one pass (order: 1,4,4,5 -> 4 slides, cloned notes!)
        reordered = td_p / "reordered.pptx"
        rrep = manage_slides.manage(merged, reordered, order="1,4,4,5", clean=True)
        assert rrep["final_slides"] == 4
        assert not office_check.check(reordered), office_check.check(reordered)
        r_prs = Presentation(str(reordered))
        assert len(r_prs.slides) == 4
        # Duplicated slide 2 & 3 must have distinct notesSlide parts
        assert r_prs.slides[1].notes_slide.part.partname != r_prs.slides[2].notes_slide.part.partname

        # 4. font_substitution_warnings catches unexpected fallback & missing declared CJK font
        w_ok = inspect_pptx.font_substitution_warnings(
            {"Source Han Serif SC", "Source Han Sans SC", "Arial"},
            ["SourceHanSerifSC-Bold", "SourceHanSansSC-Regular", "Arial-BoldMT"],
            1,
        )
        assert w_ok == []
        w_bad = inspect_pptx.font_substitution_warnings(
            {"Source Han Serif SC"},
            ["DejaVuSans", "SongtiSC-Regular"],
            2,
        )
        assert len(w_bad) >= 2 and all(w["code"] == "FONT_SUBSTITUTION" for w in w_bad)


def test_palettes_typeset_config_and_svg2pptx():
    import office_check
    import svg2pptx

    with tempfile.TemporaryDirectory() as td:
        td_p = Path(td)
        # 1. All named palettes resolve cleanly
        for name in ("crimson", "swiss_slate", "deep_navy", "forest_jade", "warm_paper", "charcoal_amber"):
            p = kit.get_palette(name)
            assert "primary" in p and "primary_soft" in p

        # 2. Project .typeset.yaml config loading (scoped ppt: overrides flat)
        (td_p / ".typeset.yaml").write_text(
            "author: 测试作者\nppt:\n  palette: deep_navy\n  style: business\n",
            encoding="utf-8",
        )
        sub = td_p / "nested"
        sub.mkdir()
        cfg = kit.load_typeset_config(sub, section="ppt")
        assert cfg["palette"] == "deep_navy" and cfg["style"] == "business" and cfg["author"] == "测试作者"

        # 3. svg2pptx compiles canonical SVG flowchart (rect, polygon diamond, polyline, opacity, text)
        svg = (
            '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 640 200">'
            '<rect x="20" y="50" width="150" height="80" rx="10" fill="#EEF2F6" fill-opacity="0.85" stroke="#2C4A6E" stroke-width="2"/>'
            '<text x="95" y="96" font-size="16" font-weight="bold" text-anchor="middle" fill="#1F2937">输入提示词</text>'
            '<polyline points="170,90 215,90 215,60 250,60" fill="none" stroke="#94070A" stroke-width="2" marker-end="url(#arr)"/>'
            '<polygon points="300,30 350,70 300,110 250,70" fill="#FDF6E7" stroke="#B4690E" stroke-width="2"/>'
            '<text x="300" y="75" font-size="14" text-anchor="middle" fill="#B4690E">判定</text>'
            '<circle cx="430" cy="70" r="38" fill="#FAF0F0" stroke="#94070A" stroke-width="2"/>'
            '<text x="430" y="76" font-size="15" text-anchor="middle" fill="#94070A">证明器</text>'
            "</svg>"
        )
        svg_file = td_p / "arch.svg"
        svg_file.write_text(svg, encoding="utf-8")
        out_pptx = td_p / "svg_native.pptx"
        subprocess.run(
            [
                sys.executable,
                str(SCRIPTS_DIR / "svg2pptx.py"),
                str(svg_file),
                "--title",
                "SVG 编译为原生可编辑形状",
                "--palette",
                "deep_navy",
                "-o",
                str(out_pptx),
            ],
            check=True,
            capture_output=True,
        )
        assert not office_check.check(out_pptx)
        rep = check_pptx.audit_pptx(out_pptx, forbid_fonts={"Georgia", "Calibri"})
        assert rep["errors"] == 0, rep["issues"]
        prs = Presentation(str(out_pptx))
        texts = "".join(sh.text for sh in prs.slides[0].shapes if sh.has_text_frame)
        assert "输入提示词" in texts and "判定" in texts and "证明器" in texts

        # 4. Editorial primitives + TITLE_FONT_INCONSISTENT detection
        ed_pptx = td_p / "editorial_kit.pptx"
        ep = Presentation()
        ep.slide_width = Inches(13.333)
        ep.slide_height = Inches(7.5)
        kit.set_theme_fonts(ep)
        s0 = ep.slides.add_slide(ep.slide_layouts[6])
        kit.add_cover_editorial(s0, "专题", "主标题", "副标题", "作者")
        kit.add_notes(s0, "讲 10 秒")
        for idx, tmode in enumerate(["serif", "serif", "sans"], 2):
            sl = ep.slides.add_slide(ep.slide_layouts[6])
            kit.add_chrome(sl, f"0{idx} · 节", f"页面标题 {idx}", f"0{idx}")
            if tmode == "sans":
                for sh in sl.shapes:
                    if sh.has_text_frame and f"页面标题 {idx}" in sh.text_frame.text:
                        for r in sh.text_frame.paragraphs[0].runs:
                            kit.set_run_fonts(r, kit.DEFAULT_SANS, kit.DEFAULT_SANS)
            kit.add_kpi_strip(sl, 0.65, 1.3, 12.0, [("3.8×", "吞吐", None), ("-62%", "显存", None)])
            kit.add_callout_strip(sl, 0.65, 5.8, 12.0, "结论", "保持全稿标题字体统一。")
            kit.add_notes(sl, "讲 20 秒")
        ep.save(str(ed_pptx))
        rep_ed = check_pptx.audit_pptx(ed_pptx, forbid_fonts={"Georgia", "Calibri"})
        assert rep_ed["errors"] == 0, rep_ed["issues"]
        assert any(i["code"] == "TITLE_FONT_INCONSISTENT" and i["slide"] == 4 for i in rep_ed["issues"])


if __name__ == "__main__":
    test_demo_deck_passes_strict_audit()
    test_audit_catches_font_math_cliche_and_missing_notes()
    test_inspect_style_and_extract_template()
    test_render_preview_if_engine_available()
    test_editorial_defaults_bg_overlap_and_json_stdout()
    test_theme_fonts_raster_font_audit_and_manage_slides()
    test_palettes_typeset_config_and_svg2pptx()
    print("All ppt-typeset tests passed.")
