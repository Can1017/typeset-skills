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


if __name__ == "__main__":
    test_demo_deck_passes_strict_audit()
    test_audit_catches_font_math_cliche_and_missing_notes()
    test_inspect_style_and_extract_template()
    test_render_preview_if_engine_available()
    test_editorial_defaults_bg_overlap_and_json_stdout()
    print("All ppt-typeset tests passed.")
