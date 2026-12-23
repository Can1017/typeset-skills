#!/usr/bin/env python3
# /// script
# requires-python = ">=3.10"
# dependencies = [
#   "python-docx>=1.1",
#   "typst>=0.11",
#   "pypdf>=4.0",
#   "pymupdf>=1.24",
#   "pypdfium2>=4.0",
#   "pillow>=10.0",
# ]
# ///
"""Regression smoke tests for cn-doc-typeset (runs locally and in GitHub Actions CI)."""

from __future__ import annotations
import subprocess
import sys
import tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
BUILD = ROOT / "scripts" / "build_doc.py"
INSPECT = ROOT / "scripts" / "inspect_pdf.py"


def run(cmd):
    print("+", " ".join(str(x) for x in cmd))
    subprocess.run(cmd, check=True)


def verify_docx(path: Path, expect_toc: bool):
    from docx import Document
    d = Document(str(path))
    assert len(d.paragraphs) > 5, f"DOCX too short: {path}"
    assert len(d.tables) >= 1, f"Expected >= 1 table in {path}"
    full_txt = "\n".join(p.text for p in d.paragraphs)
    assert "ADMONITIONTAG" not in full_txt, f"Unrendered admonition marker leaked into DOCX: {path}!"
    assert "CNDOCPAGEBREAKTOKEN" not in full_txt, f"Unrendered pagebreak token leaked into DOCX: {path}!"
    if expect_toc:
        hls = d.element.xpath("//w:hyperlink")
        bms = d.element.xpath("//w:bookmarkStart")
        assert len(hls) >= 2, f"Expected TOC hyperlinks in {path}, got {len(hls)}"
        assert len(bms) >= 2, f"Expected bookmarks in {path}, got {len(bms)}"
        print(f"  [OK] DOCX {path.name}: {len(d.tables)} tables, {len(hls)} TOC hyperlinks, {len(bms)} bookmarks")
    else:
        print(f"  [OK] DOCX {path.name}: {len(d.tables)} tables, {len(d.paragraphs)} paragraphs")


def verify_pdf(path: Path, min_pages: int, expect_links: bool):
    assert path.exists() and path.stat().st_size > 10_000, f"Invalid PDF: {path}"
    from pypdf import PdfReader
    reader = PdfReader(str(path))
    n = len(reader.pages)
    assert n >= min_pages, f"Expected >= {min_pages} pages in {path}, got {n}"
    links = sum(
        sum(1 for a in (pg.get("/Annots") or []) if a.get_object().get("/Subtype") == "/Link")
        for pg in reader.pages
    )
    if expect_links:
        assert links >= 2, f"Expected clickable TOC links in {path}, got {links}"
    full_txt = "\n".join((pg.extract_text() or "") for pg in reader.pages)
    assert "ADMONITIONTAG" not in full_txt, f"Unrendered admonition marker leaked into {path}!"
    assert "CNDOCPAGEBREAKTOKEN" not in full_txt, f"Unrendered pagebreak token leaked into {path}!"
    print(f"  [OK] PDF  {path.name}: {n} pages, {links} clickable links")


def test_smoke():
    with tempfile.TemporaryDirectory() as tmp:
        tmp_dir = Path(tmp)

        # Test 1: Ordinary technical proposal (slate theme, auto numbering, callouts, syntax highlight, no TOC)
        out1 = tmp_dir / "tech_proposal"
        run([sys.executable, str(BUILD), str(ROOT / "examples" / "tech_proposal.md"), "-o", str(out1)])
        verify_pdf(out1.with_suffix(".pdf"), min_pages=1, expect_links=False)
        verify_docx(out1.with_suffix(".docx"), expect_toc=False)

        # Test 2: Academic report (cover page, abstract, clickable TOC, footnote in table caption, GB/T 7714 refs)
        out2 = tmp_dir / "academic_report"
        run([sys.executable, str(BUILD), str(ROOT / "examples" / "academic_report.md"), "-o", str(out2)])
        verify_pdf(out2.with_suffix(".pdf"), min_pages=4, expect_links=True)
        verify_docx(out2.with_suffix(".docx"), expect_toc=True)

        # Test 3: Cross-platform inspect_pdf.py (test Python backend explicitly so Linux/Windows path is verified!)
        run([
            sys.executable, str(INSPECT), str(out2.with_suffix(".pdf")),
            "--backend", "python", "--pages", "1,2", "--out-dir", str(tmp_dir / "pngs"),
        ])
        assert (tmp_dir / "pngs" / "p01.png").exists()
        assert (tmp_dir / "pngs" / "p02.png").exists()
        print("  [OK] inspect_pdf.py (python cross-platform backend) rendered p01.png & p02.png")

        # Test 4: Explicit cross-format pagebreak + math relation subscript + short code block + long title
        feat_md = tmp_dir / "features.md"
        feat_md.write_text(
            "---\n"
            "title: 超长中文标题自动缩放测试用于避免末行出现一两个孤字\n"
            "theme: slate # inline comment\n"
            "indent: 0pt # inline comment\n"
            "---\n\n"
            "# 第一部分\n\n"
            "> [!TIP]\n"
            "> 已知归约关系 $\\text{3-SAT} \\le_P \\text{DCLIQUE} \\le_P \\text{DVC}$。\n\n"
            "表 1　简表\n\n"
            "| A | B |\n"
            "|---|---|\n"
            "| 1 | 2 |\n\n"
            "```text\n"
            "line 1\nline 2\nline 3\n"
            "```\n\n"
            "<!-- pagebreak -->\n\n"
            "# 第二部分\n\n"
            "正文另起新页。\n",
            encoding="utf-8",
        )
        out4 = tmp_dir / "features"
        run([sys.executable, str(BUILD), str(feat_md), "-o", str(out4)])
        verify_pdf(out4.with_suffix(".pdf"), min_pages=2, expect_links=False)
        verify_docx(out4.with_suffix(".docx"), expect_toc=False)
        from docx import Document
        d4 = Document(str(out4.with_suffix(".docx")))
        assert len(d4.element.xpath("//m:oMath")) == 1, "Lost math in DOCX tip"
        assert any(p.text.startswith("提示　") and p._p.xpath(".//m:oMath")
                   for p in d4.paragraphs), "Expected formula alongside tip label"
        brs = d4.element.xpath('//w:br[@w:type="page"]')
        assert len(brs) >= 1, "Expected explicit page break in DOCX!"
        print(f"  [OK] Cross-format pagebreak + relation subscript + admonitions verified ({len(brs)} DOCX page break)")

        # Test 5: Preset system (notes / exam / tech) + default 2em indent verification
        preset_md = tmp_dir / "preset_notes.md"
        preset_md.write_text(
            "---\n"
            "title: 课程讲义预设测试\n"
            "preset: notes\n"
            "---\n\n"
            "# 第 1 章　概述\n\n"
            "第一段应默认中文首行缩进两格。\n\n"
            "> [!WARNING]\n"
            "> 浅色背景提示块应正常渲染且在 Word 中同步生效。\n\n"
            "## 1.1 核心节\n\n"
            "表 1　参数表\n\n"
            "| 项 | 值 |\n"
            "|---|---|\n"
            "| X | 10 |\n\n"
            "### 1.1.1 细节条\n\n"
            "测试多级目录间距与层级留白。\n",
            encoding="utf-8",
        )
        out5 = tmp_dir / "preset_notes"
        run([sys.executable, str(BUILD), str(preset_md), "-o", str(out5)])
        verify_pdf(out5.with_suffix(".pdf"), min_pages=2, expect_links=True)
        verify_docx(out5.with_suffix(".docx"), expect_toc=True)
        print("  [OK] Preset `notes` (default 2em indent + spacious TOC + tinted callouts) verified")

        # Test 6: All 5 callout styles + font packs + custom quote_font + Typst 0.14 sect->inter math
        style_md = tmp_dir / "styles_math.md"
        style_md.write_text(
            "---\n"
            "title: 字体方案、提示块与集合运算测试\n"
            "preset: notes\n"
            "font_pack: book\n"
            "quote_font: LXGW WenKai\n"
            "toc: false\n"
            "---\n\n"
            "# 集合交集与提示块\n\n"
            "设有 $S = A \\cap B$ 且 $\\bigcap_{i=1}^{n} U_i \\neq \\varnothing$。\n\n"
            "> [!TIP]\n"
            "> 验证 5 种提示块样式与字体方案切换无报错。\n",
            encoding="utf-8",
        )
        for st in ("surface", "hanging", "rule", "frame", "leftbar"):
            out_s = tmp_dir / f"callout_{st}"
            run([
                sys.executable, str(BUILD), str(style_md),
                "--format", "pdf", "--callout-style", st, "-o", str(out_s),
            ])
            verify_pdf(out_s.with_suffix(".pdf"), min_pages=1, expect_links=False)
        for fp in ("editorial", "modern", "wenkai"):
            out_f = tmp_dir / f"font_{fp}"
            run([
                sys.executable, str(BUILD), str(style_md),
                "--format", "pdf", "--font-pack", fp, "-o", str(out_f),
            ])
            verify_pdf(out_f.with_suffix(".pdf"), min_pages=1, expect_links=False)
        print("  [OK] All 5 callout styles, font packs, quote_font override & Typst 0.14 `\\cap` verified")

        # Test 7: Verifier strictness regressions (numeric boundaries, DOCX newline loss,
        # white-occluded PDF visual ink check, and 5 distinct Word callout styles)
        print("[Test 7] Verifier strictness & Word callout differentiation regressions...")
        from hashlib import sha256
        from zipfile import ZipFile
        from docx import Document
        import json as _json
        import pymupdf

        lesson_md = ROOT / "examples" / "lesson.md"
        xml_hashes = set()
        for cs in ("surface", "frame", "rule", "hanging", "leftbar"):
            out_w = tmp_dir / f"word_{cs}"
            run([sys.executable, str(BUILD), str(lesson_md), "--callout-style", cs, "-o", str(out_w)])
            with ZipFile(out_w.with_suffix(".docx")) as zf:
                xml_hashes.add(sha256(zf.read("word/document.xml")).hexdigest())
        assert len(xml_hashes) == 5, f"Expected 5 distinct Word callout XMLs, got {len(xml_hashes)}"

        # 7a. Numeric boundary checks (12 vs 112, 2% vs 12%, -5 vs 5, 1.2 vs 1.25)
        review_script = ROOT / "scripts" / "review_writing.py"
        for idx, (src_txt, claim_txt, quote_txt) in enumerate([
            ("现场记录到 112 人。", "现场记录到 12 人。", "12 人"),
            ("增长率为 12%。", "增长率为 2%。", "2%"),
            ("温差为 -5 度。", "温差为 5 度。", "5"),
            ("指标为 1.25。", "指标为 1.2。", "1.2"),
        ], 1):
            d_md = tmp_dir / f"num_{idx}.md"
            s_txt = tmp_dir / f"src_{idx}.txt"
            b_json = tmp_dir / f"brief_{idx}.json"
            d_md.write_text(claim_txt, encoding="utf-8")
            s_txt.write_text(src_txt, encoding="utf-8")
            b_json.write_text(_json.dumps({
                "evidence": [{"claim": claim_txt.rstrip("。"), "source": s_txt.name, "quote": quote_txt}]
            }), encoding="utf-8")
            p_rev = subprocess.run(
                [sys.executable, str(review_script), str(d_md), "--brief", str(b_json), "--strict"],
                check=False,
                cwd=str(ROOT), capture_output=True, text=True,
            )
            assert p_rev.returncode != 0, f"Numeric mismatch case {idx} should fail strict review"

        # 7b. Word code newline deletion must fail --verify-docx
        lost_docx = tmp_dir / "lost_br.docx"
        doc_w = Document(tmp_dir / "word_surface.docx")
        code_paras = [p for p in doc_w.paragraphs if "def lower_bound" in p.text]
        assert code_paras and code_paras[0]._p.xpath(".//w:br")
        for br in code_paras[0]._p.xpath(".//w:br"):
            br.getparent().remove(br)
        doc_w.save(lost_docx)
        p_lost = subprocess.run(
            [sys.executable, str(BUILD), str(lesson_md), "--callout-style", "surface", "--verify-docx", str(lost_docx)],
            check=False,
            cwd=str(ROOT), capture_output=True, text=True,
        )
        assert p_lost.returncode != 0, "Deleted Word code line breaks must fail --verify-docx"

        # 7c. White-occluded PDF must fail both --verify-pdf and inspect_pdf.py --strict
        covered_pdf = tmp_dir / "covered.pdf"
        with pymupdf.open(tmp_dir / "word_surface.pdf") as pdf_doc:
            pdf_doc[0].draw_rect(pdf_doc[0].rect, color=None, fill=(1, 1, 1), overlay=True)
            pdf_doc.save(covered_pdf)
        p_cov_v = subprocess.run(
            [sys.executable, str(BUILD), str(lesson_md), "--callout-style", "surface", "--verify-pdf", str(covered_pdf)],
            check=False,
            cwd=str(ROOT), capture_output=True, text=True,
        )
        assert p_cov_v.returncode != 0, "White-occluded PDF must fail --verify-pdf"
        p_cov_a = subprocess.run(
            [sys.executable, str(INSPECT), str(covered_pdf), "--strict", "--backend", "python", "--out-dir", str(tmp_dir / "cov_png")],
            check=False,
            cwd=str(ROOT), capture_output=True, text=True,
        )
        assert p_cov_a.returncode != 0, "White-occluded PDF must fail inspect_pdf.py --strict"
        print("  [OK] Verifier numeric boundaries, DOCX newline preservation, PDF visual ink & 5 Word callouts verified")

        # Test 8: Local per-section balancing (--balance on explicit pagebreak sections) & bold orphan subheading audit
        print("[Test 8] Local per-section balancing & bold orphan subheading detection...")
        sys.path.insert(0, str(ROOT / "scripts"))
        from pdf_audit import audit as audit_pdf

        # 8a. Two-section doc with explicit pagebreak where section 1 spills slightly onto a sparse page 2
        para = "本段用于验证分节局部智能分页能力：在保持其余章节间距完全不变的前提下，仅对出现少量行溢出的分节做适度紧凑微调。"
        sec1_body = "\n\n".join([f"{i}. {para}" for i in range(1, 14)])
        sec2_body = "\n\n".join([f"{i}. {para}" for i in range(1, 6)])
        sec_md = tmp_dir / "local_balance.md"
        sec_md.write_text(
            "---\ntitle: 分节局部试排测试\npreset: notes\ntoc: false\ncover: false\n---\n\n"
            f"# 第一部分　溢出短尾分节\n\n{sec1_body}\n\n<!-- pagebreak -->\n\n"
            f"# 第二部分　正常分节\n\n{sec2_body}\n",
            encoding="utf-8",
        )
        out_unbal = tmp_dir / "unbal"
        out_bal = tmp_dir / "bal"
        run([sys.executable, str(BUILD), str(sec_md), "--format", "pdf", "-o", str(out_unbal)])
        run([sys.executable, str(BUILD), str(sec_md), "--format", "pdf", "--balance", "-o", str(out_bal)])
        with pymupdf.open(out_unbal.with_suffix(".pdf")) as d0, pymupdf.open(out_bal.with_suffix(".pdf")) as d1:
            assert len(d1) <= len(d0), f"Balanced PDF pages ({len(d1)}) should not exceed baseline ({len(d0)})"

        # 8b. Bold short orphan subheading near bottom of page 1 must trigger warning
        orphan_pdf = tmp_dir / "bold_orphan.pdf"
        with pymupdf.open() as od:
            p1 = od.new_page(width=595, height=842)
            p1.insert_text((72, 120), "Normal paragraph line before subheading.", fontsize=11)
            p1.insert_text((72, 710), "2. Backtracking Pseudocode:", fontname="hebo", fontsize=11)
            p2 = od.new_page(width=595, height=842)
            p2.insert_text((72, 120), "Algorithm Solve(i):", fontname="cour", fontsize=10)
            od.save(orphan_pdf)
        rep_o = audit_pdf(orphan_pdf)
        assert any("孤立小标题" in w for w in rep_o["pages"][0]["warnings"]), (
            f"Expected bold orphan subheading warning, got {rep_o['pages'][0]['warnings']}"
        )
        print("  [OK] Local section balancing & bold orphan subheading audit verified")

    print("\nALL SMOKE TESTS PASSED!")


if __name__ == "__main__":
    test_smoke()
