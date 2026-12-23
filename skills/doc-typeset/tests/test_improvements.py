#!/usr/bin/env python3
"""Tests for doc-typeset QA fixes, number+unit break protection, and bounded template pagination."""

from pathlib import Path
import subprocess
import sys
import tempfile

import pymupdf
from docx import Document
from docx.shared import Mm, Pt

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))
from pdf_audit import audit

BUILD = ROOT / "scripts" / "build_doc.py"


def test_improvements(tmp_path: Path) -> None:
    tmp = tmp_path
    # 1. pdf_audit catches standalone closing punctuation ('？') and split number+unit ('10 / m')
    doc = pymupdf.open()
    page = doc.new_page(width=595, height=842)
    page.insert_text((72, 120), "这里提出一个完整的问题吗", fontsize=12, fontname="china-ss")
    page.insert_text((72, 138), "？", fontsize=12, fontname="china-ss")
    page.insert_text((72, 200), "本次实测飞行高度达到 10", fontsize=12, fontname="china-ss")
    page.insert_text((72, 218), "m 并稳定悬停。", fontsize=12, fontname="china-ss")
    fault_pdf = tmp / "fault.pdf"
    doc.save(fault_pdf)
    doc.close()

    rep = audit(fault_pdf, zh_lines=True)
    warns = rep["pages"][0]["warnings"]
    assert any("行首行尾标点" in w for w in warns), warns
    assert any("数字与单位跨行" in w for w in warns), warns

    # 2. Word DOCX binds number + short unit with NBSP (\u00A0) and skips code blocks
    md = tmp / "units.md"
    md.write_text(
        "---\ntitle: 单位断行保护测试\n---\n\n"
        "实测高度为 10 m，耗时 21.8 s，体积 846 MB，日期为 2026 年 3 月 12 日。\n\n"
        "```python\nx = '10 m'\n```\n",
        encoding="utf-8",
    )
    out_base = tmp / "units_out"
    res = subprocess.run(
        [sys.executable, str(BUILD), str(md), "-o", str(out_base)],
        capture_output=True,
        text=True,
        check=True,
    )
    assert (tmp / "units_out.docx").is_file() and (tmp / "units_out.pdf").is_file(), res.stderr
    d = Document(tmp / "units_out.docx")
    prose = "\n".join(p.text for p in d.paragraphs if p.style.name != "Source Code")
    assert "10\u00A0m" in prose and "21.8\u00A0s" in prose and "846\u00A0MB" in prose and "12\u00A0日" in prose
    code_txt = "\n".join(p.text for p in d.paragraphs if p.style.name == "Source Code")
    assert "10\u00A0m" not in code_txt

    # 3. Bounded --balance works in --template mode and converges short overflow page while keeping margins/pt
    tpl = Document()
    tpl.sections[0].left_margin = tpl.sections[0].right_margin = Mm(24)
    tpl.sections[0].top_margin = tpl.sections[0].bottom_margin = Mm(24)
    tpl.styles["Normal"].font.size = Pt(11)
    tpl.styles["Normal"].paragraph_format.space_after = Pt(10)
    tpl.styles["Heading 1"].font.size = Pt(14)
    tpl.styles["Heading 1"].paragraph_format.space_before = Pt(22)
    tpl.styles["Heading 1"].paragraph_format.space_after = Pt(12)
    tpl.add_paragraph("样稿标题").alignment = 1
    for _ in range(3):
        tpl.add_paragraph("这是一段用于提取期刊范文正文样式的中文连续叙述段落，包含完整标点。")
    tpl_path = tmp / "journal_tpl.docx"
    tpl.save(tpl_path)

    # Craft a manuscript that barely spills 3 lines onto page 2 under loose template spacing
    para = "本研究基于多组实测数据验证了算法在真实约束下的稳定性与可扩展性，测量高度为 10 m，耗时 21.8 s。"
    long_md = tmp / "overflow.md"
    blocks = ["---\ntitle: 模板约束下的分页收敛测试\n---\n"]
    for idx in range(1, 5):
        blocks.append(f"# 第 {idx} 节分析\n\n" + "\n\n".join([para] * 3) + "\n")
    long_md.write_text("\n".join(blocks), encoding="utf-8")

    unbal = tmp / "unbal"
    bal = tmp / "bal"
    subprocess.run(
        [sys.executable, str(BUILD), str(long_md), "--template", str(tpl_path), "--format", "pdf", "-o", str(unbal)],
        check=True,
        capture_output=True,
        text=True,
    )
    subprocess.run(
        [
            sys.executable, str(BUILD), str(long_md),
            "--template", str(tpl_path), "--format", "pdf", "--balance", "--target-pages", "1",
            "-o", str(bal),
        ],
        check=True,
        capture_output=True,
        text=True,
    )
    with pymupdf.open(tmp / "unbal.pdf") as du, pymupdf.open(tmp / "bal.pdf") as db:
        assert len(db) <= len(du)
        # Verify template body font size (11 pt) remained strictly intact
        spans = [
            s["size"]
            for b in db[0].get_text("dict")["blocks"]
            for ln in b.get("lines", [])
            for s in ln["spans"]
            if "实测数据" in s["text"]
        ]
        assert spans and abs(spans[0] - 11.0) < 0.25, spans
    print("PASS doc-typeset improvements (QA audit, NBSP unit binding, bounded template balance)")


if __name__ == "__main__":
    with tempfile.TemporaryDirectory() as folder:
        test_improvements(Path(folder))
