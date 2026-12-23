"""Output safety, matched Word/PDF trials, and template invariants."""

from pathlib import Path
import subprocess
import sys
import tempfile

import pymupdf
from docx import Document
from docx.shared import Pt, Mm

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))
from layout_review import balance_word
from pdf_audit import split_number_unit_issues


def build(*args, ok=True):
    result = subprocess.run(
        [sys.executable, ROOT / "scripts/build_doc.py", *args], capture_output=True, text=True, check=False
    )
    assert (result.returncode == 0) == ok, (result.stderr, result.stdout)
    return result


def test_winner(root):
    # Only the gentle trial improves the score. The later trial must not replace its DOCX.
    source = root / "in.docx"
    pdf = root / "in.pdf"
    doc = Document()
    doc.add_paragraph("A simple paragraph")
    doc.styles["Normal"].font.size = Pt(11)
    doc.styles["Normal"].paragraph_format.space_after = Pt(10)
    doc.sections[0].left_margin = Mm(23)
    doc.save(source)

    def render(d, p):
        space = Document(d).styles["Normal"].paragraph_format.space_after.pt
        with pymupdf.open() as book:
            book.new_page().insert_text((92, 110), "A simple paragraph")
            if space > 9 or space < 8:
                book.new_page()
            book.save(p)

    render(source, pdf)
    assert balance_word(source, pdf, render, template_mode=True, target_pages=1)
    result = Document(source)
    assert result.styles["Normal"].font.size.pt == 11
    assert abs(result.sections[0].left_margin.mm - 23) < 0.1
    assert abs(result.styles["Normal"].paragraph_format.space_after.pt - 8.5) < 0.01
    copy = root / "reopen.pdf"
    render(source, copy)
    with pymupdf.open(copy) as a, pymupdf.open(pdf) as b:
        assert len(a) == len(b) == 1
        assert a[0].get_pixmap().samples == b[0].get_pixmap().samples
    assert not balance_word(source, pdf, render, template_mode=True, target_pages=1, scope="locked")


def test_publish(root):
    src = root / "report.md"
    src.write_text("# 报告\n\n正文。", encoding="utf8")
    target = src.with_suffix(".docx")
    target.write_bytes(b"manual")
    build(src, ok=False)
    assert target.read_bytes() == b"manual" and not src.with_suffix(".pdf").exists()
    pic = root / "old.png"
    pic.write_bytes(b"manual preview")
    build(src, "--preview", pic, ok=False)
    assert pic.read_bytes() == b"manual preview"
    src.write_text("# 部分一\n\n正文。\n\n<!-- pagebreak -->\n\n# 部分二\n\n第二页。", encoding="utf8")
    out = root / "strict"
    flags = (
        "--balance",
        "--target-pages",
        "1",
        "--template",
        ROOT / "examples/journal.json",
        "--balance-scope",
        "locked",
    )
    failure = build(src, *flags, "--strict-pages", "-o", out, ok=False)
    assert "TARGET_PAGES_EXCEEDED" in failure.stderr
    assert not out.with_suffix(".pdf").exists() and not out.with_suffix(".docx").exists()
    assert "TARGET_PAGES_EXCEEDED" in build(src, *flags, "-o", out).stdout


def test_code_and_units(root):
    src = root / "code.md"
    ticks = chr(96)
    command = "tool --delay 10 ms --mem 20 MB"
    src.write_text(
        "# 命令\n\n正文 **10** m时记录 21.8 s，日期 12 日。\n\n调用 " + ticks + command + ticks + "。", encoding="utf8"
    )
    build(src)
    paras = Document(src.with_suffix(".docx")).paragraphs
    text = " ".join(p.text for p in paras)
    assert "10\u00a0m" in text and "21.8\u00a0s" in text and "12\u00a0日" in text
    assert command in text
    blocks = [
        {"lines": [{"bbox": [40, top, 140, top + 14], "spans": [{"font": "CJK", "text": t}]}]}
        for top, t in [(100, "截至12"), (117, "⽇。"), (160, "共 128"), (177, "人参加")]
    ]
    assert len(list(split_number_unit_issues(blocks))) == 2


if __name__ == "__main__":
    for case in (test_winner, test_publish, test_code_and_units):
        with tempfile.TemporaryDirectory() as root:
            case(Path(root))
        print("PASS", case.__name__)
