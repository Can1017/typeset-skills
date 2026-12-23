"""Output safety, matched Word/PDF trials, and template invariants."""

from pathlib import Path
from zipfile import ZipFile
import os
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


def test_note_units_and_math(root):
    from docx_render import protect_units
    from docx.oxml.ns import qn
    from docx.opc.packuri import PackURI
    from docx.opc.part import Part
    from docx.opc.constants import RELATIONSHIP_TYPE as RT
    from doc_config import find_pandoc

    src = root / "example.md"
    formula = r"$\lambda \|\theta\|_2^2$ and $a \parallel b \parallel_c d$"
    src.write_text(
        "# 工程量\n\n电压 **3.3** V[^n]，温度 25 °C，功率 500 W，电量 3 kWh。\n\n"
        + formula
        + "\n\n[^n]: 10 m、500 ms 和 12.5 Gbps。\n",
        encoding="utf-8",
    )
    build(src)
    with ZipFile(root / "example.docx") as z:
        document = "".join(p.text for p in Document(root / "example.docx").paragraphs)
        assert all("\u00a0" + suffix in document for suffix in ("V", "°C", "W", "kWh"))
        footnotes = z.read("word/footnotes.xml").decode()
        assert all(t in footnotes for t in ("10\u00a0m", "500\u00a0ms", "12.5\u00a0Gbps"))
    markup = subprocess.run(
        [find_pandoc(), "-f", "markdown", "-t", "typst", "--lua-filter", ROOT / "scripts/paragraphs.lua"],
        input=formula,
        capture_output=True,
        check=True,
        encoding="utf8",
    ).stdout
    assert "lr(" in markup and "parallel b parallel" in markup, markup
    blocks = [
        {
            "lines": [
                {"spans": [{"text": "电压 3.3"}]},
                {"spans": [{"text": "V"}, {"text": "1", "flags": 1}, {"text": "。"}]},
            ]
        }
    ]
    assert len(list(split_number_unit_issues(blocks))) == 1
    blocks[0]["lines"][1]["spans"][1]["flags"] = 0
    assert not list(split_number_unit_issues(blocks))
    doc = Document()
    nested = doc.add_table(1, 1).cell(0, 0).add_table(1, 1).cell(0, 0)
    nested.text = "2 A，3 Ω"
    xml = (
        '<w:endnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        '<w:endnote w:id="1"><w:p><w:r><w:t>20 Mbps</w:t></w:r></w:p></w:endnote></w:endnotes>'
    )
    notes = Part(
        PackURI("/word/endnotes.xml"),
        "application/vnd.openxmlformats-officedocument.wordprocessingml.endnotes+xml",
        xml.encode(),
        doc.part.package,
    )
    doc.part.relate_to(notes, RT.ENDNOTES)
    protect_units(doc)
    assert "2\u00a0A，3\u00a0Ω" in nested.text
    assert b"20\xc2\xa0Mbps" in notes.blob
    assert len(list(doc.element.iter(qn("w:tbl")))) == 2


def test_readonly_assets(root):
    # Simulate an installed Mermaid renderer and keep old relative images usable.
    from PIL import Image

    folder = root / "目录 containing spaces"
    folder.mkdir()
    tool = root / "mmdc"
    Image.new("RGB", (40, 20), "navy").save(root / "photo name.png")
    (folder / "figure file.svg").write_text(
        '<svg xmlns="http://www.w3.org/2000/svg" width="80" height="20"><rect width="80" height="20" fill="red"/></svg>',
        encoding="utf8",
    )
    src = folder / "draft.md"
    src.write_text(
        "# 示例\n\n~~~mermaid\ngraph LR\nA-->B\n~~~\n\n"
        "![照片](<../photo name.png>)\n\n插图 ![](<figure file.svg>)\n\n"
        + chr(96)
        + '#image("untouched.svg")'
        + chr(96),
        encoding="utf8",
    )
    original = set(folder.iterdir())
    before = os.environ["PATH"]
    if os.name != "nt":
        tool.write_text(
            """#!/bin/sh
while [ "$1" != "-o" ]; do shift; done
cp "$(dirname "$0")/photo name.png" "$2"
""",
            encoding="utf8",
        )
        tool.chmod(0o755)
        folder.chmod(0o555)
        os.environ["PATH"] = str(root) + os.pathsep + before
    try:
        result = build(src, "-o", root / "art")
        if os.name != "nt":
            assert "自动渲染 1" in result.stdout
            assert len(Document(root / "art.docx").inline_shapes) >= 3
        with pymupdf.open(root / "art.pdf") as pdf:
            assert any(page.get_images() for page in pdf)
            assert "untouched.svg" in "".join(p.get_text() for p in pdf)
        assert set(folder.iterdir()) == original
    finally:
        os.environ["PATH"] = before
        folder.chmod(0o755)


if __name__ == "__main__":
    for case in (test_winner, test_publish, test_code_and_units, test_note_units_and_math, test_readonly_assets):
        with tempfile.TemporaryDirectory() as root:
            case(Path(root))
        print("PASS", case.__name__)
