# /// script
# requires-python = ">=3.10"
# dependencies = ["python-docx>=1.1", "typst>=0.11", "pypdf>=4.0", "pymupdf>=1.24", "pypdfium2>=4.0", "pillow>=10.0"]
# ///
"""Exercise public entry points with disposable manuscripts and reference documents."""

import json
import os
import shutil
import subprocess
import sys
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile

import pymupdf
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH as A
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt
from PIL import Image

ROOT = Path(__file__).resolve().parents[1]
EX = ROOT / "examples"
BUILD = ROOT / "scripts/build_doc.py"


def run(*args, ok=True):
    p = subprocess.run(
        [sys.executable, str(BUILD), *map(str, args)],
        text=True,
        check=False,
        capture_output=True,
    )
    assert (p.returncode == 0) == ok, (args, p.stdout, p.stderr)
    return p.stdout + p.stderr


def test_refs(root):
    md = root / "study.md"
    Image.new("RGB", (100, 60), "blue").save(root / "plot.png")
    md.write_text(
        (EX / "research.md").read_text(encoding="utf8")
        + "\n\n见{{ref:fig:chart}}和{{ref:eq:next}}。\n\n![{{fig:chart}} 示例](plot.png)\n\n"
        "$$b=a+1$$\n\n{{eq:next}}\n\n`{{ref:eq:literal}}`\n",
        encoding="utf8",
    )
    args = (md, "--crossrefs", "--bibliography", EX / "sample.bib")
    run(*args)
    docx, pdf = md.with_suffix(".docx"), md.with_suffix(".pdf")
    doc = Document(docx)
    anchors = set(doc.element.xpath("//w:bookmarkStart/@w:name"))
    links = [a for a in doc.element.xpath("//w:hyperlink/@w:anchor") if "CnRef" in a]
    assert len(links) == 4 and set(links) <= anchors, (links, anchors)
    assert len(doc.element.xpath("//m:oMath")) == 2
    with pymupdf.open(pdf) as d:
        text = "".join(p.get_text() for p in d)
        assert "式（2）" in text and "2025" in text and "{{ref:eq:literal}}" in text
        assert sum(len(p.get_links()) for p in d) >= 4
    run(*args, "--verify-docx", docx)
    run(*args, "--verify-pdf", pdf)
    doc.element.xpath("//m:t")[0].text = "w"
    doc.save(root / "tampered.docx")
    assert "公式" in run(*args, "--verify-docx", root / "tampered.docx", ok=False)
    before = docx.read_bytes(), pdf.read_bytes()
    text = md.read_text(encoding="utf8")
    md.write_text(text.replace("12 人", "13 人"), encoding="utf8")
    assert "数字" in run(*args, "--verify-docx", docx, ok=False)
    run(*args, "--verify-pdf", pdf, ok=False)
    for bad in ["{{ref:eq:unknown}}", "$$x=1$$\n\n{{eq:delta}}", "{{tab:bad}} text"]:
        md.write_text(text + "\n" + bad + "\n", encoding="utf8")
        run(*args, ok=False)
        assert before == (docx.read_bytes(), pdf.read_bytes())


def test_templates(root):
    seed = root / "seed.md"
    seed.write_text(
        "---\ntitle: SECRET_TITLE\nauthor: SECRET_AUTHOR\ncover: true\nheader: true\nnumbering: true\n---\n\n# One\n\n## Two\n\n| X | Y |\n|---|---|\n| a | b |\n",
        encoding="utf8",
    )
    run(seed, "--format", "docx")
    ref = seed.with_suffix(".docx")
    d = Document(ref)
    d.paragraphs[0].alignment = A.LEFT
    d.paragraphs[0].paragraph_format.space_before = Pt(50)
    d.sections[-1].header.paragraphs[0].alignment = A.RIGHT
    d.sections[-1].footer.paragraphs[0].alignment = A.LEFT
    d.sections[-1].header_distance = Pt(22)
    d.tables[0].style = "Table Grid" if "Table Grid" in d.styles else None
    fill = OxmlElement("w:shd")
    fill.set(qn("w:fill"), "EFDFAB")
    d.tables[0].cell(0, 0)._tc.get_or_add_tcPr().append(fill)
    num = d.part.numbering_part.element
    num.xpath("./w:abstractNum[last()]/w:lvl/w:lvlText")[0].set(qn("w:val"), "第%1章")
    d.save(ref)
    original = ref.read_bytes()
    source = root / "new.md"
    source.write_text(
        seed.read_text(encoding="utf8")
        .replace("SECRET_TITLE", "New")
        .replace("SECRET_AUTHOR", "Test")
        .replace("numbering: true", "toc: true"),
        encoding="utf8",
    )
    profile = root / "shape.json"
    run(source, "--template", ref, "--deep-template", "--save-layout", profile, "-o", root / "extracted")
    data = json.loads(profile.read_text(encoding="utf8"))
    assert "SECRET" not in str(data) and data["word"]["numbering"][0] == "第%1章", data
    run(source, "--template", profile)
    result = source.with_suffix(".docx")
    doc = Document(result)
    assert doc.paragraphs[0].alignment == A.LEFT
    assert doc.paragraphs[0].paragraph_format.space_before.pt == 50
    assert doc.sections[-1].header.paragraphs[0].alignment == A.RIGHT
    assert doc.sections[-1].footer.paragraphs[0].alignment == A.LEFT
    assert doc.sections[-1].header_distance.pt == 22
    assert doc.tables[0].cell(0, 0)._tc.xpath("./w:tcPr/w:shd/@w:fill") == ["EFDFAB"]
    assert any("第1章" in p.text for p in doc.paragraphs if p.style.name == "TOC 1")
    with ZipFile(result) as z:
        assert not any(b"SECRET" in z.read(path) for path in z.namelist())
    assert original == ref.read_bytes()
    data["word"]["numbering"] = ["PRIVATE %1"]
    profile.write_text(json.dumps(data))
    run(source, "--template", profile, "-o", root / "invalid", ok=False)


def test_pagination(root):
    sys.path.insert(0, str(ROOT / "scripts"))
    from layout_review import balance

    def write(path, compact=False, omit=False):
        with pymupdf.open() as book:
            page = book.new_page()
            page.insert_text((100, 100), "First paragraph")
            if not compact:
                page = book.new_page()
            if not omit:
                page.insert_text((100, 160), "Second paragraph")
            book.save(path)

    pdf = root / "initial.pdf"
    write(pdf)
    before = pdf.read_bytes()
    assert not balance(pdf, lambda path: write(path, True, True))
    assert pdf.read_bytes() == before
    assert balance(pdf, lambda path: write(path, True))
    with pymupdf.open(pdf) as book:
        assert len(book) == 1 and "Second" in book[0].get_text()


def test_reviews(root):
    gallery = root / "gallery.png"
    args = (
        EX / "lesson.md",
        "--preview",
        gallery,
        "--compare",
        "classic,modern," + str(EX / "seminar.json"),
    )
    run(*args)
    assert Image.open(gallery).size == (2040, 980)
    first = gallery.read_bytes()
    run(*args, ok=False)
    assert first == gallery.read_bytes()
    run(
        EX / "lesson.md",
        "--preview",
        root / "missing.png",
        "--preview-page",
        "90",
        ok=False,
    )
    assert not (root / "missing.png").exists()
    run(EX / "practice_exam.md", "-o", root / "exam", "--balance")
    with pymupdf.open(root / "exam.pdf") as d:
        assert len(d) >= 2 and "参考答案" not in d[0].get_text()
    run(EX / "lesson.md", "--template", EX / "seminar.json", "--balance", "-o", root / "tpl_bal")
    assert (root / "tpl_bal.pdf").is_file()
    run(EX / "lesson.md", "--format", "docx", "--balance", "-o", root / "no_pdf_bal", ok=False)
    run(EX / "lesson.md", "--balance", "--target-pages", "0", "-o", root / "bad_tp", ok=False)
    if shutil.which("soffice") or shutil.which("libreoffice"):
        run(
            EX / "academic_report.md",
            "-o",
            root / "lo",
            "--balance",
            "--pdf-engine",
            "libreoffice",
        )
        run(EX / "academic_report.md", "--verify-docx", root / "lo.docx")
    if os.environ.get("CN_TEST_WORD") == "1":
        run(EX / "academic_report.md", "--pdf-engine", "word", "-o", root / "word")
        with pymupdf.open(root / "word.pdf") as d:
            assert len(d) >= 4 and "1" in d[2].get_text()
    elif sys.platform != "darwin":
        run(EX / "lesson.md", "-o", root / "word", "--pdf-engine", "word", ok=False)
        assert not (root / "word.docx").exists()


if __name__ == "__main__":
    with TemporaryDirectory() as folder:
        for test in (test_refs, test_templates, test_pagination, test_reviews):
            test(Path(folder))
            print("PASS", test.__name__)
