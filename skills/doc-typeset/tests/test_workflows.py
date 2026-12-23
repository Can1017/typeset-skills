# /// script
# requires-python = ">=3.10"
# dependencies = ["python-docx>=1.1", "typst>=0.11", "pypdf>=4.0", "pymupdf>=1.24", "pypdfium2>=4.0", "pillow>=10.0"]
# ///
"""End-to-end checks for public commands. All inputs are generated locally."""

import json
import os
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path
from zipfile import ZipFile

import pymupdf
from docx import Document
from docx.shared import Pt

ROOT = Path(__file__).resolve().parents[1]
SCRIPTS = ROOT / "scripts"


def run(script, *args, ok=True):
    process = subprocess.run(
        [sys.executable, str(SCRIPTS / script), *map(str, args)],
        capture_output=True,
        text=True,
        check=False,
    )
    assert (process.returncode == 0) == ok, process.stdout + process.stderr
    return process.stdout


def test_form(root):
    form = root / "form.docx"
    paper = Document()
    p = paper.add_paragraph("申请人 ")
    p.add_run("{{姓").bold = True
    p.add_run("名}}  课程 {{课程}}")
    paper.add_table(rows=1, cols=1).cell(0, 0).text = "{{姓名}}"
    paper.sections[0].header.paragraphs[0].text = "标题 {{课程}}"
    paper.sections[0].footer.paragraphs[0].text = "保留原页脚"
    paper.save(form)
    raw = form.read_bytes()
    data = root / "data.json"
    dest = root / "filled.docx"
    assert "姓名" in run("fill_docx.py", form)
    data.write_text('{"姓名":"甲"}', encoding="utf-8")
    run("fill_docx.py", form, "--data", data, "-o", dest, ok=False)
    assert not dest.exists()
    data.write_text('{"姓名":"甲 & 乙","课程":"<应用>"}', encoding="utf-8")
    run("fill_docx.py", form, "--data", data, "-o", dest)
    filled = Document(dest)
    assert filled.paragraphs[0].text == "申请人 甲 & 乙  课程 <应用>"
    assert filled.paragraphs[0].runs[1].bold
    assert filled.tables[0].cell(0, 0).text == "甲 & 乙"
    assert filled.sections[0].header.paragraphs[0].text == "标题 <应用>"
    assert filled.sections[0].footer.paragraphs[0].text == "保留原页脚"
    assert form.read_bytes() == raw
    run("fill_docx.py", form, "--data", data, "-o", dest, ok=False)


def test_build(root):
    md = root / "source.md"
    md.write_text(
        """---
title: "C# [Review] & Analysis"
org: Sample University
toc: true
cover: true
numbering: true
highlight: true
---

**摘要**：An equation $x^2$ and [a link](https://example.org).

# Repeat

> [!TIP]
> **Important** $y^2$ and [other link](https://example.com).

```python
def example(x):
    return x + 5
```

<!-- pagebreak -->

# Repeat

Another page.
""",
        encoding="utf-8",
    )
    ref = root / "ref.docx"
    doc = Document()
    doc.styles["Normal"].font.size = Pt(13)
    doc.add_paragraph("PRIVATE SOURCE CONTENT")
    doc.save(ref)
    os.environ["CN_DOC_TEMPLATE_DIR"] = str(root / "library")
    preview = root / "preview.png"
    run(
        "build_doc.py",
        md,
        "--template",
        ref,
        "--save-layout",
        "@示例",
        "--preview",
        preview,
    )
    assert preview.read_bytes().startswith(b"\x89PNG")
    assert not md.with_suffix(".pdf").exists() and not md.with_suffix(".docx").exists()
    assert "@示例" in run("build_doc.py", "--list-templates")
    profile = root / "library/示例.json"
    assert "PRIVATE SOURCE" not in profile.read_text(encoding="utf-8")
    obj = json.loads(profile.read_text(encoding="utf-8"))
    obj["body"]["pt"] = 12.5
    profile.write_text(json.dumps(obj), encoding="utf-8")
    run("build_doc.py", md, "--template", "@示例")
    result = Document(md.with_suffix(".docx"))
    assert result.styles["Normal"].font.size.pt == 12.5
    assert len(result.sections) == 3
    assert len(result.element.xpath("//m:oMath")) == 2
    assert len(result.element.xpath("//w:hyperlink[@r:id]")) == 2
    assert len(result.element.xpath('//w:instrText[contains(.,"TOC ")]')) == 1
    assert (
        len(
            {
                n.text
                for n in result.element.xpath('//w:instrText[contains(.,"PAGEREF ")]')
            }
        )
        == 2
    )
    assert result.settings.element.xpath("./w:updateFields")
    titles = [p for p in result.paragraphs if p.style.name == "Heading 1"]
    assert len(titles) == 2 and all(p._p.xpath("./w:pPr/w:numPr") for p in titles)
    assert result.element.xpath('//w:rStyle[@w:val="KeywordTok"]')
    with pymupdf.open(md.with_suffix(".pdf")) as pdf:
        assert "C# [Review]" in pdf.metadata["title"]
    with ZipFile(md.with_suffix(".docx")) as z:
        assert b"PRIVATE SOURCE" not in z.read("word/document.xml")
    obj["body"]["pt"] = "12pt, fill: black"
    profile.write_text(json.dumps(obj), encoding="utf-8")
    run("build_doc.py", md, "--template", "@示例", "-o", root / "rejected", ok=False)
    run("build_doc.py", md, "--template", "@../escape", "-o", root / "rejected", ok=False)
    run("build_doc.py", md, "--template", ref, "--save-layout", "@示例", "-o", root / "rejected", ok=False)
    if shutil.which("soffice") or shutil.which("libreoffice"):
        run("build_doc.py", md, "--pdf-engine", "libreoffice", "-o", root / "office")
        out = Document(root / "office.docx")
        rows = [p for p in out.paragraphs if p.style.name == "TOC 1"]
        assert [p._p.xpath("./w:r/w:t")[-1].text for p in rows] == ["1", "2"]
        with pymupdf.open(root / "office.pdf") as pdf:
            assert "Sample University" in pdf[0].get_text()
            assert "Table of Contents" not in pdf[1].get_text()


def test_navigation(root):
    path = root / "links.pdf"
    report = root / "links.json"
    args = (path, "--backend", "python", "--report", report, "--out-dir", root,
            "--require-internal-links", "--scale", "0.25")
    with pymupdf.open() as pdf:
        pdf.new_page()
        pdf.new_page()
        pdf[0].insert_link({
            "kind": pymupdf.LINK_URI, "uri": "https://example.org",
            "from": pymupdf.Rect(50, 50, 130, 80),
        })
        # A zero-height jump at a page boundary cannot be clicked.
        pdf[0].insert_link({
            "kind": pymupdf.LINK_GOTO, "page": 1,
            "from": pymupdf.Rect(50, 180, 130, 180),
        })
        pdf.save(path)
        assert "未检测到" in run("inspect_pdf.py", *args, ok=False)
        pdf[0].insert_link({
            "kind": pymupdf.LINK_GOTO, "page": 1,
            "from": pymupdf.Rect(50, 90, 130, 120),
        })
        pdf.save(path)
    run("inspect_pdf.py", *args)
    data = json.loads(report.read_text(encoding="utf-8"))
    assert data["links"] == 2 and data["internal_links"] == 1
    assert data["pages"][0]["internal_targets"] == [2]


def test_check(root):
    source = root / "audit.pdf"
    with pymupdf.open() as pdf:
        for i in range(7):
            page = pdf.new_page()
            if i != 4:
                page.insert_text((50, 360), "CNDOCPAGEBREAKTOKEN" if i == 3 else "text")
        pdf.save(source)
    report = root / "check.json"
    run(
        "inspect_pdf.py",
        source,
        "--backend",
        "python",
        "--strict",
        "--scale",
        "0.3",
        "--report",
        report,
        "--out-dir",
        root,
        ok=False,
    )
    info = json.loads(report.read_text(encoding="utf-8"))
    assert (
        len(info["pages"]) == 7
        and info["pages"][3]["warnings"]
        and info["pages"][4]["warnings"]
    )
    assert (root / "p04.png").exists() and (root / "p05.png").exists()


if __name__ == "__main__":
    with tempfile.TemporaryDirectory() as tmp:
        for test in (test_form, test_build, test_check, test_navigation):
            test(Path(tmp))
            print("PASS", test.__name__)
