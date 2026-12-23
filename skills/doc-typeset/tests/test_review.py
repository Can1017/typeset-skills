# /// script
# requires-python = ">=3.10"
# dependencies = ["python-docx>=1.1", "typst>=0.11", "pypdf>=4.0", "pymupdf>=1.24", "pypdfium2>=4.0", "pillow>=10.0"]
# ///
"""Regression tests for review, master templates and safe pagination."""

import json
import os
import subprocess
import sys
import tempfile
from pathlib import Path
from unittest.mock import patch
from zipfile import ZipFile

import pymupdf
from docx import Document
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
from PIL import Image

ROOT = Path(__file__).resolve().parents[1]
EX = ROOT / "examples"
sys.path.insert(0, str(ROOT / "scripts"))
from layout_review import body
from native_word import staging_paths
from pdf_audit import chinese_line_issues
from review_writing import review, source_text


def run(name, *args, ok=True):
    p = subprocess.run(
        [sys.executable, str(ROOT / "scripts" / name), *map(str, args)],
        text=True,
        capture_output=True,
        check=False,
    )
    assert (p.returncode == 0) == ok, (p.stdout, p.stderr)
    return p


def test_template(root):
    ref = root / "master.docx"
    logo = root / "logo.png"
    Image.new("RGB", (50, 15), "blue").save(logo)
    d = Document()
    d.settings.odd_and_even_pages_header_footer = True
    sec = d.sections[0]
    sec.header.paragraphs[0].add_run().add_picture(str(logo))
    sec.even_page_header.paragraphs[0].text = "Even {{课号}}"
    p = d.add_paragraph()
    # VML text box in the cover, independent of the body marker.
    p.add_run()._r.append(
        parse_xml(
            f'<w:pict {nsdecls("w")} xmlns:v="urn:schemas-microsoft-com:vml"><v:shape id="box"><v:textbox><w:txbxContent><w:p><w:r><w:t>{{{{课号}}}}</w:t></w:r></w:p></w:txbxContent></v:textbox></v:shape></w:pict>'
        )
    )
    p = d.add_paragraph("{{正")
    p.add_run("文}}")
    d.add_paragraph("After")
    d.save(ref)
    original = ref.read_bytes()
    data = root / "fields.json"
    data.write_text('{"课号":"A12"}', encoding="utf8")
    md = root / "body.md"
    md.write_text(
        "# 目标\n\n核对**人数**和 $x=2$。\n\n|a|b|\n|---|---|\n|1|2|", encoding="utf8"
    )
    output = root / "report.docx"
    args = ("fill_docx.py", ref, "--body", md, "--data", data, "-o")
    run(*args, output)
    report = Document(output)
    assert "After" in source_text(output, None)
    assert report.sections[0].even_page_header.paragraphs[0].text == "Even A12"
    assert report.settings.odd_and_even_pages_header_footer
    assert report.paragraphs[1].style.name == "Heading 1"
    assert report.paragraphs[-1].text == "After"
    assert len(report.tables) == 1 and len(report.element.xpath("//m:oMath")) == 1
    assert "A12" in report.element.xpath("//w:txbxContent//w:t/text()")
    with ZipFile(ref) as a, ZipFile(output) as b:
        for key in a.namelist():
            if key.startswith("word/media/") or key in (
                "word/numbering.xml",
                "word/styles.xml",
            ):
                assert a.read(key) == b.read(key)
    run(*args, output, ok=False)
    for text in (
        "![asset](missing.png)",
        "{{正文}}",
        "- list",
        "[link](https://example.org)",
    ):
        md.write_text(text, encoding="utf8")
        run(*args, root / "unsafe.docx", ok=False)
        assert not (root / "unsafe.docx").exists()
    assert ref.read_bytes() == original


def test_evidence(root):
    assert not review(EX / "research.md", EX / "brief.json")["issues"]
    old = root / "before.md"
    draft = root / "after.md"
    old.write_text("# 结论\n\n可能增加 12% [@base]。$x=2$\n", encoding="utf8")
    draft.write_text(
        "# 结论\n\n预计增加 13% [@new]。$x=3$\n\n```\n12%\n```\n", encoding="utf8"
    )
    pdf = root / "data.pdf"
    with pymupdf.open() as doc:
        doc.new_page()
        doc.new_page().insert_text((100, 100), "Attendance rose by 12%")
        doc.save(pdf)
    brief = root / "rules.json"
    row = dict(
        source="data.pdf", claim="预计增加 13%", quote="Attendance rose by 12%", page=2
    )
    rules = dict(
        min_chars=60,
        headings=["背景"],
        required=["12%"],
        avoid=["预计"],
        evidence=[row],
    )
    brief.write_text(json.dumps(rules), encoding="utf8")
    p = run(
        "review_writing.py",
        draft,
        "--against",
        old,
        "--brief",
        brief,
        "--strict",
        "--json",
        ok=False,
    )
    info = json.loads(p.stdout)
    codes = {item["code"] for item in info["issues"]}
    assert p.returncode == 2 and info["excerpts_found"] == 1
    assert {
        "numbers-changed",
        "qualifiers-changed",
        "citations-changed",
        "formulas-changed",
        "length",
        "heading-missing",
        "term-missing",
        "term-review",
        "number-review",
    } <= codes, codes
    for key, val, expected in (
        ("page", 1, "source-empty"),
        ("page", 3, "source-unreadable"),
        ("quote", "unknown", "quote-missing"),
        ("source", "../data.pdf", "source-missing"),
        ("claim", "old", "claim-missing"),
    ):
        brief.write_text(json.dumps({"evidence": [{**row, key: val}]}))
        assert review(draft, brief)["issues"][0]["code"] == expected
    ppt = root / "notes.pptx"
    with ZipFile(ppt, "w") as z:
        z.writestr(
            "ppt/presentation.xml",
            '<presentation xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sldIdLst><sldId r:id="s2"/><sldId r:id="s1"/></sldIdLst></presentation>',
        )
        z.writestr(
            "ppt/_rels/presentation.xml.rels",
            '<Relationships><Relationship Id="s1" Target="slides/slide1.xml"/><Relationship Id="s2" Target="slides/slide2.xml"/></Relationships>',
        )
        for i in [1, 2]:
            z.writestr(
                f"ppt/slides/slide{i}.xml", f"<sld><p><r><t>Slide {i}</t></r></p></sld>"
            )
    assert source_text(ppt, 1) == "Slide 2"


def test_workspace(root):
    folder = root / "temporary"
    with patch.dict(os.environ, {"CN_DOC_WORD_DIR": str(folder)}):
        for _ in range(2):
            with staging_paths() as (src, dest):
                assert src.parent == folder and src.exists()
                dest.write_text("test")
            assert not list(folder.iterdir())
        saved = folder / "saved"
        saved.write_text("keep")
        try:
            with staging_paths():
                raise AssertionError("accepted non-empty workspace")
        except ValueError:
            assert saved.read_text() == "keep"


def test_pagination(root):
    def toc(name, number, target):
        path = root / name
        with pymupdf.open() as pdf:
            for _ in range(3):
                pdf.new_page()
            pdf[0].insert_text((70, 110), f"Topic .......... {number}")
            pdf[0].insert_link(
                {
                    "kind": pymupdf.LINK_GOTO,
                    "page": target,
                    "from": pymupdf.Rect(70, 96, 300, 114),
                }
            )
            pdf.set_toc([[1, "Topic", 2]])
            pdf.save(path)
        return body(path)

    assert toc("valid.pdf", 1, 1) != toc("bad-folio.pdf", 2, 1)
    assert toc("bad-target.pdf", 1, 2) != body(root / "valid.pdf")
    block = {
        "lines": [
            {
                "bbox": [0, 80, 100, 90],
                "spans": [{"text": "，这一段有问题", "font": "Body"}],
            }
        ]
    }
    assert len(list(chinese_line_issues([block]))) == 1
    block["lines"][0]["spans"][0]["font"] = "Menlo"
    assert not list(chinese_line_issues([block]))
    for style in ("surface", "leftbar"):
        dest = root / style
        opts = [EX / "lesson.md", "--callout-style", style]
        run("build_doc.py", *opts, "--format", "docx", "-o", dest)
        expected = "提示：" if style == "leftbar" else "提示　"
        assert any(
            p.text.startswith(expected) and p._p.xpath(".//m:oMath")
            for p in Document(dest.with_suffix(".docx")).paragraphs
        )
        run("build_doc.py", *opts, "--verify-docx", dest.with_suffix(".docx"))


if __name__ == "__main__":
    with tempfile.TemporaryDirectory() as tmp:
        for check in (test_template, test_evidence, test_workspace, test_pagination):
            check(Path(tmp))
            print("PASS", check.__name__)
