# /// script
# requires-python = ">=3.10"
# dependencies = ["python-docx>=1.2","pymupdf","typst"]
# ///
"""Round trip custom styles and exercise the same manuscript in several genres."""

import json
import subprocess
import sys
import tempfile
from pathlib import Path

import pymupdf
from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml.ns import qn
from docx.shared import Pt

root = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(root / "scripts"))
from layout_template import extract
from office_check import check


def test_genres(tmp_path):
    directory = tmp_path
    draft = directory / "sample.md"
    draft.write_text("""---
title: 资料来源与排版测试
toc: false
---

# 方法

来源于现场的观察记录应保留正常缩进。

> [!IMPORTANT]
> 仅观察五天，$x=2$。

表 1　观察样本

| 组别 | 人数 |
|---|---|
| A | 12 |

*资料来源　模拟记录。*

```
来源：代码中的字符串
```
""")

    def run(name, *opts, fail=False):
        dest = directory / name
        result = subprocess.run(
            [
                sys.executable,
                str(root / "scripts/build_doc.py"),
                str(draft),
                "-o",
                str(dest),
                *map(str, opts),
            ],
            check=False,
            capture_output=True,
            text=True,
        )
        if fail:
            assert result.returncode and not dest.with_suffix(".docx").exists()
            return
        assert result.returncode == 0, result.stderr
        assert not check(dest.with_suffix(".docx"))
        doc = Document(dest.with_suffix(".docx"))
        assert len(doc.element.xpath("//m:oMath")) == 1
        assert len([p for p in doc.paragraphs if p.style.name == "Source Attribution"]) == 1, [
            (p.style.name, p.text) for p in doc.paragraphs
        ]
        assert any(
            p.text.startswith("来源于") and p.style.name != "Source Attribution" for p in doc.paragraphs
        )
        assert "◆" not in doc.element.xml and "ADMONITIONTAG" not in doc.element.xml
        with pymupdf.open(dest.with_suffix(".pdf")) as pdf:
            assert all("◆" not in page.get_text() for page in pdf)
            assert not any("tsSource" in page.get_text() for page in pdf)
        return doc

    for name in ("notes", "academic", "exam", "brief", "decision"):
        doc = run(name, "--preset", name)
        p = next(p for p in doc.paragraphs if "仅观察" in p.text)
        assert bool(p._p.xpath("./w:pPr/w:shd")) == (name == "notes")
        assert p.text.startswith("重要　") == (name == "notes")
        if name in ("academic", "exam"):
            assert p.text.startswith("仅观察五天")
            assert not p._p.xpath("./w:pPr/w:shd | ./w:pPr/w:pBdr")
        assert doc.styles["Source Attribution"].paragraph_format.first_line_indent.pt == 0
        assert doc.styles["Normal"].paragraph_format.first_line_indent.pt == (
            0 if name in ("brief", "decision") else 24
        )
        assert any(
            p.text == "来源：代码中的字符串" and p.style.name != "Source Attribution"
            for p in doc.paragraphs
        )
    doc = run("override", "--preset", "academic", "--callout-style", "frame")
    assert any(p._p.xpath("./w:pPr/w:pBdr") and "仅观察" in p.text for p in doc.paragraphs)
    original = directory / "ref.docx"
    doc = Document()
    for name in ("正文定制", "样例出处"):
        st = doc.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
        st.font.name = "Arial"
        st.element.rPr.rFonts.set(qn("w:eastAsia"), "Source Han Sans SC")
        st.font.size = Pt(11 if name == "正文定制" else 9)
        if name == "正文定制":
            st.element.get_or_add_pPr().get_or_add_ind().set(qn("w:firstLineChars"), "200")
        else:
            st.paragraph_format.alignment = 2
        doc.add_paragraph("DO NOT COPY", style=name)
    doc.save(original)
    mapping = {"body": "正文定制", "source_note": "样例出处"}
    settings = extract(original, style_map=mapping)
    assert settings["body"]["indent"] == 22 and settings["source_note"]["align"] == "right"
    m = directory / "map.json"
    m.write_text(json.dumps(mapping))
    assert extract(original, style_map=mapping)["source_note"]["latin_font"] == "Arial"
    flat_profile = directory / "flat.json"
    flat_profile.write_text(
        json.dumps(
            {
                "body": {"font": "Source Han Sans SC", "pt": 12, "indent": 12},
                "source_note": {"font": "Source Han Sans SC", "pt": 9, "align": "right"},
                "title": {"align": "left"},
            }
        )
    )
    json_doc = run("from_json", "--template", flat_profile)
    assert json_doc.styles["Normal"].paragraph_format.first_line_indent.pt == 12
    out = run("mapped", "--template", original, "--style-map", m)
    assert "DO NOT COPY" not in out.element.xml
    assert out.styles["Normal"].font.name == "Arial"
    assert out.styles["Normal"].paragraph_format.first_line_indent.pt == 22
    assert out.styles["Source Attribution"].font.size.pt == 9
    saved = directory / "original-layout.json"
    out = run("flat", "--template", original, "--style-map", m, "--indent", "0pt", "--save-layout", saved)
    assert json.loads(saved.read_text(encoding="utf-8"))["body"]["indent"] == 22
    assert out.styles["Normal"].paragraph_format.first_line_indent.pt == 0
    m.write_text('{"body":"missing"}')
    run("bad", "--template", original, "--style-map", m, fail=True)


if __name__ == "__main__":
    with tempfile.TemporaryDirectory() as d:
        test_genres(Path(d))
    print("PASS genre-sensitive notes, source lines, custom Word roles and overrides")
