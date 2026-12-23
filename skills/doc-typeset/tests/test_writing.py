# /// script
# requires-python = ">=3.10"
# dependencies = ["python-docx>=1.1", "typst>=0.11", "pypdf>=4.0", "pymupdf>=1.24", "pypdfium2>=4.0", "pillow>=10.0"]
# ///
"""Writing and documentation examples. Run locally or in the CI environment."""

import json
import re
import subprocess
import sys
import tempfile
from pathlib import Path

import pymupdf
from docx import Document

ROOT = Path(__file__).resolve().parents[1]
EX = ROOT / "examples"
BUILD = ROOT / "scripts" / "build_doc.py"
CHECK = ROOT / "scripts" / "check_draft.py"


def run(*args, ok=True):
    p = subprocess.run(
        [sys.executable, *map(str, args)], capture_output=True, text=True, check=False
    )
    assert (p.returncode == 0) == ok, p.stdout + p.stderr
    return p


def read(base):
    with pymupdf.open(str(base) + ".pdf") as doc:
        pdf = [re.sub(r"\s+", "", p.get_text()) for p in doc]
    return pdf, Document(str(base) + ".docx")


def test_lint(root):
    path = root / "初稿.md"
    path.write_text(
        """# 标题
### 跳了一级
文献[1–3]及未定义脚注[^unknown]。
![](none.png)
【待确认】
````md
```
TODO [23]
```
````
`TBD [42]` 和 $a[17]$。
# 参考文献
[1] 资料甲
[3] 资料乙
[3] 资料丙
[^a]: 未使用
""",
        encoding="utf-8",
    )
    raw = path.read_bytes()
    result = run(CHECK, path, "--strict", "--json", ok=False)
    assert result.returncode == 2
    issues = json.loads(result.stdout)[0]["issues"]
    assert [(x["line"], x["code"]) for x in issues] == [
        (2, "heading-jump"),
        (3, "note-missing"),
        (3, "ref-missing"),
        (4, "image-label"),
        (4, "image-missing"),
        (5, "unfinished"),
        (15, "ref-duplicate"),
        (16, "note-unused"),
    ], issues
    assert path.read_bytes() == raw
    for bad, code in [("```python\nprint(1)", "fence-open"), ("$$\nX=1", "math-open")]:
        path.write_text(bad, encoding="utf-8")
        assert code in run(CHECK, path).stdout
    run(
        CHECK, "--strict", "--bibliography", EX / "sample.bib", *sorted(EX.glob("*.md"))
    )
    # Full-width Chinese colon after a numeric citation (e.g. [1]：) must be recognized as a citation,
    # and raw mermaid code fences must be flagged before PDF/Word delivery.
    cjk_cite = root / "cjk_cite.md"
    cjk_cite.write_text(
        "# 概述\n\n经典策略 [1]：先近似后回退。\n\n```mermaid\ngraph LR\n  A --> B\n```\n\n# 参考文献\n\n[1] Ziv 1991.\n",
        encoding="utf-8",
    )
    res_cjk = run(CHECK, cjk_cite, "--strict", "--json", ok=False)
    cjk_issues = json.loads(res_cjk.stdout)[0]["issues"]
    codes = [x["code"] for x in cjk_issues]
    assert "ref-unused" not in codes, cjk_issues
    assert "mermaid-raw" in codes, cjk_issues
    # inspect_pdf.parse_pages supports ranges like 1-3,5
    sys.path.insert(0, str(ROOT / "scripts"))
    import build_doc
    import inspect_pdf

    assert inspect_pdf.parse_pages("1-3,5,2-4", 6) == [1, 2, 3, 4, 5]
    # .typeset.yaml project config loading (doc: overrides flat, without PyYAML)
    cfg_dir = root / "cfg_proj"
    cfg_dir.mkdir(exist_ok=True)
    (cfg_dir / ".typeset.yaml").write_text(
        "theme: black\ndoc:\n  preset: notes\n  font_pack: book\n  callout_style: rule\n",
        encoding="utf-8",
    )
    loaded = build_doc.load_typeset_config(cfg_dir, section="doc")
    assert loaded["preset"] == "notes" and loaded["font_pack"] == "book" and loaded["callout_style"] == "rule"
    # render_mermaid_blocks skips gracefully when mmdc is unavailable
    from unittest.mock import patch

    with patch("shutil.which", return_value=None):
        md_out, cnt, skipped = build_doc.render_mermaid_blocks(
            "# 图\n\n```mermaid\ngraph LR\n  A-->B\n```\n", cfg_dir / "m"
        )
        assert cnt == 0 and skipped and "```mermaid" in md_out
    # Abstract followed by <!-- pagebreak --> + embedded local SVG builds cleanly to both PDF & DOCX
    (cfg_dir / "fig.svg").write_text(
        '<svg xmlns="http://www.w3.org/2000/svg" width="200" height="80">'
        '<rect width="200" height="80" fill="#2C4A6E"/></svg>',
        encoding="utf-8",
    )
    abs_svg_md = cfg_dir / "abs_svg.md"
    abs_svg_md.write_text(
        "---\ntitle: 摘要分页与矢量图测试\n---\n\n**摘　要**：测试正文。\n\n**关键词**：测试\n\n"
        "<!-- pagebreak -->\n\n# 正文\n\n![示意图](fig.svg)\n",
        encoding="utf-8",
    )
    run(BUILD, abs_svg_md, "--no-config", "-o", cfg_dir / "abs_svg_out")
    assert (cfg_dir / "abs_svg_out.pdf").is_file() and (cfg_dir / "abs_svg_out.docx").is_file()


def test_short(root):
    path = root / "一页 讲义.md"
    for content in ["# 单个标题\n\n", ""]:
        path.write_text(
            "---\npreset: notes\n---\n\n" + content + "这是一页简短的讲义。\n",
            encoding="utf-8",
        )
        dest = root / "子目录" / ("讲义.v2" if content else "讲义.v3")
        run(BUILD, path, "-o", dest)
        pdf, word = read(dest)
        assert len(pdf) == 1 and "目录" not in pdf[0] and "一页简短" in pdf[0]
        styles = [(p.style.name, p.text[:20]) for p in word.paragraphs]
        assert not word.element.xpath('//w:instrText[contains(.,"TOC ")]'), styles
        assert not word.settings.element.xpath("./w:updateFields")
        if content:
            assert ("Title", "单个标题") in styles, styles
        assert not (root / "子目录" / "讲义.pdf").exists()


def test_samples(root):
    for stem in ("lesson", "decision_memo", "practice_exam", "seminar"):
        args = ["--template", EX / "seminar.json"] if stem == "seminar" else []
        source = EX / ("lesson.md" if args else stem + ".md")
        run(BUILD, source, "-o", root / stem, *args)
        pdf, word = read(root / stem)
        if stem == "lesson":
            assert word.settings.element.xpath(
                './w:compat/w:compatSetting[@w:name="compatibilityMode"]/@w:val'
            ) == ["15"]
            assert not word.settings.element.xpath("./w:updateFields")
            normal = word.styles["Normal"]
            assert normal.paragraph_format.first_line_indent.pt == 24
            assert not normal.element.xpath("./w:pPr/w:ind/@w:firstLineChars")
            assert normal.element.xpath('./w:pPr/w:spacing[@w:lineRule="atLeast"]')
            for footer in (word.sections[0].footer, word.sections[0].first_page_footer):
                assert footer._element.xpath('.//w:instrText[contains(.,"PAGE")]')
                assert not footer._element.xpath(".//w:fldChar/@w:dirty")
        if stem == "practice_exam":
            assert len(pdf) == 2 and "参考答案" not in pdf[0] and "参考答案" in pdf[1]
            assert word.element.xpath('//w:br[@w:type="page"]')
        elif stem == "decision_memo":
            assert len(word.tables) == 1 and "使用率" in pdf[0]
        else:
            assert word.element.xpath("//m:oMath") and "lower_bound" in "".join(pdf)
            assert word.styles["Title"].font.size.pt == (23 if args else 22)
            if args:
                assert str(word.styles["Title"].font.color.rgb) == "7B3220"


def test_citations(root):
    dest = root / "citations"
    bib = EX / "sample.bib"
    run(BUILD, EX / "reading_note.md", "--bibliography", bib, "-o", dest)
    pages, word = read(dest)
    for body in (
        "".join(pages),
        "".join(p.text.replace(" ", "") for p in word.paragraphs),
    ):
        assert (
            "IllustrativeSurvey" in body
            and "@sample2025" not in body
            and body.count("参考文献") == 1
        ), body
    assert not next(
        p for p in word.paragraphs if p.text == "参考文献"
    ).paragraph_format.page_break_before
    err = run(BUILD, EX / "reading_note.md", "--format", "docx", "-o", root / "missing_bib", ok=False)
    assert "--bibliography" in err.stderr
    assert "library-missing" in run(CHECK, EX / "reading_note.md").stdout
    numeric = root / "numeric"
    run(
        BUILD,
        EX / "reading_note.md",
        "--bibliography",
        bib,
        "--csl",
        EX / "numeric-demo.csl",
        "-o",
        numeric,
    )
    pdf_num, word_num = read(numeric)
    assert "".join(pdf_num).count("[1]") == 2
    assert sum(p.text.count("[1]") for p in word_num.paragraphs) == 2
    before = [dest.with_suffix(ext).read_bytes() for ext in (".pdf", ".docx")]
    invalid = root / "missing.md"
    invalid.write_text("# A\n\nMissing [@missingkey].\n", encoding="utf-8")
    assert "key-missing" in run(CHECK, invalid, "--bibliography", bib).stdout
    result = run(BUILD, invalid, "--bibliography", bib, "-o", root / "unresolved", ok=False)
    assert "missingkey" in result.stderr
    assert before == [dest.with_suffix(ext).read_bytes() for ext in (".pdf", ".docx")]
    run(BUILD, invalid, "--csl", root / "invalid.csl", ok=False)


def test_documents(root):
    for part in [
        ROOT / "README.md",
        ROOT / "SKILL.md",
        *ROOT.glob("docs/*.md"),
        *ROOT.glob("references/*.md"),
    ]:
        for link in re.findall(r"\]\(([^() ]+)\)", part.read_text(encoding="utf-8")):
            if "://" not in link and not link.startswith("#"):
                marker = link.split("#")[0]
                assert (part.parent / marker).exists(), (part, marker)


if __name__ == "__main__":
    with tempfile.TemporaryDirectory() as temp:
        for check in (
            test_lint,
            test_short,
            test_samples,
            test_citations,
            test_documents,
        ):
            check(Path(temp))
            print("PASS", check.__name__)
