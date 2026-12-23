"""End-to-end Word and PDF references, without relying on an installed citation style."""

from pathlib import Path
from tempfile import TemporaryDirectory
import sys, subprocess

import pymupdf
from docx import Document
from docx.shared import Pt

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))
from check_draft import inspect
from office_check import check


def test_references():
    with TemporaryDirectory() as t:
        base = Path(t)

        def build(name, text, *args):
            src = base / (name + ".md")
            src.write_text("---\ntitle: 测试\ntoc: false\npreset: academic\n---\n\n" + text)
            subprocess.run(
                [sys.executable, ROOT / "scripts/build_doc.py", src, "-o", base / name, *args],
                check=True,
            )
            assert not check(base / (name + ".docx"))
            return Document(base / (name + ".docx"))

        md = "# 方法\n\n说明见[1]和[12]。\n\n参考文献：\n\n[1] 作者. 题名[J]. 期刊, 2025.\n[12] Author. *A long title*. 2026.\n\n# 附录\n\n[1] 普通附录条目。"
        doc = build("manual", md)
        refs = [p for p in doc.paragraphs if p.style.name == "Ref Item"]
        assert len(refs) == 2 and all(p.paragraph_format.keep_together for p in refs)
        assert all(p.paragraph_format.first_line_indent.pt < 0 for p in refs)
        assert refs[0].paragraph_format.left_indent == refs[1].paragraph_format.left_indent
        assert any(r.italic for r in refs[1].runs)
        assert doc.paragraphs[-1].style.name != "Ref Item"
        report = inspect(base / "manual.md")
        assert report["references"] == 2
        doc = build(
            "numeric",
            "正文 [@sample2025]。",
            "--bibliography",
            ROOT / "examples/sample.bib",
            "--citation-style",
            "numeric",
        )
        p = next(p for p in doc.paragraphs if p.style.name == "Ref Item")
        assert "[1]" in p.text and "2025" in p.text and "Fictional Press" in p.text
        assert p._p.xpath(".//w:tab") and p.paragraph_format.keep_together
        with pymupdf.open(base / "numeric.pdf") as pdf:
            assert "".join(pg.get_text() for pg in pdf).count("[1]") == 2
        ref = Document()
        ref.add_paragraph("参考文献")
        ref.add_paragraph("[1] 李某. 示例标题. 2020.").runs[0].font.size = Pt(9)
        ref.save(base / "ref.docx")
        doc = build(
            "mapped",
            "# 研究\n\n正文。\n\n## References\n\n[1] Citation text.",
            "--template",
            base / "ref.docx",
        )
        assert doc.styles["Ref Item"].font.size.pt == 9
        assert doc.paragraphs[-1].style.name == "Ref Item"


if __name__ == "__main__":
    test_references()
