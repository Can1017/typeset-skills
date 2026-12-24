"""Regression tests for GitHub-style callout admonitions with optional inline titles."""
from pathlib import Path
import sys
import tempfile

from docx import Document
import pymupdf

SCRIPTS = Path(__file__).resolve().parents[1] / "scripts"
sys.path.insert(0, str(SCRIPTS))
from docx_render import build_docx
from md_preprocess import preprocess_admonitions_md
from typst_render import build_pdf

ALERT_MARKERS = tuple("[!" + name + "]" for name in ("NOTE", "TIP", "IMPORTANT", "WARNING", "CAUTION"))


def _assert_no_leaked_markers(text: str) -> None:
    upper = text.upper()
    assert "ADMONITIONTAG" not in text, f"ADMONITIONTAG leaked: {text[:300]!r}"
    for marker in ALERT_MARKERS:
        assert marker not in upper, f"{marker} leaked: {text[:300]!r}"


def test_preprocess_admonitions_variants():
    sample = (
        "> [!NOTE]\n"
        "> 标准多行正文。\n\n"
        "> [!NOTE] 阅读定位与改写说明\n"
        "> 第一行正文。\n"
        "> 第二行正文。\n\n"
        "> [!TIP] 留给下一课：`PostToolUse` 闭环\n"
        "> 追踪决策载荷。\n\n"
        "> [!IMPORTANT] **已是粗体的标题**\n"
        "> 保持单层粗体。\n\n"
        "> [!TIP] 一句话提示\n\n"
        "> [!warning] 小写标签注意事项\n"
        "> 仍应正常识别。\n\n"
        "```markdown\n"
        "> [!NOTE] 代码围栏内示例\n"
        "> 不应被改写。\n"
        "```\n"
    )
    styled = preprocess_admonitions_md(sample, style="surface")
    assert "> ADMONITIONTAGNOTE 标准多行正文。" in styled
    assert "> ADMONITIONTAGNOTE **阅读定位与改写说明**  \n> 第一行正文。\n> 第二行正文。" in styled
    assert "> ADMONITIONTAGTIP **留给下一课：`PostToolUse` 闭环**  \n> 追踪决策载荷。" in styled
    assert "> ADMONITIONTAGIMPORTANT **已是粗体的标题**  \n> 保持单层粗体。" in styled
    assert "****已是粗体的标题****" not in styled
    assert "> ADMONITIONTAGTIP 一句话提示" in styled
    assert "> ADMONITIONTAGWARNING **小写标签注意事项**  \n> 仍应正常识别。" in styled
    assert "```markdown\n> [!NOTE] 代码围栏内示例\n> 不应被改写。\n```" in styled

    plain = preprocess_admonitions_md(sample, style="plain")
    assert "ADMONITIONTAG" not in plain
    assert "**阅读定位与改写说明**  \n第一行正文。" in plain
    assert "一句话提示" in plain
    assert "```markdown\n> [!NOTE] 代码围栏内示例\n> 不应被改写。\n```" in plain


def test_admonitions_render_pdf_and_docx():
    source = (
        "---\n"
        "title: 提示块回归测试\n"
        "preset: notes\n"
        "toc: false\n"
        "---\n\n"
        "> [!NOTE] 阅读定位与改写说明\n"
        "> 本文说明提示块带同行标题时的渲染行为。\n\n"
        "> [!TIP] 排查建议：`PostToolUse` 闭环\n"
        "> 请同时核对输入与输出。\n\n"
        "> [!IMPORTANT] 关键前提\n"
        "> 所有结论须定位到源码。\n\n"
        "> [!WARNING] 概念辨析\n"
        "> 沙箱不等同于安全隔离。\n\n"
        "> [!CAUTION] 禁止操作\n"
        "> 不要覆盖原始实验日志。\n"
    )
    with tempfile.TemporaryDirectory() as folder:
        root = Path(folder)
        md = root / "alerts.md"
        md.write_text(source, encoding="utf-8")

        for style in ("surface", "leftbar", "rule", "frame", "hanging", "plain"):
            pdf = root / f"alerts_{style}.pdf"
            build_pdf(md, pdf, callout_style=style)
            with pymupdf.open(pdf) as doc:
                text = "".join(p.get_text() for p in doc)
            _assert_no_leaked_markers(text)
            for expected in (
                "阅读定位与改写说明",
                "本文说明提示块带同行标题时的渲染行为。",
                "PostToolUse",
                "关键前提",
                "概念辨析",
                "禁止操作",
            ):
                assert expected in text, f"Missing {expected!r} in PDF ({style})"

        docx = root / "alerts_surface.docx"
        build_docx(md, docx, callout_style="surface")
        doc = Document(docx)
        docx_text = "\n".join(p.text for p in doc.paragraphs)
        _assert_no_leaked_markers(docx_text)
        assert "阅读定位与改写说明" in docx_text
        assert "本文说明提示块带同行标题时的渲染行为。" in docx_text
        assert "PostToolUse" in docx_text


if __name__ == "__main__":
    test_preprocess_admonitions_variants()
    test_admonitions_render_pdf_and_docx()
    print("PASS: test_admonitions")
