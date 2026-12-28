# /// script
# requires-python = ">=3.10"
# dependencies = ["python-docx>=1.2", "pymupdf", "typst", "pillow"]
# ///
"""End-to-end tests for the Typst/DOCX resume preset and its three built-in styles."""

from __future__ import annotations

import subprocess
import sys
import tempfile
from pathlib import Path

from PIL import Image
import pymupdf

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))
from office_check import check as office_check
from pdf_audit import audit as pdf_audit

EXAMPLE = ROOT / "examples" / "resume_ai_intern.md"


def _run(*args: object) -> subprocess.CompletedProcess[str]:
    res = subprocess.run(
        [sys.executable, str(ROOT / "scripts" / "build_doc.py"), *map(str, args)],
        capture_output=True,
        text=True,
        check=False,
    )
    assert res.returncode == 0, f"build_doc failed:\nSTDOUT:\n{res.stdout}\nSTDERR:\n{res.stderr}"
    return res


def test_resume_three_styles(tmp_path: Path) -> None:
    for style in ("classic", "modern", "editorial"):
        out = tmp_path / f"resume_{style}"
        _run(EXAMPLE, "--preset", "resume", "--resume-style", style, "-o", out)

        pdf_path = out.with_suffix(".pdf")
        docx_path = out.with_suffix(".docx")
        assert pdf_path.is_file() and docx_path.is_file()
        assert not office_check(docx_path), f"office_check issues for {style}: {office_check(docx_path)}"

        with pymupdf.open(pdf_path) as doc:
            assert len(doc) == 1, f"Expected 1 page for {style}, got {len(doc)}"
            page = doc[0]
            text = page.get_text()
            for expected in ("林知行", "138-0000-2026", "zhixing.lin@example.edu.cn", "LangGraph", "2023.09"):
                assert expected in text, f"Missing {expected!r} in {style} PDF"
            for leak in ("tsResumeEntry", "tsResumeSub", "tsResumeSection", "tsResumeIntro", "<mcp"):
                assert leak not in text, f"Leaked markup {leak!r} in {style} PDF"
            uris = [lnk.get("uri", "") for lnk in page.get_links() if lnk.get("uri")]
            assert any(u.startswith("mailto:zhixing.lin@example.edu.cn") for u in uris), uris
            assert any("github.com/zhixing-lin" in u for u in uris), uris

        rep = pdf_audit(pdf_path)
        assert rep["total"] == 1
        assert not any("疑似" in w for row in rep["pages"] for w in row["warnings"]), rep


def test_resume_compare_gallery(tmp_path: Path) -> None:
    preview = tmp_path / "compare.png"
    _run(
        EXAMPLE,
        "--preset",
        "resume",
        "--compare",
        "style:classic,style:modern,style:editorial",
        "--preview",
        preview,
    )
    assert preview.is_file() and preview.stat().st_size > 10_000


def test_resume_photo_and_accent(tmp_path: Path) -> None:
    photo = tmp_path / "avatar.png"
    Image.new("RGB", (180, 240), (30, 58, 95)).save(photo)
    draft = tmp_path / "with_photo.md"
    draft.write_text(
        f"""---
preset: resume
resume_style: modern
accent_color: "#2B5B84"
name: 张示例
role: 算法工程实习生
email: demo@example.com
photo: {photo.name}
---

# 教育背景

## 示例大学 · 人工智能 | 本科 | 2023.09 – 2027.06

- GPA 3.8/4.0。
""",
        encoding="utf-8",
    )
    before = set(tmp_path.iterdir())
    out = tmp_path / "out_dir" / "photo_resume"
    _run(draft, "--format", "pdf", "-o", out)
    assert set(tmp_path.iterdir()) - {tmp_path / "out_dir"} == before
    with pymupdf.open(out.with_suffix(".pdf")) as doc:
        assert len(doc) == 1
        assert len(doc[0].get_images()) >= 1


def test_resume_balance_fits_one_page(tmp_path: Path) -> None:
    base = EXAMPLE.read_text(encoding="utf-8")
    # Append a few extra bullet items so normal density slightly spills onto page 2.
    extra = "\n".join(
        f"- **扩展实践 {i}**：基于 `FastAPI`、`Redis` 与异步任务队列完成压测脚本、结构化日志与链路追踪接入，高并发场景平均响应时间降低 **15%**。"
        for i in range(1, 13)
    )
    draft = tmp_path / "overflow.md"
    draft.write_text(base + "\n# 补充经历\n\n## 工程实践与开源贡献 | 2025.01 – 2026.06\n\n" + extra + "\n", encoding="utf-8")

    unbalanced = tmp_path / "unbalanced"
    _run(draft, "--preset", "resume", "--resume-style", "classic", "--format", "pdf", "-o", unbalanced)
    with pymupdf.open(unbalanced.with_suffix(".pdf")) as doc:
        assert len(doc) == 2, f"Expected overflow fixture to be 2 pages, got {len(doc)}"

    balanced = tmp_path / "balanced"
    _run(
        draft,
        "--preset",
        "resume",
        "--resume-style",
        "classic",
        "--balance",
        "--target-pages",
        "1",
        "--strict-pages",
        "--format",
        "pdf",
        "-o",
        balanced,
    )
    with pymupdf.open(balanced.with_suffix(".pdf")) as doc:
        assert len(doc) == 1


def test_resume_black_theme_and_invalid_accent(tmp_path: Path) -> None:
    photo = tmp_path / "portrait.png"
    Image.new("RGB", (180, 240), (226, 232, 240)).save(photo)
    draft = tmp_path / "classic_photo.md"
    draft.write_text(
        EXAMPLE.read_text(encoding="utf-8").replace(
            "email:", f"age: 22岁\ncontact_labels: true\nphoto: {photo.name}\nemail:"
        )
        + "\n# 荣誉奖项\n\n### 蓝桥杯全国二等奖 | 2025\n\n### 国家励志奖学金 |\n",
        encoding="utf-8",
    )
    out = tmp_path / "classic_photo"
    _run(draft, "--preset", "resume", "--resume-style", "classic", "--theme", "black", "--format", "pdf", "-o", out)
    with pymupdf.open(out.with_suffix(".pdf")) as doc:
        assert len(doc) == 1
        assert len(doc[0].get_images()) >= 1
        txt = doc[0].get_text()
        compact_txt = txt.replace(" ", "")
        assert "tsResumeRow" not in txt
        assert all(
            s in compact_txt
            for s in (
                "林知行",
                "联系电话：138-0000-2026",
                "邮箱：zhixing.lin@example.edu.cn",
                "22岁",
                "蓝桥杯全国二等奖",
                "国家励志奖学金",
            )
        ), txt
        uris = [lnk.get("uri", "") for lnk in doc[0].get_links() if lnk.get("uri")]
        assert any(u.startswith("mailto:") for u in uris)

    bad = tmp_path / "bad_accent.md"
    bad.write_text("---\npreset: resume\naccent_color: not-a-color\nname: 测试\n---\n\n# 教育\n\n正文\n", encoding="utf-8")
    res = subprocess.run(
        [sys.executable, str(ROOT / "scripts" / "build_doc.py"), str(bad), "--format", "pdf", "-o", str(tmp_path / "bad")],
        capture_output=True,
        text=True,
        check=False,
    )
    assert res.returncode != 0


if __name__ == "__main__":
    with tempfile.TemporaryDirectory() as d:
        tp = Path(d)
        test_resume_three_styles(tp)
        test_resume_compare_gallery(tp)
        test_resume_photo_and_accent(tp)
        test_resume_balance_fits_one_page(tp)
        test_resume_black_theme_and_invalid_accent(tp)
    print("PASS resume preset tests")
