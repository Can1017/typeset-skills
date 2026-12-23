# /// script
# requires-python = ">=3.10"
# dependencies = ["pymupdf>=1.24", "pillow", "typst", "python-docx"]
# ///
"""Regression tests for wide words, ruled table collisions and visual comparisons."""
from pathlib import Path
import sys
import tempfile

import pymupdf

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
from build_doc import build_pdf, _apply_section_tight_typst
from inspect_pdf import visual_changes
from layout_review import _same_title
from pdf_audit import audit


def sample(root, name, second_x):
    path = root / name
    with pymupdf.open() as doc:
        p = doc.new_page()
        for y in (100, 125, 185):
            p.draw_line((70, y), (510, y))
        for i, word in enumerate(("Name", "TaskRunnerPlus", "Other")):
            p.insert_text((80, 116 + i * 24), word)
            p.insert_text((second_x, 116.3 + i * 24), "Group")
        doc.save(path)
    return path


def test_tables(root):
    bad = sample(root, "bad.pdf", 132)
    good = sample(root, "good.pdf", 200)
    assert "表格相邻列文字疑似重叠" in audit(bad)["pages"][0]["warnings"]
    assert not audit(good)["pages"][0]["warnings"]
    assert not visual_changes(good, good)
    assert visual_changes(bad, good)[0]["change"] == "pixels"
    assert _same_title("1.2Reader’sGuide", "Reader'sGuide")
    assert not _same_title("1.2ReadersGuide", "Reader'sGuide")
    assert _apply_section_tight_typst("= A\nfirst\n= B\nlast", {0: "tail-gentle"}, "2em").startswith("= A\nfirst\n")
    md = root / "table.md"
    rows = ["|Name|Group|Unit|Code|Length|Times|Comment|", "|---" * 7 + "|"]
    for word in ["TaskRunnerPlus"] + ["Plan"] * 9:
        rows.append(f"|**{word}**|项目分组|单位|A|64|10|正常文本|")
    for title in ("TaskRunnerPlus", "VeryLongIdentifier" * 4):
        md.write_text("---\ntitle: 宽表\npreset: memo\n---\n\n" +
                      "\n".join(rows).replace("TaskRunnerPlus", title) + "\n", encoding="utf-8")
        out = root / "table.pdf"
        build_pdf(md, out)
        assert all("表格相邻列文字疑似重叠" not in row["warnings"] for row in audit(out)["pages"])
        with pymupdf.open(out) as doc:
            text = "".join("".join(page.get_text().split()) for page in doc).replace("\u200b", "")
            if title == "TaskRunnerPlus":
                assert title in text
            assert text.count("项目分组") == 10


if __name__ == "__main__":
    with tempfile.TemporaryDirectory() as folder:
        test_tables(Path(folder))
    print("PASS table layout and visual comparison")
