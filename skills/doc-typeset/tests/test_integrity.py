# /// script
# requires-python = ">=3.10"
# dependencies = ["python-docx>=1.2","pymupdf","typst"]
# ///
"""Exercise scoped review edits, structural checks and non-destructive failures."""

import os
import sys
import tempfile
from pathlib import Path
from unittest.mock import patch
from zipfile import ZipFile

from docx import Document
from docx.oxml.ns import qn
from lxml import etree as ET

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
from content_check import snapshot
from native_word import staging_paths
from office_check import check
from review_writing import review
from revise_docx import inspect_revisions, revise


def rejects(fn):
    try:
        fn()
    except (ValueError, FileExistsError):
        return
    raise AssertionError("Unexpected acceptance")


def test_integrity(root):
    src = root / "sample.docx"
    out = root / "revised.docx"
    d = Document()
    para = d.add_paragraph()
    para.add_run("今日完").bold = True
    para.add_run("成初稿。")
    d.add_paragraph("另段原文。")
    d.sections[0].gutter = 123456
    d.save(src)
    original = src.read_bytes()
    revise(src, out, [dict(old="完成", new="提交", comment="确认阶段")], "审阅")
    assert not check(out)
    with ZipFile(src) as left, ZipFile(out) as right:
        for part in set(left.namelist()) - {
            "word/document.xml",
            "[Content_Types].xml",
            "word/_rels/document.xml.rels",
        }:
            assert left.read(part) == right.read(part)
        xml = ET.fromstring(right.read("word/document.xml"))
        assert [t.text for t in xml.iter(qn("w:delText"))] == ["完", "成"]
        assert list(xml.iter(qn("w:ins")))[0].find(".//" + qn("w:b")) is not None
        assert next(xml.iter(qn("w:pgMar"))).get(qn("w:gutter")) != "0"
    assert next(iter(Document(out).comments)).text == "确认阶段"
    again = root / "again.docx"
    revise(out, again, [dict(old="另段", comment="另评")], "审阅")
    assert len(Document(again).comments) == 2 and not check(again)
    # Inspect existing tracked changes and comments with anchors
    insp = inspect_revisions(again)
    assert insp["revision_count"] == 2 and insp["comment_count"] == 2
    assert {r["kind"] for r in insp["revisions"]} == {"ins", "del"}
    assert any(c["text"] == "确认阶段" and c["anchor_text"] == "提交" for c in insp["comments"])
    assert any(c["text"] == "另评" and c["anchor_text"] == "另段" for c in insp["comments"])
    # Verify office_check catches mismatched commentRangeStart/End
    broken = root / "broken_comment.docx"
    with ZipFile(again) as z_in, ZipFile(broken, "w") as z_out:
        for item in z_in.infolist():
            blob = z_in.read(item.filename)
            if item.filename == "word/document.xml":
                blob = blob.replace(b"commentRangeEnd", b"bookmarkEnd", 1)
            z_out.writestr(item, blob)
    assert any("commentRangeStart/commentRangeEnd" in msg for msg in check(broken))
    rejects(lambda: revise(src, src, [dict(old="完成", new="改")], "审阅"))
    rejects(lambda: revise(src, out, [dict(old="完成", new="改")], "审阅"))
    for old in ("不存在", "。", "完成\n"):
        rejects(lambda target=old: revise(src, root / "bad.docx", [dict(old=target, new="改")], "审阅"))
    assert not (root / "bad.docx").exists() and src.read_bytes() == original
    d = Document()
    t = d.add_table(2, 2)
    t.cell(1, 1).text = "12"
    d.save(src)
    t.cell(1, 1).text = ""
    t.cell(1, 0).text = "12"
    d.save(out)
    assert snapshot(src) != snapshot(out)
    text = root / "a.md"
    before = root / "b.md"
    before.write_text("我们测得 10 厘米。你知道吗？")
    text.write_text("我们测得 10 毫米。")
    result = review(text, against=before, sample=before)
    assert (
        result["style"]["sample"]["questions"] == 1 and result["issues"][0]["code"] == "numbers-changed"
    )
    with patch.dict(os.environ, {"CN_DOC_WORD_DIR": str(root / "stage")}):
        with staging_paths() as (s, t):
            assert s.exists() and t.exists() and not t.stat().st_size
        assert not t.exists() and not s.exists()


if __name__ == "__main__":
    with tempfile.TemporaryDirectory() as folder:
        test_integrity(Path(folder))
    print("PASS tracked changes, comment anchors, cell positions, style and private staging")
