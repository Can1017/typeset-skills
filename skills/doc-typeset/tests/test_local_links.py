"""Regression tests for converting relative local Markdown links to file:/// URIs in PDF."""
from pathlib import Path
import sys
import tempfile

import pymupdf

SCRIPTS = Path(__file__).resolve().parents[1] / "scripts"
sys.path.insert(0, str(SCRIPTS))
from typst_render import build_pdf


def test_relative_local_links_resolved_to_file_uri():
    with tempfile.TemporaryDirectory() as folder:
        root = Path(folder).resolve()
        sub = root / "docs"
        src = root / "src"
        sub.mkdir()
        src.mkdir()
        target_plain = src / "demo.ts"
        target_plain.write_text("export const x = 1;\n", encoding="utf-8")
        target_zh = src / "说明 文档.md"
        target_zh.write_text("# 中文\n", encoding="utf-8")

        md = sub / "guide.md"
        md.write_text(
            "---\n"
            "title: 链接测试\n"
            "preset: notes\n"
            "toc: false\n"
            "---\n\n"
            "# 第一节\n\n"
            "普通本地文件 [demo.ts](../src/demo.ts) 与带行号链接 [demo.ts#L1](../src/demo.ts#L1)。\n\n"
            "含中文和空格 [中文说明](../src/说明%20文档.md)。\n\n"
            "外链 [example](https://example.com) 与内部锚点 [回第一节](#第一节)。\n\n"
            "不存在的文件 [missing](../src/does-not-exist.md)。\n\n"
            "```markdown\n"
            "[代码里的链接](../src/demo.ts)\n"
            "```\n",
            encoding="utf-8",
        )
        pdf = root / "guide.pdf"
        build_pdf(md, pdf)

        import re
        uris = []
        with pymupdf.open(pdf) as doc:
            for page in doc:
                for lk in page.get_links():
                    xref = lk.get("xref")
                    if not xref:
                        continue
                    obj = doc.xref_object(xref)
                    m = re.search(r"/URI\s*\(([^)]*)\)", obj)
                    if m:
                        uris.append(m.group(1))

        assert target_plain.as_uri() in uris, f"Expected plain file URI in {uris}"
        assert target_zh.as_uri() in uris, f"Expected CJK/space file URI in {uris}"
        assert "https://example.com" in uris, f"Expected https URI untouched in {uris}"
        assert "../src/does-not-exist.md" in uris, f"Expected missing link fallback in {uris}"
        assert not any(u.endswith("#L1") for u in uris), f"Line fragment leaked into URI: {uris}"
        assert not any("TYPESETLOCALLINK" in u for u in uris), f"Placeholder leaked: {uris}"
        assert not any(u.startswith("../src/demo.ts") for u in uris), f"Unresolved relative URI: {uris}"


if __name__ == "__main__":
    test_relative_local_links_resolved_to_file_uri()
    print("PASS: test_local_links")
