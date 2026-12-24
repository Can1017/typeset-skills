"""Guard the Markdown → Typst boundary for math punctuation and verbatim content."""
from pathlib import Path
import subprocess
import sys
import tempfile

import pymupdf

SCRIPTS = Path(__file__).resolve().parents[1] / "scripts"
sys.path.insert(0, str(SCRIPTS))
from doc_config import find_pandoc
from typst_render import build_pdf


def test_inline_math_punctuation(root):
    source = """行内 $x$，嵌套 **$y$**。另起 $z$ 后留空。

字面量 `$x$，` 和普通文字。

```text
$x$。
```
"""
    typ = subprocess.run(
        [find_pandoc(), "-f", "markdown", "-t", "typst", "--wrap=none",
         "--lua-filter", str(SCRIPTS / "paragraphs.lua")],
        input=source, text=True, capture_output=True, check=True,
    ).stdout
    md = root / "inline.md"
    md.write_text(source, encoding="utf-8")
    pdf = root / "inline.pdf"
    build_pdf(md, pdf)
    with pymupdf.open(pdf) as doc:
        text = "".join(p.get_text() for p in doc).replace("\u200b", "")
    assert "sym.wj" not in text
    assert "$x$，" in text and "$x$。" in text
    assert typ.count("\u2060") == 2
    assert "$x$\u2060，" in typ and "]\u2060。" in typ


if __name__ == "__main__":
    with tempfile.TemporaryDirectory() as folder:
        test_inline_math_punctuation(Path(folder))
