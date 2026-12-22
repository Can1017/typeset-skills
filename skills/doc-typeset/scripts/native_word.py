"""Native macOS export for DOCX files generated in the current build only."""

import os
import shutil
import subprocess
import sys
import tempfile
from contextlib import contextmanager
from pathlib import Path


@contextmanager
def staging_paths():
    """Reuse only an opt-in, private, otherwise empty Word working directory."""
    location = os.environ.get("CN_DOC_WORD_DIR")
    if not location:
        with tempfile.TemporaryDirectory(prefix="cnprint") as folder:
            src = Path(folder) / (Path(folder).name + ".docx")
            yield src, src.with_suffix(".pdf")
        return
    root = Path(location).expanduser()
    if not root.is_absolute() or root.is_symlink() or root.resolve() == Path.home():
        raise ValueError(
            "CN_DOC_WORD_DIR 应是独立的绝对目录路径，不能使用符号链接或主目录"
        )
    root.mkdir(mode=0o700, parents=True, exist_ok=True)
    if (
        root.stat().st_uid != os.getuid()
        or root.stat().st_mode & 0o077
        or any(root.iterdir())
    ):
        raise ValueError(
            "Word 工作目录必须为空且仅当前用户可访问，请指定一个新的专用路径"
        )
    with tempfile.NamedTemporaryFile(
        dir=root, prefix="cnprint", suffix=".docx", delete=False
    ) as f:
        src = Path(f.name)
    dest = src.with_suffix(".pdf")
    try:
        yield src, dest
    finally:
        src.unlink(missing_ok=True)
        dest.unlink(missing_ok=True)


def render(docx, pdf):
    import pymupdf
    from docx import Document
    from docx.oxml.ns import qn

    if (
        sys.platform != "darwin"
        or not Path("/Applications/Microsoft Word.app").is_dir()
    ):
        raise ValueError("原生导出需要 macOS 上已完成首次启动的 Microsoft Word")
    with staging_paths() as (src, dest):
        sample = Document(docx)
        # Avoid global prompts. Request only TOC page refreshes on this copy.
        for node in sample.settings.element.xpath("./w:updateFields"):
            node.getparent().remove(node)
        for field in sample.element.xpath("//w:fldChar"):
            field.attrib.pop(qn("w:dirty"), None)
        sample.save(src)
        try:
            result = subprocess.run(
                [
                    "/usr/bin/osascript",
                    str(Path(__file__).with_name("render_word.applescript")),
                    str(src),
                    str(dest),
                    src.name,
                ],
                timeout=130,
                check=False,
                capture_output=True,
                text=True,
            )
        except subprocess.TimeoutExpired as exc:
            raise ValueError("Word 响应超时，请检查是否有对话框等待处理") from exc
        if result.returncode or not dest.is_file():
            raise ValueError(
                "Microsoft Word 未完成导出，请检查自动化权限和 Word 状态 "
                + result.stderr.strip()
            )
        with pymupdf.open(dest) as doc:
            if not len(doc) or not doc.is_pdf:
                raise ValueError("Word 返回的 PDF 无效")
            print(f"Microsoft Word {result.stdout.strip()} · {len(doc)} 页")
        shutil.copyfile(dest, pdf)
