#!/usr/bin/env python3
"""Verify that doc-typeset and ppt-typeset each work in complete isolation (standalone single-skill install)."""

from __future__ import annotations

from pathlib import Path
import re
import shutil
from urllib.parse import unquote
import subprocess
import sys
import tempfile

ROOT = Path(__file__).resolve().parents[1]


def check_metadata(dest):
    for page in dest.rglob("*.md"):
        text = re.sub(r"^```.*?^```", "", page.read_text(encoding="utf-8"), flags=re.M | re.S)
        for link in re.findall(r"\]\(([^\s)]+)\)", text):
            if "://" in link or link.startswith(("mailto:", "#")):
                continue
            target = (page.parent / unquote(link.partition("#")[0])).resolve()
            assert target.is_relative_to(dest.resolve()) and target.exists(), (page.name, link)
    for name in ("LICENSE", "VERSION"):
        assert (dest / name).read_bytes() == (ROOT / name).read_bytes()


def test_isolated_doc_typeset(tmp_path: Path) -> None:
    dest = tmp_path / "doc-typeset"
    shutil.copytree(
        ROOT / "skills/doc-typeset", dest, ignore=shutil.ignore_patterns(".venv", "__pycache__", ".pytest_cache")
    )
    check_metadata(dest)
    out = tmp_path / "doc_out"
    out.mkdir()
    # Run doctor + check_draft + build_doc + office_check completely outside the monorepo
    for cmd in (
        [sys.executable, str(dest / "scripts/doctor.py"), "--json"],
        [sys.executable, str(dest / "scripts/check_draft.py"), str(dest / "examples/lesson.md"), "--strict"],
        [
            sys.executable,
            str(dest / "scripts/build_doc.py"),
            str(dest / "examples/lesson.md"),
            "--balance",
            "-o",
            str(out / "lesson"),
        ],
        [sys.executable, str(dest / "scripts/office_check.py"), str(out / "lesson.docx")],
    ):
        res = subprocess.run(cmd, check=False, cwd=dest, capture_output=True, text=True, timeout=90)
        assert res.returncode == 0, f"Standalone doc-typeset failed: {cmd}\n{res.stdout}\n{res.stderr}"
    assert (out / "lesson.pdf").is_file() and (out / "lesson.docx").is_file()
    print("PASS standalone isolated doc-typeset")


def test_isolated_ppt_typeset(tmp_path: Path) -> None:
    dest = tmp_path / "ppt-typeset"
    shutil.copytree(
        ROOT / "skills/ppt-typeset", dest, ignore=shutil.ignore_patterns(".venv", "__pycache__", ".pytest_cache")
    )
    check_metadata(dest)
    out = tmp_path / "ppt_out"
    out.mkdir()
    for cmd in (
        [sys.executable, str(dest / "scripts/doctor.py"), "--json"],
        [
            sys.executable,
            str(dest / "scripts/build_slides.py"),
            str(dest / "examples/brief.md"),
            "--seconds",
            "90",
            "--auto-fit",
            "-o",
            str(out / "brief.pptx"),
        ],
        [sys.executable, str(dest / "scripts/check_pptx.py"), str(out / "brief.pptx"), "--strict"],
        [sys.executable, str(dest / "scripts/office_check.py"), str(out / "brief.pptx")],
    ):
        res = subprocess.run(cmd, check=False, cwd=dest, capture_output=True, text=True, timeout=90)
        assert res.returncode == 0, f"Standalone ppt-typeset failed: {cmd}\n{res.stdout}\n{res.stderr}"
    assert (out / "brief.pptx").is_file() and (out / "brief.script.json").is_file()
    print("PASS standalone isolated ppt-typeset")


def main() -> int:
    with tempfile.TemporaryDirectory(prefix="typeset_standalone_") as tmp:
        tmp_path = Path(tmp)
        test_isolated_doc_typeset(tmp_path)
        test_isolated_ppt_typeset(tmp_path)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
