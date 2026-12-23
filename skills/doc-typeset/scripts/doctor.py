#!/usr/bin/env python3
# /// script
# requires-python = ">=3.10"
# dependencies = []
# ///
"""Self-contained environment diagnostics for doc-typeset and ppt-typeset."""

from __future__ import annotations

import argparse
import json
import os
from pathlib import Path
import platform
import shutil
import subprocess
import sys


def _find_bin(*names: str, extra: tuple[Path, ...] = ()) -> str | None:
    for p in extra:
        if p.is_file() and os.access(p, os.X_OK):
            return str(p)
    for name in names:
        hit = shutil.which(name)
        if hit:
            return hit
    return None


def _cmd_version(binary: str, flag: str = "--version") -> str:
    try:
        res = subprocess.run([binary, flag], check=False, capture_output=True, text=True, timeout=10)
        out = (res.stdout or res.stderr).strip().splitlines()
        return out[0][:80] if out else ""
    except (OSError, subprocess.TimeoutExpired):
        return ""


def _detect_cjk_fonts() -> list[str]:
    dirs = [
        Path.home() / "Library/Fonts",
        Path("/Library/Fonts"),
        Path("/System/Library/Fonts"),
        Path("/usr/share/fonts"),
        Path.home() / ".local/share/fonts",
        Path("C:/Windows/Fonts"),
    ]
    keywords = (
        "SourceHan",
        "NotoSansCJK",
        "NotoSerifCJK",
        "PingFang",
        "Songti",
        "Heiti",
        "SimSun",
        "SimHei",
        "msyh",
        "LXGWWenKai",
    )
    found: list[str] = []
    for root in dirs:
        if not root.is_dir():
            continue
        for kw in keywords:
            if any(root.rglob(f"*{kw}*")):
                if kw not in found:
                    found.append(kw)
    return found


def libreoffice_bin():
    return _find_bin(
        "soffice",
        "libreoffice",
        extra=tuple(
            Path(root) / "LibreOffice/program/soffice.exe"
            for key in ("ProgramFiles", "ProgramFiles(x86)")
            if (root := os.getenv(key))
        ),
    )


def diagnose(skill: str = "auto") -> dict:
    if skill == "auto":
        here = Path(__file__).resolve()
        if "ppt-typeset" in here.parts:
            skill = "ppt-typeset"
        elif "doc-typeset" in here.parts:
            skill = "doc-typeset"
        else:
            skill = "all"

    home = Path.home()
    uv_bin = _find_bin("uv", extra=(home / ".local/bin/uv",))
    pandoc_bin = _find_bin(
        "pandoc",
        extra=(
            *((Path(os.environ["PANDOC_BIN"]),) if os.environ.get("PANDOC_BIN") else ()),
            home / ".local/bin/pandoc",
            Path("/opt/homebrew/bin/pandoc"),
        ),
    )
    soffice_bin = libreoffice_bin()
    mmdc_bin = _find_bin("mmdc")
    has_ppt_app = Path("/Applications/Microsoft PowerPoint.app").is_dir()
    has_word_app = Path("/Applications/Microsoft Word.app").is_dir()
    cjk_fonts = _detect_cjk_fonts()

    checks: list[dict] = []

    def add(name: str, ok: bool, required: bool, detail: str, fix: str = ""):
        checks.append(
            {
                "name": name,
                "status": "ok" if ok else ("missing" if required else "optional"),
                "required": required,
                "detail": detail,
                "fix": "" if ok else fix,
            }
        )

    add(
        "python",
        sys.version_info >= (3, 10),
        True,
        platform.python_version(),
        "Install Python 3.10+",
    )
    add(
        "uv",
        bool(uv_bin),
        True,
        _cmd_version(uv_bin) if uv_bin else "not found",
        "Install uv: https://docs.astral.sh/uv/",
    )
    need_pandoc = skill in ("doc-typeset", "all")
    add(
        "pandoc",
        bool(pandoc_bin),
        need_pandoc,
        _cmd_version(pandoc_bin) if pandoc_bin else "not found",
        "Install Pandoc: brew install pandoc (macOS) / apt install pandoc (Linux) / winget install JohnMacFarlane.Pandoc (Windows)",
    )
    add(
        "cjk_fonts",
        bool(cjk_fonts),
        True,
        ", ".join(cjk_fonts[:6]) if cjk_fonts else "no common CJK font detected",
        "Install Source Han Sans/Serif SC or Noto CJK (e.g. apt install fonts-noto-cjk)",
    )
    if skill in ("ppt-typeset", "all"):
        renderer = (
            "Microsoft PowerPoint.app" if has_ppt_app else (f"LibreOffice ({soffice_bin})" if soffice_bin else "none")
        )
        add(
            "ppt_renderer",
            has_ppt_app or bool(soffice_bin),
            False,
            renderer,
            "Install Microsoft PowerPoint (macOS) or LibreOffice Impress for inspect_pptx.py visual QA",
        )
    if skill in ("doc-typeset", "all"):
        word_renderer = (
            "Microsoft Word.app"
            if has_word_app
            else (f"LibreOffice ({soffice_bin})" if soffice_bin else "Typst built-in PDF only")
        )
        add(
            "word_pdf_renderer",
            has_word_app or bool(soffice_bin),
            False,
            word_renderer,
            "Optional: install Microsoft Word or LibreOffice for --pdf-engine word/libreoffice",
        )
        add(
            "mermaid_cli",
            bool(mmdc_bin),
            False,
            _cmd_version(mmdc_bin) if mmdc_bin else "not found",
            "Optional: npm i -g @mermaid-js/mermaid-cli for automatic ```mermaid rendering",
        )

    missing_required = [c for c in checks if c["status"] == "missing"]
    return {
        "skill": skill,
        "platform": platform.platform(),
        "ready": not missing_required,
        "scope": "detection only; no document was rendered",
        "checks": checks,
    }


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--skill", choices=("auto", "doc-typeset", "ppt-typeset", "all"), default="auto")
    ap.add_argument("--json", action="store_true", help="Print JSON diagnostics")
    args = ap.parse_args()
    report = diagnose(args.skill)
    if args.json:
        print(json.dumps(report, ensure_ascii=False, indent=2))
    else:
        print("Environment detection only. Export a sample to verify the renderer.")
        print(f"typeset-skills doctor ({report['skill']}) — {report['platform']}")
        for c in report["checks"]:
            tag = {"ok": "[OK]  ", "missing": "[FAIL]", "optional": "[OPT] "}[c["status"]]
            print(f"  {tag} {c['name']:18s} {c['detail']}")
            if c["fix"]:
                print(f"         -> {c['fix']}")
    return 0 if report["ready"] else 2


if __name__ == "__main__":
    raise SystemExit(main())
