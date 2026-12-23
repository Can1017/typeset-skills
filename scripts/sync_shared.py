#!/usr/bin/env python3
"""Sync canonical files from shared/ into each standalone skill directory (or verify parity in CI)."""

from __future__ import annotations

import argparse
from pathlib import Path
import shutil
import re
import sys

ROOT = Path(__file__).resolve().parents[1]
SHARED = ROOT / "shared"
TARGETS = (
    ROOT / "skills/doc-typeset/scripts",
    ROOT / "skills/ppt-typeset/scripts",
)
SHARED_FILES = tuple(sorted(p.name for p in SHARED.iterdir() if p.suffix in {".py", ".lua"}))
PACKAGING = ("LICENSE", "VERSION")


def sync(check_only: bool = False) -> list[str]:
    drifts: list[str] = []
    version = (ROOT / "VERSION").read_text(encoding="utf8").strip()
    if not re.search(
        r'^version\s*=\s*"' + re.escape(version) + '"', (ROOT / "pyproject.toml").read_text(encoding="utf8"), re.M
    ):
        raise ValueError("VERSION differs from pyproject.toml")
    for name in (*SHARED_FILES, *PACKAGING):
        src = (ROOT if name in PACKAGING else SHARED) / name
        if not src.is_file():
            raise FileNotFoundError(f"Missing canonical shared file: {src}")
        src_bytes = src.read_bytes()
        for dest_dir in TARGETS:
            dst = (dest_dir.parent if name in PACKAGING else dest_dir) / name
            if not dst.is_file() or dst.read_bytes() != src_bytes:
                if check_only:
                    drifts.append(str(dst.relative_to(ROOT)))
                else:
                    shutil.copy2(src, dst)
                    print(f"Synced {src.relative_to(ROOT)} -> {dst.relative_to(ROOT)}")
    return drifts


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--check", action="store_true", help="Verify parity without writing files")
    args = ap.parse_args()
    drifts = sync(check_only=args.check)
    if args.check:
        if drifts:
            print("Shared file drift detected (run `python3 scripts/sync_shared.py`):", file=sys.stderr)
            for item in drifts:
                print(f"  - {item}", file=sys.stderr)
            return 2
        print(f"All {len(SHARED_FILES)} shared files and package metadata are in sync across {len(TARGETS)} skills.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
