"""Shared YAML configuration loader for ~/.config/typeset-skills/config.yaml and .typeset.yaml."""

from __future__ import annotations

from pathlib import Path
import re
from typing import Optional


def parse_simple_yaml(text: str, section: str = "doc") -> dict[str, str]:
    """Parse flat key: value plus optional top-level sections (doc:/ppt:) without PyYAML."""
    flat: dict[str, str] = {}
    scoped: dict[str, str] = {}
    current_sec: Optional[str] = None
    for raw in text.splitlines():
        if not raw.strip() or raw.lstrip().startswith("#"):
            continue
        indent = len(raw) - len(raw.lstrip(" "))
        line = raw.strip()
        if indent == 0 and line.endswith(":") and ":" not in line[:-1]:
            current_sec = line[:-1].strip().lower()
            continue
        if ":" not in line:
            continue
        k, v = line.split(":", 1)
        val = v.strip()
        if val.startswith(('"', "'")):
            end = val.rfind(val[0])
            if end > 0:
                val = val[1:end]
        else:
            val = re.split(r"\s+#", val, maxsplit=1)[0].rstrip()
        key = k.strip().lower().replace("-", "_")
        if indent == 0:
            current_sec = None
            flat[key] = val
        elif current_sec == section:
            scoped[key] = val
    merged = dict(flat)
    merged.update(scoped)
    return merged


def load_typeset_config(start_dir: Optional[Path] = None, section: str = "doc") -> dict[str, str]:
    """Load optional user (~/.config/typeset-skills/config.yaml) and nearest project (.typeset.yaml) defaults."""
    cfg: dict[str, str] = {}
    user_cfg = Path.home() / ".config" / "typeset-skills" / "config.yaml"
    if user_cfg.is_file():
        try:
            cfg.update(parse_simple_yaml(user_cfg.read_text(encoding="utf-8-sig"), section))
        except OSError:
            pass
    cur = (Path(start_dir) if start_dir else Path.cwd()).resolve()
    for _ in range(5):
        cand = cur / ".typeset.yaml"
        if cand.is_file():
            try:
                cfg.update(parse_simple_yaml(cand.read_text(encoding="utf-8-sig"), section))
            except OSError:
                pass
            break
        if (cur / ".git").exists() or cur.parent == cur:
            break
        cur = cur.parent
    return cfg
