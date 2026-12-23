#!/usr/bin/env python3
# /// script
# requires-python = ">=3.10"
# dependencies = ["typst", "python-docx>=1.1", "pymupdf>=1.24"]
# ///
"""Build editable Word and PDF documents from Chinese or bilingual Markdown."""
from __future__ import annotations
import argparse
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path
from typing import Dict, List, Optional, Tuple
from zipfile import BadZipFile
from xml.etree.ElementTree import ParseError


# Curated cross-platform CJK + Latin + Math font packs for Typst & Word
# Each pack gracefully degrades across macOS, Windows, and Linux CI.
FONT_PACKS: Dict[str, Dict[str, str]] = {
    "classic": {
        "body": '("STIX Two Text", "Times New Roman", "Liberation Serif", "Songti SC", "SimSun", "Source Han Serif SC", "Noto Serif CJK SC", "PingFang SC")',
        "heading": '("STIX Two Text", "Times New Roman", "Liberation Sans", "Heiti SC", "SimHei", "Source Han Sans SC", "Noto Sans CJK SC", "Microsoft YaHei")',
        "quote": '("STIX Two Text", "Times New Roman", "Kaiti SC", "KaiTi", "STKaiti", "LXGW WenKai", "霞鶩文楷", "Songti SC", "Noto Serif CJK SC")',
        "code": '("Menlo", "JetBrains Mono", "Consolas", "DejaVu Sans Mono", "Source Han Sans SC", "Heiti SC", "Noto Sans CJK SC")',
        "math": '("STIX Two Math", "New Computer Modern Math")',
        "docx_body_mac": "Songti SC",
        "docx_body_win": "SimSun",
        "docx_head_mac": "Heiti SC",
        "docx_head_win": "SimHei",
    },
    "editorial": {
        "body": '("Charter", "Georgia", "Liberation Serif", "Source Han Serif SC", "Noto Serif CJK SC", "Songti SC", "SimSun")',
        "heading": '("Avenir Next", "Helvetica Neue", "Liberation Sans", "Source Han Sans SC", "Noto Sans CJK SC", "PingFang SC", "Heiti SC")',
        "quote": '("Charter", "LXGW WenKai", "霞鶩文楷", "Kaiti SC", "KaiTi", "Source Han Serif SC", "Noto Serif CJK SC")',
        "code": '("JetBrains Mono", "SF Mono", "Menlo", "Consolas", "DejaVu Sans Mono", "Source Han Sans SC", "Noto Sans CJK SC")',
        "math": '("STIX Two Math", "New Computer Modern Math")',
        "docx_body_mac": "Source Han Serif SC",
        "docx_body_win": "SimSun",
        "docx_head_mac": "Source Han Sans SC",
        "docx_head_win": "Microsoft YaHei",
    },
    "modern": {
        "body": '("Inter", "Helvetica Neue", "Liberation Sans", "Source Han Sans SC", "Noto Sans CJK SC", "PingFang SC", "Microsoft YaHei")',
        "heading": '("Inter", "Avenir Next", "Helvetica Neue", "Liberation Sans", "Source Han Sans SC", "Noto Sans CJK SC", "PingFang SC")',
        "quote": '("Inter", "Helvetica Neue", "Source Han Sans SC", "Noto Sans CJK SC", "PingFang SC")',
        "code": '("JetBrains Mono", "SF Mono", "Menlo", "Consolas", "DejaVu Sans Mono", "Source Han Sans SC", "Noto Sans CJK SC")',
        "math": '("STIX Two Math", "New Computer Modern Math")',
        "docx_body_mac": "Source Han Sans SC",
        "docx_body_win": "Microsoft YaHei",
        "docx_head_mac": "Source Han Sans SC",
        "docx_head_win": "Microsoft YaHei",
    },
    "book": {
        "body": '("Palatino", "Baskerville", "Liberation Serif", "Source Han Serif SC", "Noto Serif CJK SC", "Songti SC", "SimSun")',
        "heading": '("Palatino", "Baskerville", "Source Han Serif SC", "Noto Serif CJK SC", "Songti SC", "SimSun")',
        "quote": '("Palatino", "LXGW WenKai", "霞鶩文楷", "Kaiti SC", "FangSong", "Source Han Serif SC", "Noto Serif CJK SC")',
        "code": '("Menlo", "Consolas", "DejaVu Sans Mono", "Source Han Sans SC", "Noto Sans CJK SC")',
        "math": '("STIX Two Math", "New Computer Modern Math")',
        "docx_body_mac": "Source Han Serif SC",
        "docx_body_win": "SimSun",
        "docx_head_mac": "Source Han Serif SC",
        "docx_head_win": "SimSun",
    },
    "wenkai": {
        "body": '("Charter", "LXGW WenKai", "霞鶩文楷", "Kaiti SC", "KaiTi", "Source Han Serif SC", "Noto Serif CJK SC")',
        "heading": '("Avenir Next", "Source Han Sans SC", "LXGW WenKai", "霞鶩文楷", "Noto Sans CJK SC", "PingFang SC")',
        "quote": '("LXGW WenKai", "霞鶩文楷", "Kaiti SC", "Source Han Serif SC", "Noto Serif CJK SC")',
        "code": '("LXGW WenKai Mono", "JetBrains Mono", "SF Mono", "Menlo", "Consolas", "Source Han Sans SC", "Noto Sans CJK SC")',
        "math": '("STIX Two Math", "New Computer Modern Math")',
        "docx_body_mac": "LXGW WenKai",
        "docx_body_win": "KaiTi",
        "docx_head_mac": "Source Han Sans SC",
        "docx_head_win": "Microsoft YaHei",
    },
}

# Backward-compatible default aliases
BODY_FONTS = FONT_PACKS["classic"]["body"]
HEADING_FONTS = FONT_PACKS["classic"]["heading"]
QUOTE_FONTS = FONT_PACKS["classic"]["quote"]
CODE_FONTS = FONT_PACKS["classic"]["code"]
MATH_FONTS = FONT_PACKS["classic"]["math"]


def _prepend_typst_font(custom: str, fallback_tuple: str) -> str:
    """Prepend a user-specified font name (or comma-separated list) ahead of a Typst font tuple."""
    names = [n.strip().strip('"\'') for n in custom.split(",") if n.strip().strip('"\'')]
    if not names:
        return fallback_tuple
    inner = fallback_tuple.strip()
    if inner.startswith("(") and inner.endswith(")"):
        inner = inner[1:-1]
    prefix = ", ".join(f'"{n.replace(chr(34), "")}"' for n in names)
    return f"({prefix}, {inner})"


def discover_user_font_paths() -> List[str]:
    """Return existing user/system custom font directories so Typst always discovers newly installed fonts."""
    candidates = [
        Path.home() / "Library" / "Fonts",
        Path("/Library/Fonts"),
        Path.home() / ".local" / "share" / "fonts",
        Path.home() / ".fonts",
        Path("/usr/local/share/fonts"),
    ]
    return [str(p) for p in candidates if p.is_dir()]

ADMONITION_META = {
    "NOTE": ("注", 'rgb("#2C4A7E")', 'rgb("#F4F5F8")', "2C4A7E", "F4F5F8"),
    "TIP": ("提示", 'rgb("#1F6E5C")', 'rgb("#F2F7F5")', "1F6E5C", "F2F7F5"),
    "IMPORTANT": ("重要", 'rgb("#3A357A")', 'rgb("#F4F3F9")', "3A357A", "F4F3F9"),
    "WARNING": ("注意", 'rgb("#9A5518")', 'rgb("#FAF6EE")', "9A5518", "FAF6EE"),
    "CAUTION": ("警示", 'rgb("#8B2635")', 'rgb("#FAF2F3")', "8B2635", "FAF2F3"),
}

CALLOUT_STYLES = ("plain", "lead", "surface", "hanging", "rule", "frame", "leftbar")

# Genre presets following authoritative publishing standards:
#   - academic: GB/T 7713.1 & university thesis / formal research report (pure black, 2em CJK indent, TOC)
#   - tech:     IEEE / RFC / modern technical spec & architecture proposal (slate, 2em CJK indent, auto numbering)
#   - notes:    course handbook / study guide / textbook notes (slate, 2em CJK indent, TOC, syntax highlight)
#   - exam:     closed-book exam paper & solution set (pure black, 2em indent, no TOC, clean header)
#   - memo:     short report / project memo / cheat sheet (slate, 2em indent, no cover/TOC)
PRESETS: Dict[str, Dict[str, object]] = {
    "academic": {
        "callout_style": "plain",
        "mode": "academic",
        "theme": "black",
        "font_pack": "classic",
        "indent": "2em",
        "toc": True,
        "cover": False,
        "numbering": False,
        "highlight": False,
        "header": True,
    },
    "tech": {
        "mode": "doc",
        "theme": "slate",
        "font_pack": "modern",
        "indent": "2em",
        "toc": None,
        "cover": False,
        "numbering": True,
        "highlight": True,
        "header": None,
    },
    "notes": {
        "mode": "academic",
        "theme": "slate",
        "font_pack": "editorial",
        "indent": "2em",
        "toc": True,
        "cover": False,
        "numbering": False,
        "highlight": True,
        "header": True,
    },
    "exam": {
        "callout_style": "plain",
        "mode": "doc",
        "theme": "black",
        "font_pack": "classic",
        "indent": "2em",
        "toc": False,
        "cover": False,
        "numbering": False,
        "highlight": False,
        "header": True,
    },
    "memo": {
        "mode": "doc",
        "theme": "slate",
        "font_pack": "modern",
        "indent": "2em",
        "toc": False,
        "cover": False,
        "numbering": False,
        "highlight": True,
        "header": None,
    },
}

PRESETS["brief"] = {**PRESETS["memo"], "indent": "0pt", "header": False, "callout_style": "lead"}
PRESETS["decision"] = {**PRESETS["brief"], "callout_style": "lead"}


def resolve_options(
    meta: Dict[str, str],
    *,
    has_abstract: bool,
    heading_count: int,
    doc_title: str,
    preset_opt: str = "auto",
    mode_opt: str = "auto",
    toc_opt: str = "auto",
    indent_opt: str = "auto",
    header_opt: str = "auto",
    theme_opt: str = "auto",
    font_pack_opt: str = "auto",
    callout_style_opt: str = "auto",
    numbering_opt: str = "auto",
    cover_opt: str = "auto",
    highlight_opt: str = "auto",
) -> Dict[str, object]:
    """Resolve effective typography options with clear precedence: CLI > YAML > Preset > Smart Auto."""
    eff_preset = (preset_opt if preset_opt != "auto" else meta.get("preset", "auto")).strip().lower()
    if eff_preset=="auto" and re.search(r"决策简报|审批简报|立项申请|审批备忘录",doc_title):
        eff_preset="decision"
    elif eff_preset=="auto" and re.search(r"运营简报|商务简报|项目周报|月度简报",doc_title):
        eff_preset="brief"
    pdef = PRESETS.get(eff_preset, {})

    # mode
    if mode_opt != "auto":
        eff_mode = mode_opt
    elif meta.get("mode") and meta["mode"].lower() != "auto":
        eff_mode = meta["mode"].lower()
    elif pdef.get("mode"):
        eff_mode = str(pdef["mode"])
    else:
        eff_mode = "academic" if has_abstract else "doc"

    # theme
    if theme_opt != "auto":
        eff_theme = theme_opt
    elif meta.get("theme") and meta["theme"].lower() != "auto":
        eff_theme = meta["theme"].lower()
    elif pdef.get("theme"):
        eff_theme = str(pdef["theme"])
    else:
        eff_theme = "black"

    # font_pack
    fm_fp = meta.get("font_pack", meta.get("font-pack", "")).strip().lower()
    if font_pack_opt != "auto":
        eff_font_pack = font_pack_opt
    elif fm_fp and fm_fp != "auto":
        eff_font_pack = fm_fp
    elif pdef.get("font_pack"):
        eff_font_pack = str(pdef["font_pack"])
    else:
        eff_font_pack = "classic"
    if eff_font_pack not in FONT_PACKS:
        raise ValueError(f"无效的字体方案 `{eff_font_pack}`，可选: {', '.join(FONT_PACKS)}")

    # Direct choices take priority over the genre defaults.
    fm_cs = meta.get("callout_style", meta.get("callout-style", "")).strip().lower()
    if callout_style_opt != "auto":
        eff_callout_style = callout_style_opt
    elif fm_cs and fm_cs != "auto":
        eff_callout_style = fm_cs
    elif pdef.get("callout_style"):
        eff_callout_style = str(pdef["callout_style"])
    elif eff_mode == "academic" and eff_preset != "notes":
        eff_callout_style = "plain"
    else:
        eff_callout_style = "surface"
    if eff_callout_style not in CALLOUT_STYLES:
        raise ValueError(f"无效的提示块样式 `{eff_callout_style}`，可选: {', '.join(CALLOUT_STYLES)}")

    # Body indentation is independent of source lines, headings and captions.
    fm_indent = meta.get("indent")
    if indent_opt != "auto":
        raw_ind = indent_opt
    elif fm_indent is not None and fm_indent.lower() != "auto":
        raw_ind = fm_indent
    elif pdef.get("indent"):
        raw_ind = str(pdef["indent"])
    else:
        raw_ind = "2em"
    if not re.fullmatch(r"(?:off|false|no|0|(?:\d+(?:\.\d+)?|\.\d+)(?:pt|em|mm|cm|in))",raw_ind,re.I):
        raise ValueError("无效的首行缩进，请提供 0pt 或 2em 等长度")
    first_indent = "0pt" if raw_ind.lower() in ("0", "0pt", "off", "false", "no") else raw_ind

    # toc
    fm_toc = bool_opt(meta.get("toc"))
    if toc_opt != "auto":
        use_toc = (toc_opt == "on")
    elif fm_toc is not None:
        use_toc = fm_toc
    elif pdef.get("toc") is not None:
        use_toc = bool(pdef["toc"])
    else:
        use_toc = has_abstract or (eff_mode == "academic" and heading_count >= 5)

    # header
    fm_header = bool_opt(meta.get("header"))
    if header_opt != "auto":
        use_header = (header_opt == "on")
    elif fm_header is not None:
        use_header = fm_header
    elif pdef.get("header") is not None:
        use_header = bool(pdef["header"]) and bool(doc_title)
    else:
        use_header = bool(doc_title) and (heading_count >= 2 or eff_mode == "academic")

    # numbering
    fm_num = bool_opt(meta.get("numbering"))
    if numbering_opt != "auto":
        use_numbering = (numbering_opt == "on")
    elif fm_num is not None:
        use_numbering = fm_num
    else:
        use_numbering = bool(pdef.get("numbering", False))

    # cover
    fm_cover = bool_opt(meta.get("cover"))
    if cover_opt != "auto":
        use_cover = (cover_opt == "on")
    elif fm_cover is not None:
        use_cover = fm_cover
    else:
        use_cover = bool(pdef.get("cover", False))

    # highlight
    fm_hl = bool_opt(meta.get("highlight"))
    if highlight_opt != "auto":
        use_highlight = (highlight_opt == "on")
    elif fm_hl is not None:
        use_highlight = fm_hl
    elif pdef.get("highlight") is not None:
        use_highlight = bool(pdef["highlight"])
    else:
        use_highlight = (eff_theme == "slate")

    return {
        "preset": eff_preset,
        "mode": eff_mode,
        "theme": eff_theme,
        "font_pack": eff_font_pack,
        "callout_style": eff_callout_style,
        "indent": first_indent,
        "toc": use_toc,
        "header": use_header,
        "numbering": use_numbering,
        "cover": use_cover,
        "highlight": use_highlight,
    }


# ---------------------------------------------------------------------------
# Tool discovery & Frontmatter parsing
# ---------------------------------------------------------------------------

def find_pandoc() -> str:
    candidates = [
        os.environ.get("PANDOC_BIN"),
        str(Path.home() / ".local" / "bin" / "pandoc"),
        shutil.which("pandoc"),
        "/opt/homebrew/bin/pandoc",
        "/usr/local/bin/pandoc",
        "/usr/bin/pandoc",
    ]
    for c in candidates:
        if c and Path(c).exists():
            return str(c)
    raise SystemExit(
        "未找到 pandoc。请安装至 ~/.local/bin/pandoc 或系统 PATH（如 brew install pandoc / apt install pandoc），"
        "或通过环境变量 PANDOC_BIN 指定路径。"
    )


def _parse_simple_yaml(text: str, section: str = "doc") -> Dict[str, str]:
    """Parse flat key: value plus optional top-level sections (doc:/ppt:) without PyYAML."""
    flat: Dict[str, str] = {}
    scoped: Dict[str, str] = {}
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


def load_typeset_config(start_dir: Path, section: str = "doc") -> Dict[str, str]:
    """Load optional user (~/.config/typeset-skills/config.yaml) and nearest project (.typeset.yaml) defaults."""
    cfg: Dict[str, str] = {}
    user_cfg = Path.home() / ".config" / "typeset-skills" / "config.yaml"
    if user_cfg.is_file():
        try:
            cfg.update(_parse_simple_yaml(user_cfg.read_text(encoding="utf-8-sig"), section))
        except OSError:
            pass
    cur = start_dir.resolve()
    project_cfg: Optional[Path] = None
    for _ in range(5):
        cand = cur / ".typeset.yaml"
        if cand.is_file():
            project_cfg = cand
            break
        if (cur / ".git").exists() or cur.parent == cur:
            break
        cur = cur.parent
    if project_cfg is not None:
        try:
            cfg.update(_parse_simple_yaml(project_cfg.read_text(encoding="utf-8-sig"), section))
        except OSError:
            pass
    return cfg


def render_mermaid_blocks(md_text: str, out_dir: Path, rel_base: Optional[Path] = None) -> Tuple[str, int, bool]:
    """
    Replace fenced ```mermaid blocks with rendered PNG images using local `mmdc` (never downloads).
    Returns (updated_markdown, rendered_count, skipped_missing_mmdc).
    """
    lines = md_text.splitlines(keepends=True)
    out: List[str] = []
    i = 0
    rendered = 0
    skipped = False
    mmdc_bin = shutil.which("mmdc")
    outer_fence: Optional[Tuple[str, int]] = None

    while i < len(lines):
        raw = lines[i]
        m = re.match(r"^\s*(`{3,}|~{3,})(.*)$", raw)
        if outer_fence is not None:
            out.append(raw)
            if re.fullmatch(
                r"\s*" + re.escape(outer_fence[0][0]) + "{" + str(outer_fence[1]) + r",}\s*",
                raw.strip(),
            ):
                outer_fence = None
            i += 1
            continue
        if m:
            ticks, info = m.group(1), m.group(2).strip()
            lang = info.split(None, 1)[0].lower() if info else ""
            if lang == "mermaid":
                body: List[str] = []
                close_idx = i + 1
                found_close = False
                while close_idx < len(lines):
                    if re.fullmatch(
                        r"\s*" + re.escape(ticks[0]) + "{" + str(len(ticks)) + r",}\s*",
                        lines[close_idx].strip(),
                    ):
                        found_close = True
                        break
                    body.append(lines[close_idx])
                    close_idx += 1
                if found_close and body:
                    if not mmdc_bin:
                        skipped = True
                        out.extend(lines[i : close_idx + 1])
                        i = close_idx + 1
                        continue
                    out_dir.mkdir(parents=True, exist_ok=True)
                    idx = rendered + 1
                    mmd_file = out_dir / f"mermaid_{idx}.mmd"
                    png_file = out_dir / f"mermaid_{idx}.png"
                    mmd_file.write_text("".join(body), encoding="utf-8")
                    res = subprocess.run(
                        [mmdc_bin, "-i", str(mmd_file), "-o", str(png_file), "-s", "2", "-b", "white"],
                        capture_output=True,
                        text=True,
                        timeout=60,
                    )
                    if res.returncode == 0 and png_file.is_file() and png_file.stat().st_size > 0:
                        rendered += 1
                        img_ref = (
                            os.path.relpath(png_file, rel_base).replace(os.sep, "/")
                            if rel_base
                            else str(png_file)
                        )
                        out.append(f"\n![流程图 {idx}]({img_ref})\n\n")
                        i = close_idx + 1
                        continue
                    skipped = True
                out.extend(lines[i : close_idx + (1 if found_close else 0)])
                i = close_idx + (1 if found_close else 0)
                continue
            outer_fence = (ticks, len(ticks))
        out.append(raw)
        i += 1
    return "".join(out), rendered, skipped


def parse_frontmatter(md_text: str) -> Tuple[Dict[str, str], str]:
    """Extract simple YAML frontmatter key: value pairs without external PyYAML dependency."""
    meta: Dict[str, str] = {}
    if not md_text.startswith("---"):
        return meta, md_text
    m = re.match(r"^---\s*\n([\s\S]*?)\n---\s*\n?", md_text)
    if not m:
        return meta, md_text
    for line in m.group(1).splitlines():
        if ":" in line and not line.strip().startswith("#"):
            k, v = line.split(":", 1)
            value = v.strip()
            if value.startswith(('"', "'")):
                # Keep hashes inside a quoted scalar, drop comments after it.
                end = value.rfind(value[0])
                if end > 0:
                    value = value[1:end]
            else:
                value = re.split(r"\s+#", value, maxsplit=1)[0].rstrip()
            meta[k.strip().lower()] = value
    return meta, md_text[m.end():]


def bool_opt(val: Optional[str], default: Optional[bool] = None) -> Optional[bool]:
    if val is None:
        return default
    s = str(val).strip().lower()
    if s in ("1", "true", "yes", "on"):
        return True
    if s in ("0", "false", "no", "off"):
        return False
    return default


def escape_typst_str(s: str) -> str:
    return s.replace("\\", "\\\\").replace('"', '\\"')


def typ_literal(text):
    return "#" + json.dumps(text, ensure_ascii=False)


def preprocess_admonitions_md(md_text: str, style="surface") -> str:
    """
    Convert GitHub-style alerts (> [!NOTE] / > [!TIP] / > [!WARNING] / > [!IMPORTANT] / > [!CAUTION])
    into Pandoc-friendly marker paragraphs inside blockquotes so both Typst and Word can style them
    according to the genre. Plain mode retains the full body without the marker.
    Also converts standalone `<!-- pagebreak -->` or `\\newpage` markers into a cross-format token.
    """
    lines = md_text.splitlines(keepends=True)
    out: List[str] = []
    i = 0
    in_fence = False
    while i < len(lines):
        stripped = lines[i].strip()
        if re.match(r"^(`{3,}|~{3,})", stripped):
            in_fence = not in_fence
            out.append(lines[i])
            i += 1
            continue
        if not in_fence and re.match(r"^(?:<!--\s*pagebreak\s*-->|\\newpage|\\pagebreak)\s*$", stripped, re.I):
            out.append("\nCNDOCPAGEBREAKTOKEN\n\n")
            i += 1
            continue
        m = (not in_fence) and re.match(r"^>\s*\[!(NOTE|TIP|IMPORTANT|WARNING|CAUTION)\]\s*$", stripped)
        if m:
            kind = m.group(1)
            # Collect subsequent quoted lines belonging to this alert
            body_lines: List[str] = []
            i += 1
            while i < len(lines) and lines[i].lstrip().startswith(">"):
                cleaned = re.sub(r"^\s*>\s?", "", lines[i])
                body_lines.append(cleaned)
                i += 1
            body = "".join(body_lines).strip()
            if style=="plain":
                out.append(f"\n{body}\n\n")
            else:
                out.append(f"\n> ADMONITIONTAG{kind} {body}\n")
        else:
            out.append(lines[i])
            i += 1
    return "".join(out)


def fix_typst_relation_subscripts(typ_src: str) -> str:
    """
    Normalize Pandoc-emitted Typst math for Typst 0.14+ compatibility and clean script placement:
      1. Wrap relation symbols (`lt.eq_P`, etc.) in `scripts(...)` so subscripts sit bottom-right
         rather than underneath the operator (preventing tight line collisions in TOCs/tables).
      2. Map removed Typst 0.13 aliases emitted by older Pandoc (e.g. `pypandoc-binary` emitting
         `sect` / `sect.big` for `\\cap` / `\\bigcap`) to their Typst 0.14+ names (`inter`).
    """
    rel_pat = re.compile(
        r"(?<![A-Za-z.])(lt\.eq|gt\.eq|prec|succ|equiv|approx|subset\.eq|subset)(?=_)"
    )
    sect_pat = re.compile(r"(?<![A-Za-z.])sect(?=\b|\.)")

    def _fix_math(m: re.Match) -> str:
        s = rel_pat.sub(r"scripts(\1)", m.group(0))
        s = sect_pat.sub("inter", s)
        return s

    return re.sub(r"\$[^$]+\$", _fix_math, typ_src)


def style_typst_admonitions(
    typ_src: str,
    heading_fonts: str = HEADING_FONTS,
    quote_fonts: str = QUOTE_FONTS,
    callout_style: str = "surface",
) -> str:
    """Turn `#quote(block: true)[ADMONITIONTAGKIND ...]` into editorial print-grade callouts."""
    def _repl(m: re.Match) -> str:
        kind = m.group(1)
        body = m.group(2).strip()
        label, color, bg_color, _, _ = ADMONITION_META.get(
            kind, ("注", 'rgb("#475569")', 'rgb("#F5F4F0")', "475569", "F5F4F0")
        )
        brk = "true" if len(body) > 450 else "false"
        if callout_style == "lead":
            return f'#block(width: 100%, above: 6pt, below: 10pt)[#set par(first-line-indent: 0pt, justify: false)\n{body}]'
        if callout_style == "hanging":
            return (
                f'#block(breakable: {brk}, above: 13pt, below: 13pt, width: 100%, '
                f'inset: (y: 4pt))['
                f'#grid(columns: (4.2em, 1fr), column-gutter: 10pt, align: top,'
                f'[#text(font: {heading_fonts}, weight: "bold", size: 10.5pt, fill: {color})[{label}]],'
                f'[#set par(first-line-indent: 0pt, leading: 1.24em, spacing: 0.95em, justify: true)\n'
                f'#text(font: {quote_fonts}, size: 11pt, fill: rgb("#1F2937"))[{body}]])]'
            )
        if callout_style == "rule":
            return (
                f'#block(breakable: {brk}, above: 13pt, below: 13pt, width: 100%, '
                f'inset: (x: 2pt, top: 2pt, bottom: 9pt), '
                f'stroke: (bottom: 0.5pt + rgb("#CBD5E1")))['
                f'#set par(first-line-indent: 0pt, leading: 1.24em, spacing: 0.95em, justify: true)\n'
                f'#grid(columns: (18pt, auto, 1fr), column-gutter: 6pt, align: horizon,'
                f'[#line(length: 100%, stroke: 1.6pt + {color})],'
                f'[#text(font: {heading_fonts}, weight: "bold", size: 10.2pt, fill: {color})[{label}]],'
                f'[#line(length: 100%, stroke: 0.5pt + rgb("#CBD5E1"))])\n'
                f'#v(5pt)\n'
                f'#text(font: {quote_fonts}, size: 11pt, fill: rgb("#1F2937"))[{body}]]'
            )
        if callout_style == "frame":
            return (
                f'#block(breakable: {brk}, above: 17pt, below: 14pt, width: 100%, '
                f'radius: 2pt, inset: (x: 13pt, top: 13pt, bottom: 10pt), '
                f'stroke: 0.75pt + {color})['
                f'#place(top + left, dx: -2pt, dy: -19.5pt)['
                f'#box(fill: white, inset: (x: 5pt, y: 1pt))['
                f'#text(font: {heading_fonts}, weight: "bold", size: 9.8pt, fill: {color})[{label}]]]\n'
                f'#set par(first-line-indent: 0pt, leading: 1.24em, spacing: 0.95em, justify: true)\n'
                f'#text(font: {quote_fonts}, size: 11pt, fill: rgb("#1F2937"))[{body}]]'
            )
        if callout_style == "leftbar":
            return (
                f'#block(breakable: {brk}, above: 13pt, below: 13pt, width: 100%, '
                f'fill: {bg_color}, radius: (right: 3pt), '
                f'inset: (left: 12pt, right: 12pt, y: 9pt), '
                f'stroke: (left: 2.5pt + {color}))['
                f'#set par(first-line-indent: 0pt, leading: 1.24em, spacing: 1.0em, justify: true)\n'
                f'#text(font: {heading_fonts}, weight: "bold", size: 11pt, fill: {color})[{label}：]'
                f'#text(font: {quote_fonts}, size: 11pt, fill: rgb("#1F2937"))[{body}]]'
            )
        # Default: "surface" — tinted paper with a concise, typographic label
        return (
            f'#block(breakable: {brk}, above: 13pt, below: 13pt, width: 100%, '
            f'fill: {bg_color}, radius: 3pt, '
            f'inset: (x: 13pt, y: 10pt))['
            f'#set par(first-line-indent: 0pt, leading: 1.24em, spacing: 0.95em, justify: true)\n'
            f'#text(font: {heading_fonts}, weight: "bold", size: 10.6pt, fill: {color})[{label}]'
            f'#h(0.65em)#text(font: {quote_fonts}, size: 11pt, fill: rgb("#1F2937"))[{body}]]'
        )

    return re.sub(
        r"#quote\(block:\s*true\)\[\s*ADMONITIONTAG(NOTE|TIP|IMPORTANT|WARNING|CAUTION)\s+([\s\S]*?)\n\]",
        _repl,
        typ_src,
    )


# ---------------------------------------------------------------------------
# Universal Smart Three-Line Table Formatter (Typst)
# ---------------------------------------------------------------------------

def _visual_len(cell_typ: str) -> int:
    """Estimate visual display width (CJK = 2, ASCII = 1) ignoring Typst markup."""
    s = re.sub(r"#(?:strong|emph|text|raw)\[([^\]]*)\]", r"\1", cell_typ)
    s = re.sub(r"\$[^$]*\$", "XXXXXX", s)
    s = re.sub(r"#footnote\[[^\]]*\]", "", s)
    s = re.sub(r"[\[\]`*]", "", s).strip()
    width = 0
    for ch in s:
        width += 2 if ord(ch) > 127 else 1
    return max(width, 2)


def _is_numeric_cell(cell_typ: str) -> bool:
    s = re.sub(r"#(?:strong|emph)\[([^\]]*)\]", r"\1", cell_typ)
    s = re.sub(r"[\[\]`$,，%×x~～\-–—±+.<>=≥≤≈/\s()（）a-zA-Z秒时天倍个次条项块层万元亿]", "", s)
    return len(s) > 0 and all(ch.isdigit() for ch in s)


def _extract_bracket_cells(row_str: str) -> List[str]:
    """Split a Typst table row like `[a], [b], [c],` into balanced `[...]` cells."""
    cells: List[str] = []
    i = 0
    n = len(row_str)
    while i < n:
        if row_str[i] == "[":
            depth = 1
            j = i + 1
            while j < n and depth > 0:
                if row_str[j] == "\\":
                    j += 2
                    continue
                if row_str[j] == "[":
                    depth += 1
                elif row_str[j] == "]":
                    depth -= 1
                j += 1
            cells.append(row_str[i + 1 : j - 1])
            i = j
        else:
            i += 1
    return cells


def _table_widths(scores, cells, width_pt):
    """Keep the original proportions unless an unbroken word needs extra room."""
    import math

    count = len(scores)
    unit = width_pt / 100
    floors = []
    for col in range(count):
        lengths = []
        for row in cells:
            if col >= len(row):
                continue
            plain = re.sub(r"#\w+|\$[^$]*\$|<[^>]+>", "", row[col])
            for word in re.findall(r"[A-Za-z0-9]+", plain):
                lengths.append(sum(8 if c in "MW" else 7 if c.isupper() else 5.8 for c in word))
        # Two insets plus rounding allowance. Reserve room for at least two CJK glyphs.
        floors.append((max([20, *lengths]) + 12) / unit)
    if sum(floors) > 100:
        # Extremely long identifiers get soft wrap opportunities below.
        floors = [min(f, max(100 / count, s)) for f, s in zip(floors, scores)]
    if sum(floors) < 100:
        free = [max(0, s - f) for f, s in zip(floors, scores)]
        total = sum(free)
        if total:
            scores = [f + x * (100 - sum(floors)) / total for f, x in zip(floors, free)]
    # Distribute tenths using the largest remainders so the columns always total 100%.
    units = [math.floor(s * 10) for s in scores]
    order = sorted(range(count), key=lambda i: scores[i] * 10 - units[i], reverse=True)
    for i in order[:1000 - sum(units)]:
        units[i] += 1
    return [x / 10 for x in units]


def format_typst_tables(typ_src: str, accent_color: str = "black", width_pt: float = 425) -> str:
    """
    Convert all Pandoc-emitted #table(...) blocks into clean academic three-line tables:
      - Auto-estimates balanced proportional column widths from actual cell content
      - Preserves explicit Markdown alignments; sets `auto` columns intelligently (left for prose,
        center/right for short tags & numeric columns)
      - Short tables (< 9 data rows) stay unbreakable; tall tables (>= 9 data rows) break cleanly
        across pages with repeating top/header/bottom three-line rules.
    """
    def _transform(m: re.Match) -> str:
        blk = m.group(0)

        hdr_m = re.search(r"table\.header\(([^\n]+)\),", blk)
        hdr_cells = _extract_bracket_cells(hdr_m.group(1)) if hdr_m else []

        data_lines = [
            ln for ln in blk.splitlines()
            if re.match(r"^\s*\[", ln) and "table.header" not in ln
        ]
        rows = [_extract_bracket_cells(ln) for ln in data_lines]
        ncols = len(hdr_cells) or (len(rows[0]) if rows else 0)

        if ncols >= 2:
            col_scores: List[float] = []
            for c in range(ncols):
                lens = []
                if c < len(hdr_cells):
                    lens.append(_visual_len(hdr_cells[c]) * 1.15)
                for r in rows:
                    if c < len(r):
                        lens.append(float(_visual_len(r[c])))
                lens.sort()
                p85 = lens[min(len(lens) - 1, int(len(lens) * 0.85))] if lens else 8.0
                score = max(6.0, p85 ** 0.78)
                col_scores.append(score)

            total = sum(col_scores) or 1.0
            pcts = [s / total * 100.0 for s in col_scores]
            min_w = max(9.0, 50.0 / ncols)
            max_w = 68.0 if ncols == 2 else (52.0 if ncols == 3 else 44.0)
            pcts = [max(min_w, min(max_w, p)) for p in pcts]
            norm = sum(pcts)
            pcts = _table_widths([p / norm * 100 for p in pcts], [hdr_cells, *rows], width_pt)
            col_spec = "(" + ", ".join(f"{p:.1f}%" for p in pcts) + ")"
            blk = re.sub(r"columns:\s*(?:\([^)]+\)|\d+),", f"columns: {col_spec},", blk, count=1)

            align_m = re.search(r"align:\s*\(([^)]+)\),", blk)
            if align_m:
                raw_aligns = [a.strip() for a in align_m.group(1).split(",") if a.strip()]
                new_aligns = []
                for c in range(ncols):
                    cur = raw_aligns[c] if c < len(raw_aligns) else "auto"
                    if cur != "auto":
                        new_aligns.append(cur)
                        continue
                    col_vals = [r[c] for r in rows if c < len(r)]
                    if not col_vals:
                        new_aligns.append("left")
                        continue
                    avg_w = sum(_visual_len(v) for v in col_vals) / len(col_vals)
                    num_ratio = sum(1 for v in col_vals if _is_numeric_cell(v)) / len(col_vals)
                    if num_ratio >= 0.7 and c > 0:
                        new_aligns.append("right")
                    elif avg_w <= 8.0 and c > 0:
                        new_aligns.append("center")
                    else:
                        new_aligns.append("left")
                align_spec = "(" + ", ".join(new_aligns) + ",)"
                blk = re.sub(r"align:\s*\([^)]+\),", f"align: {align_spec},", blk, count=1)

        blk = re.sub(
            r"table\.header\(([^\n]+)\),\n\s*table\.hline\(\),",
            f"table.header(\n      table.hline(stroke: 1.5pt + {accent_color}),\n      \\1\n      table.hline(stroke: 0.75pt + {accent_color}),\n    ),",
            blk,
            count=1,
        )

        is_tall = len(rows) >= 9
        if is_tall:
            blk = re.sub(
                r"\n  \)$",
                f"\n    table.footer(table.hline(stroke: 1.5pt + {accent_color})),\n  )",
                blk,
                count=1,
            )
            return blk
        else:
            blk = re.sub(
                r"\n  \)$",
                f"\n    table.hline(stroke: 1.5pt + {accent_color}),\n  )",
                blk,
                count=1,
            )
            return f"#block(breakable: false, width: 100%)[{blk}]"

    return re.sub(r"#table\([\s\S]*?\n  \)", _transform, typ_src)


def cap_typst_image_heights(typ_src: str, max_h_mm: int = 175) -> str:
    """
    Respect explicit Pandoc image widths (e.g. ![cap](img.png){width=65%}), while ensuring
    tall vertical diagrams never blow past one page by capping max height via fit: "contain".
    """
    def _cap(m: re.Match) -> str:
        inner = m.group(1)
        if "height:" in inner:
            return m.group(0)
        if "width:" in inner:
            return f'#image({inner}, height: auto)'
        return f'#box(width: 96%, height: auto)[#image({inner}, width: 100%, height: auto)]'

    # Apply gentle height guard via layout rule in template; keep explicit width attributes intact
    return typ_src


# ---------------------------------------------------------------------------
# PDF Builder (Pandoc -> Typst -> PDF)
# ---------------------------------------------------------------------------

def _resolve_typst_root(input_dir: Path, typst_source: str) -> Path:
    """Widen Typst project root just enough to cover valid relative parent image paths (e.g. ../figures/...)."""
    base = input_dir.resolve()
    dirs = [base]
    for raw_path in re.findall(r'\bimage\(\s*"([^"]+)"', typst_source):
        if raw_path.startswith(("/", "http://", "https://", "data:")):
            continue
        candidate = (base / raw_path).resolve()
        if candidate.exists():
            dirs.append(candidate.parent)
    try:
        return Path(os.path.commonpath([str(d) for d in dirs]))
    except ValueError:
        return base


def _apply_section_tight_typst(main_typ: str, section_tight: Optional[Dict[int, str]], first_indent: str) -> str:
    """Wrap specific #pagebreak()-delimited Typst sections in local tighter spacing scopes."""
    if not section_tight:
        return main_typ
    parts = re.split(r"(?m)(^\s*#pagebreak\(\)\s*$)", main_typ)
    for sec_idx, level in section_tight.items():
        pos = sec_idx * 2
        if pos < 0 or pos >= len(parts):
            continue
        seg = parts[pos]
        if not seg.strip():
            continue
        prefix = ""
        if level.startswith("tail-"):
            # Reflow only the final chapter. Preserve all explicit section breaks.
            # A verbatim code fence can contain apparent headings. In that case
            # leave the section intact and let the regular section trial run.
            headings = list(re.finditer(r"(?m)^= [^\n]+$", seg))
            if len(headings) < 2 or "```" in seg:
                continue
            prefix, seg = seg[:headings[-1].start()], seg[headings[-1].start():]
            level = level[5:]
        if level == "compact":
            hdr = (
                f"#[\n"
                f"#set par(leading: 0.96em, spacing: {'1.08em' if first_indent != '0pt' else '1.22em'})\n"
                f"#set list(spacing: 0.34em)\n"
                f"#set enum(spacing: 0.34em)\n"
                f"#set table(inset: (x: 5pt, y: 3.5pt))\n"
            )
        else:
            hdr = (
                f"#[\n"
                f"#set par(leading: 1.08em, spacing: {'1.20em' if first_indent != '0pt' else '1.36em'})\n"
                f"#set list(spacing: 0.46em)\n"
                f"#set enum(spacing: 0.46em)\n"
                f"#set table(inset: (x: 6pt, y: 4.5pt))\n"
            )
        parts[pos] = prefix + f"\n{hdr}\n{seg}\n]\n"
    return "".join(parts)


def _split_md_pagebreak_sections(md_raw: str) -> List[str]:
    """Return plain-ish text chunks split by explicit pagebreak directives for local section matching."""
    _, body = parse_frontmatter(md_raw)
    chunks = re.split(r"(?im)^\s*(?:<!--\s*pagebreak\s*-->|\\newpage|\\pagebreak)\s*$", body)
    return [re.sub(r"[#*_`>$\\|]", " ", c) for c in chunks]


def build_pdf(
    input_md: Path,
    output_pdf: Path,
    *,
    preset: str = "auto",
    mode: str = "auto",
    toc_opt: str = "auto",
    indent_opt: str = "auto",
    header_opt: str = "auto",
    theme: str = "auto",
    font_pack: str = "auto",
    callout_style: str = "auto",
    numbering_opt: str = "auto",
    cover_opt: str = "auto",
    highlight_opt: str = "auto",
    margin_tb: float = 28.0,
    margin_lr: float = 30.0,
    layout=None,
    citation_args=(),
    crossrefs=False,
    compact=False,
    section_tight: Optional[Dict[int, str]] = None,
) -> None:
    import typst

    pandoc_bin = find_pandoc()
    md_text = input_md.read_text(encoding="utf-8")
    meta, md_no_fm = parse_frontmatter(md_text)

    doc_title = meta.get("title", "").strip()
    doc_sub = meta.get("subtitle", "").strip()
    doc_author = meta.get("author", "").strip()
    doc_org = meta.get("org", meta.get("organization", meta.get("course", ""))).strip()
    doc_date = meta.get("date", "").strip()

    first_heading_m = re.search(r"^#\s+", md_no_fm, re.M)
    pre_heading_md = md_no_fm[: first_heading_m.start()] if first_heading_m else ""
    has_abstract = bool(re.search(r"^\s*(?:\*\*)?摘[\s　]*要(?:\*\*)?[：:]", pre_heading_md, re.M))
    heading_count = len(re.findall(r"^#{1,3}\s+", md_no_fm, re.M))

    # Promote lone unnumbered H1 into document title if YAML title was omitted
    strip_first_h1_in_typ = False
    if not doc_title:
        h1_matches = list(re.finditer(r"^#\s+(.+)$", md_no_fm, re.M))
        if len(h1_matches) == 1 and not pre_heading_md.strip() and not re.match(r"^\d+[\s　.]", h1_matches[0].group(1).strip()):
            doc_title = h1_matches[0].group(1).strip()
            strip_first_h1_in_typ = True
        else:
            doc_title = input_md.stem

    opts = resolve_options(
        meta,
        has_abstract=has_abstract,
        heading_count=heading_count,
        doc_title=doc_title,
        preset_opt=preset,
        mode_opt=mode,
        toc_opt=toc_opt,
        indent_opt=indent_opt,
        header_opt=header_opt,
        theme_opt=theme,
        font_pack_opt=font_pack,
        callout_style_opt=callout_style,
        numbering_opt=numbering_opt,
        cover_opt=cover_opt,
        highlight_opt=highlight_opt,
    )
    eff_preset = str(opts["preset"])
    eff_mode = str(opts["mode"])
    eff_theme = str(opts["theme"])
    eff_font_pack = str(opts["font_pack"])
    eff_callout_style = str(opts["callout_style"])
    fp = FONT_PACKS[eff_font_pack]
    body_fonts = _prepend_typst_font(meta.get("body_font", ""), fp["body"])
    heading_fonts = _prepend_typst_font(meta.get("heading_font", ""), fp["heading"])
    quote_fonts = _prepend_typst_font(meta.get("quote_font", ""), fp["quote"])
    code_fonts = _prepend_typst_font(meta.get("code_font", ""), fp["code"])
    math_fonts = _prepend_typst_font(meta.get("math_font", ""), fp["math"])
    first_indent = str(opts["indent"])
    use_toc = bool(opts["toc"])
    use_header = bool(opts["header"])
    use_numbering = bool(opts["numbering"])
    use_cover = bool(opts["cover"])
    use_highlight = bool(opts["highlight"])
    accent = 'rgb("#1E3A5F")' if eff_theme == "slate" else "black"
    # Authoritative paragraph rhythm: indented Chinese prose uses compact inter-paragraph spacing
    # (indentation already signals paragraph boundaries); unindented tech prose uses wider spacing.
    par_spacing = "1.42em" if first_indent != "0pt" else "1.68em"

    profile = layout or {}
    page = profile.get("page", {})
    page_typ = 'paper: "a4"' if not page else f'width: {page["width"]}mm, height: {page["height"]}mm'
    margins = (f"left: {margin_lr}mm, right: {margin_lr}mm, top: {margin_tb}mm, bottom: {margin_tb}mm"
               if not page else ", ".join(f"{k}: {page[k]}mm" for k in ("left","right","top","bottom")))
    body_style = profile.get("body", {})
    leading = "1.30em"
    text_edges = ""
    heading_gaps = [(36, 18), (26, 13), (20, 10)]
    if compact == "gentle":
        heading_gaps = [(32, 16), (23, 11), (18, 9)]
        leading = "1.24em"
        par_spacing = "1.37em" if first_indent != "0pt" else "1.59em"
    elif compact:
        heading_gaps = [(29, 14), (21, 10), (16, 8)]
        leading = "1.18em"
        par_spacing = "1.32em" if first_indent != "0pt" else "1.50em"
    if "line" in body_style:
        size = body_style.get("pt",12)
        points = body_style["exact"] or body_style.get("at_least")
        height = body_style["line"] if points else body_style["line"] * size * 1.2
        # Set explicit font edges so baseline distances do not depend on cap height.
        text_edges = "top-edge: 0.8em, bottom-edge: -0.2em,"
        leading = f"{max(0, height-size):.3f}pt"
    tpl_gap_scale = (0.85 if compact == "gentle" else (0.72 if compact else 1.0)) if profile else 1.0
    if "before" in body_style or "after" in body_style:
        space = max(body_style.get("before", 0),body_style.get("after", 0)) * tpl_gap_scale
        par_spacing = f"({leading} + {space:.2f}pt)"
    if "indent" in body_style:
        first_indent = str(body_style["indent"])+"pt"
    justify = "true" if body_style.get("align","both")=="both" else "false"
    business=eff_preset in ("brief","decision")
    if business:
        accent='rgb("#135548")' if eff_preset=="decision" else 'rgb("#173B61")'
        heading_gaps=[(15,7),(12,6),(10,5)]
        if eff_theme=="black":accent="black"
        if "line" not in body_style: leading="0.95em"
        if not ({"before","after"} & body_style.keys()):par_spacing="1.24em"
    title_align = profile.get("title",{}).get("align","left" if business else "center")
    if title_align == "both":
        title_align = "left"

    def text_format(role, faces, size, weight, color):
        if not profile.get(role):
            return f'font: {faces}, size: {size}, weight: "{weight}", fill: {color}'
        from layout_template import typ_text
        return typ_text(profile[role], faces, size, weight, color)

    preprocessed_md = preprocess_admonitions_md(md_text, eff_callout_style)

    with tempfile.TemporaryDirectory() as folder:
        prep_md_path = Path(folder) / "prep.md"
        prep_md_path.write_text(preprocessed_md, encoding="utf-8")
        body_typ = Path(folder) / "body.typ"
        pandoc_cmd = [
            pandoc_bin,
            str(prep_md_path),
            "--from=markdown+tex_math_dollars+footnotes+pipe_tables+implicit_figures+fenced_code_blocks+link_attributes",
            "--to=typst",
            "--lua-filter", str(Path(__file__).with_name("paragraphs.lua")),
            *(["--lua-filter", str(Path(__file__).with_name("crossrefs.lua"))] if crossrefs else []),
            *citation_args,
            "--lua-filter", str(Path(__file__).with_name("references.lua")),
            "--wrap=none",
            "-o",
            str(body_typ),
        ]
        if not use_highlight:
            pandoc_cmd.insert(-2, "--syntax-highlighting=none")
        subprocess.run(pandoc_cmd, check=True)
        raw_typ = body_typ.read_text(encoding="utf-8")

    if crossrefs:
        # Pandoc precedes labeled spans with a zero-width space.
        raw_typ = re.sub(r"^\u200b(表 \d+)(<CnReftab\d+>)", r"\1\2", raw_typ, flags=re.M)
        raw_typ = re.sub(
            r"^(\$ [^\n]+ \$)\n+\u200b(式（\d+）<CnRefeq\d+>)$",
            r"#block(breakable: false, width: 100%)[#align(center)[\1]\n#align(right)[\2]]",
            raw_typ, flags=re.M,
        )
    raw_typ = raw_typ.replace("#horizontalrule", "")
    raw_typ = re.sub(r"^\s*CNDOCPAGEBREAKTOKEN\s*$", "#pagebreak()", raw_typ, flags=re.M)
    raw_typ = style_typst_admonitions(
        raw_typ,
        heading_fonts=heading_fonts,
        quote_fonts=quote_fonts,
        callout_style=eff_callout_style,
    )
    raw_typ = fix_typst_relation_subscripts(raw_typ)

    if strip_first_h1_in_typ:
        raw_typ = re.sub(r"^=\s+.+\n(?:<[^>]+>\n)?", "", raw_typ, count=1, flags=re.M)

    # A lone H1 can become the title. Never export an empty contents page.
    if use_toc and not re.search(r"^(?:={1,3}\s|#heading\()", raw_typ, re.M):
        use_toc = False
    if has_abstract and not re.search(r"^=\s", raw_typ, re.M):
        has_abstract = False

    abs_body = ""
    kw_block = ""
    main_typ = raw_typ
    if has_abstract:
        first_h1_typ = re.search(r"^=\s+", raw_typ, re.M)
        if first_h1_typ:
            preface_typ = re.sub(r"#pagebreak\([^)]*\)\s*", "", raw_typ[: first_h1_typ.start()]).strip()
            main_typ = raw_typ[first_h1_typ.start() :]
            parts = [x.strip() for x in preface_typ.split("\n\n") if x.strip()]
            if parts:
                abs_body = re.sub(r"^(?:#strong\[)?摘[\s　]*要(?:\])?[：:]\s*", "", parts[0])
            if len(parts) > 1:
                kw_block = "\n\n".join(parts[1:])

    # Optional academic References & Appendix styling (only activates when present!)
    main_typ = re.sub(
        r"\n=\s+附录\b",
        f'\n#pagebreak()\n#set heading(numbering: none)\n#set par(first-line-indent: (amount: {first_indent}, all: true), hanging-indent: 0pt, leading: 1.30em, spacing: {par_spacing})\n#set text(size: 12pt)\n= 附录',
        main_typ,
    )
    if section_tight:
        main_typ = _apply_section_tight_typst(main_typ, section_tight, first_indent)

    if crossrefs:
        main_typ = re.sub(
            r"^(表 [0-9]+<CnReftab[0-9]+>.*)$",
            r"#block(sticky: true, width: 100%)[#align(center)[#strong[\1]]]",
            main_typ, flags=re.M,
        )

    def role_align(role,default):
        setting=profile.get(role,{}).get("align",default)
        return "left" if setting=="both" else setting

    # Numbered table captions: ONLY match lines directly preceding a #figure( table block
    # (prevents normal prose sentences like "表 1 汇总了..." from ever being styled as captions!)
    def _wrap_table_caption(m: re.Match) -> str:
        inner = m.group(1) or m.group(2)
        trailing = m.group(3)
        return (
            f'#block(sticky: true, above: 16pt, below: 8pt, width: 100%)'
            f'[#set par(first-line-indent: 0pt, justify: false)\n'
            f'#align({role_align("caption","center")})[#text({text_format("caption",heading_fonts,"10.5pt","bold",accent)})[{inner}]]]{trailing}'
        )

    main_typ = re.sub(
        r"^(?:#strong\[((?:表\s*(?:[A-Z]\.)?\d+(?:\.\d+)?|Table\s+\d+(?:\.\d+)?)[\s　]+.+)\]|((?:表\s*(?:[A-Z]\.)?\d+(?:\.\d+)?|Table\s+\d+(?:\.\d+)?)[\s　]+.+))(\n+#figure\(\s*\n\s*align\(center\)\[#table\()",
        _wrap_table_caption,
        main_typ,
        flags=re.M,
    )

    # Source / note paragraphs are tagged in the Pandoc AST before Typst serialization.
    usable_mm = (page["width"] - page["left"] - page["right"]) if page else 210 - 2 * margin_lr
    main_typ = format_typst_tables(main_typ, accent_color=accent, width_pt=usable_mm * 72 / 25.4)

    # Optional cover page (no header/footer, clean centered academic/formal cover)
    cover_block_typ = ""
    if use_cover:
        cover_meta_rows = []
        if doc_org:
            cover_meta_rows.append(f'  [#text(weight: "bold")[单位 / 课程：]], [{typ_literal(doc_org)}],')
        if doc_author:
            cover_meta_rows.append(f'  [#text(weight: "bold")[作　　者：]], [{typ_literal(doc_author)}],')
        if doc_date:
            cover_meta_rows.append(f'  [#text(weight: "bold")[日　　期：]], [{typ_literal(doc_date)}],')
        cover_meta_grid = (
            f"""
#v(72pt)
#align(center)[
  #grid(
    columns: (auto, auto),
    gutter: 12pt,
    align: (right, left),
{chr(10).join(cover_meta_rows)}
  )
]
"""
            if cover_meta_rows
            else ""
        )
        cover_title_size = "22pt" if _visual_len(doc_title) >= 28 else "25pt"
        cover_sub_typ = (
            f'#v(14pt)\n    #text(font: {body_fonts}, size: 15pt, fill: rgb("#333333"))[{typ_literal(doc_sub)}]'
            if doc_sub
            else ""
        )
        cover_block_typ = f"""
#page(header: none, footer: none, margin: (left: 30mm, right: 30mm, top: 48mm, bottom: 36mm))[
  #set par(first-line-indent: 0pt, justify: false, leading: 1.2em)
  #align(center)[
    #v(24pt)
    #text(font: {heading_fonts}, size: {cover_title_size}, weight: "bold", fill: {accent})[{typ_literal(doc_title)}]
    {cover_sub_typ}
  ]
  {cover_meta_grid}
]
#counter(page).update(1)
"""

    meta_line_parts = [x for x in (doc_org, doc_author, doc_date) if x]
    meta_line = "　　".join(meta_line_parts)

    title_vlen = _visual_len(doc_title)
    doc_title_size = "18pt" if title_vlen >= 38 else ("20pt" if title_vlen >= 32 else "22pt")
    title_sub_typ = (
        f'#v(8pt)\n  #text({text_format("subtitle", body_fonts, "14pt", "regular", "black")})[{typ_literal(doc_sub)}]'
        if doc_sub
        else ""
    )
    title_meta_typ = (
        f'#v(8pt)\n  #text(font: {body_fonts}, size: 11.5pt, fill: rgb("#444444"))[{typ_literal(meta_line)}]'
        if meta_line
        else ""
    )
    title_block_typ = (
        ""
        if use_cover
        else f"""
#v({profile.get("title",{}).get("before",6)}pt)
#align({title_align})[
  #set par(first-line-indent: 0pt, justify: false)
  #text({text_format("title", heading_fonts, doc_title_size, "bold", accent)})[{typ_literal(doc_title)}]
  {title_sub_typ}
  {title_meta_typ}
]
"""
    )

    header_block = (
        f"""
    set text(size: 9.5pt, fill: rgb("#333333"))
    align(center)[
      {typ_literal(doc_title)}
      #v(-6pt)
      #line(length: 100%, stroke: 0.5pt + {accent})
    ]
"""
        if use_header
        else "none"
    )

    heading_num_rule = '#set heading(numbering: "1.1　")' if use_numbering else ""

    if has_abstract or use_toc:
        front_sections = title_block_typ
        if has_abstract:
            kw_section_typ = (
                f'#v(10pt)\n#block(width: 100%)[#set par(first-line-indent: 0pt, leading: 1.28em, justify: true)\n{kw_block}]'
                if kw_block
                else ""
            )
            front_sections += f"""
#v(20pt)
#align(center)[
  #set par(first-line-indent: 0pt, justify: false)
  #text(font: {heading_fonts}, size: 16pt, weight: "bold", fill: {accent})[摘　　要]
]
#v(10pt)

{abs_body}

{kw_section_typ}
"""
        if use_toc:
            if has_abstract:
                front_sections += "\n#pagebreak()\n"
            elif not use_cover:
                front_sections += "\n#v(18pt)\n"
            front_sections += f"""
#align(center)[
  #set par(first-line-indent: 0pt, justify: false)
  #text(font: {heading_fonts}, size: 16pt, weight: "bold", fill: {accent})[目　　录]
]
#v(18pt)
#show outline.entry.where(level: 1): it => {{
  set text(font: {heading_fonts}, weight: "bold", size: 11.5pt, fill: black)
  block(above: 15pt, below: 5pt, width: 100%)[#it]
}}
#show outline.entry.where(level: 2): it => {{
  set text(font: {body_fonts}, size: 11pt, fill: black)
  block(above: 7pt, below: 3pt, width: 100%)[#it]
}}
#show outline.entry.where(level: 3): it => {{
  set text(font: {body_fonts}, size: 10.5pt, fill: rgb("#222222"))
  block(above: 5pt, below: 2pt, width: 100%)[#it]
}}
#set par(first-line-indent: 0pt, leading: 1.35em, spacing: 0.55em)
#outline(title: none, depth: 3, indent: 1.6em)
"""

        body_flow = f"""
{cover_block_typ}
#set page(
  {page_typ},
  margin: ({margins}),
  header: context {{
    if counter(page).get().first() > 1 {{
      {header_block}
    }}
  }},
  footer: context {{
    set text(size: 10pt, fill: black)
    align(center)[#counter(page).display("I")]
  }},
)

{front_sections}

#pagebreak()
#counter(page).update(1)
{heading_num_rule}
#set par(
  justify: {justify},
  leading: {leading},
  spacing: {par_spacing},
  first-line-indent: (amount: {first_indent}, all: true),
)
#set page(
  {page_typ},
  margin: ({margins}),
  header: {{
    {header_block}
  }},
  footer: context {{
    set text(size: 10pt, fill: black)
    align(center)[#counter(page).display("1")]
  }},
)

{main_typ}
"""
    else:
        body_flow = f"""
{cover_block_typ}
{heading_num_rule}
#set page(
  {page_typ},
  margin: ({margins}),
  header: context {{
    if counter(page).get().first() > 1 {{
      {header_block}
    }}
  }},
  footer: context {{
    set text(size: 10pt, fill: black)
    align(center)[#counter(page).display("1")]
  }},
)

{title_block_typ}
{'' if use_cover else '#v(' + str(profile.get("title",{}).get("after",14)) + 'pt)'}

{main_typ}
"""

    ref_fmt=profile.get("reference",{})
    ref_size=ref_fmt.get("pt",10.5)
    ref_width=max(ref_fmt.get("hanging",2.45*ref_size),2.2*ref_size)
    source_style=profile.get("source_note",{})
    source_align=source_style.get("align","left")
    if source_align=="both":source_align="left"
    source_color='rgb("#465666")' if eff_theme!="black" else 'black'
    quote_fill="none" if eff_callout_style=="plain" else 'rgb("#F7F5F0")'
    quote_ink="black" if eff_callout_style=="plain" else 'rgb("#2C313A")'
    # Keep number + short unit / date tokens indivisible in Typst without mutating extracted text
    unit_keep_rule = (
        r'#show regex("\d+(?:\.\d+)?[ ]?(?:(?:m|cm|mm|km|kg|g|ms|s|min|h|Hz|kHz|MHz|GHz|KB|MB|GB|TB|px|pt)\b|'
        r'[%‰]|米|厘米|毫米|千米|公里|克|千克|秒|分|时|天|年|月|日|倍|人|个|次|元)"): it => box(it)'
    )
    tbl_pad_y = round(5.0 * tpl_gap_scale, 2) if profile else 5
    fig_gap = round(16.0 * tpl_gap_scale, 2) if profile else 16
    h1_above = round(profile.get("h1", {}).get("before", heading_gaps[0][0]) * tpl_gap_scale, 2)
    h1_below = round(profile.get("h1", {}).get("after", heading_gaps[0][1]) * tpl_gap_scale, 2)
    h2_above = round(profile.get("h2", {}).get("before", heading_gaps[1][0]) * tpl_gap_scale, 2)
    h2_below = round(profile.get("h2", {}).get("after", heading_gaps[1][1]) * tpl_gap_scale, 2)
    h3_above = round(profile.get("h3", {}).get("before", heading_gaps[2][0]) * tpl_gap_scale, 2)
    h3_below = round(profile.get("h3", {}).get("after", heading_gaps[2][1]) * tpl_gap_scale, 2)
    full_typ = f"""
#set document(title: "{escape_typst_str(doc_title)}")

#set text(
  {text_format("body", body_fonts, "12pt", "regular", "black")},
  {text_edges}
  lang: "zh",
)
{unit_keep_rule}

#set par(
  justify: {justify},
  leading: {leading},
  spacing: {par_spacing},
  first-line-indent: (amount: {first_indent}, all: true),
)

#let tsEntry(label: none, body) = block(width: 100%, above: {ref_fmt.get("before",2)}pt, below: {ref_fmt.get("after",5)}pt, inset: (bottom: 2pt))[
  #set text({text_format("reference",body_fonts,"10.5pt","regular","black")})
  #set par(first-line-indent: 0pt, justify: false, leading: 0.75em, spacing: 0pt)
  #if label != none {{
    context grid(columns: (calc.max({ref_width}pt, measure(label).width + 4pt), 1fr), label, body)
  }} else {{
    set par(hanging-indent: {ref_width}pt)
    body
  }}
]
#let tsSource(body) = block(width: 100%, above: {source_style.get("before",5)}pt, below: {source_style.get("after",6)}pt)[
  #set par(first-line-indent: {source_style.get("indent",0)}pt, justify: false, leading: 0.8em)
  #align({source_align})[#text({text_format("source_note",body_fonts,"10pt","regular",source_color)})[#body]]
]

// Headings: authoritative stepped hierarchy (H1 > H2 > H3 > body paragraph) with strong Law of Proximity
#show heading.where(level: 1): it => {{
  set align({role_align("h1","left")})
  set text({text_format("h1", heading_fonts, "16pt", "bold", accent)})
  set par(first-line-indent: 0pt, justify: false, leading: 1.05em)
  block(above: {h1_above}pt, below: {h1_below}pt, sticky: true, width: 100%)[
    #if it.numbering != none {{ counter(heading).display(it.numbering) }}#it.body
  ]
}}

#show heading.where(level: 2): it => {{
  set align({role_align("h2","left")})
  set text({text_format("h2", heading_fonts, "14pt", "bold", accent)})
  set par(first-line-indent: 0pt, justify: false, leading: 1.05em)
  block(above: {h2_above}pt, below: {h2_below}pt, sticky: true, width: 100%)[
    #if it.numbering != none {{ counter(heading).display(it.numbering) }}#it.body
  ]
}}

#show heading.where(level: 3): it => {{
  set align({role_align("h3","left")})
  set text({text_format("h3", heading_fonts, "12.5pt", "bold", accent)})
  set par(first-line-indent: 0pt, justify: false, leading: 1.05em)
  block(above: {h3_above}pt, below: {h3_below}pt, sticky: true, width: 100%)[
    #if it.numbering != none {{ counter(heading).display(it.numbering) }}#it.body
  ]
}}

// Standard Three-Line Tables
#set table(
  stroke: none,
  fill: none,
  inset: (x: 5pt, y: {tbl_pad_y}pt),
)
#show figure.where(kind: table): it => {{
  set block(breakable: true)
  block(breakable: true, above: 10pt, below: 14pt, width: 100%)[#it]
}}
#show table: it => {{
  // Only split words which cannot fit even at the start of a fresh line.
  let widths = it.columns
  show table.cell: cell => {{
    show regex("[A-Za-z0-9]{{4,}}"): word => context {{
      let col = if type(widths) == array {{ widths.at(cell.x, default: auto) }} else {{ auto }}
      if type(col) == relative and measure(word).width > col.ratio * {usable_mm}mm + col.length - 12pt {{
        word.text.clusters().join("\\u{{200b}}")
      }} else {{ word }}
    }}
    cell
  }}
  it
}}
#show table: set text(size: 9.6pt, fill: black)
#show table: set par(first-line-indent: 0pt, leading: 0.82em, justify: false)
#show table.cell.where(y: 0): set text(font: {heading_fonts}, weight: "bold", fill: {accent})

// Figures & Captions (respect explicit widths, guard tall diagrams with 175mm max height)
#show figure.where(kind: image): it => {{
  set par(first-line-indent: 0pt, justify: false, leading: 0.9em)
  block(breakable: false, above: {fig_gap}pt, below: {fig_gap}pt, width: 100%)[
    #align(center)[#box(height: auto)[#it.body]]
    #if it.caption != none [
      #v(7pt)
      #align({role_align("figure_caption","center")})[#text({text_format("figure_caption",heading_fonts,"10.5pt","bold","black")})[#it.caption.body]]
    ]
  ]
}}
#show image: it => {{
  layout(size => {{
    let dims = measure(it)
    let max-w = size.width * 0.96
    let max-h = 175mm
    if dims.height > max-h {{
      let scale = max-h / dims.height
      box(width: calc.min(max-w, dims.width * scale), it)
    }} else if dims.width > max-w {{
      box(width: max-w, it)
    }} else {{
      it
    }}
  }})
}}

// Editorial Blockquotes (borderless warm paper tint, editorial quote typeface)
#show quote.where(block: true): it => {{
  set par(first-line-indent: 0pt, leading: 1.22em, justify: true)
  set text(font: {quote_fonts}, size: 11pt, fill: {quote_ink})
  block(
    above: 12pt,
    below: 12pt,
    width: 100%,
    fill: {quote_fill},
    radius: 3pt,
    inset: (x: 14pt, y: 9pt),
  )[#it.body]
}}

// Clean Code Blocks (keep short snippets <= 24 lines intact on one page; allow long scripts to break)
#show raw.where(block: true): it => {{
  set text(font: {code_fonts}, size: 8.6pt, fill: black)
  set par(first-line-indent: 0pt, leading: 0.78em, justify: false)
  let is-long = it.text.split("\\n").len() > 24
  block(
    breakable: is-long,
    above: 10pt,
    below: 14pt,
    width: 100%,
    fill: rgb("#FAFAFA"),
    stroke: (top: 0.75pt + rgb("#94A3B8"), bottom: 0.75pt + rgb("#94A3B8")),
    inset: (x: 9pt, y: 8pt),
  )[#it]
}}
#show raw.where(block: false): it => {{
  let s = it.text
  if s.len() >= 12 {{
    s = s.replace("/", "/\\u{{200b}}").replace("_", "_\\u{{200b}}").replace("#", "#\\u{{200b}}").replace("::", "::\\u{{200b}}")
    s = s.replace(regex("([a-z])([A-Z])"), m => m.captures.at(0) + "\\u{{200b}}" + m.captures.at(1))
  }}
  text(font: {code_fonts}, size: 10.0pt, fill: black)[#s]
}}

// Subtle styling for external / document hyperlinks without altering TOC internal links
#show link: it => {{
  if type(it.dest) == str {{
    text(fill: rgb("#1D4ED8"))[#underline(stroke: 0.45pt + rgb("#93C5FD"), offset: 2pt)[#it]]
  }} else {{
    it
  }}
}}

// Footnotes
#set footnote.entry(
  separator: line(length: 32%, stroke: 0.5pt + black),
  indent: 0pt,
  gap: 0.55em,
)
#show footnote.entry: set text(size: 9pt, fill: black)
#show footnote.entry: set par(first-line-indent: 0pt, leading: 0.85em)

// Math Typography (STIX Two Math / New Computer Modern Math)
#show math.equation: set text(font: {math_fonts})
#show math.equation.where(block: true): it => {{
  block(above: 16pt, below: 16pt, width: 100%)[#align(center)[#it]]
}}

// Lists
#set list(indent: {first_indent if first_indent != "0pt" else "1.5em"}, body-indent: 0.5em, spacing: 1.3em)
#set enum(indent: {first_indent if first_indent != "0pt" else "1.5em"}, body-indent: 0.5em, spacing: 1.3em)

{body_flow}
"""

    source = tempfile.NamedTemporaryFile(dir=input_md.parent, prefix=".tmp_", suffix=".typ",
                                         mode="w", encoding="utf-8", delete=False)
    tmp_typ = Path(source.name)
    try:
        with source:
            source.write(full_typ)
        extra_fonts = discover_user_font_paths()
        typst_root = _resolve_typst_root(input_md.parent, full_typ)
        pdf_bytes = typst.compile(
            str(tmp_typ),
            root=str(typst_root),
            font_paths=extra_fonts if extra_fonts else None,
        )
        output_pdf.write_bytes(pdf_bytes)
    finally:
        if tmp_typ.exists():
            tmp_typ.unlink()

    print(
        f"[PDF] Built: {output_pdf} "
        f"(preset={eff_preset}, font_pack={eff_font_pack}, mode={eff_mode}, toc={use_toc}, cover={use_cover}, "
        f"numbering={use_numbering}, indent={first_indent}, theme={eff_theme}, highlight={use_highlight})"
    )



# ---------------------------------------------------------------------------
# Synced Word (.docx) Builder (Pandoc -> python-docx with dynamic TOC & Section Break)
# ---------------------------------------------------------------------------

def build_docx(
    input_md: Path,
    output_docx: Path,
    *,
    preset: str = "auto",
    mode: str = "auto",
    toc_opt: str = "auto",
    indent_opt: str = "auto",
    header_opt: str = "auto",
    theme: str = "auto",
    font_pack: str = "auto",
    callout_style: str = "auto",
    margin_tb: float = 28.0,
    margin_lr: float = 30.0,
    layout=None,
    citation_args=(),
    crossrefs=False,
    check_text=False,
    numbering_opt: str = "auto",
    cover_opt: str = "auto",
    highlight_opt: str = "auto",
):
    import word_layout
    from docx import Document
    from docx.enum.style import WD_STYLE_TYPE as T
    from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT as VA
    from docx.enum.table import WD_TABLE_ALIGNMENT
    from docx.enum.text import WD_ALIGN_PARAGRAPH as A
    from docx.enum.text import WD_LINE_SPACING as LS
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Mm, Pt, RGBColor
    from docx.text.paragraph import Paragraph

    md_text = input_md.read_text(encoding="utf-8")
    meta, md_no_fm = parse_frontmatter(md_text)
    doc_title = meta.get("title", "").strip() or input_md.stem
    first_h_m = re.search(r"^#\s+", md_no_fm, re.M)
    pre_h_md = md_no_fm[: first_h_m.start()] if first_h_m else ""
    has_abstract = bool(re.search(r"^\s*(?:\*\*)?摘[\s　]*要(?:\*\*)?[：:]", pre_h_md, re.M))
    heading_count = len(re.findall(r"^#{1,3}\s+", md_no_fm, re.M))

    opts = resolve_options(
        meta,
        has_abstract=has_abstract,
        heading_count=heading_count,
        doc_title=doc_title,
        preset_opt=preset,
        mode_opt=mode,
        toc_opt=toc_opt,
        indent_opt=indent_opt,
        header_opt=header_opt,
        theme_opt=theme,
        font_pack_opt=font_pack,
        callout_style_opt=callout_style,
        numbering_opt=numbering_opt, cover_opt=cover_opt, highlight_opt=highlight_opt,
    )
    eff_theme = str(opts["theme"])
    eff_font_pack = str(opts["font_pack"])
    eff_callout_style = str(opts["callout_style"])
    fp = FONT_PACKS[eff_font_pack]
    use_toc = bool(opts["toc"])
    use_header = bool(opts["header"])
    indent = str(opts["indent"]).lower()
    unit = indent[-2:]
    body_pt = (layout or {}).get("body", {}).get("pt", 12)
    indent_pt = float(indent[:-2]) * {"pt": 1, "em": body_pt, "mm": 72/25.4, "cm": 72/2.54, "in": 72}[unit]

    business = opts["preset"] in ("brief","decision")
    BLACK = "000000"
    ACCENT = "1E3A5F" if eff_theme == "slate" else BLACK
    if business and eff_theme!="black": ACCENT="135548" if opts["preset"]=="decision" else "173B61"
    GRAY_HDR = "333333"
    GRAY_RULE = "94A3B8"
    CODE_BG = "FAFAFA"
    CH_BODY = meta.get("body_font", "").strip() or (fp["docx_body_mac"] if sys.platform == "darwin" else fp["docx_body_win"])
    CH_HEAD = meta.get("heading_font", "").strip() or (fp["docx_head_mac"] if sys.platform == "darwin" else fp["docx_head_win"])

    def new_el(tag: str, **kw):
        el = OxmlElement("w:" + tag)
        for k, v in kw.items():
            el.set(qn("w:" + k), str(v))
        return el

    def set_font(target, size: float, ch=CH_BODY, en="Times New Roman", bold=False, italic=False, color=BLACK):
        target.font.name = en
        target.font.size = Pt(size)
        target.font.bold = bold
        target.font.italic = italic
        target.font.color.rgb = RGBColor.from_string(color)
        rpr = target.element.get_or_add_rPr()
        rfonts = rpr.rFonts
        if rfonts is None:
            rfonts = OxmlElement("w:rFonts")
            rpr.insert(0, rfonts)
        for k in list(rfonts.attrib):
            if "theme" in k.lower():
                del rfonts.attrib[k]
        for attr, val in (("ascii", en), ("hAnsi", en), ("cs", en), ("eastAsia", ch)):
            rfonts.set(qn(f"w:{attr}"), val)

    def make_rpr(size: float, ch=CH_BODY, en="Times New Roman", bold=False, color=BLACK):
        rpr = OxmlElement("w:rPr")
        rf = OxmlElement("w:rFonts")
        for attr, val in (("ascii", en), ("hAnsi", en), ("cs", en), ("eastAsia", ch)):
            rf.set(qn(f"w:{attr}"), val)
        rpr.append(rf)
        if bold:
            rpr.append(OxmlElement("w:b"))
        rpr.append(new_el("color", val=color))
        rpr.append(new_el("sz", val=str(int(size * 2))))
        rpr.append(new_el("szCs", val=str(int(size * 2))))
        return rpr

    def set_para_border(p, bottom=None, top=None, left=None, right=None):
        ppr = p._p.get_or_add_pPr()
        for old in ppr.xpath("./w:pBdr"):
            ppr.remove(old)
        if not any((top, bottom, left, right)):
            return
        pbdr = OxmlElement("w:pBdr")
        for side, spec in (("top", top), ("left", left), ("bottom", bottom), ("right", right)):
            if spec:
                pbdr.append(new_el(side, val=spec.get("val", "single"), sz=str(spec.get("sz", 4)),
                                   space=str(spec.get("space", 4)), color=spec.get("color", BLACK)))
        word_layout.insert_property(ppr, pbdr)

    def set_cell_borders(cell, top=None, bottom=None):
        tcpr = cell._tc.get_or_add_tcPr()
        for old in tcpr.xpath("./w:tcBorders"):
            tcpr.remove(old)
        bdr = OxmlElement("w:tcBorders")
        for side, spec in (("top", top), ("left", None), ("bottom", bottom), ("right", None)):
            if spec is None:
                bdr.append(new_el(side, val="none"))
            else:
                bdr.append(new_el(side, val="single", sz=str(spec["sz"]), space="0", color=spec["color"]))
        word_layout.insert_property(tcpr, bdr)

    def set_cell_margins(cell, top=75, bottom=75, left=85, right=85):
        tcpr = cell._tc.get_or_add_tcPr()
        for old in tcpr.xpath("./w:tcMar"):
            tcpr.remove(old)
        mar = OxmlElement("w:tcMar")
        for side, val in (("top", top), ("left", left), ("bottom", bottom), ("right", right)):
            mar.append(new_el(side, w=str(val), type="dxa"))
        word_layout.insert_property(tcpr, mar)

    def insert_para_before(anchor_p, text="", style=None):
        np = OxmlElement("w:p")
        anchor_p._p.addprevious(np)
        p = Paragraph(np, anchor_p._parent)
        if style:
            p.style = style
        if text:
            p.add_run(text)
        return p

    def set_section_pgnum(sec, fmt="decimal", start=1):
        sectPr = sec._sectPr
        for old in sectPr.xpath("./w:pgNumType"):
            sectPr.remove(old)
        sectPr.insert_element_before(new_el("pgNumType", fmt=fmt, start=str(start)),
                                     "w:cols", "w:titlePg", "w:docGrid")

    def add_page_field(p):
        for kind in ("begin", "instr", "separate", "val", "end"):
            r = OxmlElement("w:r")
            r.append(make_rpr(10.0, color=BLACK))
            if kind == "begin":
                # Word paginates PAGE automatically. Marking it dirty prompts even without a TOC.
                r.append(new_el("fldChar", fldCharType="begin"))
            elif kind == "instr":
                it = OxmlElement("w:instrText")
                it.set(qn("xml:space"), "preserve")
                it.text = " PAGE "
                r.append(it)
            elif kind == "separate":
                r.append(new_el("fldChar", fldCharType="separate"))
            elif kind == "val":
                t = OxmlElement("w:t")
                t.text = "1"
                r.append(t)
            else:
                r.append(new_el("fldChar", fldCharType="end"))
            p._p.append(r)

    pandoc_bin = find_pandoc()
    preprocessed_md = preprocess_admonitions_md(md_text, eff_callout_style)
    with tempfile.TemporaryDirectory() as folder:
        # Rasterize local .svg images to 300 DPI PNG for Word compatibility (Typst PDF keeps vector SVG).
        svg_dir = Path(folder) / "svg_png"
        def _svg_for_docx(m):
            alt_txt, raw_url = m.group(1), m.group(2)
            url_clean = raw_url.strip().strip("<>")
            if not url_clean.lower().endswith(".svg") or "://" in url_clean:
                return m.group(0)
            src_svg = (input_md.parent / url_clean).resolve()
            if not src_svg.is_file():
                return m.group(0)
            try:
                import pymupdf
                svg_dir.mkdir(exist_ok=True)
                out_png = svg_dir / f"{src_svg.stem}_{abs(hash(str(src_svg))) % 100000}.png"
                if not out_png.exists():
                    with pymupdf.open(str(src_svg)) as sdoc:
                        sdoc[0].get_pixmap(dpi=300, alpha=True).save(str(out_png))
                return f"![{alt_txt}]({out_png.as_posix()})"
            except Exception:
                return m.group(0)

        preprocessed_md = re.sub(r"!\[([^\]]*)\]\(([^)]+)\)", _svg_for_docx, preprocessed_md)
        prep_md_path = Path(folder) / "prep.md"
        prep_md_path.write_text(preprocessed_md, encoding="utf-8")
        raw_docx = Path(folder) / "raw.docx"
        subprocess.run(
            [
                pandoc_bin,
                str(prep_md_path),
                "--from=markdown+tex_math_dollars+footnotes+pipe_tables+implicit_figures+fenced_code_blocks+link_attributes",
                "--to=docx",
                *(["--lua-filter", str(Path(__file__).with_name("crossrefs.lua"))] if crossrefs else []),
                *citation_args,
                "--lua-filter", str(Path(__file__).with_name("references.lua")),
                f"--resource-path={input_md.parent}{os.pathsep}{svg_dir}",
                *([] if opts["highlight"] else ["--syntax-highlighting=none"]),
                "-o",
                str(raw_docx),
            ],
            check=True,
        )
        d = Document(raw_docx)
        # Pandoc may add a second table of contents from YAML toc: true.
        # Keep only the native field generated below.
        for item in d.element.body.xpath("./w:sdt"):
            if any((t.text or "").strip().startswith("TOC ") for t in item.iter(qn("w:instrText"))):
                d.element.body.remove(item)
        original = word_layout.inventory(d)
        if check_text:
            from content_check import track_text, check_tracked
            tracked = track_text(d)
        if not meta.get("title"):
            primary = [p for p in d.paragraphs if p.style.name == "Heading 1"]
            # Some Pandoc writers put bookmark nodes before the first paragraph.
            # Use the original Markdown to decide whether the H1 opens the draft.
            if (len(primary) == 1 and first_h_m and not pre_h_md.strip()
                    and not re.match(r"^\d+[\s　.]", primary[0].text)):
                primary[0].style = "Title"
                doc_title = primary[0].text or input_md.stem

    page = (layout or {}).get("page")
    printable_mm = page["width"] - page["left"] - page["right"] if page else 210.0 - 2 * margin_lr
    sec0 = d.sections[0]
    sec0.page_width = Mm(210)
    sec0.page_height = Mm(297)
    sec0.left_margin = sec0.right_margin = Mm(margin_lr)
    sec0.top_margin = sec0.bottom_margin = Mm(margin_tb)
    sec0.header_distance = Mm(15)
    sec0.footer_distance = Mm(15)
    sec0.different_first_page_header_footer = True

    def cfg_style(name, size, line_mult=1.5, fixed_line=None, before=0, after=0, ch=CH_BODY, en="Times New Roman", bold=False, color=BLACK):
        # Pandoc uses name "Caption", whereas python-docx looks up built-in "caption".
        # Resolve the existing id before add_style can create a second definition.
        u = d.styles[name] if name in d.styles else next(
            (st for st in d.styles if st.style_id == name.replace(" ", "") and st.type == T.PARAGRAPH), None)
        if u is None:
            u = d.styles.add_style(name, T.PARAGRAPH)
        if name == "Caption":
            u.name = "caption"
        set_font(u, size, ch=ch, en=en, bold=bold, color=color)
        pf = u.paragraph_format
        pf.space_before = Pt(before)
        pf.space_after = Pt(after)
        if fixed_line is not None:
            pf.line_spacing = Pt(fixed_line)
        elif line_mult is not None:
            pf.line_spacing_rule = LS.ONE_POINT_FIVE if abs(line_mult - 1.5) < 0.01 else LS.MULTIPLE
            pf.line_spacing = line_mult
        pf.widow_control = True
        for e in u.element.xpath("./w:pPr/w:pBdr"):
            e.getparent().remove(e)
        return u

    compact_notes = opts["preset"] in ("notes", "memo") or business or (opts["preset"]=="academic" and not layout)
    para_after_pt = 4 if indent_pt > 0 else 8
    for nm in ["Normal", "Body Text", "First Paragraph", "Compact"]:
        if nm in d.styles or nm in ("Normal", "Body Text", "First Paragraph"):
            u = cfg_style(nm, 12.0, line_mult=1.5, before=0, after=para_after_pt, color=BLACK)
            u.paragraph_format.alignment = A.JUSTIFY
            # Word inherits firstLineChars even when a child overrides firstLine
            # in twips, shifting titles, code and footers. Use twips throughout.
            u.paragraph_format.first_line_indent = Pt(indent_pt)
            for ind in u.element.xpath("./w:pPr/w:ind"):
                ind.attrib.pop(qn("w:firstLineChars"), None)
            if compact_notes:
                u.paragraph_format.line_spacing = Pt(22 if opts["preset"]=="academic" else 21)
                u.paragraph_format.line_spacing_rule = LS.AT_LEAST

    cfg_style("Title", 22, fixed_line=32, before=12, after=8, ch=CH_HEAD, bold=True, color=ACCENT)
    cfg_style("Subtitle", 14, fixed_line=22, before=0, after=20, ch=CH_BODY, color=BLACK)
    cfg_style("Heading 1", 16, fixed_line=26, before=16 if compact_notes else 28, after=7 if compact_notes else 14, ch=CH_HEAD, bold=True, color=ACCENT)
    cfg_style("Heading 2", 14, fixed_line=24, before=20, after=10, ch=CH_HEAD, bold=True, color=ACCENT)
    cfg_style("Heading 3", 12.5, fixed_line=22, before=15, after=7, ch=CH_HEAD, bold=True, color=ACCENT)
    cfg_style("Footnote Text", 9.0, fixed_line=14.0, before=1, after=2, ch=CH_BODY, color=BLACK)
    cfg_style("Caption", 10.5, fixed_line=16, before=12, after=6, ch=CH_HEAD, bold=True, color=ACCENT)
    cfg_style("Image Caption", 10.5, fixed_line=16, before=6, after=14, ch=CH_HEAD, bold=True, color=BLACK)
    cfg_style("Table item", 9.8, fixed_line=15.0, before=2, after=2, ch=CH_BODY, color=BLACK)
    cfg_style("Reference Heading", 12, fixed_line=19, before=9, after=4, ch=CH_HEAD, bold=True, color=BLACK)
    cfg_style("Ref Item", 10.5, fixed_line=17.5, before=0, after=3, ch=CH_BODY, color=BLACK)
    cfg_style("Center Heading Custom", 16, fixed_line=24, before=6, after=12, ch=CH_HEAD, bold=True, color=ACCENT)
    if "Source Code" in d.styles:
        en_code = meta.get("code_font", "").strip()
        if not en_code:
            m_cf = re.search(r'"([^"]+)"', fp.get("code", ""))
            en_code = m_cf.group(1) if m_cf else "Menlo"
        cfg_style("Source Code", 8.6, fixed_line=13.0, before=0, after=0, ch=CH_HEAD, en=en_code, color=BLACK)

    source_style=cfg_style("Source Attribution",10,line_mult=1.15,before=5,after=6,color=BLACK if eff_theme=="black" else "465666")
    source_style.paragraph_format.first_line_indent=Pt(0)
    source_style.paragraph_format.alignment=A.LEFT
    if business:
        for nm in ("Normal","Body Text","First Paragraph","Compact"):
            if nm in d.styles:
                pf=d.styles[nm].paragraph_format
                pf.line_spacing=Pt(19)
                pf.line_spacing_rule=LS.AT_LEAST
                pf.space_after=Pt(5)
                pf.alignment=A.LEFT
        cfg_style("Heading 1",14,fixed_line=22,before=12,after=5,ch=CH_HEAD,bold=True,color=ACCENT)
        cfg_style("Subtitle",11,fixed_line=17,after=8,ch=CH_BODY,color=GRAY_HDR)
    headings_for_toc: List[Tuple[int, str, str]] = []
    first_h1 = None
    bm_id = max([99] + [int(n.get(qn("w:id"))) for n in d.element.xpath("//w:bookmarkStart")]) + 1
    details = (layout or {}).get("word", {})
    for p, lvl, txt in word_layout.headings(d, opts["numbering"], details.get("numbering", [])):
        bm_name = f"_Toc_{bm_id}"
        ppr = p._p.find(qn("w:pPr"))
        b_start = new_el("bookmarkStart", id=str(bm_id), name=bm_name)
        b_end = new_el("bookmarkEnd", id=str(bm_id))
        if ppr is not None:
            ppr.addnext(b_start)
        else:
            p._p.insert(0, b_start)
        p._p.append(b_end)
        bm_id += 1
        headings_for_toc.append((lvl, txt, bm_name))
        if first_h1 is None:
            first_h1 = p

    def remove_prefix(p, pattern):
        # Only remove marker characters. Replacing Paragraph.text drops OMML,
        # bookmarks, hyperlinks and character formatting.
        nodes = p._p.xpath("./w:r/w:t")
        match = re.match(pattern, "".join(n.text or "" for n in nodes))
        if match:
            left = match.end()
            for n in nodes:
                text = n.text or ""
                n.text = text[left:]
                left -= len(text)
                if left <= 0:
                    break
        return match

    for p in list(d.paragraphs[:8]):
        txt = p.text.strip()
        if p.style.name in ("Title", "Subtitle", "Author", "Date"):
            p.alignment = A.LEFT if business else A.CENTER
            p.paragraph_format.first_line_indent = Pt(0)
            set_para_border(p)
        elif has_abstract and re.match(r"^摘[\s　]*要[：:]", txt):
            abs_h = insert_para_before(p, "摘　　要", style="Center Heading Custom")
            abs_h.alignment = A.CENTER
            abs_h.paragraph_format.first_line_indent = Pt(0)
            remove_prefix(p, r"^\s*摘[\s　]*要[：:]\s*")
            p.style = "Normal"
            p.alignment = A.JUSTIFY
            p.paragraph_format.first_line_indent = Pt(indent_pt)
        elif has_abstract and txt.startswith("关键词"):
            p.style = "Normal"
            p.alignment = A.JUSTIFY
            p.paragraph_format.first_line_indent = Pt(0)

    # Native dynamic Word TOC field (TOC \o "1-3" \h \z \u) + PAGEREF + Dual Section Break!
    if (use_toc or has_abstract) and first_h1 is not None:
        if use_toc:
            for lvl, sz, ind, bld, bef, aft in (
                (1, 11.5, 0, True, 9, 3),
                (2, 11.0, 14, False, 4, 2),
                (3, 10.5, 28, False, 2, 1),
            ):
                u_toc = cfg_style(f"TOC {lvl}", sz, fixed_line=22, before=bef, after=aft,
                                  ch=CH_HEAD if bld else CH_BODY, bold=bld, color=BLACK)
                u_toc.paragraph_format.left_indent = Pt(ind)
                u_toc.paragraph_format.first_line_indent = Pt(0)
            toc_t = insert_para_before(first_h1, "目　　录", style="Center Heading Custom")
            toc_t.alignment = A.CENTER
            toc_t.paragraph_format.page_break_before = has_abstract
            toc_t.paragraph_format.first_line_indent = Pt(0)

            p_open = insert_para_before(first_h1, "", style="Normal")
            p_open.paragraph_format.first_line_indent = Pt(0)
            p_open.paragraph_format.line_spacing = Pt(4)
            for tag_k in ("begin", "instr", "separate"):
                rr = OxmlElement("w:r")
                if tag_k == "begin":
                    fb = new_el("fldChar", fldCharType="begin")
                    fb.set(qn("w:dirty"), "true")
                    rr.append(fb)
                elif tag_k == "instr":
                    ins = OxmlElement("w:instrText")
                    ins.set(qn("xml:space"), "preserve")
                    ins.text = r' TOC \o "1-3" \h \z \u '
                    rr.append(ins)
                else:
                    rr.append(new_el("fldChar", fldCharType="separate"))
                p_open._p.append(rr)

            tab_twips = str(int(Mm(printable_mm).twips))
            for lvl, title_text, bm_name in headings_for_toc:
                tp = insert_para_before(first_h1, "", style=f"TOC {lvl}")
                tp.paragraph_format.first_line_indent = Pt(0)
                ppr = tp._p.get_or_add_pPr()
                tabs = OxmlElement("w:tabs")
                tabs.append(new_el("tab", val="right", leader="dot", pos=tab_twips))
                word_layout.insert_property(ppr, tabs)
                hl = new_el("hyperlink", anchor=bm_name, history="1")
                sz = 11.5 if lvl == 1 else (11.0 if lvl == 2 else 10.5)
                ch = CH_HEAD if lvl == 1 else CH_BODY
                bld = (lvl == 1)

                r_txt = OxmlElement("w:r")
                r_txt.append(make_rpr(sz, ch=ch, bold=bld, color=BLACK))
                t_el = OxmlElement("w:t")
                t_el.text = title_text
                r_txt.append(t_el)
                hl.append(r_txt)

                r_tab = OxmlElement("w:r")
                r_tab.append(make_rpr(sz, ch=ch, color=GRAY_HDR))
                r_tab.append(OxmlElement("w:tab"))
                hl.append(r_tab)
                tp._p.append(hl)

                # Native PAGEREF fields are resolved by the Word layout engine.
                # Typst and Word can have different page breaks.
                pg_str = ""
                for fk in ("begin", "instr", "separate", "val", "end"):
                    rr = OxmlElement("w:r")
                    rr.append(make_rpr(sz, ch=CH_BODY, bold=bld, color=BLACK))
                    if fk == "begin":
                        rr.append(new_el("fldChar", fldCharType="begin", dirty="true"))
                    elif fk == "instr":
                        ins = OxmlElement("w:instrText")
                        ins.set(qn("xml:space"), "preserve")
                        ins.text = f" PAGEREF {bm_name} \\h "
                        rr.append(ins)
                    elif fk == "separate":
                        rr.append(new_el("fldChar", fldCharType="separate"))
                    elif fk == "val":
                        tv = OxmlElement("w:t")
                        tv.text = pg_str
                        rr.append(tv)
                    else:
                        rr.append(new_el("fldChar", fldCharType="end"))
                    tp._p.append(rr)

            p_close = insert_para_before(first_h1, "", style="Normal")
            p_close.paragraph_format.first_line_indent = Pt(0)
            p_close.paragraph_format.line_spacing = Pt(4)
            r_end = OxmlElement("w:r")
            r_end.append(new_el("fldChar", fldCharType="end"))
            p_close._p.append(r_end)

        # Next-Page Section Break: Front matter = upperRoman, Main Body = decimal restart at 1
        sec_brk_p = insert_para_before(first_h1, "", style="Normal")
        sec_brk_p.paragraph_format.first_line_indent = Pt(0)
        sec_brk_p.paragraph_format.line_spacing = Pt(2)
        ppr = sec_brk_p._p.get_or_add_pPr()
        sectPr0 = OxmlElement("w:sectPr")
        sectPr0.append(new_el("pgSz", w=str(int(Mm(210).twips)), h=str(int(Mm(297).twips))))
        sectPr0.append(new_el(
            "pgMar",
            top=str(int(Mm(margin_tb).twips)),
            bottom=str(int(Mm(margin_tb).twips)),
            left=str(int(Mm(margin_lr).twips)),
            right=str(int(Mm(margin_lr).twips)),
            header=str(int(Mm(15).twips)),
            footer=str(int(Mm(15).twips)),
            gutter="0",
        ))
        sectPr0.append(new_el("pgNumType", fmt="upperRoman", start="1"))
        sectPr0.append(OxmlElement("w:titlePg"))
        ppr.append(sectPr0)
        set_section_pgnum(sec0, fmt="decimal", start=1)
        sec0.different_first_page_header_footer = False

    def callout_prefix(kind):
        label = ADMONITION_META[kind][0]
        if eff_callout_style=="lead":
            return ""
        return f"{label}：" if eff_callout_style == "leftbar" else f"{label}　"

    # Style body paragraphs
    target_img_emu = int(Mm(printable_mm * 0.96))
    max_img_h_emu = int(Mm(min(175.0, page["height"]-page["top"]-page["bottom"]-15) if page else 175.0))
    for p in list(d.paragraphs):
        txt = p.text.strip()
        sn = p.style.name
        pf = p.paragraph_format
        if txt == "CNDOCPAGEBREAKTOKEN":
            p.text = ""
            pf.first_line_indent = Pt(0)
            pf.space_before = Pt(0)
            pf.space_after = Pt(0)
            pf.line_spacing = Pt(1)
            r_br = OxmlElement("w:r")
            r_br.append(new_el("br", type="page"))
            p._p.append(r_br)
            continue
        adm_m = remove_prefix(p, r"^\s*ADMONITIONTAG(NOTE|TIP|IMPORTANT|WARNING|CAUTION)\s*")
        if adm_m:
            kind = adm_m.group(1)
            label, _, _, hex_col, fill_hex = ADMONITION_META.get(
                kind, ("注", "", "", "475569", "F8FAFC")
            )
            p.style = "Normal"
            p.alignment = A.JUSTIFY
            pf.first_line_indent = Pt(0)
            pf.left_indent = Pt(10)
            pf.right_indent = Pt(8)
            pf.space_before = Pt(9)
            pf.space_after = Pt(9)
            ppr_a = p._p.get_or_add_pPr()
            if eff_callout_style=="lead":
                pf.left_indent=pf.right_indent=Pt(0)
                p.alignment=A.LEFT
                continue
            if eff_callout_style == "leftbar":
                word_layout.insert_property(ppr_a, new_el("shd", val="clear", color="auto", fill=fill_hex))
                set_para_border(p, left={"sz": 20, "space": 10, "color": hex_col})
            elif eff_callout_style == "frame":
                pf.left_indent = Pt(12)
                pf.right_indent = Pt(12)
                word_layout.insert_property(ppr_a, new_el("shd", val="clear", color="auto", fill="FFFFFF"))
                b_spec = {"sz": 6, "space": 8, "color": hex_col}
                set_para_border(p, top=b_spec, bottom=b_spec, left=b_spec, right=b_spec)
            elif eff_callout_style == "rule":
                pf.left_indent = Pt(4)
                pf.right_indent = Pt(4)
                set_para_border(
                    p,
                    top={"sz": 8, "space": 6, "color": hex_col},
                    bottom={"sz": 6, "space": 6, "color": hex_col},
                )
            elif eff_callout_style == "hanging":
                pf.left_indent = Pt(34)
                pf.first_line_indent = Pt(-24)
                pf.right_indent = Pt(8)
                word_layout.insert_property(ppr_a, new_el("shd", val="clear", color="auto", fill=fill_hex))
                set_para_border(p)
            else:
                # surface (default): borderless soft tinted paper
                word_layout.insert_property(ppr_a, new_el("shd", val="clear", color="auto", fill=fill_hex))
                set_para_border(p)
            r_lbl = p.add_run(callout_prefix(kind))
            set_font(r_lbl, 11.0, ch=CH_HEAD, bold=True, color=hex_col)
            p._p.insert(1 if p._p.pPr is not None else 0, r_lbl._r)
            for run in p.runs:
                if run._r is not r_lbl._r:
                    set_font(run, 11.0, ch=CH_BODY, color="1F2937",
                             bold=run.bold, italic=run.italic)
            continue
        if sn == "Heading 1":
            pf.keep_with_next = True
            pf.first_line_indent = Pt(0)
            set_para_border(p)
            if txt == "附录":
                pf.page_break_before = True
            continue
        if sn in ("Heading 2", "Heading 3"):
            pf.keep_with_next = True
            pf.first_line_indent = Pt(0)
            continue
        if crossrefs and p._p.xpath('./w:bookmarkStart[contains(@w:name,"CnRefeq")]'):
            p.alignment = A.RIGHT
            pf.first_line_indent = Pt(0)
            pf.space_before = Pt(0)
            continue
        if p._p.xpath("./m:oMathPara"):
            if crossrefs and p._p.xpath('following-sibling::*[1]/w:bookmarkStart[contains(@w:name,"CnRefeq")]'):
                pf.keep_with_next = True
            p.alignment = A.CENTER
            pf.first_line_indent = Pt(0)
            pf.space_before = Pt(6)
            pf.space_after = Pt(8)
            continue
        if p._p.xpath(".//w:drawing"):
            p.alignment = A.CENTER
            pf.first_line_indent = Pt(0)
            pf.keep_with_next = True
            for extent in p._p.xpath(".//wp:extent"):
                cx, cy = int(extent.get("cx", "0")), int(extent.get("cy", "0"))
                if cx > 0 and cy > 0:
                    scale = min(target_img_emu / cx, max_img_h_emu / cy, 1.0)
                    new_cx, new_cy = int(cx * scale), int(cy * scale)
                    extent.set("cx", str(new_cx))
                    extent.set("cy", str(new_cy))
                    for aext in extent.getparent().xpath(".//a:xfrm/a:ext"):
                        aext.set("cx", str(new_cx))
                        aext.set("cy", str(new_cy))
            continue
        if p._p.xpath('./w:pPr/w:pStyle[@w:val="SourceCode"]'):
            sn = "Source Code"
        if sn in ("Normal","Body Text","First Paragraph","Compact") and not p._p.xpath('./w:pPr/w:numPr | ./w:r[1]/w:rPr/w:rStyle[@w:val="VerbatimChar"]') and re.match(
            r"^(?:数据来源|资料来源|图片来源|图源|资料出处|来源|出处|示例说明|注|表注|图注|sources?|note)(?:[：:]|[　 \t])", txt, re.I
        ):
            p.style="Source Attribution"
            previous=p._p.getprevious()
            if previous is not None and previous.tag==qn("w:p"):
                lead = Paragraph(previous, p._parent)
                if lead.style.name in ("Image Caption", "Caption") or previous.xpath(".//w:drawing"):
                    lead.paragraph_format.keep_with_next = True
            if previous is not None and previous.tag == qn("w:tbl"):
                for tail in previous.xpath("./w:tr[last()]/w:tc/w:p[last()]"):
                    Paragraph(tail, p._parent).paragraph_format.keep_with_next = True
            pf.first_line_indent = None
            p.alignment = None
            continue
        previous = p._p.getprevious()
        translated_figure = (
            previous is not None
            and re.match(r"^Fig(?:ure)?[.]?\s*\d+\s", txt, re.I)
            and previous.xpath('./w:pPr/w:pStyle[@w:val="ImageCaption"]')
        )
        if (
            sn == "Image Caption"
            or translated_figure
            or (
                previous is not None
                and previous.find(".//" + qn("w:drawing")) is not None
                and re.match(r"^(?:图\s*\d+|Figure\s+\d+)", txt)
            )
        ):
            if translated_figure:
                Paragraph(previous, p._parent).paragraph_format.keep_with_next = True
            p.style = "Image Caption"
            pf.keep_together = True
            p.alignment = A.CENTER
            pf.first_line_indent = Pt(0)
            continue
        nxt = p._p.getnext()
        bilingual_table = (nxt is not None and nxt.tag==qn("w:p") and nxt.getnext() is not None
            and nxt.getnext().tag==qn("w:tbl") and re.match(r"^Table\s+\d+\s","".join(nxt.xpath(".//w:t/text()"))))
        if nxt is not None and (nxt.tag.endswith("}tbl") or bilingual_table) and re.match(r"^(?:表\s*(?:[A-Z]\.)?\d+|Table\s+\d+)", txt):
            p.style = "Caption"
            pf.keep_together=True
            p.alignment = A.CENTER
            pf.first_line_indent = Pt(0)
            pf.keep_with_next = True
            continue
        if sn == "Source Code":
            pf.first_line_indent = Pt(0)
            pf.alignment = A.LEFT
            pf.keep_together = len(txt.splitlines()) <= 24
            ppr = p._p.get_or_add_pPr()
            word_layout.insert_property(ppr, new_el("shd", val="clear", color="auto", fill=CODE_BG))
            set_para_border(p, top={"sz": 6, "space": 4, "color": GRAY_RULE}, bottom={"sz": 6, "space": 4, "color": GRAY_RULE})
            continue
        if p._p.xpath("./w:pPr/w:numPr"):
            pf.first_line_indent = Pt(0)

    # Auto-proportioned Three-Line Tables in Word
    for tbl in d.tables:
        tbl.style = None
        tbl.autofit = False
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        ncols = len(tbl.columns)
        nrows = len(tbl.rows)
        col_scores = []
        for c in range(ncols):
            lens = sorted(_visual_len(tbl.rows[r].cells[c].text) for r in range(nrows))
            p85 = lens[min(len(lens) - 1, int(len(lens) * 0.85))] if lens else 8
            col_scores.append(max(6.0, p85 ** 0.78))
        tot = sum(col_scores) or 1.0
        widths = [printable_mm * s / tot for s in col_scores]
        for column,width in zip(tbl.columns,widths):
            column.width=Mm(width)
        tblpr = tbl._tbl.tblPr
        for old in tblpr.xpath("./w:tblBorders"):
            tblpr.remove(old)
        tb = OxmlElement("w:tblBorders")
        for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
            tb.append(new_el(side, val="none"))
        word_layout.insert_property(tblpr, tb)
        for i, row in enumerate(tbl.rows):
            trpr = row._tr.get_or_add_trPr()
            trpr.append(OxmlElement("w:cantSplit"))
            if i == 0:
                trpr.append(OxmlElement("w:tblHeader"))
            for j, cell in enumerate(row.cells):
                cell.width = Mm(widths[j])
                cell.vertical_alignment = VA.CENTER
                if details.get("cell",{}).get("pt",11)<=9:
                    set_cell_margins(cell,top=42,bottom=42)
                else:
                    set_cell_margins(cell)
                if business and i==0 and not layout:
                    word_layout.insert_property(cell._tc.get_or_add_tcPr(),new_el("shd",fill=ACCENT,val="clear"))
                top_b = {"sz": 12, "color": ACCENT} if i == 0 else None
                bot_b = {"sz": 6, "color": ACCENT} if i == 0 else ({"sz": 12, "color": ACCENT} if i == nrows - 1 else None)
                set_cell_borders(cell, top=top_b, bottom=bot_b)
                for p in cell.paragraphs:
                    p.style = "Table item"
                    if nrows < 9 and i+1 < nrows:
                        p.paragraph_format.keep_with_next = True
                    p.paragraph_format.first_line_indent = Pt(0)
                    for r in p.runs:
                        set_font(r, 9.8, ch=CH_HEAD if i == 0 else CH_BODY,
                                 bold=(i == 0 or bool(r.bold)), color=("FFFFFF" if business and not layout else ACCENT) if i == 0 else BLACK)

    if opts["cover"]:
        word_layout.cover(d, doc_title, meta.get("org") or meta.get("organization") or meta.get("course"))
    word_layout.modern_word_layout(d)
    if use_toc and first_h1 is not None:
        word_layout.refresh_on_open(d)
    sec0 = d.sections[-1]
    sec0.header.is_linked_to_previous = False
    sec0.footer.is_linked_to_previous = False
    set_section_pgnum(sec0, fmt="decimal", start=1)
    if len(d.sections) > 1:
        sec0.different_first_page_header_footer = False
    if use_header:
        hp = sec0.header.paragraphs[0]
        hp.alignment = A.CENTER
        hp.paragraph_format.first_line_indent = Pt(0)
        set_para_border(hp, bottom={"sz": 4, "space": 3, "color": ACCENT})
        hr = hp.add_run(doc_title)
        set_font(hr, 9.5, ch=CH_BODY, color=GRAY_HDR)

    for section in list(d.sections)[int(bool(opts["cover"])):]:
        section.footer.is_linked_to_previous = False
        footers = [section.footer]
        if section.different_first_page_header_footer:
            section.first_page_footer.is_linked_to_previous = False
            footers.append(section.first_page_footer)
        for footer in footers:
            fp = footer.paragraphs[0]
            fp.alignment = A.CENTER
            fp.paragraph_format.first_line_indent = Pt(0)
            add_page_field(fp)

    for el in d.element.xpath("//w:footnotePr/w:numRestart"):
        el.set(qn("w:val"), "continuous")

    for margins in d.element.xpath("//w:sectPr/w:pgMar"):
        if qn("w:gutter") not in margins.attrib:
            margins.set(qn("w:gutter"), "0")
    d.core_properties.title = doc_title
    if layout:
        from layout_template import apply_word
        apply_word(d, layout, page)
    if details:
        from word_template import apply_details
        apply_details(d,details,opts["cover"])
        if layout.get("_section_starts"):
            from word_template import map_sections
            map_sections(d, details, layout["_section_starts"])
    from reference_layout import format_references
    format_references(d,layout)
    # Bind number + short unit / date spaces with NBSP in Word prose/tables (including cross-run boundaries)
    _unit_pat = (
        r"(?:m|cm|mm|km|kg|g|ms|s|min|h|Hz|kHz|MHz|GHz|KB|MB|GB|TB|px|pt|%|‰|"
        r"米|厘米|毫米|千米|公里|克|千克|秒|分|时|天|年|月|日|倍|人|个|次|元)(?![A-Za-z0-9])"
    )
    _nbsp_unit_re = re.compile(r"(\d+(?:\.\d+)?) (?=" + _unit_pat + r")")
    _unit_head_re = re.compile(r"^" + _unit_pat)
    _sp_unit_head_re = re.compile(r"^ (?=" + _unit_pat + r")")
    for p in list(d.paragraphs) + [
        cp for tbl in d.tables for row in tbl.rows for cell in row.cells for cp in cell.paragraphs
    ]:
        if p.style and p.style.name == "Source Code":
            continue
        runs = p.runs
        for r in runs:
            if r.text and " " in r.text:
                updated = _nbsp_unit_re.sub("\\1\u00A0", r.text)
                if updated != r.text:
                    r.text = updated
        for idx_r in range(len(runs) - 1):
            t1, t2 = runs[idx_r].text or "", runs[idx_r + 1].text or ""
            if t1.endswith(" ") and re.search(r"\d $", t1) and _unit_head_re.match(t2):
                runs[idx_r].text = t1[:-1] + "\u00A0"
            elif re.search(r"\d$", t1) and _sp_unit_head_re.match(t2):
                runs[idx_r + 1].text = "\u00A0" + t2[1:]
            elif (
                idx_r + 2 < len(runs)
                and re.search(r"\d$", t1)
                and t2 == " "
                and _unit_head_re.match(runs[idx_r + 2].text or "")
            ):
                runs[idx_r + 1].text = "\u00A0"
    if check_text:
        check_tracked(d, tracked, callout_prefix)
    result = word_layout.inventory(d)
    changed = [key for key in original if result[key] != original[key]]
    if changed:
        raise ValueError("Word 排版前后内容不一致，已取消写入 " + ", ".join(changed))
    d.save(output_docx)
    print(f"[DOCX] Built: {output_docx}")


# ---------------------------------------------------------------------------
# CLI Entrypoint
# ---------------------------------------------------------------------------

def main():
    ap = argparse.ArgumentParser(description="通用中文/双语规范文档排版引擎（Markdown → PDF + DOCX）")
    ap.add_argument("input", nargs="?", help="输入 Markdown 文件路径")
    ap.add_argument("-o", "--output", help="输出文件路径（不含扩展名或含 .pdf/.docx；默认同目录同名）")
    ap.add_argument("--format", choices=("pdf", "docx", "both"), default="both", help="导出格式（默认 both）")
    ap.add_argument("--preset", choices=("auto", *PRESETS), default="auto",
                    help="文档类别预设（academic 论文 / tech 技术方案 / notes 课程讲义 / exam 试卷 / memo 备忘 / brief 商务简报 / decision 审批简报）")
    ap.add_argument("--mode", choices=("auto", "doc", "academic"), default="auto",
                    help="文档模式：auto（有摘要自动启用论文模式，否则通用文档）、doc、academic")
    ap.add_argument("--toc", choices=("auto", "on", "off"), default="auto", help="是否生成可点击目录（默认 auto）")
    ap.add_argument("--cover", choices=("auto", "on", "off"), default="auto", help="是否生成独立封面页（默认 off，支持 YAML cover: true）")
    ap.add_argument("--numbering", choices=("auto", "on", "off"), default="auto", help="是否自动生成多级章节编号（默认 off，支持 YAML numbering: true）")
    ap.add_argument("--highlight", choices=("auto", "on", "off"), default="auto", help="代码块语法高亮（默认 slate 开启、black 关闭）")
    ap.add_argument("--indent", default="auto", help="段落首行缩进：auto（默认中文 2em，商务简报 0pt）、2em、0pt/off")
    ap.add_argument("--header", choices=("auto", "on", "off"), default="auto", help="是否显示页眉（默认 auto）")
    ap.add_argument("--theme", choices=("auto", "black", "slate"), default="auto", help="配色主题：auto、black（纯黑经典）或 slate（深灰蓝科技）")
    ap.add_argument("--font-pack", choices=("auto", "classic", "editorial", "modern", "book", "wenkai"), default="auto",
                    help="字体方案：auto（随预设）、classic（经典国标）、editorial（思源宋+思源黑）、modern（全思源黑）、book（典雅全衬线）、wenkai（霞鹜文楷笔记）")
    ap.add_argument("--callout-style", choices=("auto", *CALLOUT_STYLES), default="auto",
                    help="提示块样式：auto 按文体选择、plain、lead、surface、hanging、rule、frame、leftbar")
    ap.add_argument("--margin-tb", type=float, default=28.0, help="上下页边距 mm（默认 28）")
    ap.add_argument("--margin-lr", type=float, default=30.0, help="左右页边距 mm（默认 30）")
    ap.add_argument("--bibliography", type=Path, help="使用本地 BibTeX、BibLaTeX 或 CSL JSON 文献库解析 [@key]")
    ap.add_argument("--citation-style", choices=("numeric","author-date"), help="顺序编码，或 Pandoc 默认著者年份制。院系指定格式用 --csl")
    ap.add_argument("--csl", type=Path, help="与 --bibliography 一起使用的本地 CSL 引用样式")
    ap.add_argument("--template", type=Path, help="提取并应用版式（.docx/.dotx/文本型 .pdf/.json/@名称）")
    ap.add_argument("--style-map",type=Path,help="Word 角色与段落样式名的 JSON 映射")
    ap.add_argument("--save-layout", metavar="@NAME",help="将 --template 提取的版式另存为 @名称 或 JSON 文件")
    ap.add_argument("--list-templates",action="store_true",help="列出本地版式库")
    ap.add_argument("--preview",type=Path,metavar="FILE.png",help="默认预览首页，不写正式文档")
    ap.add_argument("--compare", help="搭配 --preview，逗号分隔 2 至 5 个字体方案或模板路径")
    ap.add_argument("--preview-page", type=int, default=1, help="预览指定物理页")
    verify = ap.add_mutually_exclusive_group()
    verify.add_argument("--verify-pdf", type=Path, help="仅核对已有 Typst PDF 与同参数原稿重建结果")
    verify.add_argument("--verify-docx", type=Path, help="仅核对现有 DOCX 与同参数原稿重建结果")
    ap.add_argument("--balance", action="store_true", help="对 PDF 试排并按检查结果选择分页（模板模式下仅做有界段距与表边距微调）")
    ap.add_argument("--target-pages", type=int, default=None, help="搭配 --balance 指定目标页数上限")
    ap.add_argument("--crossrefs", action="store_true", help="解析公式、表格、图片标签和文内引用")
    ap.add_argument("--section-start", action="append", help="Word 下一节首段完整文字，按顺序重复指定")
    ap.add_argument("--inspect-template",action="store_true",help="不生成文档，只查看或保存识别结果")
    ap.add_argument("--deep-template", action="store_true", help="从 Word 范文提取封面、页眉页脚、表格和标题编号样式")
    ap.add_argument("--refresh-toc", action="store_true", help="用 LibreOffice 实际分页回填 Word 目录")
    ap.add_argument(
        "--pdf-engine",
        choices=("typst", "libreoffice", "word"),
        default="typst",
        help="默认 Typst，可用 LibreOffice 或 macOS Microsoft Word",
    )
    ap.add_argument("--no-config", action="store_true", help="忽略项目级 .typeset.yaml 与用户全局配置")
    args = ap.parse_args()
    from layout_template import library, reference, extract, save_layout

    if args.list_templates:
        print(library())
        for path in sorted(library().glob("*.json")):
            print("@" + path.stem)
        return
    if args.inspect_template:
        if not args.template or args.input or args.output or args.section_start:
            ap.error("单独使用 --inspect-template --template 范文")
        try:
            profile = extract(
                reference(args.template),
                deep=args.deep_template,
                quiet=True,
                style_map=json.loads(args.style_map.read_text(encoding="utf-8-sig"))
                if args.style_map
                else None,
            )
            print(json.dumps(profile, ensure_ascii=False, indent=2))
            if args.save_layout:
                save_layout(args.save_layout, profile, quiet=True)
        except (ValueError, OSError, KeyError, BadZipFile, ParseError) as exc:
            ap.error(str(exc))
        return
    if args.section_start and (
        not args.template
        or not args.deep_template
        or (args.format != "docx" and args.pdf_engine == "typst")
    ):
        ap.error("--section-start 需要 --deep-template 及 Word 输出或 Word 排版引擎")
    if not args.input:
        ap.error("请指定 Markdown 原稿")
    if args.style_map and not args.template:
        ap.error("--style-map 需要 --template")
    if args.save_layout and not args.template:
        ap.error("保存版式需要 --template")
    if args.preview and (args.preview.suffix.lower()!=".png" or args.format=="docx"):
        ap.error("--preview 需要 PNG 路径及 PDF 输出模式")

    checking = args.verify_docx or args.verify_pdf
    if checking and (args.output or args.preview or args.save_layout or args.refresh_toc or (args.balance and args.verify_docx) or args.pdf_engine != "typst"):
        ap.error("仅核对成品，不接受输出选项")
    if checking and not checking.is_file():
        ap.error("找不到待核对的成品")
    if args.deep_template and not args.template:
        ap.error("--deep-template 需要提供 --template")
    if args.balance and args.format == "docx":
        ap.error("--balance 需要 PDF 输出（--format pdf 或 both）以检查实际分页")
    if args.target_pages is not None and (args.target_pages < 1 or not args.balance):
        ap.error("--target-pages 需要正整数并搭配 --balance 使用")
    if args.pdf_engine == "word" and (args.format == "docx" or args.refresh_toc):
        ap.error("Word 原生导出要求 PDF 输出，且不与 LibreOffice 刷新混用")
    if args.preview_page < 1 or (args.preview_page != 1 and not args.preview):
        ap.error("--preview-page 需要 --preview 和正数页码")
    if args.compare is not None:
        variants = [x.strip() for x in args.compare.split(",")]
        if (not args.preview or args.pdf_engine != "typst" or args.balance or args.preview.exists()
                or not 2 <= len(variants) <= 5 or len(set(variants)) != len(variants)
                or args.template or not all(variants)):
            ap.error("--compare 需要 2 至 5 个不同的字体方案或模板，搭配 Typst 和新 --preview 路径，不与 --balance、--template 混用")
    in_md = Path(args.input).resolve()
    if not in_md.is_file():
        raise SystemExit(f"输入文件不存在: {in_md}")

    if args.preview and (args.preview.resolve() == in_md or args.preview.is_symlink()):
        ap.error("请使用独立的预览文件路径")
    if args.output:
        out_base = Path(args.output).expanduser().absolute()
        if out_base.suffix.lower() in (".pdf", ".docx"):
            out_base = out_base.with_suffix("")
        out_pdf = Path(str(out_base) + ".pdf")
        out_docx = Path(str(out_base) + ".docx")
    else:
        out_pdf = in_md.with_suffix(".pdf")
        out_docx = in_md.with_suffix(".docx")

    if in_md in (out_docx.resolve(),out_pdf.resolve()):
        ap.error("输出路径与输入文件冲突")
    layout = None
    if args.template:
        try:
            ref = reference(args.template).resolve()
            if not checking and ref in (out_pdf.resolve(),out_docx.resolve()):
                ap.error("参考模板与输出文件不能重名，请指定另一个 -o")
            if not ref.is_file():
                ap.error(f"找不到参考模板 {ref}")
            layout = extract(ref, deep=args.deep_template, style_map=json.loads(args.style_map.read_text(encoding="utf-8-sig")) if args.style_map else None)
            page = dict(width=210, height=297, left=args.margin_lr, right=args.margin_lr,
                        top=args.margin_tb, bottom=args.margin_tb)
            page.update(layout["page"])
            if page["width"]-page["left"]-page["right"]<40 or page["height"]-page["top"]-page["bottom"]<40:
                ap.error("模板可用版心小于 40 mm")
            if args.save_layout:
                save_layout(args.save_layout, layout)
            layout["page"] = page
            if args.section_start:
                if len(layout.get("word",{}).get("sections",[]))!=len(args.section_start)+1:
                    ap.error("分节标记数量须等于模板节数减一")
                layout["_section_starts"]=args.section_start
        except (ValueError, OSError, BadZipFile, KeyError, ParseError) as e:
            ap.error(f"无法使用模板 {e}")
    citation_args = []
    raw = in_md.read_text(encoding="utf-8")
    meta_early, _ = parse_frontmatter(raw)
    explicit_indent=args.indent!="auto"
    if not args.no_config:
        cfg = load_typeset_config(in_md.parent, section="doc")
        for attr, cfg_key in (
            ("preset", "preset"),
            ("mode", "mode"),
            ("theme", "theme"),
            ("font_pack", "font_pack"),
            ("callout_style", "callout_style"),
            ("indent", "indent"),
            ("toc", "toc"),
            ("cover", "cover"),
            ("numbering", "numbering"),
            ("highlight", "highlight"),
            ("header", "header"),
        ):
            if getattr(args, attr) == "auto" and cfg_key not in meta_early and cfg_key in cfg:
                val = cfg[cfg_key]
                if attr in ("toc", "cover", "numbering", "highlight", "header"):
                    b = bool_opt(val)
                    if b is not None:
                        setattr(args, attr, "on" if b else "off")
                else:
                    setattr(args, attr, val)
    if layout and explicit_indent and "body" in layout:
        layout["body"].pop("indent",None)
    if layout and layout.get("word"):
        meta, body = parse_frontmatter(raw)
        for key in ("header","cover","numbering"):
            if key=="cover" and args.section_start:
                # Manual section boundaries replace the automatically inferred title page.
                continue
            if (getattr(args,key)=="auto" and key not in meta and layout["word"].get(key)
                and not (key=="numbering" and re.search(r"^#{1,3}\s+\d",body,re.M))):
                setattr(args,key,"on")
    if not args.bibliography:
        if re.search(r"\[\s*-?@\w", raw):
            # Confirm with the same Markdown parser to exclude code, literals and examples.
            parsed = subprocess.run(
                [find_pandoc(), str(in_md), "--from=markdown", "--to=json"],
                check=True,
                capture_output=True,
                text=True,
            )
            if re.search(r'"t"\s*:\s*"Cite"', parsed.stdout):
                ap.error("原稿含文献引用 [@key]，请用 --bibliography 指定本地文献库")
    if args.citation_style:
        if args.csl or not args.bibliography:ap.error("--citation-style 要求本地文献库，不能与 --csl 同用")
        if args.citation_style=="numeric":args.csl=Path(__file__).with_name("numeric.csl")
    if args.csl and not args.bibliography:
        ap.error("--csl 需要 --bibliography")
    if args.bibliography:
        for path in (args.bibliography, args.csl):
            if path and not path.expanduser().is_file():
                ap.error(f"未找到文献库或样式文件 {path}")
        citation_args = [
            "--citeproc",
            "--fail-if-warnings",
            "--bibliography",
            str(args.bibliography.expanduser().resolve()),
        ]
        if not re.search(
            r"^(?:#+\s+)?(?:参考文献|References|Bibliography)[：:]?[ \t]*$|^reference-section-title:|\{#refs[ .}]",
            raw,
            re.I | re.M,
        ):
            citation_args.extend(["--metadata", "reference-section-title=参考文献"])
        if args.csl:
            citation_args.extend(["--csl", str(args.csl.expanduser().resolve())])
    options = dict(
        citation_args=citation_args,
        crossrefs=args.crossrefs,
        preset=args.preset,
        mode=args.mode,
        toc_opt=args.toc,
        indent_opt=args.indent,
        header_opt=args.header,
        theme=args.theme,
        font_pack=args.font_pack,
        callout_style=args.callout_style,
        numbering_opt=args.numbering,
        cover_opt=args.cover,
        highlight_opt=args.highlight,
        margin_tb=args.margin_tb,
        margin_lr=args.margin_lr,
        layout=layout,
    )
    mermaid_ctx: Optional[tempfile.TemporaryDirectory] = None
    active_md = in_md
    staged_md_path: Optional[Path] = None
    if re.search(r"^\s*(`{3,}|~{3,})\s*mermaid\b", raw, re.M | re.I):
        mermaid_ctx = tempfile.TemporaryDirectory(dir=in_md.parent, prefix=".mermaid_stage_")
        m_dir = Path(mermaid_ctx.name)
        rendered_md, m_count, m_skipped = render_mermaid_blocks(raw, m_dir, rel_base=in_md.parent)
        if m_count:
            tmp_md_fd = tempfile.NamedTemporaryFile(
                dir=in_md.parent, prefix=".tmp_mermaid_", suffix=".md", mode="w", encoding="utf-8", delete=False
            )
            with tmp_md_fd:
                tmp_md_fd.write(rendered_md)
            staged_md_path = Path(tmp_md_fd.name)
            active_md = staged_md_path
            raw = rendered_md
            print(f"[Mermaid] 已使用本机 mmdc 自动渲染 {m_count} 张流程图")
        elif m_skipped:
            print("[Warning] 检测到 ```mermaid 代码块，但本机未安装 mmdc；请先安装 mermaid-cli 或预先转为 SVG/PNG 图片")

    def typeset_pdf(dest):
        build_pdf(active_md, dest, **options)
        if args.balance:
            from layout_review import balance
            sec_texts = _split_md_pagebreak_sections(raw)
            balance(
                dest,
                lambda path: build_pdf(active_md, path, compact=True, **options),
                gentle_trial=lambda path: build_pdf(active_md, path, compact="gentle", **options),
                section_texts=sec_texts,
                section_trial=(
                    (lambda path, base_compact, tight_map: build_pdf(
                        active_md, path, compact=base_compact, section_tight=tight_map, **options
                    ))
                    if sec_texts
                    else None
                ),
                target_pages=args.target_pages,
            )

    try:
        if args.verify_pdf:
            from content_check import compare_pdf
            with tempfile.TemporaryDirectory() as folder:
                expected = Path(folder) / "expected.pdf"
                typeset_pdf(expected)
                compare_pdf(expected, args.verify_pdf)
            return
        if args.verify_docx:
            from content_check import compare
            with tempfile.TemporaryDirectory() as folder:
                expected = Path(folder) / "expected.docx"
                build_docx(active_md, expected, check_text=True, **options)
                compare(expected, args.verify_docx)
            return
        target_dir = args.preview.parent if args.preview else out_pdf.parent
        target_dir.mkdir(parents=True, exist_ok=True)
        with tempfile.TemporaryDirectory() as folder:
            need_pdf = args.format in ("both", "pdf")
            keep_word = args.format in ("both","docx") and not args.preview
            # Stage both formats so failed validation doesn't replace a previous output.
            pdf = Path(folder)/"result.pdf"
            docx = Path(folder)/"result.docx"
            if args.compare:
                from layout_review import gallery
                def variant_pdf(index,name):
                    dest = Path(folder) / f"variant{index}.pdf"
                    if name in FONT_PACKS:
                        build_pdf(active_md, dest, **dict(options, font_pack=name))
                        return dest, name
                    try:
                        profile = extract(reference(name))
                    except (OSError, ValueError, BadZipFile, ParseError, KeyError) as e:
                        ap.error(f"第 {index+1} 个模板无法使用 {e}")
                    dims = dict(width=210, height=297, left=args.margin_lr, right=args.margin_lr,
                                top=args.margin_tb, bottom=args.margin_tb)
                    dims.update(profile["page"])
                    if min(dims["width"]-dims["left"]-dims["right"],dims["height"]-dims["top"]-dims["bottom"])<40:
                        ap.error("模板可用版心小于 40 mm")
                    profile["page"] = dims
                    print(f"Template {index+1}  {name}")
                    build_pdf(active_md,dest,**dict(options,layout=profile))
                    return dest, f"Template {index+1}"
                gallery(args.preview, variants, args.preview_page, variant_pdf)
                print(f"预览已保存 {args.preview}")
                return
            if keep_word or args.pdf_engine in ("libreoffice","word"):
                build_docx(active_md, docx, **options)
            from_word = need_pdf and args.pdf_engine=="libreoffice"
            if from_word or (args.refresh_toc and keep_word):
                from word_layout import render_with_toc
                render_with_toc(docx,pdf if from_word else Path(folder)/"word.pdf")
            if args.pdf_engine == "word":
                from native_word import render
                from pdf_audit import audit
                render(docx, pdf)
                if args.balance:
                    from layout_review import balance_word
                    balance_word(docx, pdf, render, template_mode=bool(layout), target_pages=args.target_pages)
                for row in audit(pdf)["pages"]:
                    if row["warnings"]:
                        print(f"Word 第 {row['page']} 页待复核", *row["warnings"])
            elif from_word and args.balance:
                from layout_review import balance_word
                balance_word(docx, pdf, render_with_toc, template_mode=bool(layout), target_pages=args.target_pages)
            elif need_pdf and not from_word:
                typeset_pdf(pdf)
            if args.preview:
                import pymupdf
                with pymupdf.open(pdf) as src:
                    if args.preview_page > len(src):
                        ap.error(f"只有 {len(src)} 页")
                    src[args.preview_page-1].get_pixmap(matrix=pymupdf.Matrix(1.7,1.7)).save(str(args.preview))
                    print(f"预览第 {args.preview_page} 页，共 {len(src)} 页  {args.preview}")
                return
            for enabled,source,target in [(keep_word,docx,out_docx),(need_pdf,pdf,out_pdf)]:
                if enabled:
                    with tempfile.NamedTemporaryFile(dir=target.parent,delete=False) as temp:
                        staged = Path(temp.name)
                    try:
                        shutil.copyfile(source, staged)
                        staged.replace(target)
                    finally:
                        staged.unlink(missing_ok=True)
                    print(f"已生成 {target}")
    finally:
        if staged_md_path and staged_md_path.exists():
            staged_md_path.unlink(missing_ok=True)
        if mermaid_ctx is not None:
            mermaid_ctx.cleanup()


if __name__ == "__main__":
    try:
        main()
    except (OSError, ValueError, BadZipFile) as exc:
        raise SystemExit(str(exc)) from None
    except subprocess.CalledProcessError as exc:
        raise SystemExit(f"{Path(exc.cmd[0]).name} 运行失败，请检查上方诊断信息") from None
