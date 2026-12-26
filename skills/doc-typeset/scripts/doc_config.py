"""Document typography presets, font packs, option resolution, and Pandoc discovery."""

from __future__ import annotations

import os
from pathlib import Path
import re
import shutil
from typing import Dict, List, Optional

from typeset_config import load_typeset_config as load_typeset_config, parse_simple_yaml as _parse_simple_yaml  # noqa: F401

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
RESUME_STYLES = ("classic", "modern", "editorial")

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
PRESETS["resume"] = {
    "mode": "doc",
    "theme": "slate",
    "font_pack": "modern",
    "indent": "0pt",
    "toc": False,
    "cover": False,
    "numbering": False,
    "highlight": False,
    "header": False,
    "callout_style": "lead",
    "resume_style": "modern",
}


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
    resume_style_opt: str = "auto",
) -> Dict[str, object]:
    """Resolve effective typography options with clear precedence: CLI > YAML > Preset > Smart Auto."""
    eff_preset = (preset_opt if preset_opt != "auto" else meta.get("preset", "auto")).strip().lower()
    fm_rs = meta.get("resume_style", meta.get("resume-style", "")).strip().lower()
    if eff_preset == "auto" and (
        fm_rs or re.search(r"个人简历|求职简历|求职履历", doc_title)
    ):
        eff_preset = "resume"
    elif eff_preset=="auto" and re.search(r"决策简报|审批简报|立项申请|审批备忘录",doc_title):
        eff_preset="decision"
    elif eff_preset=="auto" and re.search(r"运营简报|商务简报|项目周报|月度简报",doc_title):
        eff_preset="brief"
    pdef = PRESETS.get(eff_preset, {})

    # resume_style
    if resume_style_opt != "auto":
        eff_resume_style = resume_style_opt.strip().lower()
    elif fm_rs and fm_rs != "auto":
        eff_resume_style = fm_rs
    else:
        eff_resume_style = str(pdef.get("resume_style", "modern"))
    if eff_resume_style not in RESUME_STYLES:
        raise ValueError(f"无效的简历样式 `{eff_resume_style}`，可选: {', '.join(RESUME_STYLES)}")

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
    elif eff_preset == "resume":
        eff_theme = "black" if eff_resume_style == "classic" else "slate"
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
    elif eff_preset == "resume":
        eff_font_pack = "editorial" if eff_resume_style == "editorial" else "modern"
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
        "resume_style": eff_resume_style,
    }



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



def bool_opt(val: Optional[str], default: Optional[bool] = None) -> Optional[bool]:
    if val is None:
        return default
    s = str(val).strip().lower()
    if s in ("1", "true", "yes", "on"):
        return True
    if s in ("0", "false", "no", "off"):
        return False
    return default




def _visual_len(cell_typ: str) -> int:
    """Estimate visual display width (CJK = 2, ASCII = 1) ignoring Typst markup."""
    s = re.sub(r'#link\("[^"]*"\)\[([^\]]*)\]', r"\1", cell_typ)
    s = re.sub(r"#(?:strong|emph|text|raw)\[([^\]]*)\]", r"\1", s)
    s = re.sub(r"\$[^$]*\$", "XXXXXX", s)
    s = re.sub(r"#footnote\[[^\]]*\]", "", s)
    s = re.sub(r"[\[\]`*]", "", s).strip()
    width = 0
    for ch in s:
        width += 2 if ord(ch) > 127 else 1
    return max(width, 2)
