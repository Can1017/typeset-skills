"""Markdown preprocessing, frontmatter parsing, Mermaid rendering, and Typst admonition styling."""

from __future__ import annotations

import json
import os
from pathlib import Path
import re
import shutil
import subprocess
from typing import Dict, List, Optional, Tuple

from doc_config import ADMONITION_META, HEADING_FONTS, QUOTE_FONTS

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
                    try:
                        res = subprocess.run(
                            [mmdc_bin, "-i", str(mmd_file), "-o", str(png_file), "-s", "2", "-b", "white"],
                            check=False,
                            capture_output=True,
                            text=True,
                            timeout=60,
                        )
                    except (OSError, subprocess.TimeoutExpired):
                        res = None
                    if res is not None and res.returncode == 0 and png_file.is_file() and png_file.stat().st_size > 0:
                        rendered += 1
                        img_ref = (
                            os.path.relpath(png_file, rel_base).replace(os.sep, "/")
                            if rel_base
                            else png_file.resolve().as_posix()
                        )
                        out.append(f"\n![流程图 {idx}](<{img_ref}>)\n\n")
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
        m = (not in_fence) and re.match(
            r"^>\s*\[!(NOTE|TIP|IMPORTANT|WARNING|CAUTION)\](?:[ \t]+(.*))?$",
            stripped,
            re.I,
        )
        if m:
            kind = m.group(1).upper()
            inline = (m.group(2) or "").strip()
            # Collect subsequent quoted lines belonging to this alert
            body_lines: List[str] = []
            i += 1
            while i < len(lines) and lines[i].lstrip().startswith(">"):
                cleaned = re.sub(r"^\s*>\s?", "", lines[i])
                body_lines.append(cleaned)
                i += 1
            body = "".join(body_lines).strip()
            if inline and body:
                title = inline if ("**" in inline or "__" in inline) else f"**{inline}**"
                content = f"{title}  \n{body}"
            else:
                content = inline or body
            if style == "plain":
                out.append(f"\n{content}\n\n")
            else:
                quoted = "\n> ".join(content.splitlines())
                out.append(f"\n> ADMONITIONTAG{kind} {quoted}\n\n")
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


