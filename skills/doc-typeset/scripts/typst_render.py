"""Typst table formatting, layout tightening, and PDF compilation engine."""

from __future__ import annotations

import os
import shutil
from pathlib import Path
import re
import subprocess
import tempfile
from urllib.parse import unquote
from typing import Dict, List, Optional

from doc_config import (
    _visual_len,
    FONT_PACKS,
    _prepend_typst_font,
    discover_user_font_paths,
    find_pandoc,
    resolve_options,
)
from md_preprocess import (
    escape_typst_str,
    fix_typst_relation_subscripts,
    parse_frontmatter,
    preprocess_admonitions_md,
    style_typst_admonitions,
    typ_literal,
)

# ---------------------------------------------------------------------------
# Universal Smart Three-Line Table Formatter (Typst)
# ---------------------------------------------------------------------------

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
            plain = re.sub(r'#link\("[^"]*"\)\[([^\]]*)\]', r"\1", row[col])
            plain = re.sub(r"#\w+|\$[^$]*\$|<[^>]+>", "", plain)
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
    """Compatibility helper for callers compiling from paths. build_pdf stages images separately."""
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
    markdown_text: str | None = None,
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
    resume_style: str = "auto",
    margin_tb: Optional[float] = None,
    margin_lr: Optional[float] = None,
    layout=None,
    citation_args=(),
    crossrefs=False,
    compact=False,
    balance_scope="all",
    section_tight: Optional[Dict[int, str]] = None,
) -> None:
    import typst

    pandoc_bin = find_pandoc()
    md_text = markdown_text if markdown_text is not None else input_md.read_text(encoding="utf-8")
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
        resume_style_opt=resume_style,
    )
    eff_preset = str(opts["preset"])
    eff_mode = str(opts["mode"])
    eff_theme = str(opts["theme"])
    eff_font_pack = str(opts["font_pack"])
    eff_callout_style = str(opts["callout_style"])
    eff_resume_style = str(opts["resume_style"])
    is_resume = eff_preset == "resume" and not layout
    eff_margin_tb = margin_tb if margin_tb is not None else (13.0 if eff_preset == "resume" else 28.0)
    eff_margin_lr = margin_lr if margin_lr is not None else (15.0 if eff_preset == "resume" else 30.0)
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
    margins = (f"left: {eff_margin_lr}mm, right: {eff_margin_lr}mm, top: {eff_margin_tb}mm, bottom: {eff_margin_tb}mm"
               if not page else ", ".join(f"{k}: {page[k]}mm" for k in ("left","right","top","bottom")))
    body_style = profile.get("body", {})
    leading = "1.30em"
    text_edges = ""
    heading_gaps = [(36, 18), (26, 13), (20, 10)]
    if not profile and compact == "gentle":
        heading_gaps = [(32, 16), (23, 11), (18, 9)]
        leading = "1.24em"
        par_spacing = "1.37em" if first_indent != "0pt" else "1.59em"
    elif not profile and compact:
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
    table_scale = tpl_gap_scale if balance_scope != "paragraphs" else 1.0
    if balance_scope == "tables":
        tpl_gap_scale = 1.0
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
        manifest = Path(folder) / "images"
        link_manifest = Path(folder) / "links"
        subprocess.run(
            pandoc_cmd,
            check=True,
            env=dict(
                os.environ,
                TYPESET_IMAGE_MANIFEST=str(manifest),
                TYPESET_LINK_MANIFEST=str(link_manifest),
            ),
        )
        images = manifest.read_bytes().decode("utf-8").split("\0") if manifest.is_file() else []
        links = link_manifest.read_bytes().decode("utf-8").split("\0") if link_manifest.is_file() else []
        raw_typ = body_typ.read_text(encoding="utf-8")

    # Resolve AST-captured relative local file links to file:/// URIs so macOS Preview does not throw -50.
    for token, orig_target in zip(links[::2], links[1::2]):
        if not token:
            continue
        path_part = unquote(orig_target.split("#", 1)[0])
        candidate = (input_md.parent / path_part).resolve() if path_part else None
        resolved = candidate.as_uri() if (candidate is not None and candidate.exists()) else escape_typst_str(orig_target)
        raw_typ = raw_typ.replace(token, resolved)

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
    usable_mm = (page["width"] - page["left"] - page["right"]) if page else 210 - 2 * eff_margin_lr
    photo_info = None
    if is_resume:
        from resume_render import build_resume_typst
        full_typ, photo_info = build_resume_typst(
            main_typ=main_typ,
            meta=meta,
            doc_title=doc_title,
            doc_sub=doc_sub,
            doc_org=doc_org,
            doc_author=doc_author,
            doc_date=doc_date,
            resume_style=eff_resume_style,
            theme=eff_theme,
            body_fonts=body_fonts,
            heading_fonts=heading_fonts,
            code_fonts=code_fonts,
            math_fonts=math_fonts,
            margin_tb=margin_tb,
            margin_lr=margin_lr,
            input_dir=input_md.parent,
            compact=compact,
        )
        with tempfile.TemporaryDirectory(prefix="typeset-assets-") as td:
            assets = Path(td)
            for name, ref in zip(images[::2], images[1::2]):
                if not re.fullmatch(r"asset-\d+(?:\.[a-zA-Z0-9]+)?", name):
                    raise ValueError("Invalid temporary image name")
                source = (input_md.parent / unquote(ref)).resolve()
                if not source.is_file():
                    raise ValueError(f"Missing local image: {ref}")
                shutil.copyfile(source, assets / name)
            if photo_info is not None:
                p_name, p_src = photo_info
                shutil.copyfile(p_src, assets / p_name)
            extra_fonts = discover_user_font_paths()
            output_pdf.write_bytes(
                typst.compile(full_typ.encode("utf-8"), root=str(assets), font_paths=extra_fonts if extra_fonts else None)
            )
        print(
            f"[PDF] Built: {output_pdf} "
            f"(preset={eff_preset}, resume_style={eff_resume_style}, font_pack={eff_font_pack}, theme={eff_theme})"
        )
        return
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
    from unit_breaks import ENGINEERING, OTHER
    unit_keep_rule = (
        r'#show regex("\d+(?:\.\d+)?[ ]?(?:(?:' + ENGINEERING +
        r')(?-u:\b)|' + OTHER + r')"): it => box(it)'
    )
    tbl_pad_y = round(5.0 * table_scale, 2) if profile else 5
    fig_gap = 16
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
#show table: set text(size: 9.6pt, fill: black, top-edge: 0.8em, bottom-edge: -0.2em)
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
    text(fill: rgb("#1D4ED8"))[#it]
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

    # Compile in memory. Keep the document directory read-only, including when
    # images come from a parent folder or a temporary Mermaid render.
    with tempfile.TemporaryDirectory(prefix="typeset-assets-") as td:
        assets = Path(td)
        for name, ref in zip(images[::2], images[1::2]):
            if not re.fullmatch(r"asset-\d+(?:\.[a-zA-Z0-9]+)?", name):
                raise ValueError("Invalid temporary image name")
            source = (input_md.parent / unquote(ref)).resolve()
            if not source.is_file():
                raise ValueError(f"Missing local image: {ref}")
            shutil.copyfile(source, assets / name)
        extra_fonts = discover_user_font_paths()
        output_pdf.write_bytes(
            typst.compile(full_typ.encode("utf-8"), root=str(assets), font_paths=extra_fonts if extra_fonts else None)
        )

    print(
        f"[PDF] Built: {output_pdf} "
        f"(preset={eff_preset}, font_pack={eff_font_pack}, mode={eff_mode}, toc={use_toc}, cover={use_cover}, "
        f"numbering={use_numbering}, indent={first_indent}, theme={eff_theme}, highlight={use_highlight})"
    )
