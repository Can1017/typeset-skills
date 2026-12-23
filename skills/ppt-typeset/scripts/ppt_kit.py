#!/usr/bin/env python3
"""
Reusable editorial PPTX layout, typography, table, chart, and safe-backup primitives.

Key guarantees:
- Sets BOTH a:latin and a:ea in OOXML so CJK fonts (e.g. Source Han Serif SC / Source Han Sans SC)
  are explicitly requested in PowerPoint.
- Supports lightweight _{sub} and ^{sup} markup rendered as native OOXML baseline shifts.
- Editorial-first components: open numbered items, academic three-line tables, clean hairline rules,
  no cliché left-stripe boxed cards.
"""

from __future__ import annotations

from datetime import datetime
from pathlib import Path
import re
import shutil
from typing import Iterable, Optional, Sequence, Tuple

from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Inches, Pt

from deck import atomic
from unit_breaks import bind_units
from ppt_assets import (  # noqa: F401
    clean_watermark_alpha,
    composite_cover_scrim,
    configure_matplotlib_cjk,
    crop_white_bg,
    ensure_raster_image,
)
from ppt_theme import (  # noqa: F401
    DEFAULT_NUM,
    DEFAULT_SANS,
    DEFAULT_SERIF,
    DRAWINGML_NS,
    PALETTE_DEFAULT,
    PALETTES,
    extract_template_brand_color,
    get_palette,
    load_typeset_config,
    set_theme_fonts,
)

SUB_SUP_RE = re.compile(r"(_\{[^}]+\}|\^\{[^}]+\})")

def enable_cjk_line_break(paragraph) -> None:
    """Enable OOXML East Asian kinsoku line breaking so CJK punctuation does not start a line."""
    pPr = paragraph._p.get_or_add_pPr()
    pPr.set("eaLnBrk", "1")
    pPr.set("hangingPunct", "1")


def clear_shape_shadow(shape) -> None:
    """Suppress PowerPoint's default theme drop-shadow on geometric rules/shapes."""
    shape.shadow.inherit = False
    sp = shape._element
    for ref in sp.xpath("./p:style/a:effectRef"):
        ref.set("idx", "0")



def set_run_fonts(run, latin: str, ea: str, baseline: int = 0) -> None:
    """Explicitly set a:latin, a:ea, and a:cs typefaces plus optional baseline offset."""
    rPr = run._r.get_or_add_rPr()
    if baseline != 0:
        rPr.set("baseline", str(baseline))
    for tag, face in (("a:latin", latin), ("a:ea", ea), ("a:cs", latin)):
        local = tag.split(":")[1]
        for child in list(rPr):
            if child.tag == f"{{{DRAWINGML_NS}}}{local}":
                rPr.remove(child)
        el = OxmlElement(tag)
        el.set("typeface", face)
        rPr.append(el)


def style_run(
    run,
    size_pt: float,
    color: RGBColor,
    bold: bool = False,
    font_mode: str = "sans",
    baseline: int = 0,
    serif_font: str = DEFAULT_SERIF,
    sans_font: str = DEFAULT_SANS,
    num_font: str = DEFAULT_NUM,
) -> None:
    """
    Apply consistent typography to a PowerPoint run.
    font_mode:
      - "sans":  sans_font for BOTH a:latin and a:ea (prevents PowerPoint fallback on mixed text)
      - "serif": serif_font for BOTH a:latin and a:ea
      - "num":   num_font for a:latin + sans_font for a:ea (for pure indices/numbers/KPIs)
    """
    run.font.size = Pt(size_pt)
    run.font.color.rgb = color
    run.font.bold = bold
    if font_mode == "serif":
        run.font.name = serif_font
        set_run_fonts(run, serif_font, serif_font, baseline=baseline)
    elif font_mode == "num" and not re.search(r"[\u3400-\u9fff]", run.text):
        run.font.name = num_font
        set_run_fonts(run, num_font, sans_font, baseline=baseline)
    else:
        run.font.name = sans_font
        set_run_fonts(run, sans_font, sans_font, baseline=baseline)


def append_formatted_text(
    paragraph,
    text: str,
    size_pt: float,
    color: RGBColor,
    bold: bool = False,
    font_mode: str = "sans",
    serif_font: str = DEFAULT_SERIF,
    sans_font: str = DEFAULT_SANS,
    num_font: str = DEFAULT_NUM,
) -> None:
    """Parse lightweight _{sub} and ^{sup} markers into native PowerPoint runs."""
    pos = 0
    for m in SUB_SUP_RE.finditer(text):
        if m.start() > pos:
            r = paragraph.add_run()
            r.text = text[pos : m.start()]
            style_run(
                r,
                size_pt,
                color,
                bold=bold,
                font_mode=font_mode,
                serif_font=serif_font,
                sans_font=sans_font,
                num_font=num_font,
            )
        tok = m.group(0)
        r = paragraph.add_run()
        r.text = tok[2:-1]
        base = -25000 if tok.startswith("_") else 30000
        style_run(
            r,
            size_pt,
            color,
            bold=bold,
            font_mode=font_mode,
            baseline=base,
            serif_font=serif_font,
            sans_font=sans_font,
            num_font=num_font,
        )
        pos = m.end()
    if pos < len(text):
        r = paragraph.add_run()
        r.text = text[pos:]
        style_run(
            r,
            size_pt,
            color,
            bold=bold,
            font_mode=font_mode,
            serif_font=serif_font,
            sans_font=sans_font,
            num_font=num_font,
        )


def add_textbox(
    slide,
    x: float,
    y: float,
    w: float,
    h: float,
    text: str = "",
    size_pt: float = 14,
    color: RGBColor = PALETTE_DEFAULT["dark"],
    bold: bool = False,
    font_mode: str = "sans",
    align=PP_ALIGN.LEFT,
    valign=MSO_ANCHOR.TOP,
    line_spacing: float = 1.25,
    serif_font: str = DEFAULT_SERIF,
    sans_font: str = DEFAULT_SANS,
    num_font: str = DEFAULT_NUM,
):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = valign
    tf.margin_left = Inches(0.03)
    tf.margin_right = Inches(0.03)
    tf.margin_top = Inches(0.02)
    tf.margin_bottom = Inches(0.02)
    if text:
        for idx, line in enumerate(text.split("\n")):
            p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
            p.alignment = align
            p.line_spacing = line_spacing
            enable_cjk_line_break(p)
            append_formatted_text(
                p,
                line,
                size_pt,
                color,
                bold=bold,
                font_mode=font_mode,
                serif_font=serif_font,
                sans_font=sans_font,
                num_font=num_font,
            )
    return tb


def add_rule(
    slide, x: float, y: float, w: float, h: float = 0.014, color: RGBColor = PALETTE_DEFAULT["rule"]
):
    sh = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    sh.fill.solid()
    sh.fill.fore_color.rgb = color
    sh.line.fill.background()
    clear_shape_shadow(sh)
    return sh


def add_editorial_item(
    slide,
    x: float,
    y: float,
    w: float,
    num_str: str,
    heading: str,
    body: str,
    accent: RGBColor = PALETTE_DEFAULT["primary"],
    head_size: float = 14.0,
    body_size: float = 12.0,
    bottom_rule: bool = False,
    item_h: float = 1.45,
    serif_font: str = DEFAULT_SERIF,
    sans_font: str = DEFAULT_SANS,
    num_font: str = DEFAULT_NUM,
) -> None:
    """Open editorial numbered block directly on white canvas (no left-stripe boxes)."""
    add_textbox(
        slide,
        x,
        y,
        0.50,
        0.34,
        num_str,
        size_pt=14,
        color=accent,
        bold=True,
        font_mode="num",
        serif_font=serif_font,
        sans_font=sans_font,
        num_font=num_font,
    )
    add_textbox(
        slide,
        x + 0.48,
        y,
        w - 0.48,
        0.34,
        heading,
        size_pt=head_size,
        color=PALETTE_DEFAULT["dark"],
        bold=True,
        font_mode="sans",
        serif_font=serif_font,
        sans_font=sans_font,
        num_font=num_font,
    )
    add_textbox(
        slide,
        x + 0.48,
        y + 0.38,
        w - 0.48,
        max(0.35, item_h - 0.42),
        body,
        size_pt=body_size,
        color=PALETTE_DEFAULT["body"],
        font_mode="sans",
        line_spacing=1.32,
        serif_font=serif_font,
        sans_font=sans_font,
        num_font=num_font,
    )
    if bottom_rule:
        add_rule(slide, x, y + item_h - 0.04, w, h=0.012, color=PALETTE_DEFAULT["rule"])


def add_kpi_strip(
    slide,
    x: float,
    y: float,
    w: float,
    items: Sequence[Tuple[str, str, Optional[RGBColor]]],
    *,
    palette: Optional[dict] = None,
    num_size: float = 24.0,
    label_size: float = 10.8,
    bottom_rule: bool = True,
    sans_font: str = DEFAULT_SANS,
    num_font: str = DEFAULT_NUM,
) -> None:
    """Open frameless KPI metric bar with crisp tabular numerals and hairline vertical dividers."""
    if not items:
        return
    pal = palette or PALETTE_DEFAULT
    n = len(items)
    gap = 0.14
    col_w = (w - gap * (n - 1)) / n
    for idx, item in enumerate(items):
        num_text, label_text = item[0], item[1]
        accent = item[2] if len(item) > 2 and item[2] is not None else pal["primary"]
        sx = x + idx * (col_w + gap)
        add_textbox(
            slide,
            sx,
            y,
            col_w,
            0.48,
            num_text,
            size_pt=num_size,
            color=accent,
            bold=True,
            font_mode="num",
            num_font=num_font,
            sans_font=sans_font,
        )
        add_textbox(
            slide,
            sx,
            y + 0.48,
            col_w,
            0.34,
            label_text,
            size_pt=label_size,
            color=pal["muted"],
            font_mode="sans",
            sans_font=sans_font,
        )
        if idx < n - 1:
            add_rule(slide, sx + col_w + gap * 0.35, y + 0.08, 0.012, h=0.64, color=pal["rule"])
    if bottom_rule:
        add_rule(slide, x, y + 0.90, w, h=0.012, color=pal["rule"])


def add_timeline_columns(
    slide,
    x: float,
    y: float,
    w: float,
    columns: Sequence[Tuple[str, str, str, str, str, str]],
    *,
    palette: Optional[dict] = None,
    sans_font: str = DEFAULT_SANS,
    num_font: str = DEFAULT_NUM,
) -> None:
    """Open multi-column evolution/comparison layout with large muted step/year numerals (zero cards).
    Each column tuple: (marker, title, subtitle, focus_tag, body, bottom_stat)."""
    if not columns:
        return
    pal = palette or PALETTE_DEFAULT
    n = len(columns)
    gap = 0.42
    col_w = (w - gap * (n - 1)) / n
    for idx, (marker, title, subtitle, focus, body, stat) in enumerate(columns):
        cx = x + idx * (col_w + gap)
        add_textbox(
            slide,
            cx,
            y,
            min(2.4, col_w),
            0.70,
            marker,
            size_pt=34,
            color=RGBColor(0xD5, 0xDC, 0xE4),
            bold=True,
            font_mode="num",
            num_font=num_font,
            sans_font=sans_font,
        )
        add_rule(slide, cx, y + 0.76, col_w, h=0.032, color=pal["primary"] if idx == n - 1 else pal["slate"])
        add_textbox(slide, cx, y + 0.92, col_w, 0.40, title, size_pt=19, color=pal["dark"], bold=True, sans_font=sans_font)
        add_textbox(slide, cx, y + 1.34, col_w, 0.28, subtitle, size_pt=10.5, color=pal["muted"], sans_font=sans_font)
        add_textbox(slide, cx, y + 1.72, col_w, 0.34, focus, size_pt=13, color=pal["primary"], bold=True, sans_font=sans_font)
        add_textbox(slide, cx, y + 2.12, col_w, 1.25, body, size_pt=12.4, color=pal["body"], line_spacing=1.35, sans_font=sans_font)
        add_rule(slide, cx, y + 3.48, 1.25, h=0.015, color=pal["rule"])
        add_textbox(slide, cx, y + 3.62, col_w, 0.56, stat, size_pt=12.0, color=pal["slate"], bold=True, line_spacing=1.28, sans_font=sans_font)


def add_callout_strip(
    slide,
    x: float,
    y: float,
    w: float,
    label: str,
    body: str,
    *,
    palette: Optional[dict] = None,
    label_w: float = 2.25,
    serif_font: str = DEFAULT_SERIF,
    sans_font: str = DEFAULT_SANS,
) -> None:
    """Clean editorial bottom conclusion strip: top accent rule + left serif label + right takeaway."""
    pal = palette or PALETTE_DEFAULT
    add_rule(slide, x, y, w, h=0.026, color=pal["primary"])
    add_textbox(
        slide,
        x,
        y + 0.16,
        label_w,
        0.42,
        label,
        size_pt=14.5,
        color=pal["primary"],
        bold=True,
        font_mode="serif",
        serif_font=serif_font,
        sans_font=sans_font,
    )
    add_textbox(
        slide,
        x + label_w + 0.15,
        y + 0.16,
        w - label_w - 0.15,
        0.78,
        body,
        size_pt=12.6,
        color=pal["dark"],
        line_spacing=1.36,
        sans_font=sans_font,
    )


def add_cover_editorial(
    slide,
    kicker: str,
    title: str,
    subtitle: str,
    meta_text: str,
    *,
    palette: Optional[dict] = None,
    bg_image: Optional[Path] = None,
    serif_font: str = DEFAULT_SERIF,
    sans_font: str = DEFAULT_SANS,
) -> None:
    """Layered editorial cover with subtle architectural accent strips (or optional scrim photo)."""
    pal = palette or PALETTE_DEFAULT
    prs = slide.part.package.presentation_part.presentation
    w, h = prs.slide_width / 914400, prs.slide_height / 914400
    if bg_image and Path(bg_image).is_file():
        slide.shapes.add_picture(str(bg_image), Inches(0), Inches(0), width=Inches(w), height=Inches(h))
    else:
        add_rule(slide, 0, 0, w, h=h, color=pal["primary"])
        # Subtle layered geometric architectural bands on right third for visual depth
        r, g, b = pal["primary"][0], pal["primary"][1], pal["primary"][2]
        band1 = RGBColor(max(0, int(r * 0.80)), max(0, int(g * 0.80)), max(0, int(b * 0.80)))
        band2 = RGBColor(min(255, int(r * 1.18 + 12)), min(255, int(g * 1.18 + 12)), min(255, int(b * 1.18 + 12)))
        add_rule(slide, w * 0.72, 0, w * 0.28, h=h, color=band1)
        add_rule(slide, w * 0.72, 0, 0.04, h=h, color=band2)
        add_rule(slide, w * 0.76, h * 0.16, w * 0.18, h=0.025, color=pal["primary_soft"])
        add_rule(slide, w * 0.76, h * 0.82, w * 0.14, h=0.015, color=band2)
    add_textbox(
        slide,
        0.82,
        1.55,
        8.6,
        0.42,
        kicker,
        size_pt=15.5,
        color=pal["primary_soft"],
        bold=True,
        font_mode="serif",
        serif_font=serif_font,
        sans_font=sans_font,
    )
    add_textbox(
        slide,
        0.82,
        2.15,
        8.8,
        1.80,
        title,
        size_pt=36,
        color=pal["white"],
        bold=True,
        font_mode="serif",
        line_spacing=1.22,
        serif_font=serif_font,
        sans_font=sans_font,
    )
    if subtitle:
        add_textbox(
            slide,
            0.82,
            4.12,
            8.4,
            0.55,
            subtitle,
            size_pt=16.5,
            color=pal["primary_soft"],
            font_mode="sans",
            sans_font=sans_font,
        )
    add_rule(slide, 0.82, 4.92, 2.5, h=0.036, color=pal["primary_soft"])
    if meta_text:
        add_textbox(
            slide,
            0.82,
            5.22,
            8.4,
            1.15,
            meta_text,
            size_pt=14.0,
            color=pal["white"],
            font_mode="sans",
            line_spacing=1.45,
            sans_font=sans_font,
        )


def set_cell_borders(cell, top=None, bottom=None, left=None, right=None) -> None:
    """Set academic three-line table cell borders. Each spec is None or (width_pt, 'RRGGBB')."""
    tcPr = cell._tc.get_or_add_tcPr()
    for side, spec in (("lnB", bottom), ("lnT", top), ("lnR", right), ("lnL", left)):
        for child in list(tcPr):
            if child.tag == f"{{{DRAWINGML_NS}}}{side}":
                tcPr.remove(child)
        ln = OxmlElement(f"a:{side}")
        if spec is None:
            ln.append(OxmlElement("a:noFill"))
        else:
            width_pt, hex_col = spec
            ln.set("w", str(int(width_pt * 12700)))
            ln.set("cap", "flat")
            ln.set("cmpd", "sng")
            ln.set("algn", "ctr")
            sf = OxmlElement("a:solidFill")
            clr = OxmlElement("a:srgbClr")
            clr.set("val", hex_col)
            sf.append(clr)
            ln.append(sf)
            dash = OxmlElement("a:prstDash")
            dash.set("val", "solid")
            ln.append(dash)
        tcPr.insert(0, ln)


def add_three_line_table(
    slide,
    x: float,
    y: float,
    w: float,
    h: float,
    rows: Sequence[Sequence[str]],
    col_widths: Optional[Sequence[float]] = None,
    highlight_rows: Iterable[int] = (),
    center_cols: Iterable[int] = (),
    font_size: float = 11.6,
    accent: RGBColor = PALETTE_DEFAULT["primary"],
    accent_soft: RGBColor = PALETTE_DEFAULT["primary_soft"],
    sans_font: str = DEFAULT_SANS,
    *,
    dark_canvas: Optional[RGBColor] = None,
):
    """Add a clean academic three-line table with native _{}/^{} support."""
    n_rows, n_cols = len(rows), len(rows[0])
    tbl = slide.shapes.add_table(n_rows, n_cols, Inches(x), Inches(y), Inches(w), Inches(h)).table
    tblPr = tbl._tbl.tblPr
    if tblPr is not None:
        tblPr.set("firstRow", "0")
        tblPr.set("bandRow", "0")
        for sid in tblPr.xpath("./a:tableStyleId"):
            sid.text = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}"
    if col_widths:
        for ci, cw in enumerate(col_widths):
            tbl.columns[ci].width = Inches(cw)
    hl = set(highlight_rows)
    cc = set(center_cols)
    night = dark_canvas is not None
    line, fine = ("B3C9DB", "819BAB") if night else ("1F2937", "4B5563")
    if night:
        # Interpolate from the actual template background, keeping rows subdued.
        def tint(color, amount):
            return RGBColor(*(round((1 - amount) * a + amount * b) for a, b in zip(dark_canvas, color)))

        bands = (tint(PALETTE_DEFAULT["white"], 0.07), dark_canvas)
        header = tint(accent, 0.20)
        highlight = tint(accent, 0.28)
    for ri, row in enumerate(rows):
        for ci, val in enumerate(row):
            cell = tbl.cell(ri, ci)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.fill.solid()
            if night:
                cell.fill.fore_color.rgb = header if ri == 0 else highlight if ri in hl else bands[ri % 2]
            else:
                cell.fill.fore_color.rgb = accent_soft if ri in hl else PALETTE_DEFAULT["white"]
            top_b = (1.5, line) if ri == 0 else None
            if ri == 0:
                bot_b = (0.9, fine)
            elif ri == n_rows - 1:
                bot_b = (1.5, line)
            else:
                bot_b = None
            if ri == 1:
                top_b = (0.9, fine)
            set_cell_borders(cell, top=top_b, bottom=bot_b, left=None, right=None)
            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER if ci in cc else PP_ALIGN.LEFT
            enable_cjk_line_break(p)
            col = accent if ri in hl else PALETTE_DEFAULT["dark"]
            if night:
                col = RGBColor.from_string("FFFFFF" if ri == 0 or ri in hl else "DFEAF3")
            append_formatted_text(
                p,
                bind_units(val),
                font_size,
                col,
                bold=(ri == 0 or ri in hl or ci in cc),
                font_mode="sans",
                sans_font=sans_font,
            )
    return tbl


def add_chrome(
    slide,
    section_tag: str,
    title: str,
    page_label: str,
    footer_ref: str = "",
    logo_path: Optional[Path] = None,
    primary: RGBColor = PALETTE_DEFAULT["primary"],
    serif_font: str = DEFAULT_SERIF,
    sans_font: str = DEFAULT_SANS,
    num_font: str = DEFAULT_NUM,
) -> None:
    """Standard editorial white header + reference footer (empty footer when no source)."""
    prs = slide.part.package.presentation_part.presentation
    width, height = prs.slide_width / 914400, prs.slide_height / 914400
    scale = min(width / (40 / 3), height / 7.5, 1)
    margin = 0.65 * scale
    content = width - 2 * margin
    add_textbox(
        slide,
        margin,
        0.175 * scale,
        content - 1.6 * scale,
        0.30 * scale,
        section_tag,
        size_pt=14 * scale,
        color=primary,
        bold=True,
        font_mode="serif",
        serif_font=serif_font,
        sans_font=sans_font,
    )
    logo = logo_path and Path(logo_path).is_file()
    add_textbox(
        slide,
        margin,
        0.50 * scale,
        content - (1.65 * scale if logo else 0),
        0.58 * scale,
        title,
        size_pt=25 * scale,
        color=PALETTE_DEFAULT["dark"],
        bold=True,
        font_mode="serif",
        serif_font=serif_font,
        sans_font=sans_font,
    )
    if logo:
        add_image_fit(
            slide, logo_path, width - margin - 1.42 * scale, 0.22 * scale, 1.42 * scale, 0.8 * scale
        )
    add_rule(slide, margin, 1.14 * scale, content, h=0.012 * scale)
    add_rule(
        slide, margin, height - 0.48 * scale, content, h=0.01 * scale, color=PALETTE_DEFAULT["faint_rule"]
    )
    if footer_ref:
        add_textbox(
            slide,
            margin,
            height - 0.42 * scale,
            content - 1.5 * scale,
            0.31 * scale,
            footer_ref,
            size_pt=10 * scale,
            color=PALETTE_DEFAULT["muted"],
            sans_font=sans_font,
        )
    add_textbox(
        slide,
        width - margin - 1.3 * scale,
        height - 0.43 * scale,
        1.3 * scale,
        0.31 * scale,
        page_label,
        size_pt=10 * scale,
        color=primary,
        bold=True,
        font_mode="num",
        align=PP_ALIGN.RIGHT,
        num_font=num_font,
        sans_font=sans_font,
    )


def add_chart(slide, x, y, w, h, categories, series, *, kind="column", title="", alt="", colors=None):
    """Editable category chart, including its workbook. Series maps labels to numbers."""
    from math import isfinite

    from pptx.chart.data import CategoryChartData
    from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_LEGEND_POSITION

    types = {
        "column": XL_CHART_TYPE.COLUMN_CLUSTERED,
        "bar": XL_CHART_TYPE.BAR_CLUSTERED,
        "line": XL_CHART_TYPE.LINE_MARKERS,
        "area": XL_CHART_TYPE.AREA,
        "stacked": XL_CHART_TYPE.COLUMN_STACKED,
        "pie": XL_CHART_TYPE.PIE,
        "doughnut": XL_CHART_TYPE.DOUGHNUT,
    }
    if (
        not categories
        or not series
        or any(len(v) != len(categories) or not all(isfinite(a) for a in v) for v in series.values())
    ):
        raise ValueError("Expected nonempty, finite data matching category count")
    circular = kind in ("pie", "doughnut")
    if kind not in types:
        raise ValueError(f"Unsupported chart kind {kind}")
    if circular:
        values = next(iter(series.values()))
        if len(series) != 1 or min(values) < 0 or sum(values) <= 0:
            raise ValueError("Pie and doughnut charts require one nonnegative, nonzero series")
    data = CategoryChartData()
    data.categories = list(categories)
    for name, values in series.items():
        data.add_series(name, values)
    frame = slide.shapes.add_chart(types[kind], Inches(x), Inches(y), Inches(w), Inches(h), data)
    frame._element.xpath("./p:nvGraphicFramePr/p:cNvPr")[0].set(
        "descr", alt or title or " / ".join(series)
    )
    chart = frame.chart
    chart.font.name = DEFAULT_SANS
    chart.font.size = Pt(13)
    chart.has_legend = circular or len(series) > 1
    if chart.has_legend:
        chart.legend.position = XL_LEGEND_POSITION.BOTTOM
        chart.legend.include_in_layout = False
    if title:
        chart.has_title = True
        chart.chart_title.text_frame.text = title
        for r in chart.chart_title.text_frame.paragraphs[0].runs:
            style_run(r, 16, PALETTE_DEFAULT["dark"], True)
    if circular:
        palette = colors or [PALETTE_DEFAULT[k] for k in ("slate", "primary", "jade", "amber", "muted")]
        for i, point in enumerate(chart.series[0].points):
            point.format.fill.solid()
            point.format.fill.fore_color.rgb = palette[i % len(palette)]
        labels = chart.plots[0]
        labels.has_data_labels = True
        labels.data_labels.show_percentage = True
        labels.data_labels.show_value = False
        labels.data_labels.font.size = Pt(12 if w < 7 else 15)
        labels.data_labels.font.bold = True
        labels.data_labels.font.color.rgb = PALETTE_DEFAULT["white"]
        if kind == "doughnut":
            hole = chart._chartSpace.xpath(".//c:holeSize")
            if hole:
                hole[0].set("val", "32")
        return chart
    chart.value_axis.has_major_gridlines = True
    chart.value_axis.major_gridlines.format.line.color.rgb = PALETTE_DEFAULT["rule"]
    if kind not in ("line", "area"):
        for i, s in enumerate(chart.series):
            s.format.fill.solid()
            s.format.fill.fore_color.rgb = PALETTE_DEFAULT[("slate", "primary", "jade", "amber")[i % 4]]
            if colors:
                for point, color in zip(s.points, colors):
                    point.format.fill.solid()
                    point.format.fill.fore_color.rgb = color
        plot = chart.plots[0]
        plot.gap_width = 95
        if kind == "stacked":
            plot.overlap = 100
        if kind != "stacked" and len(categories) <= 8 and len(series) == 1:
            plot.has_data_labels = True
            plot.data_labels.position = XL_LABEL_POSITION.OUTSIDE_END
            plot.data_labels.font.size = Pt(14)
            plot.data_labels.font.bold = True
            plot.data_labels.number_format = "0.0"
    return chart


def add_image_fit(slide, img_path: Path, x: float, y: float, max_w: float, max_h: float):
    """Embed image centered inside (x, y, max_w, max_h) preserving aspect ratio.
    Automatically rasterizes .svg / .pdf / .webp assets to high-DPI PNG first."""
    raster_path = ensure_raster_image(Path(img_path))
    with Image.open(raster_path) as im:
        iw, ih = im.size
    aspect = iw / ih
    if max_w / max_h > aspect:
        h = max_h
        w = h * aspect
    else:
        w = max_w
        h = w / aspect
    cx = x + (max_w - w) / 2
    cy = y + (max_h - h) / 2
    return slide.shapes.add_picture(
        str(raster_path), Inches(cx), Inches(cy), width=Inches(w), height=Inches(h)
    )


def add_notes(slide, text: str) -> None:
    slide.notes_slide.notes_text_frame.text = text.strip()


def clear_slide_shapes(slide, *, keep_notes=False) -> None:
    """
    Remove all shapes on an existing slide.
    WARNING: Destroys manual user edits (positions, fonts, styles). Never call on pages where
    the user has manually fine-tuned typography or layout; prefer revise.py (--edits / --images
    / --notes) for scoped in-place edits that preserve exact PowerPoint XML and untouched parts.
    """
    spTree = slide.shapes._spTree
    for child in list(spTree):
        tag = child.tag.split("}")[-1]
        if tag in ("sp", "pic", "graphicFrame", "grpSp", "cxnSp"):
            spTree.remove(child)
    root = slide._element
    for node in root.xpath("./p:timing | ./p:transition"):
        root.remove(node)
    live = {
        v
        for node in root.iter()
        for k, v in node.attrib.items()
        if k.startswith("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}")
    }
    for rid, rel in list(slide.part.rels.items()):
        kind = rel.reltype.rsplit("/", 1)[-1]
        if kind == "slideLayout" or (kind == "notesSlide" and keep_notes) or rid in live:
            continue
        slide.part.drop_rel(rid)
    if not keep_notes:
        slide.part.__dict__.pop("notes_slide", None)


def backup_pptx(pptx_path: Path, backup_dir: Optional[Path] = None) -> Path:
    """
    Create a timestamped, non-destructive backup of the CURRENT live .pptx file on disk.
    Never overwrites an existing backup file.
    """
    src = Path(pptx_path).resolve()
    if not src.exists():
        raise FileNotFoundError(f"Cannot back up missing file: {src}")
    bdir = Path(backup_dir).resolve() if backup_dir else (src.parent / ".backups")
    bdir.mkdir(parents=True, exist_ok=True)
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    dest = bdir / f"{src.stem}_{ts}{src.suffix}"
    n = 1
    while True:
        try:
            with atomic(dest, ".pptx", src, fresh=True) as tmp:
                shutil.copy2(src, tmp)
            return dest
        except FileExistsError:
            dest = bdir / f"{src.stem}_{ts}_{n}{src.suffix}"
            n += 1


def open_for_incremental_edit(
    pptx_path: Path, backup_dir: Optional[Path] = None
) -> Tuple[Presentation, Path]:
    """
    Safe entry point when custom Python code must open an existing .pptx:
    1. Backs up the CURRENT live file on disk with a timestamp (never a stale hardcoded backup).
    2. Loads the live file directly; caller should save to a NEW output path via deck.save_deck().
    """
    src = Path(pptx_path).resolve()
    bak = backup_pptx(src, backup_dir=backup_dir)
    return Presentation(str(src)), bak



def add_flow_diagram(slide, x: float, y: float, w: float, h: float, nodes: Sequence[dict], *, palette: Optional[dict] = None) -> None:
    """Add a native editable horizontal/serpentine workflow diagram."""
    from diagrams import render_diagram

    render_diagram(slide, {"kind": "flow", "nodes": list(nodes)}, (x, y, w, h), palette or PALETTE_DEFAULT)


def add_timeline_diagram(slide, x: float, y: float, w: float, h: float, events: Sequence[dict], *, palette: Optional[dict] = None) -> None:
    """Add a native editable horizontal milestone timeline."""
    from diagrams import render_diagram

    render_diagram(slide, {"kind": "timeline", "events": list(events)}, (x, y, w, h), palette or PALETTE_DEFAULT)


def add_layers_diagram(slide, x: float, y: float, w: float, h: float, layers: Sequence[dict], *, palette: Optional[dict] = None) -> None:
    """Add a native editable stacked system architecture diagram."""
    from diagrams import render_diagram

    render_diagram(slide, {"kind": "layers", "layers": list(layers)}, (x, y, w, h), palette or PALETTE_DEFAULT)


def add_compare_diagram(slide, x: float, y: float, w: float, h: float, columns: Sequence[dict], *, palette: Optional[dict] = None) -> None:
    """Add a native editable multi-column comparison diagram."""
    from diagrams import render_diagram

    render_diagram(slide, {"kind": "compare", "columns": list(columns)}, (x, y, w, h), palette or PALETTE_DEFAULT)
