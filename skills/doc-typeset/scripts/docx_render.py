"""Synced Microsoft Word (.docx) document builder with dynamic TOC, three-line tables, and NBSP unit binding."""

from __future__ import annotations

from pathlib import Path
import os
import re
import subprocess
import sys
import tempfile
from typing import List, Tuple

from doc_config import ADMONITION_META, FONT_PACKS, find_pandoc, resolve_options
from md_preprocess import parse_frontmatter, preprocess_admonitions_md
from doc_config import _visual_len

# ---------------------------------------------------------------------------
# Synced Word (.docx) Builder (Pandoc -> python-docx with dynamic TOC & Section Break)
# ---------------------------------------------------------------------------

def build_docx(
    input_md: Path,
    output_docx: Path,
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
    resume_style: str = "auto",
    margin_tb: float | None = None,
    margin_lr: float | None = None,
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

    md_text = markdown_text if markdown_text is not None else input_md.read_text(encoding="utf-8")
    meta, md_no_fm = parse_frontmatter(md_text)
    doc_title = meta.get("title", "").strip() or meta.get("name", "").strip() or input_md.stem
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
        resume_style_opt=resume_style,
    )
    is_resume = opts["preset"] == "resume" and not layout
    eff_margin_tb = margin_tb if margin_tb is not None else (13.0 if opts["preset"] == "resume" else 28.0)
    eff_margin_lr = margin_lr if margin_lr is not None else (15.0 if opts["preset"] == "resume" else 30.0)
    eff_theme = str(opts["theme"])
    eff_font_pack = str(opts["font_pack"])
    eff_callout_style = str(opts["callout_style"])
    fp = FONT_PACKS[eff_font_pack]
    use_toc = bool(opts["toc"])
    use_header = bool(opts["header"])
    indent = str(opts["indent"]).lower()
    unit = indent[-2:]
    body_pt = (layout or {}).get("body", {}).get("pt", 9.5 if is_resume else 12)
    indent_pt = float(indent[:-2]) * {"pt": 1, "em": body_pt, "mm": 72/25.4, "cm": 72/2.54, "in": 72}[unit]

    business = opts["preset"] in ("brief","decision")
    BLACK = "000000"
    ACCENT = "1E3A5F" if eff_theme == "slate" else BLACK
    if business and eff_theme!="black": ACCENT="135548" if opts["preset"]=="decision" else "173B61"
    if is_resume and eff_theme != "black":
        if opts["resume_style"] == "editorial":
            ACCENT = "135548"
        elif opts["resume_style"] == "modern":
            ACCENT = "3182CE"
    if is_resume:
        raw_acc = meta.get("accent_color", meta.get("accent", "")).strip()
        if re.fullmatch(r"#[0-9a-fA-F]{6}", raw_acc):
            ACCENT = raw_acc[1:].upper()
    GRAY_HDR = "333333"
    GRAY_RULE = "94A3B8"
    CODE_BG = "FAFAFA"
    def family(role):
        if sys.platform.startswith("linux"):
            return "Noto Serif CJK SC" if fp[f"docx_{role}_win"] == "SimSun" else "Noto Sans CJK SC"
        return fp[f"docx_{role}_mac" if sys.platform == "darwin" else f"docx_{role}_win"]

    CH_BODY = meta.get("body_font", "").strip() or family("body")
    CH_HEAD = meta.get("heading_font", "").strip() or family("head")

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
                return f"![{alt_txt}](<{out_png.as_posix()}>)"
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
    printable_mm = page["width"] - page["left"] - page["right"] if page else 210.0 - 2 * eff_margin_lr
    sec0 = d.sections[0]
    sec0.page_width = Mm(210)
    sec0.page_height = Mm(297)
    sec0.left_margin = sec0.right_margin = Mm(eff_margin_lr)
    sec0.top_margin = sec0.bottom_margin = Mm(eff_margin_tb)
    sec0.header_distance = Mm(10 if is_resume else 15)
    sec0.footer_distance = Mm(10 if is_resume else 15)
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
    if is_resume:
        for nm in ("Normal","Body Text","First Paragraph","Compact"):
            if nm in d.styles:
                st = d.styles[nm]
                set_font(st, 9.5, ch=CH_BODY, color="1F2937")
                pf = st.paragraph_format
                pf.line_spacing = Pt(13.8)
                pf.line_spacing_rule = LS.AT_LEAST
                pf.space_before = Pt(0)
                pf.space_after = Pt(2)
                pf.first_line_indent = Pt(0)
                pf.alignment = A.LEFT
        cfg_style("Title", 18, fixed_line=23, before=0, after=2, ch=CH_HEAD, bold=True, color=ACCENT)
        cfg_style("Subtitle", 10, fixed_line=14, before=0, after=3, ch=CH_BODY, color=GRAY_HDR)
        cfg_style("Heading 1", 11.2, fixed_line=16, before=8, after=3, ch=CH_HEAD, bold=True, color=ACCENT)
        cfg_style("Heading 2", 9.8, fixed_line=14, before=5, after=1.5, ch=CH_HEAD, bold=True, color="111827")
        cfg_style("Heading 3", 9.4, fixed_line=13.5, before=3.5, after=1, ch=CH_HEAD, bold=True, color=GRAY_HDR)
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

    if is_resume and d.paragraphs:
        r_name = meta.get("name", "").strip() or doc_title
        r_role = meta.get("role", meta.get("target", "")).strip() or meta.get("subtitle", "").strip()
        show_labels = meta.get("contact_labels", meta.get("contact-labels", "")).strip().lower() in (
            "1", "true", "yes", "on"
        )
        r_phone = meta.get("phone", meta.get("tel", "")).strip()
        r_email = meta.get("email", meta.get("mail", "")).strip()
        r_contacts = [
            v for v in (
                (f"联系电话：{r_phone}" if show_labels else r_phone) if r_phone else "",
                (f"邮箱：{r_email}" if show_labels else r_email) if r_email else "",
                meta.get("age", "").strip(),
                meta.get("github", "").strip(),
                meta.get("website", meta.get("blog", meta.get("homepage", ""))).strip(),
                meta.get("linkedin", "").strip(),
                meta.get("location", meta.get("city", "")).strip(),
                meta.get("availability", meta.get("status", "")).strip(),
            ) if v
        ]
        header_align = A.LEFT
        anchor = d.paragraphs[0]
        if anchor.style.name != "Title":
            t_p = insert_para_before(anchor, r_name, style="Title")
            t_p.alignment = header_align
            t_p.paragraph_format.first_line_indent = Pt(0)
            if r_role:
                s_p = insert_para_before(anchor, r_role, style="Subtitle")
                s_p.alignment = header_align
                s_p.paragraph_format.first_line_indent = Pt(0)
        if r_contacts:
            c_p = insert_para_before(anchor, "  |  ".join(r_contacts), style="Normal")
            c_p.alignment = header_align
            c_p.paragraph_format.first_line_indent = Pt(0)
            c_p.paragraph_format.space_after = Pt(4)
            for run in c_p.runs:
                set_font(run, 8.8, ch=CH_BODY, color=GRAY_HDR)

    for p in list(d.paragraphs[:8]):
        txt = p.text.strip()
        if p.style.name in ("Title", "Subtitle", "Author", "Date"):
            p.alignment = A.LEFT if (business or is_resume) else A.CENTER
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
            top=str(int(Mm(eff_margin_tb).twips)),
            bottom=str(int(Mm(eff_margin_tb).twips)),
            left=str(int(Mm(eff_margin_lr).twips)),
            right=str(int(Mm(eff_margin_lr).twips)),
            header=str(int(Mm(10 if is_resume else 15).twips)),
            footer=str(int(Mm(10 if is_resume else 15).twips)),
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
            if is_resume:
                set_para_border(p, bottom={"sz": 8 if opts["resume_style"] == "classic" else 6, "space": 2, "color": ACCENT})
            else:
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

    if not is_resume:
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
    protect_units(d)
    if check_text:
        check_tracked(d, tracked, callout_prefix)
    result = word_layout.inventory(d)
    changed = [key for key in original if result[key] != original[key]]
    if changed:
        raise ValueError("Word 排版前后内容不一致，已取消写入 " + ", ".join(changed))
    d.save(output_docx)
    print(f"[DOCX] Built: {output_docx}")


def protect_units(document):
    """Bind in plain Word text nodes, including nested cells and foot/endnotes."""
    from docx.oxml import parse_xml
    from docx.oxml.ns import qn, nsmap
    from lxml import etree
    from unit_breaks import bind_units

    excluded = re.compile(r"verbatim|code|hyperlink|literal", re.I)
    names = {s.style_id: s.name or "" for s in document.styles}

    def protected(node, path):
        style = node.find(path, namespaces=nsmap)
        sid = style.get(qn("w:val"), "") if style is not None else ""
        return excluded.search(sid + " " + names.get(sid, ""))

    def apply(root):
        changed = False
        for p in root.iter(qn("w:p")):
            if protected(p, "w:pPr/w:pStyle"):
                continue
            nodes = []
            for run in p:
                if run.tag != qn("w:r") or protected(run, "w:rPr/w:rStyle"):
                    nodes.append(None)
                    continue
                for child in run:
                    if child.tag == qn("w:t"):
                        nodes.append(child)
                    elif child.tag != qn("w:rPr"):
                        nodes.append(None)
            raw = "".join((t.text or "") if t is not None else "\n" for t in nodes)
            bound = bind_units(raw)
            if raw == bound:
                continue
            offset = 0
            for t in nodes:
                if t is None:
                    offset += 1
                else:
                    end = offset + len(t.text or "")
                    t.text = bound[offset:end]
                    offset = end
            changed = True
        return changed

    apply(document.element)
    for rel in document.part.rels.values():
        if rel.is_external or rel.reltype.rsplit("/", 1)[-1] not in ("footnotes", "endnotes"):
            continue
        part = rel.target_part
        root = parse_xml(part.blob)
        if apply(root):
            part._blob = etree.tostring(root, encoding="UTF-8", xml_declaration=True, standalone=True)
