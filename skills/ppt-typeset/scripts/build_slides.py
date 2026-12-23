#!/usr/bin/env python3
# /// script
# requires-python = ">=3.10"
# dependencies = ["python-pptx>=1.0.2", "python-docx>=1.2", "pymupdf>=1.24", "pillow"]
# ///
"""Build an extractive draft from a local document, optionally using real slide layouts."""

from __future__ import annotations

import argparse
import json
import re
from copy import deepcopy
from io import BytesIO
from pathlib import Path
from zipfile import ZipFile

import ppt_kit as kit
import image_pages
import data_layout
import slide_layouts as layouts_api
from deck import guard, index, save_deck, write_json
from pptx import Presentation
from pptx.enum.shapes import PP_PLACEHOLDER as PH
from pptx.util import Inches
from sources import drafts
from story import configure
from structured import materialize, readable

STYLES = ("academic", "business", "technical")


def times(entries, total):
    if total < len(entries):
        raise ValueError("Provide at least one second per slide")
    weights = [
        max(24, sum(map(len, e["body"])))
        + 30 * int(any(k in e for k in ("figure", "gallery", "table", "chart", "code")))
        for e in entries
    ]
    quotas = [(total - len(entries)) * w / sum(weights) for w in weights]
    seconds = [1 + int(q) for q in quotas]
    for i in sorted(range(len(entries)), key=lambda i: quotas[i] % 1, reverse=True)[
        : total - sum(seconds)
    ]:
        seconds[i] += 1
    return seconds


def template_deck(path):
    """Retain native master/layout trees. Do not bring the sample slides or preview forward."""
    with ZipFile(path) as z:
        index(z, allow_empty=True)
        if any(n.endswith("vbaProject.bin") for n in z.namelist()):
            raise ValueError("Macro-enabled templates are unsupported")
        if path.suffix.lower() == ".potx":
            # python-pptx requires the presentation content type even for a template.
            buf = BytesIO()
            with ZipFile(buf, "w") as out:
                for entry in z.namelist():
                    data = z.read(entry)
                    if entry == "[Content_Types].xml":
                        data = data.replace(
                            b"presentationml.template.main+xml", b"presentationml.presentation.main+xml"
                        )
                    out.writestr(entry, data)
            buf.seek(0)
            prs = Presentation(buf)
        else:
            prs = Presentation(str(path))
    # Record active latent placeholders before removing the sample slides.
    root = prs._element
    active = {}
    for slide in prs.slides:
        for ph in slide.placeholders:
            if ph.placeholder_format.type in (PH.DATE, PH.FOOTER, PH.SLIDE_NUMBER):
                if ph._element.xpath(".//a:fld") or (
                    ph.placeholder_format.type == PH.FOOTER and ph.text.strip()
                ):
                    key = (slide.slide_layout.part.partname, ph.placeholder_format.idx)
                    copy = deepcopy(ph._element)
                    if not any(
                        k.startswith(
                            "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
                        )
                        for node in copy.iter()
                        for k in node.attrib
                    ):
                        active.setdefault(key, copy)
    prs.active_fields = active
    for item in list(root.sldIdLst):
        root.sldIdLst.remove(item)
        prs.part.drop_rel(item.rId)
    for node in root.xpath("./p:custShowLst | ./p:extLst"):
        root.remove(node)
    for rid, rel in list(prs.part.rels.items()):
        if rel.reltype.split("/")[-1] in ("slide", "commentAuthors", "tags", "customXml", "viewProps"):
            prs.part._rels.pop(rid)
    package = prs.part.package
    for rid, rel in list(package._rels.items()):
        if not rel.reltype.endswith("/officeDocument"):
            package._rels.pop(rid)
    for part in package.iter_parts():
        if part.partname.startswith("/ppt/slides/"):
            raise ValueError("Template links to old slides. Remove navigation links first.")
    return prs


def inherit(prs, layout, item, slots):
    s = prs.slides.add_slide(layout)
    for ph in layout.placeholders:
        proto = prs.active_fields.get((layout.part.partname, ph.placeholder_format.idx))
        if proto is not None:
            clone = deepcopy(proto)
            clone.xpath(".//p:cNvPr")[0].set("id", str(s.shapes._next_shape_id))
            s.shapes._spTree.insert_element_before(clone, "p:extLst")
    if layout.name in layouts_api.NAMES.values() and not slots:
        names = {p.name for p in layout.placeholders}
        if {"章节", "出处", "页码", "页标题"} <= names and (
            layout.name != "关键指标" or "metrics" in item
        ):
            return s, layouts_api.fill_generated(
                s,
                item,
                next(k for k, v in layouts_api.NAMES.items() if v == layout.name),
                len(prs.slides),
                prs.planned_count,
                wrap_prose,
            )
    return s, layouts_api.fill_external(s, item, slots)


_UNIT_TOKEN_RE = re.compile(
    r"\d+(?:\.\d+)?[ \u00A0]?(?:m|cm|mm|km|kg|g|ms|s|min|h|Hz|kHz|MHz|GHz|KB|MB|GB|TB|px|pt|%|‰|"
    r"米|厘米|毫米|千米|公里|克|千克|秒|分|时|天|年|月|日|倍|人|个|次|元)(?![A-Za-z0-9])"
)


def wrap_prose(text, width, size):
    """Break dense CJK lines at phrase boundaries without splitting number+unit or stranding punctuation."""
    import unicodedata

    def extent(s):
        return sum(1 if unicodedata.east_asian_width(c) in "WF" else 0.53 for c in s)

    limit = (width - 0.12) * 72 / size
    if not re.search(r"[\u3400-\u9fff]", text):
        return text
    lines = []
    while extent(text) > limit:
        protected = [(m.start(), m.end()) for m in _UNIT_TOKEN_RE.finditer(text)]

        def inside_protected(pos):
            return any(a < pos < b for a, b in protected)

        cuts = [
            m.end()
            for m in re.finditer(r"[。！？，；、]", text)
            if limit * 0.42 <= extent(text[: m.end()]) <= limit and not inside_protected(m.end())
        ]
        if not cuts:
            # Fallback: break before a protected number+unit token or safe character boundary
            pos = 0
            acc = 0.0
            for idx_c, ch in enumerate(text):
                acc += 1 if unicodedata.east_asian_width(ch) in "WF" else 0.53
                if acc > limit:
                    pos = idx_c
                    break
            if pos <= 0 or pos >= len(text) - 1:
                break
            for a, b in protected:
                if a < pos < b and a > 0:
                    pos = a
                    break
            while pos > 1 and text[pos] in "，。！？；：、）】》」』”’":
                pos -= 1
            if pos <= 1 or extent(text[pos:]) < 1.5:
                break
            lines.append(text[:pos])
            text = text[pos:]
            continue
        point = cuts[-1]
        if extent(text[point:]) < 3 and len(cuts) > 1:
            point = cuts[-2]
        lines.append(text[:point])
        text = text[point:]
    return "\n".join(lines + [text])


def _template_accent(template_path: Path) -> str | None:
    """Extract a saturated primary accent1 hex color from an external template's theme XML."""
    import xml.etree.ElementTree as ET

    with ZipFile(template_path) as z:
        theme_parts = sorted(n for n in z.namelist() if n.startswith("ppt/theme/theme") and n.endswith(".xml"))
        for part in theme_parts:
            root = ET.fromstring(z.read(part))
            for tag in ("accent1", "dk2"):
                node = root.find(f".//{{http://schemas.openxmlformats.org/drawingml/2006/main}}{tag}")
                if node is None:
                    continue
                srgb = node.find("{http://schemas.openxmlformats.org/drawingml/2006/main}srgbClr")
                if srgb is not None:
                    val = (srgb.get("val") or "").upper()
                    if re.fullmatch(r"[0-9A-F]{6}", val) and val not in ("000000", "FFFFFF"):
                        return val
    return None


def evidence(slide, item, rect, palette=None):
    x, y, w, h = rect
    accent = data_layout.color(item, (palette or kit.PALETTE_DEFAULT)["primary"])
    if "code" in item:
        font = min(
            14,
            h * 72 / (max(1, len(item["code"].splitlines())) * 1.55),
            w * 72 / (max(map(len, item["code"].splitlines())) * 0.62 + 1),
        )
        if font < 9:
            raise ValueError("Code is too wide. Shorten lines before export.")
        # Do not interpret literal code as subscript markup.
        box = kit.add_textbox(slide, x, y, w, h)
        box.name = "Source Code"
        box.text_frame.word_wrap = False
        for i, line in enumerate(item["code"].splitlines()):
            para = box.text_frame.add_paragraph() if i else box.text_frame.paragraphs[0]
            run = para.add_run()
            run.text = line
            kit.style_run(
                run,
                font,
                kit.PALETTE_DEFAULT["slate"],
                sans_font="Consolas" if line.isascii() else kit.DEFAULT_SANS,
            )
    elif "diagram" in item:
        from diagrams import render_diagram

        pal = dict(palette or kit.PALETTE_DEFAULT)
        pal["primary"] = accent
        render_diagram(slide, item["diagram"], rect, pal)
    elif "figure" in item:
        image_pages.picture(slide, item["figure"], rect, item)
    elif "table" in item:
        if item.get("caption"):
            kit.add_textbox(
                slide, x, y, w, 0.45, item["caption"], 15, kit.PALETTE_DEFAULT["slate"], True
            )
            y += 0.55
            h -= 0.55
        rows = item["table"]
        if not rows or any(len(r) != len(rows[0]) for r in rows):
            raise ValueError("Review uneven source table")
        if h < 0.36 * len(rows):
            raise ValueError("Insufficient table height. Use fewer rows or a separate page")
        selected = [i for i, row in enumerate(rows) if i and row[0] == item.get("emphasize")]
        subtle = kit.RGBColor(*(round(244 + 0.04 * c) for c in accent))
        tab = kit.add_three_line_table(
            slide,
            x,
            y,
            w,
            min(h, len(rows) * 0.72),
            rows,
            font_size=14,
            highlight_rows=selected,
            accent=accent,
            accent_soft=subtle,
        )
        if item.get("tone") == "vivid":
            for cell in tab.rows[0].cells:
                cell.fill.solid()
                cell.fill.fore_color.rgb = accent
                for para in cell.text_frame.paragraphs:
                    for run in para.runs:
                        run.font.color.rgb = data_layout.contrast(accent)
    elif "chart" in item:
        chart = kit.add_chart(slide, x, y, w, h, **item["chart"])
        if "accent" in item and item["chart"]["kind"] in ("column", "bar") and len(chart.series) == 1:
            series = chart.series[0]
            series.format.fill.solid()
            series.format.fill.fore_color.rgb = kit.RGBColor.from_string(item["accent"])
        if "source_rows" in item and item["chart"]["kind"] in ("column", "bar"):
            from pptx.enum.chart import XL_LABEL_POSITION
            from pptx.util import Pt

            if palette and not item.get("external_template") and len(chart.series) == 2:
                for series, key in zip(chart.series, ("muted", "primary")):
                    series.format.fill.solid()
                    series.format.fill.fore_color.rgb = palette[key]
            if len(chart.series) <= 2 and len(item["source_rows"]) <= 7:
                plot = chart.plots[0]
                plot.has_data_labels = True
                plot.gap_width = 65
                labels = plot.data_labels
                labels.position = XL_LABEL_POSITION.OUTSIDE_END
                labels.number_format = "General"
                labels.font.size = Pt(12)
                labels.font.bold = True
                chart.category_axis.tick_labels.font.size = Pt(12)
        if item.get("emphasize"):
            data_layout.highlight_chart(chart, item, accent)


def speech(item, seconds):
    source = " · ".join(dict.fromkeys(filter(None, [item["source"], item.get("credit"), *item["refs"]])))
    if item.get("highlight"):
        source += "\n重点　" + "　".join(item["highlight"])
    if item.get("indicators"):
        source += "\n" + "\n".join(
            "　".join(row[k] for k in ("label", "value", "detail") if k in row)
            for row in item["indicators"]
        )
    if item.get("script"):
        return f"建议 {seconds} 秒\n{item['script']}\n\n来源　{source}"
    title = item["title"]
    lines = item["body"]
    question = f"「{title}」的结论适用于哪些条件？"
    if "table" in item:
        table = item["table"]
        question = f"表中「{table[0][-1]}」的统计口径是什么？" if table else question
    elif image_pages.images(item):
        question = f"图中哪些细节支持「{title}」？"
    elif "chart" in item:
        question = "这张图的类别、单位和比较基准如何确定？"
    cue = "\n".join(lines) or f"请看「{title}」中的图表。"
    if "table" in item and item["table"] and len(item["table"]) > 1:
        row = item["table"][1]
        cue = (
            "先看表里的第一组记录。"
            + "，".join(f"{k}为{v}" for k, v in zip(item["table"][0], row))
            + "。\n"
            + cue
        )
    elif "chart" in item:
        cue = "请先对照图中的" + "、".join(item["chart"]["series"]) + "。\n" + cue
    elif len(lines) > 1:
        cue = "先看这一点。" + cue
    if item.get("metrics"):
        cue += "\n" + "。".join(label + " " + value for value, label in item["metrics"])
    if item.get("code"):
        cue += "\n" + item["code"]
    if item.get("supplement"):
        cue += "\n" + "\n".join(item["supplement"])
    if item.get("omitted"):
        cue += "\n补充材料　" + "".join(item["omitted"])
    return readable(
        f"建议 {seconds} 秒\n{cue}\n\n备选提问　{question}\n来源　{source}", item.get("equations", [])
    )


def _auto_fit_pass(path: Path, source: Path, template: Path | None) -> int:
    """Bounded self-healing reflow (max 2 passes) for overflow or shape-box overlap on built decks."""
    from check_pptx import audit_pptx
    from office_check import check as pkg_check

    fixed_slides = 0
    for _attempt in range(2):
        rep = audit_pptx(path, set(), require_notes=False)
        target_issues = [
            i for i in rep["issues"] if i["code"] in ("POSSIBLE_OVERFLOW", "POSSIBLE_OVERLAP")
        ]
        if not target_issues:
            break
        prs = Presentation(str(path))
        slide_h = prs.slide_height / 914400
        touched = False
        for issue in target_issues:
            s_idx = issue["slide"] - 1
            if not (0 <= s_idx < len(prs.slides)):
                continue
            slide = prs.slides[s_idx]
            if issue["code"] == "POSSIBLE_OVERFLOW":
                target_name = issue["message"]
                for sh in slide.shapes:
                    if sh.name == target_name and sh.has_text_frame:
                        for p in sh.text_frame.paragraphs:
                            for r in p.runs:
                                if r.font.size and r.font.size.pt > 11.5:
                                    r.font.size = kit.Pt(max(11.0, round(r.font.size.pt * 0.88, 1)))
                                    touched = True
                            if p.font.size and p.font.size.pt > 11.5:
                                p.font.size = kit.Pt(max(11.0, round(p.font.size.pt * 0.88, 1)))
                                touched = True
            elif issue["code"] == "POSSIBLE_OVERLAP" and " / " in issue["message"]:
                a_name, b_name = issue["message"].split(" / ", 1)
                sh_a = next((s for s in slide.shapes if s.name == a_name), None)
                sh_b = next((s for s in slide.shapes if s.name == b_name), None)
                if sh_a is not None and sh_b is not None and all(
                    v is not None for v in (sh_a.top, sh_a.height, sh_b.top, sh_b.height)
                ):
                    upper, lower = (sh_a, sh_b) if sh_a.top <= sh_b.top else (sh_b, sh_a)
                    u_bot = (upper.top + upper.height) / 914400
                    l_top = lower.top / 914400
                    l_h = lower.height / 914400
                    overlap = u_bot - l_top
                    if 0.02 < overlap < 2.2:
                        shift = overlap + 0.08
                        avail_below = max(0.0, slide_h - 0.35 - (l_top + l_h))
                        if shift <= avail_below:
                            lower.top = Inches(l_top + shift)
                            touched = True
                        elif l_h - shift >= 1.2:
                            lower.top = Inches(l_top + shift)
                            lower.height = Inches(l_h - shift)
                            touched = True
        if not touched:
            break
        trial = path.with_name(path.stem + ".autofit.pptx")
        try:
            save_deck(prs, trial, source, template)
            if not pkg_check(trial):
                new_rep = audit_pptx(trial, set(), require_notes=False)
                new_cnt = sum(
                    1
                    for i in new_rep["issues"]
                    if i["code"] in ("POSSIBLE_OVERFLOW", "POSSIBLE_OVERLAP")
                )
                if new_cnt < len(target_issues):
                    trial.replace(path)
                    fixed_slides += len({i["slide"] for i in target_issues})
                    continue
        finally:
            trial.unlink(missing_ok=True)
        break
    return fixed_slides


def build(
    entries,
    path,
    *,
    source,
    template=None,
    layout=None,
    style=None,
    palette=None,
    seconds=None,
    layouts=None,
    auto_fit=False,
    slots=None,
    template_text=None,
    example=None,
    tone="auto",
):
    if tone not in data_layout.TONES:
        raise ValueError("Invalid tone")
    if not entries:
        raise ValueError("Provide at least one slide")
    if (layout or layouts or slots or template_text is not None) and not template:
        raise ValueError("--layout requires --template")
    if (example is not None or any("example" in e for e in entries)) and not template:
        raise ValueError("Example pages require --template")
    prs = template_deck(template) if template else Presentation()
    if template:
        from template_text import update_master_text
        from example_slides import candidates, decorate, pick_auto_example

        with ZipFile(template) as z:
            wh, pages = index(z, allow_empty=True)
            inventory = candidates(z, pages, wh)
        auto_example_enabled = (
            example in (None, "auto")
            and not layout
            and not layouts
            and not slots
        )
        if example == "none":
            auto_example_enabled = False
            example = None
        elif example == "auto":
            example = None
        if (
            any(r["suggested"] or r.get("cover_suggested") for rows in inventory.values() for r in rows)
            and not example
            and not auto_example_enabled
            and not any(e.get("example") for e in entries)
        ):
            print(
                "Template artwork lives on sample slides. Review example_art and use --example auto or --example N to keep it."
            )

        retained, counts = update_master_text(prs, {} if template_text is None else template_text)
        if retained:
            print(
                f"Review {len(retained)} fixed template paragraph(s) in the master/layout inventory before sharing."
            )
        if counts:
            print(f"Updated {sum(counts.values())} template paragraph(s).")
    prs.planned_count = len(entries)
    style = style or layouts_api.select_style(entries, source)
    if template is None and style is not None and style not in STYLES:
        raise ValueError(f"Unknown design style {style!r}")
    tone_palette = bool(palette)
    if not template:
        palette = (
            palette
            or {"business": "forest_jade", "technical": "deep_navy", "academic": "swiss_slate"}[style]
        )
        prs.slide_width = Inches(40 / 3)
        prs.slide_height = Inches(7.5)
        kit.set_theme_fonts(prs)
    tpl_accent = _template_accent(template) if template and not palette else None
    colors = kit.get_palette(palette or "swiss_slate")
    if tpl_accent:
        colors["primary"] = kit.RGBColor.from_string(tpl_accent)
    if not template:
        builtins = layouts_api.install(prs, style, colors)
    slots = slots or {}
    if not isinstance(slots, dict) or not set(slots) <= set(map(str, range(1, len(entries) + 1))) | {
        "default"
    }:
        raise ValueError("Map placeholder indices by slide number or default")
    layouts = layouts or {}
    if not isinstance(layouts, dict) or any(
        key not in {str(i + 1) for i in range(len(entries))} or not isinstance(v, str)
        for key, v in layouts.items()
    ):
        raise ValueError("Expected a slide number to layout mapping")
    plan = []
    if any("duration" in e for e in entries):
        if not all(type(e.get("duration")) == int and e["duration"] > 0 for e in entries):
            raise ValueError("Specify positive durations for all slides")
        durations = [e["duration"] for e in entries]
        if seconds is not None and sum(durations) != seconds:
            raise ValueError("Plan time differs from --seconds")
    else:
        durations = times(entries, 45 * len(entries) if seconds is None else seconds)
    for n, (item, duration) in enumerate(zip(entries, durations), 1):
        item = dict(item)
        item.setdefault("tone", tone)
        if (
            item.get("metrics")
            and item["tone"] != "auto"
            and "indicators" not in item
            and not slots.get(str(n), slots.get("default"))
        ):
            pairs = item["metrics"]
            if (
                not isinstance(pairs, list)
                or not 1 <= len(pairs) <= 2
                or any(not isinstance(pair, list) or len(pair) != 2 for pair in pairs)
            ):
                raise ValueError("Use one or two focus pairs")
            item["indicators"] = [{"value": v, "label": label} for v, label in item.pop("metrics")]
            if item.get("role") == "focus":
                item.pop("role")
        data_layout.validate(item)
        if (
            item["tone"] != "auto"
            and "accent" not in item
            and not slots.get(str(n), slots.get("default"))
        ):
            if palette and (template or tone_palette):
                item["accent"] = str(kit.get_palette(palette)["primary"])
            elif tpl_accent:
                item["accent"] = tpl_accent
        if template:
            item["external_template"] = True
        asset = any(k in item for k in ("chart", "table", "figure", "gallery", "code", "diagram"))
        role = layouts_api.role_for(item, n, len(entries), style)
        selected = item.get("example", example)
        auto_keep = None
        if (
            template
            and selected is None
            and auto_example_enabled
            and "keep_shapes" not in item
        ):
            selected, auto_keep = pick_auto_example(pages, inventory, role)
            if selected is not None and auto_keep:
                item["example"] = selected
                item["keep_shapes"] = auto_keep
                if n == 1:
                    print(
                        f"Auto-preserved template artwork from sample slide {selected} (shape IDs {auto_keep}); pass --example none to disable."
                    )
        elif selected is not None:
            if (
                type(selected) != int
                or selected < 1
                or selected > len(pages)
                or pages[selected - 1]["hidden"]
            ):
                raise ValueError("Select a visible, existing example slide")
            item["example"] = selected
        if "keep_shapes" in item and selected is None:
            raise ValueError("keep_shapes requires an example slide")
        if "metrics" in item:
            metrics = item["metrics"]
            if (
                asset
                or not isinstance(metrics, list)
                or not 1 <= len(metrics) <= 2
                or not all(
                    isinstance(pair, list)
                    and len(pair) == 2
                    and all(isinstance(t, str) and t.strip() for t in pair)
                    for pair in metrics
                )
            ):
                raise ValueError("Use one or two [value, label] pairs on a text-only slide")
        bindings_requested = bool(slots.get(str(n), slots.get("default", {})))
        visual = bool(
            selected
            or "indicators" in item
            or "diagram" in item
            or (item["tone"] != "auto" and not bindings_requested and not item.get("metrics"))
            or "gallery" in item
            or any(k in item for k in ("highlight", "region", "ink", "accent", "visual"))
        )
        bindings = slots.get(str(n), slots.get("default", {}))
        if visual:
            from deck import related

            if bindings or (selected and layouts.get(str(n), layout)):
                raise ValueError("Choose visual composition or manual layout/slot bindings")
            if selected:
                page = pages[selected - 1]
                with ZipFile(template) as z:
                    target = related(z, page["part"], "slideLayout")
                    native = next(
                        (
                            candidate
                            for master in prs.slide_masters
                            for candidate in master.slide_layouts
                            if str(candidate.part.partname).lstrip("/") == target
                        ),
                        None,
                    )
                    if native is None:
                        raise ValueError("Example does not reference an available layout")
                    slide = prs.slides.add_slide(native)
                    item["kept_art"] = decorate(
                        z, slide, page, inventory[selected], item.get("keep_shapes")
                    )
            else:
                choice = layouts.get(str(n), layout)
                if template:
                    native = (
                        layouts_api.match_layout(prs, choice)
                        if choice
                        else image_pages.visual_layout(prs)
                    )
                else:
                    native = builtins["picture" if image_pages.images(item) else "content"]
                slide = prs.slides.add_slide(native)
            rect = image_pages.compose(prs, slide, item, role, colors["primary"], wrap_prose)
        elif template:
            native = layouts_api.choose(prs, item, role, layouts.get(str(n), layout))
            slide, rect = inherit(prs, native, item, slots.get(str(n), slots.get("default", {})))
        else:
            slide = prs.slides.add_slide(builtins[role])
            rect = layouts_api.fill_generated(slide, item, role, n, len(entries), wrap_prose)
        if asset and not rect:
            raise ValueError(f"Slide {n} requires a media layout")
        if rect != "inserted":
            evidence(slide, item, rect or (0, 0, 0, 0), colors)
        for ph in list(slide.placeholders):
            if (
                ph.has_text_frame
                and not ph.text.strip()
                and ph.placeholder_format.type not in layouts_api.META
            ):
                layouts_api.drop(ph)
        equations = item.get("equations", [])
        materialize(slide, equations)
        notes = speech(item, duration)
        kit.add_notes(slide, notes)

        def clean(value):
            if isinstance(value, str):
                return readable(value, equations)
            if isinstance(value, list):
                return [clean(t) for t in value]
            return value

        plan.append(
            dict(
                slide=n,
                seconds=duration,
                notes=notes,
                layout=slide.slide_layout.name,
                design="template" if template else style,
                pictures=image_pages.image_info(item),
                **{k: clean(v) for k, v in item.items() if k not in ("figure", "gallery", "equations")},
            )
        )
    sidecar = path.with_suffix(".script.json")
    guard(sidecar, ".json", source, template, fresh=True)
    save_deck(prs, path, source, template)
    if auto_fit:
        repaired = _auto_fit_pass(path, source, template)
        if repaired:
            print(f"Auto-fit refined layout geometry on {repaired} slide(s).")
    write_json(sidecar, plan, source, template)
    return plan


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("source", type=Path)
    ap.add_argument("-o", "--output", required=True, type=Path)
    ap.add_argument("--mode", choices=("talk", "reading"), default="talk")
    ap.add_argument("--layouts", type=Path, help="JSON slide to master:layout overrides")
    ap.add_argument("--template", type=Path)
    ap.add_argument(
        "--example",
        default=None,
        help="Reuse template sample artwork: 'auto' (default with --template), 'none', or 1-based slide index",
    )
    ap.add_argument("--image-group", choices=("auto", "single", "pair", "triple"), default="auto")
    ap.add_argument(
        "--scenario",
        choices=("briefing", "lesson"),
        help="Use the first explicit key finding to open, or preserve the teaching sequence",
    )
    ap.add_argument(
        "--image-variants", action="store_true", help="Compare photo positions in a fresh directory"
    )
    ap.add_argument("--layout", help="Unique layout name or one-based master:layout")
    ap.add_argument(
        "--template-text", type=Path, help="Exact replacements of static master/layout paragraphs"
    )
    ap.add_argument("--slots", type=Path, help="Map existing template slots by placeholder idx")
    ap.add_argument("--credit", help="Short display source, detailed locators stay in notes")
    ap.add_argument(
        "--image-fit", choices=("contain", "cover"), default="contain", help="Picture placeholder fit"
    )
    ap.add_argument(
        "--plan", type=Path, help="JSON page directions, notes, timing and explicit chart conversion"
    )
    ap.add_argument("--focus", type=Path, help="JSON with up to two [value, label] pairs per slide")
    ap.add_argument(
        "--tone", choices=data_layout.TONES, help="Visual emphasis, independent of subject style"
    )
    ap.add_argument(
        "--compare-tones",
        action="store_true",
        help="Render plain and vivid variants using identical content and template",
    )
    ap.add_argument("--style", choices=STYLES, default=None)
    ap.add_argument(
        "--palette",
        choices=tuple(kit.PALETTES.keys()),
        default=None,
        help="Named color palette (default by style or .typeset.yaml)",
    )
    ap.add_argument(
        "--no-config", action="store_true", help="Ignore project/user .typeset.yaml defaults"
    )
    ap.add_argument("--seconds", type=int)
    ap.add_argument(
        "--auto-fit",
        action="store_true",
        help="Run up to 2 bounded post-build reflow passes to resolve overflow or placeholder overlap",
    )
    ap.add_argument("--sample", action="store_true", help="Compare only dense and data-heavy pages")
    ap.add_argument("--bibliography", type=Path, help="Local BibTeX for citation display only")
    ap.add_argument(
        "--compare",
        action="store_true",
        help="Output a new directory containing three styles and previews",
    )
    ap.add_argument("--engine", choices=("auto", "powerpoint", "libreoffice"), default="auto")
    args = ap.parse_args()
    if sum(map(bool, (args.template, args.style, args.compare))) > 1:
        ap.error("Choose one of --style, --template and --compare")
    if (args.layouts or args.layout or args.slots or args.template_text) and not args.template:
        ap.error("Layout arguments require --template")
    if args.compare_tones and (
        args.compare or args.image_variants or args.sample or args.slots or args.tone
    ):
        ap.error("Use --compare-tones without other comparisons, manual slots or --tone")
    if args.image_variants and (args.compare or args.sample or args.slots):
        ap.error("Image variants are a separate comparison without manual slots")
    if args.example is not None and not args.template:
        ap.error("--example requires --template")
    if args.example is not None:
        raw_ex = str(args.example).strip().lower()
        if raw_ex in ("auto", "none"):
            args.example = raw_ex
        elif raw_ex.isdigit() and int(raw_ex) >= 1:
            args.example = int(raw_ex)
        else:
            ap.error("--example must be 'auto', 'none', or a positive slide number")
    # A manual placeholder map is one-to-one unless the caller requests a gallery.
    entries = drafts(
        args.source,
        args.mode,
        "single" if args.slots and args.image_group == "auto" else args.image_group,
    )
    for entry in entries:
        if entry.get("unresolved_images"):
            print(f"Review {len(entry['unresolved_images'])} unavailable image(s) at {entry['source']}")
        entry.update(credit=args.credit or "", fit=args.image_fit)
        if image_pages.images(entry):
            lines = entry["body"]
            credits = [
                t for t in lines if re.match(r"^(?:来源|图源|资料来源|图片来源|Source)[：:　 ]", t, re.I)
            ]
            if (
                credits
                and not args.credit
                and len(credits) == 1
                and len(credits[0]) <= 64
                and (not args.template or args.example or "gallery" in entry)
            ):
                entry["credit"] = credits[0]
                entry["body"] = [line for line in lines if line != credits[0]]
    if args.focus:
        data = json.loads(args.focus.read_text(encoding="utf-8"))
        if not isinstance(data, dict):
            ap.error("--focus needs a page to metrics object")
        for num, metrics in data.items():
            if num not in set(map(str, range(1, len(entries) + 1))):
                ap.error(f"Invalid focus page {num}")
            entry = entries[int(num) - 1]
            if any(k in entry for k in ("chart", "figure", "gallery", "table", "code")):
                ap.error("Use a text-only page for --focus")
            entry["metrics"] = metrics
    if args.plan:
        configure(entries, json.loads(args.plan.read_text(encoding="utf-8-sig")))
    for e in entries:
        if "point" in e and e["fit"] != "cover":
            ap.error("A focus point requires --image-fit cover")
    if args.scenario:
        if args.layouts or args.slots:
            ap.error("Do not mix scenario ordering with slide-index overrides")
        for i, e in enumerate(entries, 1):
            e["original_page"] = i
        if args.scenario == "briefing":
            pos = next(
                (
                    i
                    for i, e in enumerate(entries)
                    if "highlight" in e or "metrics" in e or "indicators" in e
                ),
                None,
            )
            if pos is None:
                ap.error("Briefing requires an explicit highlight or focus")
            start = int(entries[0].get("role") == "cover")
            if pos > start:
                entries.insert(start, entries.pop(pos))
        else:
            for e in entries:
                if "gallery" in e:
                    e.setdefault("visual", "compare")
                elif "figure" in e:
                    e.setdefault("visual", "left")
    if args.bibliography:
        from structured import bind_citations

        bind_citations(entries, args.bibliography)
    if args.sample:
        if not args.compare:
            ap.error("--sample requires --compare")
        dense = max(range(len(entries)), key=lambda i: len("".join(entries[i]["body"])))
        data = max(
            range(len(entries)),
            key=lambda i: len(entries[i].get("table", [])) + int("chart" in entries[i]),
        )
        entries = [entries[i] for i in sorted({dense, data})]
        if args.plan:
            args.seconds = None
    cfg = {} if args.no_config else kit.load_typeset_config(args.source.parent, section="ppt")
    tone = args.tone or cfg.get("tone", "auto")
    if tone not in data_layout.TONES:
        ap.error("Unknown tone in configuration")
    eff_palette = args.palette or cfg.get("palette")
    if eff_palette and eff_palette not in kit.PALETTES:
        ap.error(f"Unknown palette in config: {eff_palette}")
    eff_style = (
        args.style
        or (cfg.get("style") if cfg.get("style") in STYLES else None)
        or layouts_api.select_style(entries, args.source)
    )
    if args.image_variants or args.compare_tones:
        from inspect_pptx import inspect

        if args.image_variants and not any(image_pages.images(e) for e in entries):
            ap.error("No image pages to compare")
        args.output.mkdir(parents=True)
        variants = (
            ("left", "right", "top") if any("figure" in e for e in entries) else ("compare", "top")
        )
        if args.compare_tones:
            variants = ("plain", "vivid")
        for variant in variants:
            version = [dict(e) for e in entries]
            for e in version:
                if args.compare_tones:
                    continue
                if "gallery" in e:
                    e["visual"] = "top" if variant == "top" else "compare"
                if "figure" in e:
                    e["visual"] = variant
            out = args.output / (variant + ".pptx")
            build(
                version,
                out,
                source=args.source,
                tone=variant if args.compare_tones else tone,
                template=args.template,
                layout=args.layout,
                example=args.example,
                layouts=json.loads(args.layouts.read_text(encoding="utf8")) if args.layouts else None,
                template_text=json.loads(args.template_text.read_text(encoding="utf8"))
                if args.template_text
                else None,
                style=eff_style,
                palette=eff_palette,
                seconds=args.seconds,
            )
            rep = inspect(out, args.output / variant, args.engine)
            if rep["issues"]:
                ap.error(str(rep["issues"]))
            print(rep["sheet"])
    elif args.compare:
        from inspect_pptx import inspect

        args.output.mkdir(parents=True)
        for style in STYLES:
            out = args.output / (style + ".pptx")
            build(
                entries,
                out,
                source=args.source,
                tone=tone,
                style=style,
                palette=eff_palette,
                seconds=args.seconds,
            )
            report = inspect(out, args.output / style, args.engine)
            if report["issues"]:
                ap.error(str(report["issues"]))
            print(report["sheet"])
    else:
        build(
            entries,
            args.output,
            source=args.source,
            template=args.template,
            layout=args.layout,
            example=args.example,
            tone=tone,
            template_text=json.loads(args.template_text.read_text(encoding="utf-8-sig"))
            if args.template_text
            else None,
            slots=json.loads(args.slots.read_text(encoding="utf8")) if args.slots else None,
            layouts=json.loads(args.layouts.read_text(encoding="utf-8")) if args.layouts else None,
            style=eff_style,
            palette=eff_palette,
            seconds=args.seconds,
            auto_fit=args.auto_fit,
        )
        print(
            f"{len(entries)} slides, verify extracts and citations in {args.output.with_suffix('.script.json')}"
        )


if __name__ == "__main__":
    main()
