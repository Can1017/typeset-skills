#!/usr/bin/env python3
# /// script
# requires-python = ">=3.10"
# dependencies = ["python-pptx>=1.0.2", "python-docx>=1.2", "pymupdf>=1.24", "pillow"]
# ///
"""Build an extractive draft from a local document, optionally using real slide layouts."""

from __future__ import annotations

import argparse
from copy import deepcopy
from io import BytesIO
from pathlib import Path
from zipfile import ZipFile

import ppt_kit as kit
from deck import guard, index, save_deck, write_json
from PIL import Image
from pptx import Presentation
from pptx.enum.shapes import PP_PLACEHOLDER as PH
from pptx.util import Inches
from sources import drafts

STYLES = ("academic", "business", "technical")


def times(entries, total):
    if total < len(entries):
        raise ValueError("Provide at least one second per slide")
    weights = [
        max(24, sum(map(len, e["body"]))) + 30 * int(any(k in e for k in ("figure", "table", "chart")))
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


def layout_at(prs, spec):
    master, sep, layout = spec.partition(":")
    m, n = (int(master), int(layout)) if sep else (1, int(master))
    if min(m, n) < 1:
        raise ValueError("Layout numbers start at 1")
    return prs.slide_masters[m - 1].slide_layouts[n - 1]


def choose_layout(prs, spec=None):
    if spec:
        return layout_at(prs, spec)
    for master in prs.slide_masters:
        for layout in master.slide_layouts:
            roles = {ph.placeholder_format.type for ph in layout.placeholders}
            if roles & {PH.TITLE, PH.CENTER_TITLE} and roles & {PH.BODY, PH.OBJECT}:
                return layout
    raise ValueError("No title/content layout. Use --layout with a title and body placeholder.")


def inherit(prs, layout, item, has_asset):
    s = prs.slides.add_slide(layout)
    for ph in layout.placeholders:
        proto = prs.active_fields.get((layout.part.partname, ph.placeholder_format.idx))
        if proto is not None:
            clone = deepcopy(proto)
            clone.xpath(".//p:cNvPr")[0].set("id", str(s.shapes._next_shape_id))
            s.shapes._spTree.insert_element_before(clone, "p:extLst")
    title = s.shapes.title
    bodies = [
        ph for ph in s.placeholders if ph.placeholder_format.type in (PH.BODY, PH.OBJECT, PH.SUBTITLE)
    ]
    if title is None or not bodies:
        raise ValueError("Select a layout with title and text placeholders")
    title.text = item["title"]
    body = bodies[0]
    x, y, w, h = [int(t) / 914400 for t in (body.left, body.top, body.width, body.height)]
    if has_asset:
        if len(bodies) > 1:
            ref = bodies[1]
            x, y, w, h = [int(t) / 914400 for t in (ref.left, ref.top, ref.width, ref.height)]
        elif item["body"]:
            # A partial a:xfrm zeros the remaining axes in PowerPoint.
            body.left, body.top, body.width, body.height = map(Inches, (x, y, w * 0.52, h))
            x += w * 0.56
            w *= 0.44
    body.text = "\n".join(item["body"])
    return s, (x, y, w, h)


def compose(prs, item, num, total, style, has_asset):
    pal = kit.PALETTE_DEFAULT
    s = prs.slides.add_slide(prs.slide_layouts[6])
    accent = pal[dict(academic="primary", business="slate", technical="jade")[style]]
    if style == "academic":
        kit.add_chrome(s, "资料摘录", item["title"], f"{num:02d} / {total:02d}", item["source"])
        y = 1.65
    elif style == "business":
        kit.add_textbox(s, 0.72, 0.48, 11.8, 0.83, item["title"], 32, pal["slate"], True)
        kit.add_rule(s, 0.75, 1.45, 11.8, 0.03, accent)
        y = 1.98
    else:
        kit.add_textbox(s, 0.75, 0.52, 0.95, 0.65, f"{num:02d}", 26, accent, True, "num")
        kit.add_textbox(s, 1.75, 0.50, 10.8, 0.80, item["title"], 28, pal["dark"], True)
        y = 1.7
    if style != "academic":
        kit.add_textbox(s, 0.72, 6.9, 11.8, 0.32, item["source"], 11, pal["muted"])
    width = 6.08 if has_asset else 11.8
    size = 18 if has_asset else 23
    if style == "business" and has_asset:
        x = 6.48
        asset = (0.72, y, 5.35, 6.47 - y)
    else:
        x = 0.72
        asset = (7.18, y, 5.40, 6.47 - y)
    if not item["body"]:
        asset = (0.72, y, 11.8, 6.47 - y)
    if style == "technical" and not has_asset:
        for i, para in enumerate(item["body"]):
            kit.add_textbox(s, x, y + i * 1.57, 0.72, 0.55, f"{i + 1}.", 20, accent, True)
            kit.add_textbox(s, x + 0.85, y + i * 1.57, 10.9, 1.49, para, 19, pal["body"])
    else:
        kit.add_textbox(
            s,
            x,
            y,
            width,
            6.68 - y,
            "\n\n".join(item["body"]),
            size,
            pal["body"],
            font_mode="serif" if style == "academic" else "sans",
        )
    return s, asset


def evidence(slide, item, rect):
    x, y, w, h = rect
    if "figure" in item:
        blob, alt = item["figure"]
        with Image.open(BytesIO(blob)) as im:
            factor = min(w / im.width, h / im.height)
        iw, ih = im.width * factor, im.height * factor
        shape = slide.shapes.add_picture(
            BytesIO(blob), Inches(x + (w - iw) / 2), Inches(y + (h - ih) / 2), Inches(iw), Inches(ih)
        )
        shape._element.xpath(".//p:cNvPr")[0].set("descr", alt)
    elif "table" in item:
        rows = item["table"]
        if not rows or any(len(r) != len(rows[0]) for r in rows):
            raise ValueError("Review uneven source table")
        kit.add_three_line_table(slide, x, y, w, min(h, len(rows) * 0.72), rows, font_size=14)
    elif "chart" in item:
        kit.add_chart(slide, x, y, w, h, **item["chart"])


def speech(item, seconds):
    source = " · ".join([item["source"], *item["refs"]])
    title = item["title"]
    lines = item["body"]
    question = f"「{title}」的结论适用于哪些条件？"
    if "table" in item:
        table = item["table"]
        question = f"表中「{table[0][-1]}」的统计口径是什么？" if table else question
    elif "figure" in item:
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
    return f"建议 {seconds} 秒\n{cue}\n\n备选提问　{question}\n来源　{source}"


def build(entries, path, *, source, template=None, layout=None, style="academic", seconds=None):
    if layout and not template:
        raise ValueError("--layout requires --template")
    prs = template_deck(template) if template else Presentation()
    if not template:
        prs.slide_width = Inches(40 / 3)
        prs.slide_height = Inches(7.5)
    native = choose_layout(prs, layout) if template else None
    plan = []
    for n, (item, duration) in enumerate(
        zip(entries, times(entries, 45 * len(entries) if seconds is None else seconds)), 1
    ):
        asset = any(k in item for k in ("chart", "table", "figure"))
        if template:
            slide, rect = inherit(prs, native, item, asset)
        else:
            slide, rect = compose(prs, item, n, len(entries), style, asset)
        evidence(slide, item, rect)
        notes = speech(item, duration)
        kit.add_notes(slide, notes)
        plan.append(
            dict(
                slide=n, seconds=duration, notes=notes, **{k: v for k, v in item.items() if k != "figure"}
            )
        )
    sidecar = path.with_suffix(".script.json")
    guard(sidecar, ".json", source, template, fresh=True)
    save_deck(prs, path, source, template)
    write_json(sidecar, plan, source, template)
    return plan


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("source", type=Path)
    ap.add_argument("-o", "--output", required=True, type=Path)
    ap.add_argument("--template", type=Path)
    ap.add_argument("--layout", help="One-based layout or master:layout")
    ap.add_argument("--style", choices=STYLES, default=None)
    ap.add_argument("--seconds", type=int)
    ap.add_argument(
        "--compare",
        action="store_true",
        help="Output a new directory containing three styles and previews",
    )
    ap.add_argument("--engine", choices=("auto", "powerpoint", "libreoffice"), default="auto")
    args = ap.parse_args()
    if sum(map(bool, (args.template, args.style, args.compare))) > 1:
        ap.error("Choose one of --style, --template and --compare")
    entries = drafts(args.source)
    if args.compare:
        from inspect_pptx import inspect

        args.output.mkdir(parents=True)
        for style in STYLES:
            out = args.output / (style + ".pptx")
            build(entries, out, source=args.source, style=style, seconds=args.seconds)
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
            style=args.style or "academic",
            seconds=args.seconds,
        )
        print(
            f"{len(entries)} slides, verify extracts and citations in {args.output.with_suffix('.script.json')}"
        )


if __name__ == "__main__":
    main()
