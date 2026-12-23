"""Compose native picture comparisons in a safe area of a supplied or generated slide."""

from io import BytesIO
from math import ceil
import re
import unicodedata
from PIL import Image
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR, MSO_AUTO_SIZE
from pptx.dml.color import RGBColor
import ppt_kit as kit
import data_layout


def units(text):
    return sum(1 if unicodedata.east_asian_width(c) in "WF" else 0.55 for c in text)


def images(item):
    return item.get("gallery") or ([item["figure"]] if "figure" in item else [])


def image_info(item):
    records = []
    for blob, label in images(item):
        with Image.open(BytesIO(blob)) as im:
            records.append(dict(alt=label, width_px=im.width, height_px=im.height))
    return records


def fit(pic, blob, frame, mode, point):
    x, y, w, h = frame
    with Image.open(BytesIO(blob)) as im:
        ratio = im.width / im.height
    pic.crop_top = pic.crop_left = pic.crop_bottom = pic.crop_right = 0
    if mode == "cover":
        from crop import window

        pic.crop_left, pic.crop_top, pic.crop_right, pic.crop_bottom = window(ratio, w / h, point)
    else:
        width = min(w, h * ratio)
        height = width / ratio
        x += (w - width) / 2
        y += (h - height) / 2
        w, h = width, height
    pic.left, pic.top, pic.width, pic.height = map(Inches, (x, y, w, h))


def picture(s, pair, frame, item):
    blob, alt = pair
    pic = s.shapes.add_picture(BytesIO(blob), Inches(frame[0]), Inches(frame[1]))
    pic.name = "Figure"
    pic._element.xpath(".//p:cNvPr")[0].set("descr", alt)
    fit(pic, blob, frame, item.get("fit", "contain"), item.get("point", (0.5, 0.5)))


def visual_layout(prs):
    """Prefer a spacious, high title-only frame, especially over thumbnail slots."""
    layouts = [x for m in prs.slide_masters for x in m.slide_layouts]
    from slide_layouts import TITLES, META

    def cost(layout):
        content = [p for p in layout.placeholders if p.placeholder_format.type not in META]
        titles = [p for p in content if p.placeholder_format.type in TITLES]
        from slide_layouts import vertical
        if not titles or vertical(layout):
            return 99
        p = titles[0]
        return (12 if (p.top or 0) > prs.slide_height * 0.23 else 0) + len(content)

    return min(layouts, key=cost)


def compose(prs, s, item, role, accent, wrap_prose):
    """Return an evidence region for non-picture assets. Keep template title placeholders."""
    W, H = prs.slide_width / 914400, prs.slide_height / 914400
    title = s.shapes.title
    for obj in list(s.placeholders):
        if title is None or obj.shape_id != title.shape_id:
            obj._element.getparent().remove(obj._element)
    ink = RGBColor.from_string(item.get("ink", "192E42"))
    accent = data_layout.color(item, accent)
    vivid = item.get("tone") == "vivid"
    band = item.get("surface") == "band"
    if (
        vivid
        and not item.get("external_template")
        and role in ("cover", "closing")
        and not item.get("ink")
        and not any(k in item for k in ("diagram", "chart", "table", "code", "figure", "gallery"))
    ):
        background = s.background.fill
        background.solid()
        background.fore_color.rgb = accent
        ink = data_layout.contrast(accent)
        if not band:
            accent = ink
    scale = min(1, W / 12, H / 7.5)
    top = max(0.48, (title.top or 0) / 914400 if title is not None else 0)
    if top > H * 0.23 or item.get("kept_art"):
        top = 0.48
    if (
        not item.get("external_template")
        and role in ("cover", "closing")
        and not item.get("indicators")
        and not item.get("highlight")
    ):
        top = H * 0.30 if role == "cover" else H * 0.235
    default_x = 0.055 * W
    default_w = 0.89 * W
    if item.get("kept_art") and "region" not in item:
        # Clear any tall vertical edge bars or top-left badges inherited from template art
        for sh in s.shapes:
            if not sh.name.startswith("Template art "):
                continue
            if any(v is None for v in (sh.left, sh.top, sh.width, sh.height)):
                continue
            ax = sh.left / 914400
            aw, ah = sh.width / 914400, sh.height / 914400
            if ax < 0.25 and aw < W * 0.22 and ah > H * 0.45:
                safe_x = ax + aw + 0.36
                if safe_x > default_x:
                    default_w -= safe_x - default_x
                    default_x = safe_x
    x, y, w, h = item.get("region", (default_x, top, default_w, H - top - 0.46))
    if x < 0 or y < 0 or w < 3 or h < 2.5 or x + w > W + 0.001 or y + h > H + 0.001:
        raise ValueError("Content region must be on-slide, in inches, and large enough for the content")

    def label(rect, text, sz, color=ink, bold=False, center=False, name=None):
        xx, yy, ww, hh = rect
        if not text:
            return
        if ww <= 0 or hh <= 0:
            raise ValueError("No space for text")
        sz = (
            min(sz, ww * 69 / max(units(t) or 1 for t in text.splitlines()))
            if name in ("Metric", "Credit", "Caption")
            else sz
        )
        if sz < 9:
            raise ValueError(f"Shorten {name} or use a larger layout")
        box = kit.add_textbox(
            s,
            xx,
            yy,
            ww,
            hh,
            text,
            sz,
            color,
            bold,
            align=PP_ALIGN.CENTER if center else PP_ALIGN.LEFT,
            valign=MSO_ANCHOR.MIDDLE,
            line_spacing=1.05,
        )
        box.text_frame.auto_size = MSO_AUTO_SIZE.NONE
        box.name = name or "Explanation"
        if name == "Metric" and vivid:
            data_layout.type_value(box)

    head_h = 0.78 * scale
    head_w = w
    hx = x
    if item.get("kept_art") and "region" not in item:
        # Reserve the upper corners for the identity and the page mark without double-indenting
        head_w = 0.77 * w
        if x <= 0.08 * W:
            hx = x + 0.04 * w
    size = min((39 if role == "cover" else 30) * scale, head_w * 68 / max(units(item["title"]), 1))
    if size < 16:
        raise ValueError("Shorten the title or select a wider title area")
    if vivid and role == "cover":
        size = min(46 * scale, head_w * 67 / max(units(item["title"]), 1))
        head_h = max(head_h, size * 1.31 / 72)
    if title is None:
        label((hx, y, head_w, head_h), item["title"], size, ink, True, name="Heading")
    else:
        title.left, title.top, title.width, title.height = map(Inches, (hx, y, head_w, head_h))
        tf = title.text_frame
        tf.clear()
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.LEFT
        p.space_before = p.space_after = Pt(0)
        p.line_spacing = 1.0
        kit.style_run(p.add_run(), size, ink, True)
        p.runs[0].text = item["title"]
    bottom = y + h
    credit = item.get("credit", "")
    if credit:
        label((x, bottom - 0.3, w, 0.3), credit, 10.5, ink, name="Credit")
        bottom -= 0.44
    y += head_h + 0.19
    h = bottom - y
    if "indicators" in item:
        layout = item.get("indicator_layout", "auto")
        has_chart_or_tbl = "chart" in item or "table" in item
        auto_hero = (
            has_chart_or_tbl
            and len(item["indicators"]) >= 2
            and w >= 8.5
            and h >= 3.4
            and item.get("mode", "talk") != "reading"
            and item.get("visual", "auto") in ("auto", "top")
            and bool(item.get("emphasize"))
        )
        automatic_rail = (
            vivid
            and "chart" in item
            and w >= 10
            and h >= 1.48 * len(item["indicators"])
            and len(item["indicators"]) <= 3
            and item.get("visual", "auto") in ("auto", "top")
        )
        if layout == "hero" or (layout == "auto" and auto_hero):
            used = data_layout.metric_hero(s, item, (x, y, w, h), ink, accent, units)
            if has_chart_or_tbl or any(k in item for k in ("figure", "gallery", "code", "diagram")):
                x += used
                w -= used
            else:
                y += used
                h -= used
            item["indicator_layout"] = "hero"
        elif layout == "rail" or (layout == "auto" and automatic_rail):
            used = data_layout.metric_rail(s, item, (x, y, w, h), ink, accent, units)
            x += used
            w -= used
            item["indicator_layout"] = "rail"
        else:
            used = data_layout.metric_row(s, item, (x, y, w, h), ink, accent, units)
            y += used
            h -= used
            item["indicator_layout"] = "row"
    pictures = images(item)
    visual = item.get("visual", "auto")
    if visual == "auto":
        visual = (
            "compare"
            if len(pictures) > 1
            else (
                "top"
                if ("diagram" in item or ("indicators" in item and not pictures))
                else "left"
            )
        )
    if len(pictures) < 2 and visual == "compare":
        raise ValueError("Compare requires two or three pictures")
    if len(pictures) > 1 and visual in ("left", "right"):
        raise ValueError("Use compare or top for multiple pictures")
    lines = item["body"][:]
    if item.get("section"):
        lines.insert(0, item["section"])
    if item.get("metrics"):
        lines = [v + "　" + k for v, k in item["metrics"]] + lines
    highlight = item.get("highlight")
    font = 18 if scale >= 0.94 else 15
    if not pictures and not any(k in item for k in ("table", "chart", "code", "diagram")):
        font = 20 if scale >= 0.94 else 17

    def height(width):
        return sum(max(1, ceil(units(t) * font / (width * 68))) * font * 1.25 / 72 + 0.05 for t in lines)

    has_media = bool(pictures or any(k in item for k in ("chart", "table", "code", "diagram")))
    if not has_media:
        tx, ty, tw, th = x, y, w, h
        if role == "cover" and not item.get("external_template") and not highlight:
            th = min(h, max(1.1, height(tw) + 0.7))
    elif visual in ("compare", "top"):
        th = height(w) + (0.65 if highlight else 0)
        if th > h * 0.5:
            raise ValueError("Shorten the on-slide text above or below the pictures")
        tx, ty, tw = x, bottom - th, w
        if visual == "compare" or "diagram" in item:
            ty = y
            y += th + 0.16
        h -= th + 0.16
    elif lines or highlight:
        gap = w * 0.045
        tw = w * (0.325 if vivid and highlight else 0.35 if highlight else 0.4)
        tx = x if visual == "right" else x + w - tw
        ty, th = y, h
        w -= tw + gap
        if visual == "right":
            x += tw + gap
    else:
        tx, ty, tw, th = x, y, w, 0
    if highlight:
        val, desc = highlight
        if visual in ("compare", "top"):
            if band:
                data_layout.panel(s, tx, ty, tw, 0.61, accent)
            label(
                (tx + 0.08, ty, tw - 0.16, 0.61),
                val + "    " + desc,
                21,
                data_layout.contrast(accent) if band else accent,
                True,
                name="Metric",
            )
            ty += 0.65
            th -= 0.65
        else:
            block = 2.08 if vivid and th >= 3.45 else 1.72
            if th < block:
                raise ValueError("Increase metric height")
            if band:
                data_layout.panel(s, tx, ty, tw, block, accent)
            pad = 0.12 if band else 0
            high = data_layout.contrast(accent) if band else accent
            label(
                (tx + pad, ty + 0.06, tw - 2 * pad, block - 0.68),
                val,
                (65 if vivid else 37) * scale,
                high,
                True,
                name="Metric",
            )
            label(
                (tx + pad, ty + block - 0.62, tw - 2 * pad, 0.48),
                desc,
                font,
                high if band else ink,
                True,
                name="Caption",
            )
            th -= block + 0.1
            ty += block + 0.1
    if lines:
        if highlight and has_media and visual in ("left", "right"):
            # Keep the figure and its explanation together even on a tall page.
            th = min(th, max(height(tw) + 0.6, 1.52))
        lines = [piece for line in lines for piece in wrap_prose(line, tw - 0.06, font).splitlines()]
        if height(tw) > th + 0.1:
            raise ValueError(
                "Too much body text in this region. Split the paragraph or use speaker notes."
            )
        if (
            not has_media
            and not highlight
            and role != "cover"
            and len(lines) > 1
            and max(units(t) for t in lines) < tw * 68 / 22
        ):
            line_h = min(0.84, 0.82 * th / len(lines))
            for i, line in enumerate(lines):
                label(
                    (tx, ty + (0.17 * th) + line_h * i, tw, line_h),
                    line,
                    21 if not i else 17,
                    accent if not i else ink,
                    not i,
                )
        else:
            label((tx, ty, tw, th), "\n".join(lines), font)
    if not has_media:
        return "inserted"
    if w <= 0 or h < 1:
        raise ValueError("Increase the media area")
    if not pictures:
        if "table" in item and visual == "top":
            y += max(0, (h - len(item["table"]) * 0.72) / 2)
        return x, y, w, min(h, len(item["table"]) * 0.72) if "table" in item else h
    gap = 0.18
    pw = (w - (len(pictures) - 1) * gap) / len(pictures)
    captions = [
        alt if alt and not re.search(r"(?: §\d+| p\.\d+|\.(?:jpe?g|png|gif))$", alt, re.I) else ""
        for _, alt in pictures
    ]
    ph = h - (0.44 if any(captions) else 0)
    if ph < 0.65 or pw < 0.65:
        raise ValueError("Increase the picture area")
    for i, pair in enumerate(pictures):
        px = x + (pw + gap) * i
        picture(s, pair, (px, y, pw, ph), item)
        label((px, y + ph + 0.05, pw, 0.38), captions[i], 14 * scale, ink, True, True, "Caption")
    return "inserted"
