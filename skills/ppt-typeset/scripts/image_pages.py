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
        dx = max(0, 1 - w / h / ratio)
        dy = max(0, 1 - ratio * h / w)
        left = max(0, min(dx, point[0] - (1 - dx) / 2))
        top = max(0, min(dy, point[1] - (1 - dy) / 2))
        pic.crop_left = left
        pic.crop_right = dx - left
        pic.crop_top = top
        pic.crop_bottom = dy - top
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
        if not titles:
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
    accent = RGBColor.from_string(item["accent"]) if "accent" in item else accent
    scale = min(1, W / 12, H / 7.5)
    top = max(0.48, (title.top or 0) / 914400 if title is not None else 0)
    if top > H * 0.23 or item.get("kept_art"):
        top = 0.48
    x, y, w, h = item.get("region", (0.055 * W, top, 0.89 * W, H - top - 0.46))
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

    head_h = 0.78 * scale
    head_w = w
    if item.get("kept_art") and "region" not in item:
        # Reserve the upper corners for the identity and the page mark.
        head_w = 0.77 * w
    hx = x + 0.04 * w if item.get("kept_art") and "region" not in item else x
    size = min((39 if role == "cover" else 30) * scale, head_w * 68 / max(units(item["title"]), 1))
    if size < 16:
        raise ValueError("Shorten the title or select a wider title area")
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
    pictures = images(item)
    visual = item.get("visual", "auto")
    if visual == "auto":
        visual = "compare" if len(pictures) > 1 else "left"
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
    if not pictures and not any(k in item for k in ("table", "chart", "code")):
        font = 20 if scale >= 0.94 else 17

    def height(width):
        return sum(max(1, ceil(units(t) * font / (width * 68))) * font * 1.25 / 72 + 0.05 for t in lines)

    has_media = bool(pictures or any(k in item for k in ("chart", "table", "code")))
    if not has_media:
        tx, ty, tw, th = x, y, w, h
    elif visual in ("compare", "top"):
        th = height(w) + (0.65 if highlight else 0)
        if th > h * 0.5:
            raise ValueError("Shorten the on-slide text above or below the pictures")
        tx, ty, tw = x, bottom - th, w
        if visual == "compare":
            ty = y
            y += th + 0.12
        h -= th + 0.12
    elif lines or highlight:
        gap = w * 0.045
        tw = w * (0.35 if highlight else 0.4)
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
            label((tx, ty, tw, 0.61), val + "    " + desc, 21, accent, True, name="Metric")
            ty += 0.65
            th -= 0.65
        else:
            if th < 1.7:
                raise ValueError("Increase metric height")
            label((tx, ty + 0.12, tw, 0.91), val, 40 * scale, accent, True, name="Metric")
            label((tx, ty + 1.09, tw, 0.46), desc, font, ink, True, name="Caption")
            th -= 1.78
            ty += 1.78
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
