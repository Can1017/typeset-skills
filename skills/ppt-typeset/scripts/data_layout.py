"""Optional emphasis, editable metric rows and explicit chart highlighting."""

from __future__ import annotations
import re
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE
from pptx.util import Inches
import ppt_kit as kit

TONES = ("auto", "plain", "vivid")
rgb = RGBColor.from_string


def validate(item):
    if "tone" in item and item["tone"] not in TONES:
        raise ValueError("Choose auto, plain or vivid")
    if "surface" in item and (
        item["surface"] not in ("open", "band") or not ("indicators" in item or "highlight" in item)
    ):
        raise ValueError("Set surface only on a page with highlight or indicators")
    if item.get("highlight") and item.get("metrics"):
        raise ValueError("Use one emphasis method per slide")
    if "indicator_layout" in item and (
        "indicators" not in item or item["indicator_layout"] not in ("row", "rail", "auto")
    ):
        raise ValueError("Select row, rail or auto for indicators")
    if item.get("indicator_layout") == "rail" and (
        "chart" not in item
        or not isinstance(item.get("indicators"), list)
        or len(item["indicators"]) > 3
    ):
        raise ValueError("The indicator rail supports one to three indicators next to a chart")
    if "indicators" not in item:
        if "primary" in item:
            raise ValueError("primary requires indicators")
    else:
        rows = item["indicators"]
        if (
            not isinstance(rows, list)
            or not 1 <= len(rows) <= 4
            or "highlight" in item
            or "metrics" in item
        ):
            raise ValueError("Provide one to four indicators without highlight or focus")
        for row in rows:
            if (
                not isinstance(row, dict)
                or not {"value", "label"} <= set(row) <= {"value", "label", "detail"}
                or not all(
                    isinstance(t, str) and t.strip() and not set("\r\n\t") & set(t) for t in row.values()
                )
            ):
                raise ValueError("Each indicator needs a one-line value, label and optional detail")
        primary = item.get("primary", 1)
        if type(primary) != int or not 1 <= primary <= len(rows):
            raise ValueError("Invalid primary indicator number")
    if "emphasize" in item:
        choice = item["emphasize"]
        if "chart" in item:
            chart = item["chart"]
            if chart["kind"] not in ("column", "bar") or len(chart["series"]) != 1:
                raise ValueError("Emphasize one category in a single-series bar or column chart")
            labels = chart["categories"]
        elif "table" in item:
            labels = [r[0] for r in item["table"][1:]]
        else:
            raise ValueError("emphasize needs a chart or table")
        if not isinstance(choice, str) or not choice.strip() or labels.count(choice) != 1:
            raise ValueError("Match exactly one data row by category")


def contrast(color):
    def linear(c):
        v = c / 255
        return v / 12.92 if v <= 0.04045 else ((v + 0.055) / 1.055) ** 2.4

    lum = sum(k * linear(c) for k, c in zip((0.2126, 0.7152, 0.0722), color))
    return rgb("FFFFFF" if lum < 0.179 else "000000")


def color(item, fallback):
    if item.get("accent"):
        return rgb(item["accent"])
    return {"plain": rgb("284656"), "vivid": rgb("3D36C8")}.get(item.get("tone"), fallback)


def panel(s, x, y, w, h, fill):
    box = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, *map(Inches, (x, y, w, h)))
    box.name = "Metric background"
    box.fill.solid()
    box.fill.fore_color.rgb = fill
    box.line.fill.background()
    kit.clear_shape_shadow(box)


def type_value(box):
    """Give the unit a smaller run on the same baseline. Never convert or round data."""
    p = box.text_frame.paragraphs[0]
    if len(p.runs) != 1:
        return
    run = p.runs[0]
    m = re.fullmatch(r"([+−-]?[0-9][0-9,.]*)([ 　]*[%‰A-Za-z一-龥]+)", run.text)
    if not m or not run.font.size:
        return
    size = run.font.size.pt
    run.text = m[1]
    tail = p.add_run()
    tail.text = m[2]
    kit.style_run(tail, max(13, size * 0.55), run.font.color.rgb, True)


def metric_row(s, item, bounds, ink, accent, unit_length):
    """Align values and labels. Only explicit page-level requests add a background."""
    x, y, w, h = bounds
    rows = item["indicators"]
    vivid = item.get("tone") == "vivid"
    band = item.get("surface") == "band"
    primary = item.get("primary", 1) - 1
    extra = any(row.get("detail") for row in rows)
    ratio = min(1, w / 10.5)
    display = not any(k in item for k in ("figure", "gallery", "table", "chart", "code"))
    height = (2.14 if extra else 1.68) * ratio
    growth = min(0.36 if not display else 0.62, max(0, h - height - 3.15)) if vivid else 0
    height += growth
    if height < 1.1 or height > h - 0.06:
        raise ValueError("Increase the indicator area")
    gap = 0.18 * ratio
    col = (w - (len(rows) - 1) * gap) / len(rows)
    inset = 0.17 * ratio if band else 0.025
    if band:
        panel(s, x, y, w, height, accent)
    foreground = contrast(accent) if band else ink
    primary_ink = foreground if band or str(accent) == "FFFFFF" else accent
    for i, row in enumerate(rows):
        left = x + i * (col + gap) + inset
        width = col - 2 * inset
        value_size = (49 if primary == i else 38) if vivid else (34 if primary == i else 30)
        if vivid and display:
            value_size += 7
        for key, top, space, pt in [
            ("value", 0.04, 0.88, value_size),
            ("label", 0.96, 0.5, 17),
            ("detail", 1.49, 0.49, 14),
        ]:
            if not row.get(key):
                continue
            val = row[key]
            value = key == "value"
            size = min(
                pt * ratio,
                (width - 0.09) * 66 / (unit_length(val) or 1),
                (0.88 * ratio + growth) * 51 if value else 99,
            )
            if size < (17 if value else 10):
                raise ValueError(f"Indicator {i + 1} {key} is too long for this slide")
            col_ink = primary_ink if value and i == primary else foreground
            sh = kit.add_textbox(
                s,
                left,
                y + top * ratio + (0 if value else growth),
                width,
                space * ratio + (growth if value else 0),
                val,
                size,
                col_ink,
                bold=value or key == "label",
                valign=MSO_ANCHOR.MIDDLE,
                line_spacing=1.0,
            )
            if value and vivid:
                type_value(sh)
            sh.name = f"Indicator {i + 1} {key}"
            sh.text_frame.auto_size = MSO_AUTO_SIZE.NONE
    return height + 0.2


def highlight_chart(chart, item, accent):
    labels = item["chart"]["categories"]
    target = labels.index(item["emphasize"])
    for j, point in enumerate(chart.series[0].points):
        point.format.fill.solid()
        point.format.fill.fore_color.rgb = (
            accent if j == target else rgb("9AAABE" if item.get("tone") != "vivid" else "7891A6")
        )
    # Colour is secondary to the numeric label and emphasized outline.
    chart.series[0].points[target].format.line.color.rgb = accent
    chart.plots[0].has_data_labels = True
    chart.plots[0].data_labels.show_value = True
    chart.plots[0].data_labels.number_format = "General"


def metric_rail(s, item, bounds, ink, accent, unit_length):
    """Give a wide-screen chart its full height. Keep labels attached to their own value."""
    x, y, w, h = bounds
    rows = item["indicators"]
    width = w * 0.32
    step = h / len(rows)
    if step < 1.44 or w < 8.3:
        raise ValueError("Use row indicators or a larger chart region")
    band = item.get("surface") == "band"
    if band:
        panel(s, x, y, width, h, accent)
    normal = contrast(accent) if band else ink
    left = x + (0.18 if band else 0)
    width -= 0.36 if band else 0.05
    for i, row in enumerate(rows):
        main = i + 1 == item.get("primary", 1)
        detail = "detail" in row
        slot = min(1.08, step - (0.86 if detail else 0.53))
        top = y + i * step + max(0, step - slot - (0.83 if detail else 0.48)) * 0.38
        for field, dy, height, font in [
            ("value", 0, slot, min(49 if main else 36, slot * 51)),
            ("label", slot, 0.38, 16),
            ("detail", slot + 0.4, 0.33, 13),
        ]:
            val = row.get(field)
            if not val:
                continue
            size = min(font, (width - 0.08) * 66 / (unit_length(val) or 1))
            if size < (18 if field == "value" else 10):
                raise ValueError(f"Shorten indicator {i + 1} {field} or use rows")
            color = accent if main and not band and field == "value" else normal
            sh = kit.add_textbox(
                s,
                left,
                top + dy,
                width,
                height,
                val,
                size,
                color,
                bold=field != "detail",
                valign=MSO_ANCHOR.MIDDLE,
                line_spacing=1,
            )
            sh.name = f"Indicator {i + 1} {field}"
            sh.text_frame.auto_size = MSO_AUTO_SIZE.NONE
            if field == "value" and item["tone"] == "vivid":
                type_value(sh)
    return w * 0.35
