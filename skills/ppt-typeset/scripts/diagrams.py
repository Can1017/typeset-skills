"""Native editable PowerPoint diagram primitives (flow, timeline, layers, compare)."""

from __future__ import annotations

from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Inches, Pt

import ppt_kit as kit
from unit_breaks import bind_units
import re
import math
import unicodedata


def _width(text):
    return sum(1 if unicodedata.east_asian_width(c) in "WF" else 0.56 for c in text)


def _fit(text, w, h, size):
    """Bound the font by available lines; do not silently clip at the minimum."""
    if w <= 0.08 or h <= 0.03:
        raise ValueError("Increase the diagram area")
    while size >= 10:
        lines = sum(max(1, math.ceil(_width(line) * size / ((w - 0.08) * 68))) for line in text.splitlines())
        if lines * size * 1.32 <= (h - 0.025) * 72:
            return size
        size -= 0.5
    raise ValueError("Diagram label exceeds available space. Split the slide or shorten the text.")


def _heading(text, width, height, size):
    """Keep a CJK heading on one line or balance two lines without splitting tokens."""
    text = bind_units(str(text))
    if re.fullmatch(r"[\u3400-\u9fff]{4,}", text) and _width(text) * size > (width - 0.08) * 68:
        # Keep nearly fitting labels on one line when half a point is enough.
        if _width(text) * (size - 0.5) <= (width - 0.08) * 68:
            size -= 0.5
        else:
            mid = (len(text) + 1) // 2
            head, tail = text[:mid], text[mid:]
            if height * 72 >= 2 * 10 * 1.32 + 1.8:
                text = head + "\n" + tail
    return text, _fit(text, width, height, size)


def _surface(palette, accent, weight):
    if not palette.get("night"):
        return _blend(accent, weight)
    return RGBColor(*(round(a * 0.15 + b * 0.85) for a, b in zip(accent, palette["canvas"])))


KINDS = ("flow", "timeline", "layers", "compare")


def _blend(base: RGBColor, weight: float = 0.09) -> RGBColor:
    return RGBColor(
        round(255 * (1 - weight) + base[0] * weight),
        round(255 * (1 - weight) + base[1] * weight),
        round(255 * (1 - weight) + base[2] * weight),
    )


def _add_arrow(slide, x1: float, y1: float, x2: float, y2: float, color: RGBColor, width_pt: float = 1.6):
    conn = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1), Inches(x2), Inches(y2))
    conn.line.color.rgb = color
    conn.line.width = Pt(width_pt)
    ln = conn._element.xpath(".//a:ln")
    if ln:
        end = OxmlElement("a:tailEnd")
        end.set("type", "triangle")
        end.set("w", "med")
        end.set("len", "med")
        ln[0].append(end)
    kit.clear_shape_shadow(conn)
    return conn


def validate_diagram(spec: dict) -> None:
    if not isinstance(spec, dict) or spec.get("kind") not in KINDS:
        raise ValueError(f"Diagram requires kind in {KINDS}")
    kind = spec["kind"]
    if kind == "flow":
        nodes = spec.get("nodes")
        if not isinstance(nodes, list) or not 2 <= len(nodes) <= 6:
            raise ValueError("flow diagram requires 2 to 6 nodes")
        for node in nodes:
            if not isinstance(node, dict) or not isinstance(node.get("title"), str) or not node["title"].strip():
                raise ValueError("Each flow node requires a nonempty title")
    elif kind == "timeline":
        events = spec.get("events")
        if not isinstance(events, list) or not 2 <= len(events) <= 6:
            raise ValueError("timeline diagram requires 2 to 6 events")
        for ev in events:
            if (
                not isinstance(ev, dict)
                or not isinstance(ev.get("date"), (int, str))
                or not str(ev["date"]).strip()
                or not isinstance(ev.get("title"), str)
                or not ev["title"].strip()
            ):
                raise ValueError("Each timeline event requires nonempty date and title")
    elif kind == "layers":
        layers = spec.get("layers")
        if not isinstance(layers, list) or not 2 <= len(layers) <= 5:
            raise ValueError("layers diagram requires 2 to 5 layers")
        for layer in layers:
            if not isinstance(layer, dict) or not isinstance(layer.get("name"), str) or not layer["name"].strip():
                raise ValueError("Each layer requires a nonempty name")
            items = layer.get("items", [])
            if (
                not isinstance(items, list)
                or not 1 <= len(items) <= 6
                or not all(isinstance(i, str) and i.strip() for i in items)
            ):
                raise ValueError("Each layer requires 1 to 6 items")
    elif kind == "compare":
        cols = spec.get("columns")
        if not isinstance(cols, list) or not 2 <= len(cols) <= 4:
            raise ValueError("compare diagram requires 2 to 4 columns")
        for col in cols:
            if not isinstance(col, dict) or not isinstance(col.get("title"), str) or not col["title"].strip():
                raise ValueError("Each compare column requires a nonempty title")
            pts = col.get("points", [])
            if (
                not isinstance(pts, list)
                or not 1 <= len(pts) <= 6
                or not all(isinstance(i, str) and i.strip() for i in pts)
            ):
                raise ValueError("Each compare column requires 1 to 6 points")


def render_flow(slide, spec: dict, rect: tuple[float, float, float, float], palette: dict) -> None:
    """Horizontal (or 2-row) native stepped workflow with top-accented nodes and arrow connectors."""
    x, y, w, h = rect
    nodes = spec["nodes"]
    n = len(nodes)
    primary = palette["primary"]
    slate = palette["slate"]
    dark = palette["dark"]
    body_c = palette["body"]
    rule_c = palette["rule"]

    rows = [nodes] if n <= 4 else [nodes[: (n + 1) // 2], nodes[(n + 1) // 2 :]]
    n_rows = len(rows)
    row_gap = 0.42 if n_rows > 1 else 0.0
    box_h = min(2.45, (h - row_gap * (n_rows - 1)) / n_rows)
    start_y = y + max(0.0, (h - (box_h * n_rows + row_gap * (n_rows - 1))) / 2.0)

    previous = None
    step_idx = 0
    for r_idx, row_nodes in enumerate(rows):
        cols = len(rows[0])
        arrow_gap = 0.34
        box_w = (w - arrow_gap * (cols - 1)) / cols
        ry = start_y + r_idx * (box_h + row_gap)
        for c_idx, node in enumerate(row_nodes):
            step_idx += 1
            bx = x + (cols - 1 - c_idx if r_idx else c_idx) * (box_w + arrow_gap)
            start = len(slide.shapes)
            hl = bool(node.get("highlight")) or (step_idx == n and not any(nd.get("highlight") for nd in nodes))
            accent = primary if hl else slate
            bg = slide.shapes.add_shape(
                MSO_SHAPE.ROUNDED_RECTANGLE, Inches(bx), Inches(ry), Inches(box_w), Inches(box_h)
            )
            bg.name = f"Diagram Flow Node {step_idx}"
            if bg.adjustments:
                bg.adjustments[0] = 0.06
            bg.fill.solid()
            bg.fill.fore_color.rgb = _surface(palette, accent, 0.08 if hl else 0.04)
            bg.line.color.rgb = accent if hl else rule_c
            bg.line.width = Pt(1.2 if hl else 0.75)
            kit.clear_shape_shadow(bg)

            # Crisp top hairline bar (avoids cliché left-stripe cards)
            kit.add_rule(slide, bx + 0.14, ry + 0.02, box_w - 0.28, h=0.036, color=accent)

            tag = str(node.get("tag") or f"{step_idx:02d}")
            kit.add_textbox(
                slide,
                bx + 0.14,
                ry + 0.14,
                box_w - 0.28,
                0.28,
                tag,
                size_pt=11.5,
                color=accent,
                bold=True,
                font_mode="num",
            )
            title_h = min(0.56, box_h * 0.34)
            t_size = 15.0 if cols <= 3 else 13.5
            kit.add_textbox(
                slide,
                bx + 0.14,
                ry + 0.44,
                box_w - 0.28,
                title_h,
                str(node["title"]),
                size_pt=_fit(node["title"], box_w - 0.28, title_h, t_size),
                color=dark,
                bold=True,
                line_spacing=1.12,
            )
            detail = bind_units(str(node.get("detail") or "").strip())
            if detail:
                d_top = ry + 0.44 + title_h + 0.06
                d_h = max(0.35, ry + box_h - d_top - 0.10)
                kit.add_textbox(
                    slide,
                    bx + 0.14,
                    d_top,
                    box_w - 0.28,
                    d_h,
                    detail,
                    size_pt=_fit(detail, box_w - 0.28, d_h, 11.8 if cols <= 3 else 10.8),
                    color=body_c,
                    line_spacing=1.24,
                )
            group = slide.shapes.add_group_shape(list(slide.shapes)[start:])
            group.name = bg.name
            if previous is not None:
                tail, head = (2, 0) if c_idx == 0 else ((1, 3) if r_idx else (3, 1))
                arrow = _add_arrow(slide, 0, 0, 1, 1, slate)
                arrow.begin_connect(previous, tail)
                arrow.end_connect(group, head)
            previous = group


def render_timeline(slide, spec: dict, rect: tuple[float, float, float, float], palette: dict) -> None:
    """Horizontal milestone timeline with native spine, nodes, dates, titles and concise descriptions."""
    x, y, w, h = rect
    events = spec["events"]
    n = len(events)
    primary = palette["primary"]
    slate = palette["slate"]
    dark = palette["dark"]
    body_c = palette["body"]
    rule_c = palette["rule"]

    spine_y = y + h * 0.36
    pad = min(0.75, w / (2 * n))
    kit.add_rule(slide, x + pad * 0.4, spine_y, w - pad * 0.8, h=0.028, color=rule_c)

    col_w = w / n
    for idx, ev in enumerate(events):
        cx = x + col_w * (idx + 0.5)
        hl = bool(ev.get("highlight")) or (idx == n - 1 and not any(e.get("highlight") for e in events))
        accent = primary if hl else slate

        date = bind_units(str(ev["date"]))
        if _width(date) * 14.5 > (col_w * 0.88 - 0.06) * 68:
            date = re.sub(r"(?<=年)\s*", "\n", date, count=1)
        # Date badge above spine
        kit.add_textbox(
            slide,
            cx - col_w * 0.44,
            spine_y - 1.06,
            col_w * 0.88,
            0.86,
            date,
            size_pt=_fit(date, col_w * 0.88, 0.86, 17 if n <= 4 else 14.5),
            color=accent,
            bold=True,
            font_mode="num",
            align=PP_ALIGN.CENTER,
            valign=MSO_ANCHOR.BOTTOM,
        )
        # Milestone circle on spine
        diam = 0.26 if hl else 0.20
        dot = slide.shapes.add_shape(
            MSO_SHAPE.OVAL, Inches(cx - diam / 2), Inches(spine_y - diam / 2 + 0.014), Inches(diam), Inches(diam)
        )
        dot.name = f"Diagram Milestone {idx + 1}"
        dot.fill.solid()
        dot.fill.fore_color.rgb = accent if hl else palette["white"]
        dot.line.color.rgb = accent
        dot.line.width = Pt(2.2)
        kit.clear_shape_shadow(dot)

        # Vertical tick + title + detail below spine
        kit.add_rule(slide, cx - 0.007, spine_y + diam / 2 + 0.05, 0.014, h=0.22, color=accent)
        box_w = col_w - 0.20
        bx = cx - box_w / 2
        t_y = spine_y + diam / 2 + 0.32
        heading, font = _heading(ev["title"], box_w, 0.46, 14.0 if n <= 4 else 12.5)
        kit.add_textbox(
            slide,
            bx,
            t_y,
            box_w,
            0.46,
            heading,
            size_pt=font,
            color=dark,
            bold=True,
            align=PP_ALIGN.CENTER,
            line_spacing=1.15,
        )
        detail = bind_units(str(ev.get("detail") or "").strip())
        if detail:
            d_y = t_y + 0.50
            d_h = max(0.45, y + h - d_y - 0.08)
            kit.add_textbox(
                slide,
                bx,
                d_y,
                box_w,
                d_h,
                detail,
                size_pt=_fit(detail, box_w, d_h, 11.5 if n <= 4 else 10.5),
                color=body_c,
                align=PP_ALIGN.CENTER,
                line_spacing=1.25,
            )


def render_layers(slide, spec: dict, rect: tuple[float, float, float, float], palette: dict) -> None:
    """Stacked system architecture / protocol-layer diagram with native editable blocks."""
    x, y, w, h = rect
    layers = spec["layers"]
    n = len(layers)
    primary = palette["primary"]
    slate = palette["slate"]
    dark = palette["dark"]
    body_c = palette["body"]
    rule_c = palette["rule"]

    gap = 0.16
    row_h = (h - gap * (n - 1)) / n
    label_size = 13.5 if n <= 4 else 12.0
    desired = max(_width(layer["name"]) for layer in layers) * label_size / 68 + 0.28
    label_w = max(min(2.35, w * 0.24), min(desired, w * 0.28))
    has_notes = any(str(layer.get("note") or "").strip() for layer in layers)
    note_w = min(2.25, w * 0.21) if has_notes else 0.0
    body_x = x + label_w + 0.18
    body_w = w - label_w - 0.18 - (note_w + 0.18 if has_notes else 0.0)

    for idx, layer in enumerate(layers):
        ry = y + idx * (row_h + gap)
        hl = bool(layer.get("highlight")) or (idx == 0 and not any(l.get("highlight") for l in layers))
        accent = primary if hl else slate

        # Layer header pillar
        hdr = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(ry), Inches(label_w), Inches(row_h))
        hdr.name = f"Diagram Layer {idx + 1}"
        if hdr.adjustments:
            hdr.adjustments[0] = 0.08
        hdr.fill.solid()
        hdr.fill.fore_color.rgb = accent if hl else _surface(palette, slate, 0.14)
        hdr.line.fill.background()
        kit.clear_shape_shadow(hdr)
        heading, font = _heading(layer["name"], label_w - 0.20, row_h - 0.08, label_size)
        kit.add_textbox(
            slide,
            x + 0.10,
            ry + 0.04,
            label_w - 0.20,
            row_h - 0.08,
            heading,
            size_pt=font,
            color=kit.PALETTE_DEFAULT["dark"] if hl and palette.get("night") else (palette["white"] if hl else dark),
            bold=True,
            align=PP_ALIGN.CENTER,
            valign=MSO_ANCHOR.MIDDLE,
            line_spacing=1.15,
        )

        # Horizontal modules inside layer
        items = [str(it) for it in layer.get("items", [])]
        m = len(items)
        item_gap = 0.12
        item_w = (body_w - item_gap * (m - 1)) / m
        # Use one editable module list per row when narrow boxes would split identifiers.
        if any(_width(t) * 11 > (item_w - 0.16) * 65 * 2 for t in items):
            items = ["   ·   ".join(items)]
            item_w = body_w
        for j, item_text in enumerate(items):
            ix = body_x + j * (item_w + item_gap)
            cell = slide.shapes.add_shape(
                MSO_SHAPE.ROUNDED_RECTANGLE, Inches(ix), Inches(ry), Inches(item_w), Inches(row_h)
            )
            cell.name = f"Diagram Layer {idx + 1} Item {j + 1}"
            if cell.adjustments:
                cell.adjustments[0] = 0.07
            cell.fill.solid()
            cell.fill.fore_color.rgb = _surface(palette, accent, 0.07 if hl else 0.03)
            cell.line.color.rgb = accent if hl else rule_c
            cell.line.width = Pt(1.0 if hl else 0.75)
            kit.clear_shape_shadow(cell)
            kit.add_textbox(
                slide,
                ix + 0.08,
                ry + 0.04,
                item_w - 0.16,
                row_h - 0.08,
                item_text,
                size_pt=_fit(item_text, item_w - 0.16, row_h - 0.08, 12.2 if m <= 3 else 11.5),
                color=dark,
                bold=hl,
                align=PP_ALIGN.CENTER,
                valign=MSO_ANCHOR.MIDDLE,
                line_spacing=1.15,
            )

        if has_notes:
            note = str(layer.get("note") or "").strip()
            if note:
                kit.add_textbox(
                    slide,
                    body_x + body_w + 0.18,
                    ry + 0.04,
                    note_w,
                    row_h - 0.08,
                    note,
                    size_pt=10.8,
                    color=body_c,
                    valign=MSO_ANCHOR.MIDDLE,
                    line_spacing=1.20,
                )


def render_compare(slide, spec: dict, rect: tuple[float, float, float, float], palette: dict) -> None:
    """Clean multi-column comparison layout with top accent bars and hairline dividers (no heavy boxes)."""
    x, y, w, h = rect
    cols = spec["columns"]
    n = len(cols)
    primary = palette["primary"]
    slate = palette["slate"]
    dark = palette["dark"]
    body_c = palette["body"]
    rule_c = palette["rule"]

    gap = 0.34
    col_w = (w - gap * (n - 1)) / n
    for idx, col in enumerate(cols):
        cx = x + idx * (col_w + gap)
        hl = bool(col.get("highlight"))
        accent = primary if hl else slate

        if hl:
            tint = slide.shapes.add_shape(
                MSO_SHAPE.RECTANGLE, Inches(cx - 0.08), Inches(y), Inches(col_w + 0.16), Inches(h)
            )
            tint.name = f"Diagram Compare Highlight {idx + 1}"
            tint.fill.solid()
            tint.fill.fore_color.rgb = _surface(palette, primary, 0.05)
            tint.line.fill.background()
            kit.clear_shape_shadow(tint)

        kit.add_rule(slide, cx, y + 0.02, col_w, h=0.048 if hl else 0.024, color=accent)
        tag = str(col.get("tag") or "").strip()
        cur_y = y + 0.14
        if tag:
            kit.add_textbox(
                slide,
                cx,
                cur_y,
                col_w,
                0.26,
                tag,
                size_pt=11.0,
                color=accent,
                bold=True,
            )
            cur_y += 0.28
        kit.add_textbox(
            slide,
            cx,
            cur_y,
            col_w,
            0.44,
            str(col["title"]),
            size_pt=_fit(col["title"], col_w, 0.44, 17.5 if n <= 3 else 15.5),
            color=dark,
            bold=True,
            line_spacing=1.12,
        )
        cur_y += 0.50
        kit.add_rule(slide, cx, cur_y, col_w, h=0.012, color=rule_c)
        cur_y += 0.14

        pts = [bind_units(str(p)) for p in col.get("points", [])]
        avail_h = max(0.8, y + h - cur_y - 0.06)
        # Proportional spacing gives long points room without wasting a line on short ones.
        pt_size = 12.6 if n <= 3 else 11.4
        while True:
            cap = (col_w - 0.1) * 66 / pt_size
            weights = [math.ceil((_width(t) + 2.0) / cap) for t in pts]
            if sum(weights) * pt_size * 1.4 / 72 + 0.10 * len(pts) < avail_h:
                break
            if pt_size <= 10.5:
                raise ValueError("Comparison is too dense. Split it across two slides.")
            pt_size = max(10.5, pt_size - 0.5)
        py = cur_y
        for p_idx, pt_text in enumerate(pts):
            step_h = 0.10 + (avail_h - 0.10 * len(pts)) * weights[p_idx] / sum(weights)
            text = f"·  {pt_text}"
            if weights[p_idx] > 1:
                from slide_text import wrap_prose

                text = wrap_prose(text, col_w - 0.1, pt_size)
            kit.add_textbox(
                slide,
                cx,
                py,
                col_w,
                max(0.32, step_h - 0.08),
                text,
                size_pt=pt_size,
                color=dark if hl else body_c,
                line_spacing=1.24,
            )
            if p_idx < len(pts) - 1:
                kit.add_rule(slide, cx, py + step_h - 0.04, col_w, h=0.008, color=rule_c)
            py += step_h


def render_diagram(slide, spec: dict, rect: tuple[float, float, float, float], palette: dict | None = None) -> None:
    """Dispatch a validated diagram specification to its native DrawingML renderer."""
    validate_diagram(spec)
    pal = palette or kit.PALETTE_DEFAULT
    kind = spec["kind"]
    if kind == "flow":
        render_flow(slide, spec, rect, pal)
    elif kind == "timeline":
        render_timeline(slide, spec, rect, pal)
    elif kind == "layers":
        render_layers(slide, spec, rect, pal)
    elif kind == "compare":
        render_compare(slide, spec, rect, pal)
