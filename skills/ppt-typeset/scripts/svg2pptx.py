#!/usr/bin/env python3
# /// script
# requires-python = ">=3.10"
# dependencies = ["python-pptx>=1.0.2", "pillow"]
# ///
"""
Lightweight SVG-to-Native-DrawingML compiler for editable PowerPoint architecture/flow diagrams.

Inspired by SVG-intermediate presentation workflows: lets authors or AI agents draw clean
architecture/flowchart diagrams in canonical SVG (<rect>, <circle>, <ellipse>, <line>,
<text>/<tspan>, <g transform="translate(...)">) and compiles every element into clickable,
editable native PowerPoint shapes and CJK-locked textboxes (a:latin == a:ea, eaLnBrk="1").
For complex plots or arbitrary Bezier paths, use ppt_kit.add_image_fit() (300 DPI PNG fallback).
"""

from __future__ import annotations

import argparse
import re
import unicodedata
import xml.etree.ElementTree as ET
from pathlib import Path
from typing import Optional

import ppt_kit as kit
from deck import save_deck
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Inches, Pt

NAMED_COLORS = {
    "white": (255, 255, 255),
    "black": (0, 0, 0),
    "red": (148, 7, 10),
    "gray": (107, 114, 128),
    "grey": (107, 114, 128),
    "slate": (44, 74, 110),
    "navy": (15, 41, 66),
    "green": (30, 107, 82),
    "amber": (180, 105, 14),
}


def _parse_color(raw: Optional[str]) -> Optional[RGBColor]:
    if not raw:
        return None
    s = raw.strip().lower()
    if s in ("none", "transparent") or s.startswith("url("):
        return None
    if s in NAMED_COLORS:
        return RGBColor(*NAMED_COLORS[s])
    if s.startswith("#"):
        hx = s[1:]
        if len(hx) == 3:
            hx = "".join(c * 2 for c in hx)
        if len(hx) == 6:
            return RGBColor(int(hx[0:2], 16), int(hx[2:4], 16), int(hx[4:6], 16))
    m = re.match(r"rgb\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)\s*\)", s)
    if m:
        return RGBColor(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    return None


def _parse_style(el) -> dict[str, str]:
    props: dict[str, str] = {}
    for k, v in el.attrib.items():
        if not k.startswith("{"):
            props[k] = v
    style = el.get("style", "")
    for item in style.split(";"):
        if ":" in item:
            k, v = item.split(":", 1)
            props[k.strip()] = v.strip()
    return props


def _num(val: Optional[str], default: float = 0.0) -> float:
    if val is None:
        return default
    m = re.match(r"\s*([-+]?\d+(?:\.\d+)?)", str(val))
    return float(m.group(1)) if m else default


def _parse_translate(transform: str) -> tuple[float, float]:
    m = re.search(r"translate\(\s*([-+]?\d+(?:\.\d+)?)(?:[\s,]+([-+]?\d+(?:\.\d+)?))?\s*\)", transform or "")
    if not m:
        return 0.0, 0.0
    return float(m.group(1)), float(m.group(2) or 0.0)


def _apply_alpha(color_parent, opacity_str: Optional[str]) -> None:
    if not opacity_str:
        return
    try:
        val = float(opacity_str)
    except ValueError:
        return
    if 0.0 <= val < 0.999:
        srgb = color_parent.xpath(".//a:srgbClr")
        if srgb:
            alpha = OxmlElement("a:alpha")
            alpha.set("val", str(int(round(val * 100000))))
            srgb[0].append(alpha)


def _apply_shape_style(shape, props: dict[str, str], scale_pt: float) -> None:
    fill = _parse_color(props.get("fill"))
    if fill is not None:
        shape.fill.solid()
        shape.fill.fore_color.rgb = fill
        _apply_alpha(shape._element, props.get("fill-opacity") or props.get("opacity"))
    else:
        shape.fill.background()
    stroke = _parse_color(props.get("stroke"))
    if stroke is not None:
        shape.line.color.rgb = stroke
        sw = _num(props.get("stroke-width"), 1.2)
        shape.line.width = Pt(max(0.5, sw * scale_pt))
        if props.get("stroke-dasharray") and props.get("stroke-dasharray") != "none":
            ln = shape._element.xpath(".//a:ln")
            if ln:
                dash = OxmlElement("a:prstDash")
                dash.set("val", "dash")
                ln[0].append(dash)
    else:
        shape.line.fill.background()
    kit.clear_shape_shadow(shape)


def _parse_points(pts_str: str) -> list[tuple[float, float]]:
    nums = [float(x) for x in re.findall(r"[-+]?\d+(?:\.\d+)?", pts_str or "")]
    return [(nums[i], nums[i + 1]) for i in range(0, len(nums) - 1, 2)]


def _parse_straight_path(d: str) -> tuple[list[tuple[float, float]], bool]:
    """Parse straight-segment SVG paths (M/L/H/V/Z, absolute or relative) into point lists."""
    tokens = re.findall(r"[MmLlHhVvZz]|[-+]?\d+(?:\.\d+)?", d or "")
    pts: list[tuple[float, float]] = []
    closed = False
    cmd = ""
    cx = cy = 0.0
    i = 0
    while i < len(tokens):
        t = tokens[i]
        if t.isalpha():
            cmd = t
            i += 1
            if cmd in ("Z", "z"):
                closed = True
            continue
        if cmd in ("M", "L"):
            cx, cy = float(tokens[i]), float(tokens[i + 1])
            pts.append((cx, cy))
            i += 2
            if cmd == "M":
                cmd = "L"
        elif cmd in ("m", "l"):
            cx += float(tokens[i])
            cy += float(tokens[i + 1])
            pts.append((cx, cy))
            i += 2
            if cmd == "m":
                cmd = "l"
        elif cmd == "H":
            cx = float(tokens[i])
            pts.append((cx, cy))
            i += 1
        elif cmd == "h":
            cx += float(tokens[i])
            pts.append((cx, cy))
            i += 1
        elif cmd == "V":
            cy = float(tokens[i])
            pts.append((cx, cy))
            i += 1
        elif cmd == "v":
            cy += float(tokens[i])
            pts.append((cx, cy))
            i += 1
        else:
            break
    return pts, closed


def _set_arrow(connector, start: bool = False, end: bool = True) -> None:
    ln = connector._element.xpath(".//a:ln")
    if not ln:
        return
    if start:
        el = OxmlElement("a:headEnd")
        el.set("type", "triangle")
        el.set("w", "med")
        el.set("len", "med")
        ln[0].append(el)
    if end:
        el = OxmlElement("a:tailEnd")
        el.set("type", "triangle")
        el.set("w", "med")
        el.set("len", "med")
        ln[0].append(el)


def add_svg_diagram(
    slide,
    svg_source: Path | str,
    x: float,
    y: float,
    w: float,
    h: float,
    *,
    serif_font: str = kit.DEFAULT_SERIF,
    sans_font: str = kit.DEFAULT_SANS,
) -> int:
    """
    Compile a canonical SVG file (or raw SVG XML string) into native editable PowerPoint shapes
    fitted inside (x, y, w, h) inches while preserving aspect ratio. Returns count of created shapes.
    """
    if isinstance(svg_source, Path) or (isinstance(svg_source, str) and not svg_source.lstrip().startswith("<")):
        xml_text = Path(svg_source).read_text(encoding="utf-8")
    else:
        xml_text = svg_source

    root = ET.fromstring(xml_text)
    vb = root.get("viewBox")
    if vb:
        parts = [float(t) for t in re.split(r"[\s,]+", vb.strip()) if t]
        vx, vy, vw, vh = parts[0], parts[1], parts[2], parts[3]
    else:
        vx, vy = 0.0, 0.0
        vw = _num(root.get("width"), 800.0)
        vh = _num(root.get("height"), 450.0)
    if vw <= 0 or vh <= 0:
        raise ValueError("SVG must define positive viewBox or width/height")

    scale = min(w / vw, h / vh)
    ox = x + (w - vw * scale) / 2.0
    oy = y + (h - vh * scale) / 2.0
    # Convert SVG px-scale to approximate PowerPoint points (1 in = 72 pt)
    scale_pt = scale * 72.0
    created = 0

    def map_x(px: float) -> float:
        return ox + (px - vx) * scale

    def map_y(py: float) -> float:
        return oy + (py - vy) * scale

    def walk(node, dx: float = 0.0, dy: float = 0.0, inherited: Optional[dict[str, str]] = None):
        nonlocal created
        tag = node.tag.split("}")[-1].lower()
        if tag in ("defs", "title", "desc", "metadata", "marker", "style"):
            return
        tx, ty = _parse_translate(node.get("transform", ""))
        cur_dx, cur_dy = dx + tx, dy + ty
        props = dict(inherited or {})
        props.update(_parse_style(node))

        if tag in ("svg", "g"):
            for child in node:
                walk(child, cur_dx, cur_dy, props)
            return

        if tag == "rect":
            rx = _num(props.get("rx"), _num(props.get("ry"), 0.0))
            rw = _num(props.get("width"))
            rh = _num(props.get("height"))
            if rw <= 0 or rh <= 0:
                return
            kind = MSO_SHAPE.ROUNDED_RECTANGLE if rx > 0.5 else MSO_SHAPE.RECTANGLE
            sh = slide.shapes.add_shape(
                kind,
                Inches(map_x(_num(props.get("x")) + cur_dx)),
                Inches(map_y(_num(props.get("y")) + cur_dy)),
                Inches(rw * scale),
                Inches(rh * scale),
            )
            if kind == MSO_SHAPE.ROUNDED_RECTANGLE and sh.adjustments:
                sh.adjustments[0] = min(0.5, rx / max(1e-6, min(rw, rh)))
            _apply_shape_style(sh, props, scale_pt)
            created += 1

        elif tag in ("circle", "ellipse"):
            cx = _num(props.get("cx")) + cur_dx
            cy = _num(props.get("cy")) + cur_dy
            rx = _num(props.get("r")) if tag == "circle" else _num(props.get("rx"))
            ry = rx if tag == "circle" else _num(props.get("ry"))
            if rx <= 0 or ry <= 0:
                return
            sh = slide.shapes.add_shape(
                MSO_SHAPE.OVAL,
                Inches(map_x(cx - rx)),
                Inches(map_y(cy - ry)),
                Inches(2 * rx * scale),
                Inches(2 * ry * scale),
            )
            _apply_shape_style(sh, props, scale_pt)
            created += 1

        elif tag == "line":
            x1 = map_x(_num(props.get("x1")) + cur_dx)
            y1 = map_y(_num(props.get("y1")) + cur_dy)
            x2 = map_x(_num(props.get("x2")) + cur_dx)
            y2 = map_y(_num(props.get("y2")) + cur_dy)
            conn = slide.shapes.add_connector(
                MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1), Inches(x2), Inches(y2)
            )
            stroke = _parse_color(props.get("stroke")) or kit.PALETTE_DEFAULT["slate"]
            conn.line.color.rgb = stroke
            conn.line.width = Pt(max(0.75, _num(props.get("stroke-width"), 1.6) * scale_pt))
            if props.get("marker-end") or props.get("marker-start"):
                _set_arrow(conn, start=bool(props.get("marker-start")), end=bool(props.get("marker-end")))
            kit.clear_shape_shadow(conn)
            created += 1

        elif tag in ("polygon", "polyline", "path"):
            if tag == "path":
                raw_pts, closed = _parse_straight_path(props.get("d", ""))
            else:
                raw_pts = _parse_points(props.get("points", ""))
                closed = tag == "polygon"
            if len(raw_pts) < 2:
                return
            pts_in = [(map_x(px + cur_dx), map_y(py + cur_dy)) for px, py in raw_pts]
            if closed and len(pts_in) >= 3:
                fb = slide.shapes.build_freeform(Inches(pts_in[0][0]), Inches(pts_in[0][1]))
                fb.add_line_segments([(Inches(px), Inches(py)) for px, py in pts_in[1:]], close=True)
                sh = fb.convert_to_shape()
                _apply_shape_style(sh, props, scale_pt)
                created += 1
            else:
                stroke = _parse_color(props.get("stroke")) or kit.PALETTE_DEFAULT["slate"]
                sw_pt = max(0.75, _num(props.get("stroke-width"), 1.6) * scale_pt)
                for seg_idx, ((ax, ay), (bx, by)) in enumerate(zip(pts_in, pts_in[1:])):
                    conn = slide.shapes.add_connector(
                        MSO_CONNECTOR.STRAIGHT, Inches(ax), Inches(ay), Inches(bx), Inches(by)
                    )
                    conn.line.color.rgb = stroke
                    conn.line.width = Pt(sw_pt)
                    if props.get("stroke-dasharray") and props.get("stroke-dasharray") != "none":
                        ln = conn._element.xpath(".//a:ln")
                        if ln:
                            dash = OxmlElement("a:prstDash")
                            dash.set("val", "dash")
                            ln[0].append(dash)
                    if seg_idx == 0 and props.get("marker-start"):
                        _set_arrow(conn, start=True, end=False)
                    if seg_idx == len(pts_in) - 2 and props.get("marker-end"):
                        _set_arrow(conn, start=False, end=True)
                    kit.clear_shape_shadow(conn)
                    created += 1

        elif tag == "text":
            tspans = [c for c in node if c.tag.split("}")[-1].lower() == "tspan"]
            if tspans:
                lines = ["".join(t.itertext()).strip() for t in tspans if "".join(t.itertext()).strip()]
            else:
                txt = "".join(node.itertext()).strip()
                lines = [ln.strip() for ln in txt.splitlines() if ln.strip()]
            if not lines:
                return
            fsize_px = _num(props.get("font-size"), 14.0)
            size_pt = max(8.0, round(fsize_px * scale_pt * 0.92, 1))
            anchor = (props.get("text-anchor") or "start").strip().lower()
            align = {
                "middle": PP_ALIGN.CENTER,
                "end": PP_ALIGN.RIGHT,
            }.get(anchor, PP_ALIGN.LEFT)
            bold = str(props.get("font-weight", "")).lower() in ("bold", "600", "700", "800", "900")
            fam = (props.get("font-family") or "").lower()
            font_mode = "serif" if "serif" in fam or "song" in fam else "sans"
            color = _parse_color(props.get("fill")) or kit.PALETTE_DEFAULT["dark"]
            max_units = max(
                sum(1.05 if unicodedata.east_asian_width(ch) in "WF" else 0.58 for ch in ln)
                for ln in lines
            )
            est_w = max(0.85, min(w, (max_units * size_pt) / 72.0 + 0.28))
            est_h = max(0.30, (len(lines) * size_pt * 1.42) / 72.0 + 0.08)
            tx_in = map_x(_num(props.get("x")) + cur_dx)
            ty_in = map_y(_num(props.get("y")) + cur_dy)
            if align == PP_ALIGN.CENTER:
                box_x = tx_in - est_w / 2.0
            elif align == PP_ALIGN.RIGHT:
                box_x = tx_in - est_w
            else:
                box_x = tx_in
            dom_base = (props.get("dominant-baseline") or "").strip().lower()
            if dom_base in ("middle", "central"):
                box_y = ty_in - est_h / 2.0
            else:
                box_y = ty_in - (size_pt * 0.95) / 72.0
            kit.add_textbox(
                slide,
                box_x,
                box_y,
                est_w,
                est_h,
                "\n".join(lines),
                size_pt=size_pt,
                color=color,
                bold=bold,
                font_mode=font_mode,
                align=align,
                valign=MSO_ANCHOR.TOP,
                line_spacing=1.22,
                serif_font=serif_font,
                sans_font=sans_font,
            )
            created += 1

    walk(root)
    return created


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("svg", type=Path, help="Input canonical SVG diagram")
    ap.add_argument("-o", "--output", type=Path, required=True, help="Output single-slide .pptx")
    ap.add_argument("--title", default="", help="Optional slide header title")
    ap.add_argument("--palette", default="crimson", help="Named palette from ppt_kit.PALETTES")
    args = ap.parse_args()
    pal = kit.get_palette(args.palette)
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    kit.set_theme_fonts(prs)
    sl = prs.slides.add_slide(prs.slide_layouts[6])
    if args.title:
        kit.add_chrome(sl, "矢量图示", args.title, "01", primary=pal["primary"])
        rect = (0.65, 1.35, 12.0, 5.45)
    else:
        rect = (0.5, 0.5, 12.33, 6.5)
    count = add_svg_diagram(sl, args.svg, *rect)
    kit.add_notes(sl, f"建议 30 秒。本页图示由 {args.svg.name} 编译为 {count} 个原生可编辑矢量形状。")
    save_deck(prs, args.output, args.svg)
    print(f"Compiled {count} native shape(s) -> {args.output}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
