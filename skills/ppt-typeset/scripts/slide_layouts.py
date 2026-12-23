"""Native PowerPoint layouts for generated decks and slot matching for supplied templates."""

from __future__ import annotations

import re
from copy import deepcopy

import ppt_kit as kit
from lxml import etree as ET
from pptx.enum.shapes import PP_PLACEHOLDER as PH
from pptx.opc.constants import CONTENT_TYPE as CT
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml.ns import qn
from pptx.oxml.xmlchemy import OxmlElement
from pptx.parts.slide import SlideLayoutPart
from pptx.util import Inches, Pt

NAMES = {
    "cover": "封面",
    "content": "正文",
    "data": "数据对照",
    "picture": "图文",
    "steps": "步骤",
    "focus": "关键指标",
    "closing": "结论",
}
MEDIA = {"figure": PH.PICTURE, "table": PH.TABLE, "chart": PH.CHART}
TEXT = (PH.BODY, PH.OBJECT, PH.SUBTITLE)
TITLES = (PH.TITLE, PH.CENTER_TITLE)
META = (PH.DATE, PH.FOOTER, PH.SLIDE_NUMBER, PH.HEADER)


def child(node, tag, **attrs):
    sub = OxmlElement(tag)
    sub.attrib.update({k: str(v) for k, v in attrs.items()})
    node.append(sub)
    return sub


def theme(prs, pal):
    """Make the named palette available to the PowerPoint theme picker too."""
    part = prs.slide_master.part.part_related_by(RT.THEME)
    root = ET.fromstring(part.blob)
    scheme = root.find(".//{*}clrScheme")
    scheme.set("name", "Typeset")
    for i, key in enumerate(("primary", "slate", "jade", "amber", "muted", "body"), 1):
        el = scheme.find("{*}accent" + str(i))
        el.clear()
        child(el, "a:srgbClr", val=pal[key])
    part._blob = ET.tostring(root, encoding="UTF-8", xml_declaration=True, standalone=True)


def new_layout(prs, name, background):
    master = prs.slide_master
    package = prs.part.package
    root = deepcopy(prs.slide_layouts[6]._element)
    root.set("type", "cust")
    common = root.find(qn("p:cSld"))
    common.set("name", name)
    for e in root.xpath("./p:cSld/p:extLst | ./p:cSld/p:spTree/p:sp"):
        e.getparent().remove(e)
    bg = OxmlElement("p:bg")
    common.insert(0, bg)
    child(child(child(bg, "p:bgPr"), "a:solidFill"), "a:srgbClr", val=background)
    path = package.next_partname("/ppt/slideLayouts/slideLayout%d.xml")
    part = SlideLayoutPart(path, CT.PML_SLIDE_LAYOUT, package, root)
    part.relate_to(master.part, RT.SLIDE_MASTER)
    rel = master.part.relate_to(part, RT.SLIDE_LAYOUT)
    ids = master._element.find(qn("p:sldLayoutIdLst"))
    num = max(int(node.get("id")) for node in ids) + 1
    child(ids, "p:sldLayoutId", id=num).set(qn("r:id"), rel)
    return part.slide_layout


def slot(layout, idx, name, kind, rect, size, color, bold=False, face=None):
    tree = layout.shapes._spTree
    sp = tree.add_placeholder(idx + 2, name, kind, "horz", "full", idx)
    x, y, w, h = map(Inches, rect)
    xf = child(sp.find(qn("p:spPr")), "a:xfrm")
    child(xf, "a:off", x=x, y=y)
    child(xf, "a:ext", cx=w, cy=h)
    body = sp.find(qn("p:txBody"))
    if body is None:
        return
    body.find(qn("a:bodyPr")).attrib.update(
        dict(anchor="t", lIns="0", rIns="0", tIns="0", bIns="0", wrap="square")
    )
    lvl = child(
        body.find(qn("a:lstStyle")), "a:lvl1pPr", algn="l", marL=0, indent=0, eaLnBrk=1, hangingPunct=1
    )
    child(lvl, "a:buNone")
    props = child(lvl, "a:defRPr", sz=round(size * 100), b=int(bold))
    child(child(props, "a:solidFill"), "a:srgbClr", val=color)
    for key in ("latin", "ea"):
        child(props, "a:" + key, typeface=face or kit.DEFAULT_SANS)


def install(prs, style, pal):
    theme(prs, pal)
    result = {}
    for role, name in NAMES.items():
        dark = style == "business" and role in ("cover", "closing", "focus")
        bg = pal["primary"] if dark else pal["canvas"]
        main = pal["white"] if dark else pal["dark"]
        ink = pal["primary_soft"] if dark else pal["body"]
        accent = pal["primary_soft"] if dark else pal["primary"]
        layout = new_layout(prs, name, bg)
        result[role] = layout
        opening = role in ("cover", "closing")
        title_rect = (0.80, 1.48, 11.73, 1.57) if opening else (0.78, 0.73, 11.8, 1.02)
        title_size = 39 if opening else 31
        slot(
            layout,
            0,
            "页标题",
            PH.TITLE,
            title_rect,
            title_size,
            main,
            True,
            kit.DEFAULT_SERIF if style == "academic" else kit.DEFAULT_SANS,
        )
        body = (0.8, 2.13, 11.65, 4.4)
        if opening:
            body = (0.83, 3.15, 11.52, 3.25)
        if role == "focus":
            body = (0.8, 5.14, 11.75, 1.33)
        if role == "steps":
            body = (0.8, 2.02, 11.6, 4.54)
        if role in ("picture", "data"):
            left = style == "business" or role == "picture"
            media = (0.78 if left else 6.54, 1.98, 6.53 if left else 6.04, 4.53)
            body = (7.8 if left else 0.8, 2.02, 4.8 if left else 5.43, 4.54)
            slot(
                layout,
                2,
                "插图" if role == "picture" else "数据",
                PH.PICTURE if role == "picture" else PH.OBJECT,
                media,
                16,
                ink,
            )
        slot(layout, 1, "正文", PH.BODY, body, 18 if body[2] < 6 else 22, ink)
        if role == "focus":
            for n in range(2):
                x = 0.79 + n * 6.05
                slot(
                    layout,
                    3 + n,
                    "数字" + str(n + 1),
                    PH.BODY,
                    (x, 2.10, 5.76, 1.31),
                    62,
                    (kit.RGBColor.from_string("FFD3A0") if dark and n else accent),
                    True,
                )
                slot(layout, 5 + n, "指标" + str(n + 1), PH.BODY, (x, 3.68, 5.75, 1.02), 18, main, True)
        slot(layout, 7, "章节", PH.BODY, (0.80, 0.31, 11.65, 0.34), 13, accent, True)
        slot(layout, 8, "出处", PH.BODY, (0.8, 6.89, 10.65, 0.34), 10.5, ink if dark else pal["muted"])
        slot(layout, 9, "页码", PH.BODY, (11.74, 6.86, 0.88, 0.36), 12, accent, True)
    return result


def role_for(item, number, total, style):
    specified = item.get("role")
    if specified:
        if ("metrics" in item) != (specified == "focus"):
            raise ValueError("Use --focus with the focus layout only")
        if specified not in NAMES:
            raise ValueError(f"Unknown layout role: {specified}")
        return specified
    if "figure" in item or "gallery" in item:
        return "picture"
    if "metrics" in item:
        return "focus"
    if any(key in item for key in ("table", "chart", "code", "diagram")):
        return "data"
    if number == 1 and total > 1 and len("".join(item["body"])) < 64:
        return "cover"
    if number == total and total > 1 and len("".join(item["body"])) < 85:
        return "closing"
    return "steps" if style == "technical" and len(item["body"]) >= 2 else "content"


def rect(ph):
    values = (ph.left, ph.top, ph.width, ph.height)
    if any(v is None for v in values) or min(values[2:]) <= 0:
        raise ValueError(f"No usable geometry for {ph.name}")
    return tuple(v / 914400 for v in values)


def drop(ph):
    ph._element.getparent().remove(ph._element)


def match_layout(prs, spec):
    if not spec or not isinstance(spec, str):
        raise ValueError("Expected a layout name or 1-based master:layout")
    left, sep, right = spec.partition(":")
    if left.isdigit() and (not sep or right.isdigit()):
        m, n = (int(left), int(right)) if sep else (1, int(left))
        if 1 <= m <= len(prs.slide_masters) and 1 <= n <= len(prs.slide_masters[m - 1].slide_layouts):
            return prs.slide_masters[m - 1].slide_layouts[n - 1]
        raise ValueError(f"Layout index out of range: {spec}")
    matches = [
        layout
        for master in prs.slide_masters
        for layout in master.slide_layouts
        if layout.name.casefold() == spec.casefold()
    ]
    if len(matches) != 1:
        raise ValueError(f"Expected one layout called {spec!r}, got {len(matches)}. Use master:layout.")
    return matches[0]


def vertical(layout):
    if re.search(r"竖排|vertical (?:text|title)", layout.name, re.I):
        return True
    return any(s._element.xpath(".//a:bodyPr[@vert and @vert!='horz']") or
               s._element.xpath(".//p:ph[@orient='vert']") for s in layout.placeholders
               if s.placeholder_format.type not in META)


def branded_layouts(prs):
    """Select native branded backgrounds without inheriting cramped example text slots."""
    covers, bodies = [], []
    for m in prs.slide_masters:
        for layout in m.slide_layouts:
            if vertical(layout) or layout.name in NAMES.values():
                continue
            title = next((p for p in layout.placeholders if p.placeholder_format.type in TITLES), None)
            if title is None or not title.width or title.top is None:
                continue
            if not any(not s.is_placeholder and s.width and s.width > prs.slide_width * .65
                       and s._element.xpath(".//a:blip") for s in layout.shapes):
                continue
            target = covers if title.top > prs.slide_height * .25 else bodies
            target.append(layout)
    def best(pool):
        return max(pool, key=lambda l: max(p.width or 0 for p in l.placeholders
                                          if p.placeholder_format.type in TITLES), default=None)
    return best(covers), best(bodies)


def needs_reflow(prs, layout):
    """Recognize legacy narrow layouts left at 4:3 coordinates on a wide slide."""
    if layout.name in NAMES.values():
        return False
    boxes = [
        p
        for p in layout.placeholders
        if p.placeholder_format.type in TITLES + TEXT and all(v is not None for v in (p.left, p.top, p.width, p.height))
    ]
    titles = [p for p in boxes if p.placeholder_format.type in TITLES]
    bodies = [p for p in boxes if p.placeholder_format.type in TEXT and p.placeholder_format.type != PH.SUBTITLE]
    if not titles or not bodies:
        return False
    title = titles[0]
    return (
        max(p.left + p.width for p in boxes) < prs.slide_width * 0.78
        or title.width < prs.slide_width * 0.38
        or any(
            p.left < title.left + title.width
            and p.left + p.width > title.left
            and p.top < title.top + title.height
            and p.top + p.height > title.top
            for p in bodies
        )
    )


def choose(prs, item, role, explicit):
    if explicit:
        return match_layout(prs, explicit)
    asset = next((v for k, v in MEDIA.items() if k in item), None)
    needs_media = asset or "code" in item
    slide_w = prs.slide_width / 914400
    slide_h = prs.slide_height / 914400
    slide_area = prs.slide_width * prs.slide_height
    candidates = []
    for master in prs.slide_masters:
        for layout in master.slide_layouts:
            if vertical(layout):
                continue
            kinds = [s.placeholder_format.type for s in layout.placeholders]
            if not any(k in TITLES for k in kinds):
                continue
            count = sum(k in TEXT and k != PH.SUBTITLE for k in kinds)
            cover = role == "cover" and PH.SUBTITLE in kinds
            if not count and not cover and not (asset in kinds and not item["body"]):
                continue
            score = abs(count - (2 if needs_media else 1))
            if cover:
                score -= 6
            if asset and asset in kinds:
                score -= 5
                frames = [p for p in layout.placeholders if p.placeholder_format.type == asset]
                if all(
                    (p.width or 0) * (p.height or 0) < slide_area * 0.08
                    for p in frames
                ):
                    score += 16
            if (
                needs_media
                and max(
                    (
                        (p.width or 0) * (p.height or 0)
                        for p in layout.placeholders
                        if p.placeholder_format.type in TEXT
                    ),
                    default=0,
                )
                < slide_area * 0.08
            ):
                score += 8
            if layout.name == NAMES[role]:
                score -= 12
            else:
                if layout.name in NAMES.values():
                    score += 6
                # Geometric sanity for external templates: penalize colliding title/body boxes, tiny slivers, or misplaced titles
                title_phs = [p for p in layout.placeholders if p.placeholder_format.type in TITLES]
                body_phs = [
                    p
                    for p in layout.placeholders
                    if p.placeholder_format.type in TEXT and p.placeholder_format.type != PH.SUBTITLE
                ]
                if title_phs and body_phs:
                    tp = title_phs[0]
                    if (tp.width or 0) < prs.slide_width * .38:
                        score += 24
                    bp = max(body_phs, key=lambda p: (p.width or 0) * (p.height or 0))
                    if all(v is not None for v in (tp.top, tp.height, bp.top, bp.width, bp.height)):
                        t_top, t_bot = tp.top / 914400, (tp.top + tp.height) / 914400
                        b_top, b_w, b_h = bp.top / 914400, bp.width / 914400, bp.height / 914400
                        if t_bot > b_top + 0.02:
                            score += 20
                        elif b_top - t_bot >= 0.12:
                            score -= 2
                        if b_w < slide_w * 0.28 or b_h < slide_h * 0.20:
                            score += 14
                        if role != "cover" and t_top > slide_h * 0.35:
                            score += 10
            candidates.append((score, layout))
    if not candidates:
        raise ValueError(
            "Template has no usable title and content layout. Map a layout and slots explicitly."
        )
    return min(candidates, key=lambda pair: pair[0])[1]


def write(ph, lines, *, size=None, spacing=0):
    ph.text = "\n".join(lines)
    for p in ph.text_frame.paragraphs:
        if size:
            p.font.size = Pt(size)
        if spacing:
            p.space_after = Pt(spacing)
        kit.enable_cjk_line_break(p)


def fill_generated(s, item, role, number, total, wrap):
    ph = s.placeholders
    title = item["title"]
    import unicodedata

    units = sum(1 if unicodedata.east_asian_width(c) in "WF" else 0.56 for c in title)
    if units > 44:
        raise ValueError("Shorten the title or supply a layout with more title space")
    size = None
    if units > 20:
        # Keep long content headings away from the media area.
        size = min(29, max(18, int(810 / units)))
    write(ph[0], [title], size=size)
    write(ph[7], [item.get("section") or f"{number:02d}   /   {total:02d}"])
    if item.get("section"):
        write(ph[9], [f"{number:02d} / {total:02d}"])
    else:
        drop(ph[9])
    if item.get("credit"):
        write(ph[8], [item["credit"]])
    else:
        drop(ph[8])
    x, y, w, h = rect(ph[1])
    body = item["body"]
    size = (
        (16 if w < 6 else 20)
        if item.get("mode") == "reading" or len("".join(body)) > 88
        else (18 if w < 6 else 22)
    )
    if role == "focus":
        metrics = item.get("metrics")
        if not isinstance(metrics, list) or not 1 <= len(metrics) <= 2:
            raise ValueError("Focus pages require one or two measures")
        for i in range(2):
            if i < len(metrics):
                pair = metrics[i]
                if (
                    not isinstance(pair, list)
                    or len(pair) != 2
                    or not all(isinstance(v, str) and v for v in pair)
                ):
                    raise ValueError("Expected [value, caption]")
                value, label = pair
                write(ph[3 + i], [value], size=44 if len(value) > 7 else None)
                write(ph[5 + i], [label])
            else:
                drop(ph[3 + i])
                drop(ph[5 + i])
    if role == "steps":
        body = [f"{i:02d}　{line}" for i, line in enumerate(body, 1)]
    if body:
        lines = [wrap(t, w, size) for t in body]
        write(ph[1], lines, size=size, spacing=7 if sum(map(len, body)) > 88 else 14)
    else:
        drop(ph[1])
    if role not in ("picture", "data"):
        return None
    frame = ph[2]
    if role == "picture" and "figure" in item:
        insert_picture(frame, item)
        return "inserted"
    media_rect = rect(frame)
    drop(frame)
    if not body and role == "data":
        return (0.8, 1.93, 11.68, 4.68)
    return media_rect


def insert_picture(ph, item):
    """Use a real picture placeholder. Fit entire illustrations unless explicitly cropped."""
    from io import BytesIO

    blob, alt = item["figure"]
    x, y, w, h = rect(ph)
    pic = ph.insert_picture(BytesIO(blob))
    pic._element.xpath(".//p:cNvPr")[0].set("descr", alt)
    from image_pages import fit

    fit(pic, blob, (x, y, w, h), item.get("fit", "contain"), item.get("point", (0.5, 0.5)))


def fill_external(s, item, bindings):
    """Respect native geometry, accepting explicit slot indices from the manifest."""
    all_ph = {p.placeholder_format.idx: p for p in s.placeholders}
    if not isinstance(bindings, dict) or set(bindings) - {"title", "body", "media", "source", "section"}:
        raise ValueError("Expected title/body/media/source slot indices")
    if any(type(n) != int or n not in all_ph for n in bindings.values()) or len(
        set(bindings.values())
    ) != len(bindings):
        raise ValueError("Invalid or duplicate placeholder indices")
    assigned = {k: all_ph[n] for k, n in bindings.items()}
    for role, shape in assigned.items():
        if role != "media" and (
            shape.placeholder_format.type not in TEXT + TITLES or not shape.has_text_frame
        ):
            raise ValueError(f"{role} requires a text placeholder")
        if role == "media" and shape.placeholder_format.type not in (*TEXT, *MEDIA.values()):
            raise ValueError("Unsupported media placeholder")
    available = [p for i, p in all_ph.items() if i not in bindings.values()]

    def take(key, kinds):
        if key in assigned:
            return assigned[key]
        return next((p for p in available if p.placeholder_format.type in kinds), None)

    title = take("title", TITLES)
    if title is None:
        raise ValueError("Map the template's title placeholder")
    if "section" in assigned:
        assigned["section"].text = item.get("section", "")
    if "source" in assigned:
        assigned["source"].text = item.get("credit") or item["source"]
    import math
    import unicodedata

    title.text = item["title"]
    for p in title.text_frame.paragraphs:
        kit.enable_cjk_line_break(p)
    # Prevent long titles in unfamiliar templates from wrapping into body placeholders
    title_units = sum(1 if unicodedata.east_asian_width(c) in "WF" else 0.56 for c in item["title"])
    t_box = None
    if all(v is not None and v > 0 for v in (title.width, title.height)):
        t_box = rect(title)
        t_w_pt = max(72.0, (t_box[2] - 0.12) * 72.0)
        est_size = next(
            (p.font.size.pt for p in title.text_frame.paragraphs if p.font.size),
            28.0,
        )
        est_lines = max(1, math.ceil(title_units * est_size / t_w_pt))
        if est_lines * est_size * 1.25 > t_box[3] * 72.0:
            fit_pt = max(18.0, min(est_size, (t_w_pt / max(title_units, 1.0)) * 1.85))
            for p in title.text_frame.paragraphs:
                p.font.size = Pt(round(fit_pt, 1))
            est_size = fit_pt
            est_lines = max(1, math.ceil(title_units * est_size / t_w_pt))
    available = [p for p in available if p is not title]
    body = take("body", TEXT)
    if item.get("metrics"):
        item = dict(item, body=[f"{v}　{label}" for v, label in item["metrics"]] + item["body"])
    if body is not None:
        # Guard against title-body overlap on external templates with tight title boxes
        if (
            t_box is not None
            and not bindings
            and all(v is not None and v >= 0 for v in (body.left, body.top, body.width, body.height))
        ):
            b_box = rect(body)
            title_needed_bot = max(
                t_box[1] + t_box[3],
                t_box[1] + (est_lines * est_size * 1.28) / 72.0,
            )
            horiz_overlap = min(t_box[0] + t_box[2], b_box[0] + b_box[2]) - max(t_box[0], b_box[0])
            if horiz_overlap > 0.25 and title_needed_bot + 0.08 > b_box[1]:
                shift = min(title_needed_bot + 0.12 - b_box[1], max(0.0, b_box[3] - 1.5))
                if shift > 0.02:
                    body.top = Inches(b_box[1] + shift)
                    body.height = Inches(b_box[3] - shift)
        from unit_breaks import bind_units
        body.text = bind_units("\n".join(item["body"]))
        for p in body.text_frame.paragraphs:
            kit.enable_cjk_line_break(p)
    elif item["body"]:
        raise ValueError("Map the template's text placeholder")
    media = next((MEDIA[k] for k in MEDIA if k in item), None)
    if not media and "code" not in item:
        return None
    available = [p for p in available if p is not body]
    frame = take("media", (media,)) or take("media", (PH.OBJECT, PH.BODY))
    if frame is not None:
        if frame.placeholder_format.type == PH.PICTURE and "figure" in item:
            insert_picture(frame, item)
            return "inserted"
        bounds = rect(frame)
        drop(frame)
        return bounds
    if body is None:
        raise ValueError("Select a layout with an available media slot")
    x, y, w, h = rect(body)
    if item["body"]:
        body.left, body.top, body.width, body.height = map(Inches, (x, y, w * 0.52, h))
        return x + w * 0.56, y, w * 0.44, h
    drop(body)
    return x, y, w, h


def select_style(entries, source):
    text = source.stem + " " + " ".join(e["title"] for e in entries)
    if any("metrics" in e for e in entries) or re.search(
        r"decision|审批|决策|商务|运营|预算|复盘|周报|月报|立项|试点|briefing|budget", text, re.I
    ):
        return "business"
    if any("code" in e for e in entries) or re.search(r"架构|开发|接口|部署|技术方案|API\b", text):
        return "technical"
    return "academic"
