"""Inventory and reuse only reviewed, text-free drawing objects from example pages."""

from collections import defaultdict
from hashlib import sha256
from io import BytesIO
import xml.etree.ElementTree as ET

from deck import NS, box, relationships

R = "{" + NS["r"] + "}"


def candidates(z, pages, wh):
    result = {}
    seen = defaultdict(set)
    digests = {}
    for p in pages:
        part = p["part"]
        rels = relationships(z, part)
        rows = result[p["slide"]] = []
        for shape in ET.fromstring(z.read(part)).findall("p:cSld/p:spTree/*", NS):
            if shape.tag.split("}")[-1] not in {"pic", "sp", "grpSp"}:
                continue
            nv = shape.find("./*/p:cNvPr", NS)
            bounds = box(shape)
            if not bounds or nv is None or nv.get("hidden") in ("true", "1"):
                continue
            if shape.tag.endswith("}grpSp") and (
                any(
                    shape.find(".//" + k, NS) is not None
                    for k in (
                        "p:graphicFrame",
                        "p:cxnSp",
                        "p:contentPart",
                        "p:oleObj",
                        "a:videoFile",
                        "a:audioFile",
                    )
                )
                or any(n.get("hidden") in ("1", "true") for n in shape.findall(".//p:cNvPr", NS))
            ):
                continue
            if any((t.text or "").strip() for t in shape.findall(".//a:t", NS)):
                continue
            if any(shape.find(".//" + x, NS) is not None for x in ("p:ph", "a:fld", "a:hlinkClick", "a:hlinkHover")):
                continue
            refs = [(key, v) for el in shape.iter() for key, v in el.attrib.items() if key.startswith(R)]
            if any(key != R + "embed" or rels.get(v, ("",))[0] != "image" for key, v in refs):
                continue
            if any(
                not rels[v][1].lower().endswith((".png", ".jpg", ".jpeg", ".gif", ".bmp", ".tif", ".tiff"))
                for _, v in refs
            ):
                continue
            media = []
            for _, v in refs:
                path = rels[v][1]
                if path not in digests:
                    digests[path] = sha256(z.read(path)).hexdigest()
                media.append(digests[path])
            x, y, w, h = (bounds[k] for k in "xywh")
            slide_area = wh[0] * wh[1]
            area_ratio = (w * h) / slide_area if slide_area else 0.0
            edge = min(x, y, wh[0] - x - w, wh[1] - y - h) < min(wh) * 0.12
            shape_type = shape.find(".//a:prstGeom", NS)
            colors = tuple(c.get("val") for c in shape.iter() if c.tag.endswith(("}srgbClr", "}schemeClr")))
            sig = (
                shape.tag,
                tuple(media),
                tuple(round(v, 2) for v in (x, y, w, h)),
                shape_type.get("prst") if shape_type is not None else None,
                colors,
            )
            if not p.get("hidden"):
                seen[sig].add(p["slide"])
            is_pic = shape.tag.endswith("}pic")
            is_grp = shape.tag.endswith("}grpSp")
            rows.append(
                dict(
                    id=int(nv.get("id")),
                    name=nv.get("name", ""),
                    bbox_in=bounds,
                    signature=sig,
                    fingerprint=sha256(repr(sig).encode()).hexdigest(),
                    fill=next((c.get("val") for c in shape.findall("./p:spPr/a:solidFill/a:srgbClr", NS)), None),
                    raster=bool(media),
                    grouped=is_grp,
                    is_pic=is_pic,
                    area_ratio=round(area_ratio, 4),
                    edge=not is_grp and edge and area_ratio < 0.15,
                    cover_edge=edge and area_ratio < 0.22,
                )
            )
    first_visible = next((p["slide"] for p in pages if not p.get("hidden")), None)
    for slide_num, rows in result.items():
        for row in rows:
            row["occurrences"] = len(seen[row.pop("signature")])
            row["suggested"] = row.pop("edge") and row["occurrences"] >= 2
            area_ratio = row.pop("area_ratio")
            is_pic = row.pop("is_pic")
            cover_edge = row.pop("cover_edge")
            row["cover_suggested"] = bool(
                slide_num == first_visible
                and (
                    row["suggested"]
                    or ((is_pic or row["raster"]) and area_ratio >= 0.35)
                    or (row["fill"] and area_ratio >= 0.30 and row["bbox_in"]["h"] >= wh[1] * 0.85)
                    or (cover_edge and (is_pic or area_ratio >= 0.01))
                )
            )
    return result


def pick_auto_example(pages, inventory, role):
    """Conservatively pick a sample slide and text-free decoration IDs for cover or content pages."""
    visible = [p["slide"] for p in pages if not p.get("hidden")]
    if not visible:
        return None, None
    first = visible[0]
    if role == "cover":
        cover_rows = inventory.get(first, [])
        keep = [r["id"] for r in cover_rows if r.get("cover_suggested")]
        if keep:
            return first, keep
    # Prefer a non-cover content slide with recurring edge artwork, falling back to slide 1
    best = None
    for snum in [s for s in visible if s != first] + [first]:
        keep = [r["id"] for r in inventory.get(snum, []) if r.get("suggested")]
        if keep and (best is None or len(keep) > len(best[1])):
            best = (snum, keep)
    return best if best is not None else (None, None)


def decorate(z, slide, page, inventory, keep):
    from pptx.oxml import parse_xml

    options = {r["id"]: r for r in inventory}
    if len(options) != len(inventory):
        raise ValueError("Duplicate shape IDs in example slide")
    if keep is None:
        keep = [i for i, r in options.items() if r["suggested"]]
    if (
        not isinstance(keep, list)
        or any(type(i) != int or i not in options for i in keep)
        or len(set(keep)) != len(keep)
    ):
        raise ValueError("Select only unique, text-free decoration IDs from this example")
    links = relationships(z, page["part"])
    root = parse_xml(z.read(page["part"]))
    shapes = slide.shapes
    anchor = next(iter(shapes), None)
    identifiers = [el.get("id") for el in root.xpath(".//p:cNvPr")]
    if len(set(identifiers)) != len(identifiers):
        raise ValueError("Ambiguous source shape identities")
    for obj in root.xpath("./p:cSld/p:spTree/*"):
        nv = obj.xpath("./*/p:cNvPr")
        if not nv or int(nv[0].get("id")) not in keep:
            continue
        if obj.tag.split("}")[-1] not in {"pic", "sp", "grpSp"}:
            continue
        # Never transplant navigation targets, comments, tags, alt text or old identities.
        for ext in obj.xpath(".//a:extLst|.//p:extLst|.//p:custDataLst"):
            ext.getparent().remove(ext)
        for ident, child in enumerate(obj.xpath(".//p:cNvPr"), shapes._next_shape_id):
            old_id = child.get("id")
            child.attrib.clear()
            child.set("id", str(ident))
            child.set("name", f"Template art {old_id}")
        for node in obj.iter():
            rid = node.get(R + "embed")
            if rid:
                _, new = slide.part.get_or_add_image_part(BytesIO(z.read(links[rid][1])))
                node.set(R + "embed", new)
        if anchor is not None:
            anchor._element.addprevious(obj)
        else:
            shapes._spTree.insert_element_before(obj, "p:extLst")
    return keep


def cover_region(rows, wh):
    """Use a side panel next to a full-height photograph, clear of corner logos."""
    from data_layout import contrast, rgb

    width, height = wh
    for row in rows:
        rect, fill = row["bbox_in"], row.get("fill")
        if not fill or rect["h"] < height * 0.85 or not 0.32 * width <= rect["w"] <= 0.78 * width:
            continue
        left = max(0, rect["x"]) + 0.38
        right = min(width, rect["x"] + rect["w"]) - 0.38
        if right - left >= 3:
            return [left, height * 0.30, right - left, max(2.5, height * 0.38)], str(contrast(rgb(fill)))
    return None, None


def missing_art(template, output):
    """Compare per-slide media, geometry and paint against viable sample layouts."""
    from zipfile import ZipFile
    from deck import index

    with ZipFile(template) as z:
        size, pages = index(z, allow_empty=True)
        inv = candidates(z, pages, size)
    cover, cover_ids = pick_auto_example(pages, inv, "cover")

    def expected(num, ids):
        return {r["fingerprint"] for r in inv.get(num, []) if r["id"] in ids}

    front = expected(cover, cover_ids or [])
    patterns = [expected(num, [r["id"] for r in rows if r["suggested"]]) for num, rows in inv.items() if num != cover]
    patterns = [pat for pat in patterns if pat]
    if not front and not patterns:
        return
    with ZipFile(output) as z:
        size, pages = index(z)
        actual = candidates(z, pages, size)
    for i, page in enumerate(p for p in pages if not p["hidden"]):
        n = page["slide"]
        keys = {r["fingerprint"] for r in actual[n]}
        required = [front] if i == 0 and front else patterns
        if required and not any(pat <= keys for pat in required):
            yield dict(
                slide=n,
                severity="warning",
                code="MISSING_TEMPLATE_ART",
                message="Review missing or relocated template artwork on this slide.",
            )
