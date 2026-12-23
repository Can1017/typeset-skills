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
            if any(
                shape.find(".//" + x, NS) is not None
                for x in ("p:ph", "a:fld", "a:hlinkClick", "a:hlinkHover")
            ):
                continue
            refs = [(key, v) for el in shape.iter() for key, v in el.attrib.items() if key.startswith(R)]
            if any(key != R + "embed" or rels.get(v, ("",))[0] != "image" for key, v in refs):
                continue
            if any(
                not rels[v][1]
                .lower()
                .endswith((".png", ".jpg", ".jpeg", ".gif", ".bmp", ".tif", ".tiff"))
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
            edge = min(x, y, wh[0] - x - w, wh[1] - y - h) < min(wh) * 0.12
            shape_type = shape.find(".//a:prstGeom", NS)
            colors = tuple(
                c.get("val") for c in shape.iter() if c.tag.endswith(("}srgbClr", "}schemeClr"))
            )
            sig = (
                shape.tag,
                tuple(media),
                tuple(round(v, 2) for v in (x, y, w, h)),
                shape_type.get("prst") if shape_type is not None else None,
                colors,
            )
            if not p.get("hidden"):
                seen[sig].add(p["slide"])
            rows.append(
                dict(
                    id=int(nv.get("id")),
                    name=nv.get("name", ""),
                    bbox_in=bounds,
                    signature=sig,
                    grouped=shape.tag.endswith("}grpSp"),
                    edge=not shape.tag.endswith("}grpSp") and edge and w * h < wh[0] * wh[1] * 0.15,
                )
            )
    for rows in result.values():
        for row in rows:
            row["occurrences"] = len(seen[row.pop("signature")])
            row["suggested"] = row.pop("edge") and row["occurrences"] >= 2
    return result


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
