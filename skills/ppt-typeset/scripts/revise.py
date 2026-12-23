#!/usr/bin/env python3
# /// script
# requires-python = ">=3.10"
# dependencies = ["lxml", "pymupdf>=1.24", "pillow"]
# ///
"""Exact, scoped in-place revisions (text, images, speaker notes) without clearing slide shapes."""

from __future__ import annotations

import argparse
import copy
from decimal import Decimal
import json
import posixpath
import shutil
from pathlib import Path
from io import BytesIO
from zipfile import ZipFile

from new_outputs import check_new, new_outputs
from deck import (
    NS,
    guard,
    index,
    parse_slide_list,
    related,
    relationships,
    write_json,
)
from inspect_pptx import inspect
from lxml import etree as ET
from PIL import Image

EMBED_ATTR = "{%s}embed" % NS["r"]
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
IMG_MIME = {
    ".png": "image/png",
    ".jpg": "image/jpeg",
    ".jpeg": "image/jpeg",
    ".gif": "image/gif",
    ".bmp": "image/bmp",
    ".webp": "image/webp",
}


def replace(root, old, new):
    """Locate an unambiguous span before changing any of its text runs."""
    if (
        not isinstance(old, str)
        or not old
        or not isinstance(new, str)
        or any(c in old + new for c in "\r\n")
    ):
        raise ValueError("Expected single-line text and nonempty search string")
    hits = []
    for para in root.findall(".//a:p", NS):
        text = ""
        runs = []
        for child in para:
            node = child.find("a:t", NS)
            if child.tag == "{%s}r" % NS["a"] and node is not None:
                runs.append((len(text), node))
                text += node.text or ""
            elif child.tag.split("}")[-1] in ("br", "fld"):
                text += "\n"
        start = text.find(old)
        while start >= 0:
            hits.append((start, runs))
            start = text.find(old, start + 1)
    if len(hits) != 1:
        raise ValueError(f"{old!r} matched {len(hits)} times on selected page, expected one")
    start, runs = hits[0]
    end = start + len(old)
    for offset, node in runs:
        value = node.text or ""
        if offset >= end or offset + len(value) <= start:
            continue
        node.text = value[: max(0, start - offset)] + new + value[end - offset :]
        new = ""


def _fit_pic_xfrm(pic_el, img_path, mode, point):
    """Fit new image inside existing <p:pic> bounding box preserving aspect ratio."""
    xfrm = pic_el.find("p:spPr/a:xfrm", NS)
    if xfrm is None:
        raise ValueError("Replace a picture with explicit dimensions")
    off = xfrm.find("a:off", NS)
    ext = xfrm.find("a:ext", NS)
    if off is None or ext is None:
        raise ValueError("Picture position or size is missing")
    bx, by = int(off.get("x")), int(off.get("y"))
    bw, bh = int(ext.get("cx")), int(ext.get("cy"))
    if bw <= 0 or bh <= 0:
        raise ValueError("Picture size must be positive")
    with Image.open(img_path) as im:
        iw, ih = im.size
    if iw <= 0 or ih <= 0:
        return
    aspect = iw / ih
    if mode == "cover":
        from crop import window

        vals = window(aspect, bw / bh, point)
        fill = pic_el.find("p:blipFill", NS)
        blip = fill.find("a:blip", NS)
        crop = ET.Element(
            "{%s}srcRect" % NS["a"], **{k: str(round(v * 100000)) for k, v in zip("ltrb", vals)}
        )
        blip.addnext(crop)
        return
    if (bw / bh) > aspect:
        nh = bh
        nw = int(round(nh * aspect))
    else:
        nw = bw
        nh = int(round(nw / aspect))
    nx = bx + (bw - nw) // 2
    ny = by + (bh - nh) // 2
    off.set("x", str(nx))
    off.set("y", str(ny))
    ext.set("cx", str(nw))
    ext.set("cy", str(nh))


def _media_ref_counts(z: ZipFile) -> dict[str, int]:
    counts: dict[str, int] = {}
    for name in z.namelist():
        if not name.endswith(".rels"):
            continue
        owner = name.replace("/_rels/", "/").removesuffix(".rels")
        for _, target in relationships(z, owner).values():
            if target.startswith("ppt/media/"):
                counts[target] = counts.get(target, 0) + 1
    return counts


def _ensure_content_type(ct_root, ext: str):
    ext_clean = ext.lstrip(".").lower()
    mime = IMG_MIME.get(f".{ext_clean}")
    if not mime:
        return
    for el in ct_root.findall(f"{{{CT_NS}}}Default"):
        if (el.get("Extension") or "").lower() == ext_clean:
            return
    ET.SubElement(ct_root, f"{{{CT_NS}}}Default", Extension=ext_clean, ContentType=mime)


def replace_images_on_slide(
    z: ZipFile,
    slide_num: int,
    part: str,
    slide_root,
    pic_specs: dict,
    updates: dict[str, bytes],
    additions: dict[str, bytes],
    media_counts: dict[str, int],
    ct_root,
    removed: set[str],
):
    """
    Replace embedded images on a slide IN-PLACE without touching any textboxes or fonts.
    pic_specs maps 1-based picture index (e.g. "1", "2") OR exact shape name (e.g. "Picture 4")
    to a replacement local image file path.
    """
    pics = slide_root.findall(".//p:pic", NS)
    if not pics:
        raise ValueError(f"Slide {slide_num} has no picture shapes")

    folder, fname = posixpath.split(part)
    rels_part = posixpath.join(folder, "_rels", fname + ".rels")
    if rels_part not in z.namelist():
        raise ValueError(f"Slide {slide_num} is missing relationships part {rels_part}")
    rels_raw = updates.get(rels_part, z.read(rels_part))
    rels_root = ET.fromstring(rels_raw, parser=ET.XMLParser(resolve_entities=False))
    rels_changed = False

    # Build lookup from rId -> Rel element and target path
    rid_map = {el.get("Id"): el for el in rels_root.findall(f"{{{REL_NS}}}Relationship")}

    selected = set()
    for selector, img_raw_path in pic_specs.items():
        spec = img_raw_path if isinstance(img_raw_path, dict) else {"path": img_raw_path}
        if not isinstance(spec.get("path"), (str, Path)) or set(spec) - {"path", "fit", "point", "alt"}:
            raise ValueError("Use an image path or path, fit, point and alt")
        img_path = Path(spec["path"])
        mode = spec.get("fit", "contain")
        point = spec.get("point", [0.5, 0.5])
        if (
            mode not in ("contain", "cover")
            or ("point" in spec and mode != "cover")
            or not isinstance(point, list)
            or len(point) != 2
            or any(type(v) not in (float, int) or not 0 <= v <= 1 for v in point)
        ):
            raise ValueError("Use contain or cover with a normalized [x,y] point")
        if "alt" in spec and (not isinstance(spec["alt"], str) or not spec["alt"].strip()):
            raise ValueError("Invalid alternative text")
        if not img_path.is_file():
            raise FileNotFoundError(f"Replacement image not found: {img_path}")
        ext = img_path.suffix.lower()
        if ext in (".svg", ".pdf"):
            import pymupdf

            with pymupdf.open(str(img_path)) as rdoc:
                if not len(rdoc):
                    raise ValueError("Empty vector asset")
                img_bytes = rdoc[0].get_pixmap(dpi=300, alpha=(ext == ".svg")).tobytes("png")
            ext = ".png"
        elif ext in (".webp", ".tif", ".tiff"):
            out = BytesIO()
            with Image.open(img_path) as im:
                im.convert("RGBA").save(out, format="PNG")
            img_bytes = out.getvalue()
            ext = ".png"
        elif ext in IMG_MIME:
            img_bytes = img_path.read_bytes()
        else:
            raise ValueError(f"Unsupported replacement image format: {img_path}")
        target_pic = None
        sel_str = str(selector).strip()
        if sel_str.startswith("#") and sel_str[1:].isdigit():
            from native_edit import locate

            target_pic = locate(slide_root, int(sel_str[1:]))
            if target_pic not in pics:
                raise ValueError("Selected object is not a picture")
        elif sel_str.isdigit():
            idx = int(sel_str)
            if not 1 <= idx <= len(pics):
                raise ValueError(
                    f"Picture index {idx} out of range (1..{len(pics)}) on slide {slide_num}"
                )
            target_pic = pics[idx - 1]
        else:
            matches = [
                p
                for p in pics
                if (
                    p.find("p:nvPicPr/p:cNvPr", NS) is not None
                    and p.find("p:nvPicPr/p:cNvPr", NS).get("name") == sel_str
                )
            ]
            if len(matches) != 1:
                raise ValueError(
                    f"Picture name {sel_str!r} matched {len(matches)} times on slide {slide_num}, expected 1"
                )
            target_pic = matches[0]

        if target_pic in selected:
            raise ValueError("Two selectors refer to the same picture")
        selected.add(target_pic)
        blip = target_pic.find(".//a:blip", NS)
        if blip is None or not blip.get(EMBED_ATTR):
            raise ValueError(f"Picture {sel_str!r} on slide {slide_num} has no embedded image reference")
        rid = blip.get(EMBED_ATTR)
        rel_el = rid_map.get(rid)
        if rel_el is None:
            raise ValueError(f"Missing relationship {rid} on slide {slide_num}")
        old_target = posixpath.normpath(posixpath.join(folder, rel_el.get("Target"))).lstrip("/")
        if (
            not rel_el.get("Type", "").endswith("/image")
            or not old_target.startswith("ppt/media/")
            or old_target not in z.NameToInfo
        ):
            raise ValueError("Expected an embedded slide image")
        with Image.open(BytesIO(img_bytes)) as image:
            if Image.MIME.get(image.format) != IMG_MIME[ext]:
                raise ValueError("Image type does not match extension")
            image.verify()

        # Several picture shapes may use the same rId, even on a single slide.
        shared_here = (
            sum(
                1
                for node in slide_root.iter()
                for k, v in node.attrib.items()
                if k.startswith("{%s}" % NS["r"]) and v == rid
            )
            > 1
        )
        if blip.get("{%s}link" % NS["r"]) or any(t.tag.endswith("}svgBlip") for t in blip.iter()):
            raise ValueError(
                "Linked or dual SVG/raster images require replacing both source representations"
            )
        for crop in target_pic.findall("p:blipFill/a:srcRect", NS):
            crop.getparent().remove(crop)

        # Fit picture box aspect ratio cleanly inside original bounding box
        if "alt" in spec:
            target_pic.find("p:nvPicPr/p:cNvPr", NS).set("descr", spec["alt"])
        _fit_pic_xfrm(target_pic, BytesIO(img_bytes), mode, point)

        # Safe in-place replacement: overwrite media bytes only if unshared AND same extension;
        # otherwise allocate a fresh media part so no other slide/master is ever affected.
        if (
            not shared_here
            and media_counts.get(old_target, 0) == 1
            and Path(old_target).suffix.lower() == ext
            and old_target not in updates
        ):
            updates[old_target] = img_bytes
        else:
            existing_names = set(z.namelist()) | set(additions.keys())
            seq = 1
            new_media = f"ppt/media/revised_s{slide_num}_{seq}{ext}"
            while new_media in existing_names:
                seq += 1
                new_media = f"ppt/media/revised_s{slide_num}_{seq}{ext}"
            additions[new_media] = img_bytes
            _ensure_content_type(ct_root, ext)

            if not shared_here:
                rel_el.set("Target", posixpath.relpath(new_media, folder))
                rels_changed = True
                media_counts[old_target] -= 1
                if not media_counts[old_target]:
                    removed.add(old_target)
                    for override in list(ct_root):
                        if override.get("PartName", "").lstrip("/") == old_target:
                            ct_root.remove(override)
                continue

            # Create new relationship ID on this slide
            used_rids = set(rid_map.keys())
            rnum = len(used_rids) + 1
            new_rid = f"rId{rnum}"
            while new_rid in used_rids:
                rnum += 1
                new_rid = f"rId{rnum}"
            rel_target = posixpath.relpath(new_media, folder)
            new_rel = ET.SubElement(
                rels_root,
                f"{{{REL_NS}}}Relationship",
                Id=new_rid,
                Type=rel_el.get("Type"),
                Target=rel_target,
            )
            rid_map[new_rid] = new_rel
            blip.set(EMBED_ATTR, new_rid)
            rels_changed = True

    if rels_changed:
        updates[rels_part] = ET.tostring(
            rels_root, encoding="UTF-8", xml_declaration=True, standalone=True
        )


def replace_notes_on_slide(
    z: ZipFile, slide_num: int, part: str, new_notes: str, updates: dict[str, bytes]
):
    """Replace speaker notes body text IN-PLACE on an existing notesSlide part."""
    notes_part = related(z, part, "notesSlide")
    if not notes_part or notes_part not in z.namelist():
        raise ValueError(f"Slide {slide_num} has no existing notesSlide part to update in-place")
    nroot = ET.fromstring(z.read(notes_part), parser=ET.XMLParser(resolve_entities=False))
    body_sp = None
    for sp in nroot.findall(".//p:sp", NS):
        if sp.find(".//p:ph[@type='body']", NS) is not None:
            body_sp = sp
            break
    if body_sp is None:
        raise ValueError(f"Slide {slide_num} notesSlide is missing body placeholder")
    txBody = body_sp.find("p:txBody", NS)
    if txBody is None:
        raise ValueError(f"Slide {slide_num} notesSlide body placeholder is missing txBody")

    tmpl_rPr = None
    for r in txBody.findall(".//a:r", NS):
        rPr = r.find("a:rPr", NS)
        if rPr is not None:
            tmpl_rPr = copy.deepcopy(rPr)
            break

    for child in list(txBody):
        if child.tag == "{%s}p" % NS["a"]:
            txBody.remove(child)

    for line in new_notes.strip().split("\n"):
        p_el = ET.SubElement(txBody, "{%s}p" % NS["a"])
        r_el = ET.SubElement(p_el, "{%s}r" % NS["a"])
        if tmpl_rPr is not None:
            r_el.append(copy.deepcopy(tmpl_rPr))
        t_el = ET.SubElement(r_el, "{%s}t" % NS["a"])
        t_el.text = line

    updates[notes_part] = ET.tostring(nroot, encoding="UTF-8", xml_declaration=True, standalone=True)


def revise(
    source,
    output,
    edits=None,
    keep="",
    engine="auto",
    *,
    visual=True,
    plan=None,
    images=None,
    notes=None,
    objects=None,
    strict_impact=False,
    impact_pages="",
    impact_report=None,
):
    guard(output, ".pptx", source, plan, fresh=True)
    if source.suffix.lower() != ".pptx":
        raise ValueError("Only PPTX revisions are supported")
    backup = output.with_suffix(".original.pptx")
    report = output.with_suffix(".changes.json")
    comparison = output.with_suffix(".comparison")
    if impact_report is not None:
        if any(p.resolve() in impact_report.resolve().parents for p in (output, backup, report, comparison)):
            raise ValueError("Choose a diagnostic path outside all delivery paths")
        guard(impact_report, ".json", source, plan, report, fresh=True)
    if visual:
        check_new([comparison])
    for path in (backup, report):
        guard(path, path.suffix, source, plan, fresh=True)
    if objects is not None and not isinstance(objects, dict):
        raise ValueError("Expected a slide-to-object mapping")
    if not edits and not images and not notes and not objects:
        raise ValueError("Provide at least one of edits, objects, images, or notes")
    if edits is not None and not isinstance(edits, dict):
        raise ValueError("edits must be a slide-to-replacement mapping")
    if images is not None and not isinstance(images, dict):
        raise ValueError("images must be a slide-to-picture mapping")
    if notes is not None and not isinstance(notes, dict):
        raise ValueError("notes must be a slide-to-text mapping")

    def identity():
        st = source.stat()
        return st.st_dev, st.st_ino, st.st_size, st.st_mtime_ns

    version = identity()
    with ZipFile(source) as z:
        _, pages = index(z)
        watch = set(parse_slide_list(impact_pages,len(pages))) if impact_pages else set()
        locked = set(parse_slide_list(keep, len(pages))) if keep else set()
        changed_visual: set[int] = set()
        changed_any: set[int] = set()
        updates: dict[str, bytes] = {}
        additions: dict[str, bytes] = {}
        removed: set[str] = set()
        slide_roots: dict[int, tuple[str, object]] = {}
        media_counts = _media_ref_counts(z) if images else {}
        ct_orig = z.read("[Content_Types].xml")
        ct_root = ET.fromstring(ct_orig, parser=ET.XMLParser(resolve_entities=False))

        def _get_slide(n: int):
            if n in locked or not 1 <= n <= len(pages):
                raise ValueError(f"Protected or out-of-range slide edit: {n}")
            if n not in slide_roots:
                part = pages[n - 1]["part"]
                root = ET.fromstring(z.read(part), parser=ET.XMLParser(resolve_entities=False))
                slide_roots[n] = (part, root)
            return slide_roots[n]

        if edits:
            seen_edit: set[int] = set()
            for number, changes in edits.items():
                n = int(number)
                if n in seen_edit or not changes or not isinstance(changes, dict):
                    raise ValueError(f"Duplicate or empty slide text edit: {n}")
                seen_edit.add(n)
                _, root = _get_slide(n)
                for old, new in changes.items():
                    replace(root, old, new)
                changed_visual.add(n)
                changed_any.add(n)

        if objects:
            import native_edit
            from chart_review import read_chart, series_unit

            inbound = native_edit.counts(z)
            data_changes: list[dict] = []
            for number, operations in objects.items():
                n = int(number)
                if n in changed_any:
                    raise ValueError("Do not combine slide-wide text and object edits on the same slide")
                part, root = _get_slide(n)
                rels = relationships(z, part)
                for op in operations:
                    if isinstance(op, dict) and {"id", "series", "expected", "values"} <= set(op):
                        shape = native_edit.locate(root, op["id"])
                        c_el = shape.find(".//" + native_edit.C + "chart")
                        if c_el is not None:
                            rid = c_el.get(native_edit.RID)
                            kind, cpath = rels.get(rid, ("", None))
                            if kind == "chart" and cpath:
                                info = read_chart(z, cpath)
                                s_idx = op["series"] - 1
                                if 0 <= s_idx < len(info["series"]):
                                    pts = info["series"][s_idx]["points"]
                                    old_vals = op["expected"]
                                    new_vals = op["values"]
                                    valid_nums = (
                                        isinstance(old_vals, list)
                                        and isinstance(new_vals, list)
                                        and len(old_vals) == len(new_vals)
                                        and all(
                                            type(v) in (int, float) for v in (*old_vals, *new_vals)
                                        )
                                    )
                                    if valid_nums:
                                        old_vals = [Decimal(str(x)) for x in old_vals]
                                        new_vals = [Decimal(str(x)) for x in new_vals]
                                        old_sum = sum(old_vals) if len(old_vals) > 1 else None
                                        new_sum = sum(new_vals) if len(new_vals) > 1 else None
                                        for idx_pt, (ov, nv) in enumerate(zip(old_vals, new_vals)):
                                            if ov != nv:
                                                cat = pts[idx_pt][0] if idx_pt < len(pts) else ""
                                                others = [
                                                    (pts[j][0], old_vals[j], new_vals[j])
                                                    for j in range(len(new_vals))
                                                    if j != idx_pt and j < len(pts)
                                                ]
                                                data_changes.append(
                                                    {
                                                        "slide": n,
                                                        "source_kind": "chart",
                                                        "percent": series_unit(info["series"][s_idx], info["title"])
                                                        in ("%", "‰"),
                                                        "category": cat,
                                                        "old": ov,
                                                        "new": nv,
                                                        "old_sum": old_sum,
                                                        "new_sum": new_sum,
                                                        "other_points": others,
                                                    }
                                                )
                    elif isinstance(op, dict) and {"id", "cell", "old", "new"} <= set(op):
                        if op["old"] != op["new"]:
                            data_changes.append(
                                {
                                    "slide": n,
                                    "source_kind": "table",
                                    "category": "",
                                    "old": op["old"],
                                    "new": op["new"],
                                }
                            )
                if not native_edit.apply(z, part, root, operations, updates, inbound, replace):
                    # Only chart parts changed. Preserve slide XML byte-for-byte.
                    slide_roots.pop(n)
                changed_visual.add(n)
                changed_any.add(n)
        if images:
            seen_img: set[int] = set()
            for number, pic_specs in images.items():
                n = int(number)
                if n in seen_img or not pic_specs or not isinstance(pic_specs, dict):
                    raise ValueError(f"Duplicate or empty slide image edit: {n}")
                seen_img.add(n)
                part, root = _get_slide(n)
                replace_images_on_slide(
                    z, n, part, root, pic_specs, updates, additions, media_counts, ct_root, removed
                )
                changed_visual.add(n)
                changed_any.add(n)

        for n, (part, root) in slide_roots.items():
            updates[part] = ET.tostring(root, encoding="UTF-8", xml_declaration=True, standalone=True)

        if notes:
            seen_notes: set[int] = set()
            for number, text in notes.items():
                n = int(number)
                if (
                    n in locked
                    or not 1 <= n <= len(pages)
                    or n in seen_notes
                    or not isinstance(text, str)
                ):
                    raise ValueError(f"Protected, duplicate, or invalid slide notes edit: {n}")
                seen_notes.add(n)
                part = pages[n - 1]["part"]
                replace_notes_on_slide(z, n, part, text, updates)
                changed_any.add(n)

        if additions:
            ct_new = ET.tostring(ct_root, encoding="UTF-8", xml_declaration=True, standalone=True)
            if ct_new != ct_orig:
                updates["[Content_Types].xml"] = ct_new

        changed = sorted(changed_any)
        with new_outputs(backup, report, output, directories=[comparison] if visual else []) as staged:
            staged_backup, staged_report, temp = staged[:3]
            shutil.copyfile(source, staged_backup)
            with ZipFile(temp, "w") as dst:
                for entry in z.infolist():
                    name = entry.filename
                    if name in removed:
                        continue
                    dst.writestr(copy.copy(entry), updates[name] if name in updates else z.read(name))
                for name, blob in additions.items():
                    dst.writestr(name, blob)
            with ZipFile(temp) as result:
                from collections import Counter

                from office_check import issues

                if Counter(issues(result)) - Counter(issues(z)):
                    raise ValueError("Revision introduced new package errors")
                if (
                    index(result)[1] != pages
                    or result.testzip()
                    or any(
                        result.read(name) != z.read(name)
                        for name in z.namelist()
                        if name not in updates and name not in removed
                    )
                ):
                    raise ValueError("Preserved package parts changed")
            if identity() != version:
                raise ValueError("Source changed during editing. Re-open the current version.")
            if objects:
                from chart_review import check_tables
                from inspect_style import inspect_slides

                def inconsistencies(path):
                    findings = set()
                    for snum, shapes in (
                        inspect_slides(path, ",".join(map(str, changed))).get("slides", {}).items()
                    ):

                        def flag(code, message, severity="warning", slide_key=snum):
                            if code in ("CHART_TABLE_MISMATCH", "CHART_WORKBOOK"):
                                findings.add((slide_key, code, message))

                        check_tables(shapes, flag)
                    return findings

                if new_issues := inconsistencies(temp) - inconsistencies(source):
                    raise ValueError(
                        f"Review table and chart data on edited slide: {sorted(new_issues)[0]}"
                    )
            impact_review: list[dict] = []
            if objects and data_changes:
                from data_impact import scan_change_impact

                with ZipFile(temp) as res_z:
                    impact_review = scan_change_impact(
                        res_z,
                        pages,
                        data_changes,
                        watch=watch,
                    )
            if impact_review:
                for hit in impact_review:
                    print(
                        f"  [IMPACT] Slide {hit['slide']:2d} ({hit['location']} · {hit['kind']}): "
                        f"found {hit['found']!r} — {hit['reason']}"
                    )
            summary = dict(
                changed=changed,
                visual_changed=sorted(changed_visual),
                preserved=[p["slide"] for p in pages if p["slide"] not in changed],
                backup=str(backup),
                edits=edits or {},
                objects=objects or {},
                images=images or {},
                notes_slides=sorted(int(k) for k in (notes or {}).keys()),
                changed_parts=sorted(set(updates) | set(additions) | removed),
                impact_review=impact_review,
                visual=False,
            )
            if strict_impact and impact_review:
                if impact_report is not None:
                    with new_outputs(impact_report) as (diagnostic,):
                        write_json(diagnostic, {"impact_review": impact_review}, source, plan)
                raise ValueError(f"Found {len(impact_review)} potentially stale linked value(s); review [IMPACT] above")
            if visual:
                folder = staged[3]
                folder.mkdir()
                allow_spec = ",".join(map(str, sorted(changed_visual))) if changed_visual else ""
                res = inspect(temp, folder, engine, baseline=staged_backup, allow=allow_spec)
                # Preview manifests are consumed after staging directories have gone.
                for manifest in (folder / "render.json", folder / "baseline" / "render.json"):
                    if manifest.is_file():
                        record = json.loads(manifest.read_text(encoding="utf8"))
                        record["source"] = str(backup if manifest.parent != folder else output)
                        for field in ("sheet", "pdf"):
                            if record.get(field):
                                record[field] = str(comparison / Path(record[field]).relative_to(folder))
                        record["slide_images"] = [
                            str(comparison / Path(pic).relative_to(folder)) for pic in record.get("slide_images", [])
                        ]
                        write_json(manifest, record)
                summary.update(
                    visual=True,
                    comparison=str(comparison),
                    issues=res["issues"],
                    warnings=res.get("warnings", []),
                    diff=res["changes"],
                )
                shown = {p["slide"] for p in res["pages_detail"]}
                summary["unrendered"] = [p["slide"] for p in pages if p["slide"] not in shown]
                if res["issues"] or any(c["unexpected"] for c in res["changes"]):
                    raise ValueError(f"Review visual differences before publishing: {res['issues']} {res['changes']}")
            if identity() != version:
                raise ValueError("Source changed while reviewing. Use the current version.")
            write_json(staged_report, summary, source, plan)
    return summary


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("source", type=Path)
    ap.add_argument("--edits", type=Path, default=None, help='Text JSON, e.g. {"2":{"old":"new"}}')
    ap.add_argument(
        "--images", type=Path, default=None, help='Image JSON, e.g. {"5":{"1":"/abs/fig.png"}}'
    )
    ap.add_argument("--objects", type=Path, help="Object IDs with scoped text, cell and series edits")
    ap.add_argument("--notes", type=Path, default=None, help='Notes JSON, e.g. {"1":"新讲稿..."}')
    ap.add_argument("--impact-report", type=Path, help="Optional fresh JSON path for a blocked strict-impact review")
    ap.add_argument("--impact-pages", default="", help="Also check these pages for the same quantities, e.g. 1,3-4")
    ap.add_argument("--keep", default="", help="Additional explicit locks, e.g. 1,3-4")
    ap.add_argument("--engine", choices=["auto", "powerpoint", "libreoffice"], default="auto")
    ap.add_argument("--no-render", action="store_true", help="Structural check only")
    ap.add_argument(
        "--strict-impact",
        action="store_true",
        help="Fail if linked KPIs, derived numbers, or notes appear stale after data edits",
    )
    ap.add_argument("-o", "--output", type=Path, required=True)
    args = ap.parse_args()
    try:
        edits = json.loads(args.edits.read_text(encoding="utf8")) if args.edits else None
        images = json.loads(args.images.read_text(encoding="utf8")) if args.images else None
        notes = json.loads(args.notes.read_text(encoding="utf8")) if args.notes else None
        print(
            revise(
                args.source,
                args.output,
                edits,
                args.keep,
                args.engine,
                visual=not args.no_render,
                plan=args.edits or args.images or args.notes or args.objects,
                objects=json.loads(args.objects.read_text(encoding="utf-8-sig"))
                if args.objects
                else None,
                images=images,
                notes=notes,
                strict_impact=args.strict_impact,
                impact_pages=args.impact_pages,
                impact_report=args.impact_report,
            )
        )
    except (OSError, ValueError, RuntimeError, KeyError) as exc:
        ap.error(str(exc))


if __name__ == "__main__":
    main()
