#!/usr/bin/env python3
# /// script
# requires-python = ">=3.10"
# dependencies = ["lxml"]
# ///
"""
Slide-level structural operations on .pptx decks with full OOXML package verification:
- Reorder, delete, or duplicate slides (--order / --drop)
- Purge unreferenced media, orphan slides, notes, charts, and stale overrides (--clean)
- Merge one or more .pptx decks while preserving distinct masters, layouts, themes, notes, and media (--merge)
"""

from __future__ import annotations

import argparse
import copy
import json
import posixpath
from collections import Counter
from pathlib import Path
from zipfile import ZIP_DEFLATED, BadZipFile, ZipFile

from deck import NS, PRES, RID, atomic, guard, index, parse_slide_list
from lxml import etree as ET
from office_check import issues as package_issues

REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
P_NS = NS["p"]
R_NS = NS["r"]
XML_PARSER = ET.XMLParser(resolve_entities=False, no_network=True)


def _rels_path(part: str) -> str:
    if not part:
        return "_rels/.rels"
    folder, fname = posixpath.split(part)
    return posixpath.join(folder, "_rels", fname + ".rels")


def _to_xml(root) -> bytes:
    return ET.tostring(root, encoding="UTF-8", xml_declaration=True, standalone=True)


def _parse_order_spec(spec: str, total: int) -> list[int]:
    """Parse ordered slide spec allowing duplicates and custom order, e.g. '1,3,3,2,5-6'."""
    out: list[int] = []
    for raw_tok in spec.split(","):
        tok = raw_tok.strip()
        if not tok:
            continue
        if "-" in tok:
            lo_s, hi_s = tok.split("-", 1)
            lo, hi = int(lo_s.strip()), int(hi_s.strip())
            if not (1 <= lo <= total and 1 <= hi <= total):
                raise ValueError(f"Slide range {tok!r} out of bounds for {total} slides")
            step = 1 if lo <= hi else -1
            out.extend(range(lo, hi + step, step))
        else:
            n = int(tok)
            if not 1 <= n <= total:
                raise ValueError(f"Slide number {n} out of bounds for {total} slides")
            out.append(n)
    if not out:
        raise ValueError("Slide order cannot be empty")
    return out


def _next_numbered(existing: set[str], prefix: str, suffix: str = ".xml") -> str:
    n = 1
    while f"{prefix}{n}{suffix}" in existing:
        n += 1
    name = f"{prefix}{n}{suffix}"
    existing.add(name)
    return name


def _next_rid(rels_root) -> str:
    used = {el.get("Id") for el in rels_root.findall(f"{{{REL_NS}}}Relationship")}
    n = 1
    while f"rId{n}" in used:
        n += 1
    return f"rId{n}"


def _sync_content_types(ct_root, files: dict[str, bytes]) -> None:
    """Drop stale Override entries whose PartName no longer exists in the package."""
    valid = set(files.keys())
    for el in list(ct_root.findall(f"{{{CT_NS}}}Override")):
        part = (el.get("PartName") or "").lstrip("/")
        if part and part not in valid:
            ct_root.remove(el)


def _ensure_override(ct_root, part: str, content_type: str) -> None:
    pname = "/" + part.lstrip("/")
    for el in ct_root.findall(f"{{{CT_NS}}}Override"):
        if el.get("PartName") == pname:
            return
    ET.SubElement(ct_root, f"{{{CT_NS}}}Override", PartName=pname, ContentType=content_type)


def _ensure_default(ct_root, ext: str, content_type: str) -> None:
    ext_l = ext.lstrip(".").lower()
    for el in ct_root.findall(f"{{{CT_NS}}}Default"):
        if (el.get("Extension") or "").lower() == ext_l:
            return
    ET.SubElement(ct_root, f"{{{CT_NS}}}Default", Extension=ext_l, ContentType=content_type)


def _live_parts(files: dict[str, bytes]) -> set[str]:
    """Trace every part reachable from _rels/.rels and ppt/presentation.xml."""
    pending = ["", PRES]
    seen: set[str] = {"[Content_Types].xml"}
    while pending:
        owner = pending.pop()
        if owner in seen:
            continue
        if owner:
            seen.add(owner)
        rp = _rels_path(owner)
        if rp not in files:
            continue
        seen.add(rp)
        rels_root = ET.fromstring(files[rp], parser=XML_PARSER)
        owner_dir = posixpath.dirname(owner)
        live_rids = None
        if owner.endswith(".xml") and owner in files:
            try:
                doc_root = ET.fromstring(files[owner], parser=XML_PARSER)
                live_rids = {
                    v
                    for el in doc_root.iter()
                    for k, v in el.attrib.items()
                    if k.startswith(f"{{{R_NS}}}")
                }
            except ET.XMLSyntaxError:
                live_rids = None
        for rel in rels_root.findall(f"{{{REL_NS}}}Relationship"):
            if rel.get("TargetMode") == "External":
                continue
            rid = rel.get("Id", "")
            raw_target = (rel.get("Target") or "").partition("#")[0]
            target = (
                posixpath.normpath(posixpath.join(owner_dir, raw_target)).lstrip("/")
                if raw_target
                else owner
            )
            # Only keep media/chart/embedding rels if actually referenced by the XML
            if (
                live_rids is not None
                and target.startswith(("ppt/media/", "ppt/charts/", "ppt/embeddings/"))
                and rid not in live_rids
            ):
                continue
            if target in files:
                pending.append(target)
    return seen


def _clean_package(files: dict[str, bytes]) -> list[str]:
    """Remove unreferenced parts (orphan slides, notes, media, charts, embeddings, rels)."""
    live = _live_parts(files)
    removable_prefixes = (
        "ppt/slides/",
        "ppt/notesSlides/",
        "ppt/media/",
        "ppt/charts/",
        "ppt/embeddings/",
    )
    removed = []
    for name in sorted(list(files.keys())):
        if name not in live and name.startswith(removable_prefixes):
            del files[name]
            removed.append(name)
    ct_root = ET.fromstring(files["[Content_Types].xml"], parser=XML_PARSER)
    _sync_content_types(ct_root, files)
    files["[Content_Types].xml"] = _to_xml(ct_root)
    return removed


def _reorder_and_duplicate(files: dict[str, bytes], order: list[int]) -> None:
    """Apply slide ordering/deletion/duplication directly to the in-memory package."""
    pres_root = ET.fromstring(files[PRES], parser=XML_PARSER)
    pres_rels_path = _rels_path(PRES)
    pres_rels = ET.fromstring(files[pres_rels_path], parser=XML_PARSER)
    ct_root = ET.fromstring(files["[Content_Types].xml"], parser=XML_PARSER)

    rel_by_id = {el.get("Id"): el for el in pres_rels.findall(f"{{{REL_NS}}}Relationship")}
    sld_id_lst = pres_root.find(f"{{{P_NS}}}sldIdLst")
    if sld_id_lst is None:
        raise ValueError("Presentation is missing p:sldIdLst")
    orig_entries = list(sld_id_lst.findall(f"{{{P_NS}}}sldId"))
    max_sld_id = max([int(el.get("id", "255")) for el in orig_entries], default=255)
    existing_paths = set(files.keys())

    # Capture original (sldId_el, part_path, rel_el)
    orig_slides: list[tuple[object, str, object]] = []
    for el in orig_entries:
        rid = el.get(RID)
        rel_el = rel_by_id[rid]
        part = posixpath.normpath(posixpath.join("ppt", rel_el.get("Target"))).lstrip("/")
        orig_slides.append((el, part, rel_el))

    ct_map = {
        (el.get("PartName") or "").lstrip("/"): el.get("ContentType")
        for el in ct_root.findall(f"{{{CT_NS}}}Override")
    }

    new_sld_els = []
    used_indices: set[int] = set()
    kept_rids: set[str] = set()

    for idx in order:
        orig_el, orig_part, orig_rel = orig_slides[idx - 1]
        if idx not in used_indices:
            used_indices.add(idx)
            kept_rids.add(orig_el.get(RID))
            new_sld_els.append(copy.deepcopy(orig_el))
            continue

        # Duplicate slide cleanly (new slide XML, new slide rels, cloned notesSlide if present)
        new_slide_part = _next_numbered(existing_paths, "ppt/slides/slide", ".xml")
        files[new_slide_part] = files[orig_part]
        _ensure_override(
            ct_root,
            new_slide_part,
            ct_map.get(
                orig_part,
                "application/vnd.openxmlformats-officedocument.presentationml.slide+xml",
            ),
        )
        orig_srels_path = _rels_path(orig_part)
        if orig_srels_path in files:
            srels_root = ET.fromstring(files[orig_srels_path], parser=XML_PARSER)
            for rel in srels_root.findall(f"{{{REL_NS}}}Relationship"):
                if rel.get("TargetMode") == "External":
                    continue
                if rel.get("Type", "").endswith("/chart"):
                    # A cloned slide owns its chart data. Keep style and color parts shared and read-only.
                    chart = posixpath.normpath(
                        posixpath.join(posixpath.dirname(orig_part), rel.get("Target"))
                    ).lstrip("/")
                    if chart not in files or posixpath.dirname(chart) != "ppt/charts":
                        raise ValueError("Unsupported chart location for slide duplication")
                    copy_chart = _next_numbered(existing_paths, "ppt/charts/chart")
                    files[copy_chart] = files[chart]
                    _ensure_override(
                        ct_root,
                        copy_chart,
                        ct_map.get(
                            chart, "application/vnd.openxmlformats-officedocument.drawingml.chart+xml"
                        ),
                    )
                    rel.set("Target", posixpath.relpath(copy_chart, posixpath.dirname(new_slide_part)))
                    if _rels_path(chart) in files:
                        cr = ET.fromstring(files[_rels_path(chart)], parser=XML_PARSER)
                        for link in cr:
                            if link.get("TargetMode") == "External" or not link.get("Type", "").endswith(
                                "/package"
                            ):
                                continue
                            book = posixpath.normpath(
                                posixpath.join("ppt/charts", link.get("Target"))
                            ).lstrip("/")
                            if book not in files or not book.startswith("ppt/embeddings/"):
                                raise ValueError("Unsupported embedded chart workbook")
                            new_book = _next_numbered(
                                existing_paths, "ppt/embeddings/ChartData", posixpath.splitext(book)[1]
                            )
                            files[new_book] = files[book]
                            if book in ct_map:
                                _ensure_override(ct_root, new_book, ct_map[book])
                            link.set("Target", posixpath.relpath(new_book, "ppt/charts"))
                        files[_rels_path(copy_chart)] = _to_xml(cr)
                        existing_paths.add(_rels_path(copy_chart))
                if rel.get("Type", "").endswith("/notesSlide"):
                    orig_notes = posixpath.normpath(
                        posixpath.join(posixpath.dirname(orig_part), rel.get("Target"))
                    ).lstrip("/")
                    if orig_notes in files:
                        new_notes = _next_numbered(existing_paths, "ppt/notesSlides/notesSlide", ".xml")
                        files[new_notes] = files[orig_notes]
                        _ensure_override(
                            ct_root,
                            new_notes,
                            ct_map.get(
                                orig_notes,
                                "application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml",
                            ),
                        )
                        rel.set(
                            "Target", posixpath.relpath(new_notes, posixpath.dirname(new_slide_part))
                        )
                        orig_nrels = _rels_path(orig_notes)
                        if orig_nrels in files:
                            nrels_root = ET.fromstring(files[orig_nrels], parser=XML_PARSER)
                            for nrel in nrels_root.findall(f"{{{REL_NS}}}Relationship"):
                                if nrel.get("Type", "").endswith("/slide"):
                                    nrel.set(
                                        "Target",
                                        posixpath.relpath(new_slide_part, posixpath.dirname(new_notes)),
                                    )
                            new_nrels = _rels_path(new_notes)
                            files[new_nrels] = _to_xml(nrels_root)
                            existing_paths.add(new_nrels)
            new_srels_path = _rels_path(new_slide_part)
            files[new_srels_path] = _to_xml(srels_root)
            existing_paths.add(new_srels_path)

        new_rid = _next_rid(pres_rels)
        ET.SubElement(
            pres_rels,
            f"{{{REL_NS}}}Relationship",
            Id=new_rid,
            Type=orig_rel.get("Type"),
            Target=posixpath.relpath(new_slide_part, "ppt"),
        )
        kept_rids.add(new_rid)
        max_sld_id += 1
        new_el = ET.Element(f"{{{P_NS}}}sldId")
        new_el.set("id", str(max_sld_id))
        new_el.set(RID, new_rid)
        new_sld_els.append(new_el)

    # Remove dropped slide relationships from presentation.xml.rels
    for el in list(pres_rels.findall(f"{{{REL_NS}}}Relationship")):
        if el.get("Type", "").endswith("/slide") and el.get("Id") not in kept_rids:
            pres_rels.remove(el)

    for el in list(sld_id_lst):
        sld_id_lst.remove(el)
    for el in new_sld_els:
        sld_id_lst.append(el)

    files[PRES] = _to_xml(pres_root)
    files[pres_rels_path] = _to_xml(pres_rels)
    files["[Content_Types].xml"] = _to_xml(ct_root)


def _merge_other(files: dict[str, bytes], other_path: Path, merge_seq: int) -> int:
    """Merge all slides (with their layouts, masters, themes, notes, media, charts) from other_path."""
    with ZipFile(other_path) as oz:
        o_wh, o_pages = index(oz)
        other_files = {n: oz.read(n) for n in oz.namelist() if not n.endswith("/")}

    pres_root = ET.fromstring(files[PRES], parser=XML_PARSER)
    sz = pres_root.find(f"{{{P_NS}}}sldSz")
    b_wh = (int(sz.get("cx")) / 914400, int(sz.get("cy")) / 914400)
    if abs(b_wh[0] - o_wh[0]) > 0.05 or abs(b_wh[1] - o_wh[1]) > 0.05:
        raise ValueError(
            f"Slide size mismatch: base is {b_wh[0]:.2f}x{b_wh[1]:.2f} in, "
            f"{other_path.name} is {o_wh[0]:.2f}x{o_wh[1]:.2f} in"
        )

    pres_rels_path = _rels_path(PRES)
    pres_rels = ET.fromstring(files[pres_rels_path], parser=XML_PARSER)
    ct_root = ET.fromstring(files["[Content_Types].xml"], parser=XML_PARSER)
    other_ct = ET.fromstring(other_files["[Content_Types].xml"], parser=XML_PARSER)

    # Copy any missing Default content types (e.g. jpg/webp/xlsx)
    for d in other_ct.findall(f"{{{CT_NS}}}Default"):
        if d.get("Extension") and d.get("ContentType"):
            _ensure_default(ct_root, d.get("Extension"), d.get("ContentType"))

    other_ct_overrides = {
        (el.get("PartName") or "").lstrip("/"): el.get("ContentType")
        for el in other_ct.findall(f"{{{CT_NS}}}Override")
    }

    # Find existing notesMaster in base deck (if any) to reuse for imported notesSlides
    base_notes_master = None
    for rel in pres_rels.findall(f"{{{REL_NS}}}Relationship"):
        if rel.get("Type", "").endswith("/notesMaster"):
            base_notes_master = posixpath.normpath(posixpath.join("ppt", rel.get("Target"))).lstrip("/")
            break

    # Collect all reachable parts starting from other's slides
    other_slide_parts = [p["part"] for p in o_pages]
    to_visit = list(other_slide_parts)
    reachable: set[str] = set()
    while to_visit:
        part = to_visit.pop()
        if part in reachable or part not in other_files:
            continue
        reachable.add(part)
        rp = _rels_path(part)
        if rp not in other_files:
            continue
        rroot = ET.fromstring(other_files[rp], parser=XML_PARSER)
        pdir = posixpath.dirname(part)
        for rel in rroot.findall(f"{{{REL_NS}}}Relationship"):
            if rel.get("TargetMode") == "External":
                continue
            raw_t = (rel.get("Target") or "").partition("#")[0]
            if not raw_t:
                continue
            target = posixpath.normpath(posixpath.join(pdir, raw_t)).lstrip("/")
            # Skip back-links to other's presentation.xml or notesMaster if base already has one
            if target == PRES:
                continue
            if rel.get("Type", "").endswith("/notesMaster") and base_notes_master:
                continue
            if target in other_files and target not in reachable:
                to_visit.append(target)

    # Allocate non-colliding target paths for every reachable part from other
    existing_paths = set(files.keys())
    path_map: dict[str, str] = {}

    def alloc_path(old_p: str) -> str:
        if old_p in path_map:
            return path_map[old_p]
        if old_p.startswith("ppt/slides/"):
            new_p = _next_numbered(existing_paths, "ppt/slides/slide", ".xml")
        elif old_p.startswith("ppt/slideLayouts/"):
            new_p = _next_numbered(existing_paths, "ppt/slideLayouts/slideLayout", ".xml")
        elif old_p.startswith("ppt/slideMasters/"):
            new_p = _next_numbered(existing_paths, "ppt/slideMasters/slideMaster", ".xml")
        elif old_p.startswith("ppt/theme/"):
            new_p = _next_numbered(existing_paths, "ppt/theme/theme", ".xml")
        elif old_p.startswith("ppt/notesSlides/"):
            new_p = _next_numbered(existing_paths, "ppt/notesSlides/notesSlide", ".xml")
        elif old_p.startswith("ppt/notesMasters/"):
            new_p = _next_numbered(existing_paths, "ppt/notesMasters/notesMaster", ".xml")
        elif old_p.startswith("ppt/charts/"):
            new_p = _next_numbered(existing_paths, "ppt/charts/chart", ".xml")
        elif old_p.startswith("ppt/media/"):
            stem = Path(old_p).stem
            ext = Path(old_p).suffix
            new_p = _next_numbered(existing_paths, f"ppt/media/m{merge_seq}_{stem}_", ext)
        elif old_p.startswith("ppt/embeddings/"):
            stem = Path(old_p).stem
            ext = Path(old_p).suffix
            new_p = _next_numbered(existing_paths, f"ppt/embeddings/m{merge_seq}_{stem}_", ext)
        else:
            folder, fname = posixpath.split(old_p)
            stem = Path(fname).stem
            ext = Path(fname).suffix
            new_p = _next_numbered(existing_paths, posixpath.join(folder, f"m{merge_seq}_{stem}_"), ext)
        path_map[old_p] = new_p
        return new_p

    for part in sorted(reachable):
        alloc_path(part)

    # Track unique IDs for masters (>= 2147483648), layouts (>= 2147483648), slides (>= 256)
    used_big_ids: set[int] = set()
    for name, blob in files.items():
        if name == PRES or name.startswith("ppt/slideMasters/"):
            try:
                rt = ET.fromstring(blob, parser=XML_PARSER)
                for tag in ("sldMasterId", "sldLayoutId"):
                    for el in rt.findall(f".//{{{P_NS}}}{tag}"):
                        if (el.get("id") or "").isdigit():
                            used_big_ids.add(int(el.get("id")))
            except ET.XMLSyntaxError:
                pass
    next_big_id = max(used_big_ids, default=2147483648) + 1

    sld_id_lst = pres_root.find(f"{{{P_NS}}}sldIdLst")
    if sld_id_lst is None:
        sld_id_lst = ET.SubElement(pres_root, f"{{{P_NS}}}sldIdLst")
    next_sld_id = (
        max([int(el.get("id", "255")) for el in sld_id_lst.findall(f"{{{P_NS}}}sldId")], default=255) + 1
    )

    master_id_lst = pres_root.find(f"{{{P_NS}}}sldMasterIdLst")
    if master_id_lst is None:
        master_id_lst = ET.Element(f"{{{P_NS}}}sldMasterIdLst")
        pres_root.insert(0, master_id_lst)

    # Copy parts & rewrite rels
    imported_masters: list[str] = []
    imported_notes_masters: list[str] = []
    for old_p in sorted(reachable):
        new_p = path_map[old_p]
        blob = other_files[old_p]
        if old_p.startswith("ppt/slideMasters/"):
            # Remap sldLayoutId attributes to avoid collisions with base deck
            mroot = ET.fromstring(blob, parser=XML_PARSER)
            for l_el in mroot.findall(f".//{{{P_NS}}}sldLayoutId"):
                l_el.set("id", str(next_big_id))
                next_big_id += 1
            blob = _to_xml(mroot)
            imported_masters.append(new_p)
        elif old_p.startswith("ppt/notesMasters/"):
            imported_notes_masters.append(new_p)
        files[new_p] = blob
        if old_p in other_ct_overrides:
            _ensure_override(ct_root, new_p, other_ct_overrides[old_p])

        old_rp = _rels_path(old_p)
        if old_rp in other_files:
            rroot = ET.fromstring(other_files[old_rp], parser=XML_PARSER)
            old_dir = posixpath.dirname(old_p)
            new_dir = posixpath.dirname(new_p)
            for rel in list(rroot.findall(f"{{{REL_NS}}}Relationship")):
                if rel.get("TargetMode") == "External":
                    continue
                raw_t = (rel.get("Target") or "").partition("#")[0]
                if not raw_t:
                    continue
                old_target = posixpath.normpath(posixpath.join(old_dir, raw_t)).lstrip("/")
                if rel.get("Type", "").endswith("/notesMaster") and base_notes_master:
                    new_target = base_notes_master
                elif old_target in path_map:
                    new_target = path_map[old_target]
                else:
                    rroot.remove(rel)
                    continue
                rel.set("Target", posixpath.relpath(new_target, new_dir))
            new_rp = _rels_path(new_p)
            files[new_rp] = _to_xml(rroot)
            existing_paths.add(new_rp)

    # Register imported slideMasters into presentation.xml
    for new_m in imported_masters:
        m_rid = _next_rid(pres_rels)
        ET.SubElement(
            pres_rels,
            f"{{{REL_NS}}}Relationship",
            Id=m_rid,
            Type=f"{R_NS}/slideMaster",
            Target=posixpath.relpath(new_m, "ppt"),
        )
        m_el = ET.SubElement(master_id_lst, f"{{{P_NS}}}sldMasterId")
        m_el.set("id", str(next_big_id))
        m_el.set(RID, m_rid)
        next_big_id += 1

    # Register notesMaster if base lacked one and other provided one
    if not base_notes_master and imported_notes_masters:
        nm_part = imported_notes_masters[0]
        nm_rid = _next_rid(pres_rels)
        ET.SubElement(
            pres_rels,
            f"{{{REL_NS}}}Relationship",
            Id=nm_rid,
            Type=f"{R_NS}/notesMaster",
            Target=posixpath.relpath(nm_part, "ppt"),
        )
        nm_lst = pres_root.find(f"{{{P_NS}}}notesMasterIdLst")
        if nm_lst is None:
            nm_lst = ET.Element(f"{{{P_NS}}}notesMasterIdLst")
            # Insert immediately after sldMasterIdLst per OOXML CT_Presentation order
            idx_m = list(pres_root).index(master_id_lst)
            pres_root.insert(idx_m + 1, nm_lst)
        nm_el = ET.SubElement(nm_lst, f"{{{P_NS}}}notesMasterId")
        nm_el.set(RID, nm_rid)

    # Append imported slides in their original order
    for old_s in other_slide_parts:
        new_s = path_map[old_s]
        s_rid = _next_rid(pres_rels)
        ET.SubElement(
            pres_rels,
            f"{{{REL_NS}}}Relationship",
            Id=s_rid,
            Type=f"{R_NS}/slide",
            Target=posixpath.relpath(new_s, "ppt"),
        )
        s_el = ET.SubElement(sld_id_lst, f"{{{P_NS}}}sldId")
        s_el.set("id", str(next_sld_id))
        s_el.set(RID, s_rid)
        next_sld_id += 1

    files[PRES] = _to_xml(pres_root)
    files[pres_rels_path] = _to_xml(pres_rels)
    files["[Content_Types].xml"] = _to_xml(ct_root)
    return len(other_slide_parts)


def manage(
    source: Path,
    output: Path,
    *,
    order: str | None = None,
    drop: str | None = None,
    clean: bool = False,
    merge: list[Path] | None = None,
) -> dict:
    if not (order or drop or clean or merge):
        raise ValueError("Specify at least one of --order, --drop, --clean, or --merge")
    if order and drop:
        raise ValueError("Use either --order or --drop, not both together")
    sources = [source, *(merge or [])]
    for src in sources:
        if not src.exists() or src.suffix.lower() != ".pptx":
            raise ValueError(f"Expected an existing .pptx input: {src}")
    guard(output, ".pptx", *sources, fresh=True)

    with ZipFile(source) as z:
        _, orig_pages = index(z)
        orig_issues = Counter(package_issues(z))
        files = {n: z.read(n) for n in z.namelist() if not n.endswith("/")}

    merged_counts: dict[str, int] = {}
    if merge:
        for seq, other in enumerate(merge, 1):
            merged_counts[str(other)] = _merge_other(files, other, seq)

    # Re-read total count after any merge so --order / --drop can refer to merged deck too
    pres_root = ET.fromstring(files[PRES], parser=XML_PARSER)
    total_now = len(pres_root.findall(f"{{{P_NS}}}sldIdLst/{{{P_NS}}}sldId"))

    applied_order: list[int] | None = None
    if order:
        applied_order = _parse_order_spec(order, total_now)
        _reorder_and_duplicate(files, applied_order)
    elif drop:
        drop_set = set(parse_slide_list(drop, total_now))
        kept = [i for i in range(1, total_now + 1) if i not in drop_set]
        if not kept:
            raise ValueError("Cannot drop every slide in the presentation")
        applied_order = kept
        _reorder_and_duplicate(files, kept)

    removed_parts: list[str] = []
    if clean or order or drop:
        removed_parts = _clean_package(files)

    # Some Office exports declare the main part via an XML default only.
    # A redundant explicit override also works with readers requiring the canonical main part.
    ct = ET.fromstring(files["[Content_Types].xml"], parser=XML_PARSER)
    main_type = "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"
    if any(e.get("Extension") == "xml" and e.get("ContentType") == main_type for e in ct) and not any(
        e.get("PartName") == "/" + PRES for e in ct
    ):
        _ensure_override(ct, PRES, main_type)
        files["[Content_Types].xml"] = _to_xml(ct)
    with atomic(output, ".pptx", *sources, fresh=True) as tmp:
        with ZipFile(tmp, "w", compression=ZIP_DEFLATED) as dst:
            for name in sorted(files.keys()):
                dst.writestr(name, files[name])
        with ZipFile(tmp) as check_z:
            _, final_pages = index(check_z)
            new_errs = Counter(package_issues(check_z)) - orig_issues
            if new_errs:
                raise ValueError(f"Operation introduced package errors: {dict(new_errs)}")

    return {
        "source": str(source),
        "output": str(output),
        "original_slides": len(orig_pages),
        "merged_slides": merged_counts,
        "applied_order": applied_order,
        "final_slides": len(final_pages),
        "cleaned_parts": removed_parts,
    }


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("source", type=Path, help="Base .pptx file")
    ap.add_argument(
        "--order", default=None, help="Ordered slide list (supports duplicates), e.g. 1,2,2,4,3"
    )
    ap.add_argument("--drop", default=None, help="Slides to remove, e.g. 5,7-8")
    ap.add_argument("--clean", action="store_true", help="Purge unreferenced media and orphan parts")
    ap.add_argument(
        "--merge", type=Path, nargs="+", default=None, help="Additional .pptx decks to append"
    )
    ap.add_argument("-o", "--output", type=Path, required=True, help="New output .pptx path")
    args = ap.parse_args()
    try:
        rep = manage(
            args.source,
            args.output,
            order=args.order,
            drop=args.drop,
            clean=args.clean,
            merge=args.merge,
        )
    except (OSError, ValueError, KeyError, BadZipFile, ET.XMLSyntaxError) as exc:
        ap.error(str(exc))
    print(json.dumps(rep, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
