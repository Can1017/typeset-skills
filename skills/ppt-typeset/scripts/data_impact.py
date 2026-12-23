"""Cross-object data dependency and change-impact analysis for PowerPoint revisions."""

from __future__ import annotations

from decimal import Decimal, InvalidOperation
import re
from xml.etree import ElementTree as ET

from deck import NS, notes as read_notes, text_of

NUM_TOKEN_RE = re.compile(r"(?<![A-Za-z0-9_.])[-+]?\d{1,3}(?:,\d{3})*(?:\.\d+)?(?![A-Za-z0-9_])")
PCT_TOKEN_RE = re.compile(r"(?<![A-Za-z0-9_.])([-+]?\d+(?:\.\d+)?)\s*%")


def _to_dec(raw: str | int | float | Decimal) -> Decimal | None:
    try:
        d = Decimal(str(raw).replace(",", "").strip())
        return d if d.is_finite() else None
    except (InvalidOperation, ValueError):
        return None


def _fmt_num(d: Decimal) -> str:
    norm = d.normalize()
    text = format(norm, "f")
    return text.rstrip("0").rstrip(".") if "." in text else text


def _extract_numbers(text: str) -> list[tuple[Decimal, str]]:
    out: list[tuple[Decimal, str]] = []
    for m in NUM_TOKEN_RE.finditer(text):
        val = _to_dec(m.group(0))
        if val is not None:
            out.append((val, m.group(0)))
    return out


def _extract_percentages(text: str) -> list[tuple[Decimal, str]]:
    out: list[tuple[Decimal, str]] = []
    for m in PCT_TOKEN_RE.finditer(text):
        val = _to_dec(m.group(1))
        if val is not None:
            out.append((val, m.group(0)))
    return out


def _slide_text_blocks(z, part: str, exclude_ids: set[int]) -> list[dict]:
    """Return all text-bearing shapes (and notes) on a slide for impact scanning."""
    root = ET.fromstring(z.read(part))
    blocks: list[dict] = []
    for sp in root.findall(".//p:sp", NS):
        cNvPr = sp.find("./p:nvSpPr/p:cNvPr", NS)
        if cNvPr is None:
            continue
        sid = int(cNvPr.get("id", "0"))
        if sid in exclude_ids:
            continue
        txt = text_of(sp).strip()
        if not txt:
            continue
        blocks.append(
            {
                "location": f"shape:{cNvPr.get('name', f'#{sid}')}",
                "shape_id": sid,
                "text": txt,
            }
        )
    for gf in root.findall(".//p:graphicFrame", NS):
        if gf.find(".//a:tbl", NS) is None:
            continue
        cNvPr = gf.find("./p:nvGraphicFramePr/p:cNvPr", NS)
        if cNvPr is None:
            continue
        sid = int(cNvPr.get("id", "0"))
        if sid in exclude_ids:
            continue
        txt = text_of(gf).strip()
        if not txt:
            continue
        blocks.append(
            {
                "location": f"table:{cNvPr.get('name', f'#{sid}')}",
                "shape_id": sid,
                "text": txt,
            }
        )
    return blocks


def _match_value(d: Decimal, target: Decimal, tol: Decimal = Decimal("0")) -> bool:
    return abs(d - target) <= tol


def scan_change_impact(
    z,
    pages: list[dict],
    changes: list[dict],
    edited_ids_by_slide: dict[int, set[int]],
    edited_notes_slides: set[int],
) -> list[dict]:
    """
    Scan shapes and speaker notes on modified slides for potentially stale values
    (direct old values, series sums, complements against a shared total, and derived percentages).
    """
    if not changes:
        return []
    part_by_slide = {p["slide"]: p["part"] for p in pages}
    findings: list[dict] = []
    seen_keys: set[tuple] = set()

    by_slide: dict[int, list[dict]] = {}
    for ch in changes:
        by_slide.setdefault(ch["slide"], []).append(ch)

    for slide_num, slide_changes in sorted(by_slide.items()):
        part = part_by_slide.get(slide_num)
        if not part:
            continue
        excluded = set(edited_ids_by_slide.get(slide_num, set()))
        blocks = _slide_text_blocks(z, part, excluded)
        if slide_num not in edited_notes_slides:
            note_text = read_notes(z, part).strip()
            if note_text:
                blocks.append({"location": "notes", "shape_id": None, "text": note_text})

        # Gather plausible totals/capacities mentioned anywhere on the slide (including notes)
        all_slide_nums: set[Decimal] = set()
        for blk in blocks:
            for val, _ in _extract_numbers(blk["text"]):
                if val > 0:
                    all_slide_nums.add(val)

        for ch in slide_changes:
            old_val = _to_dec(ch["old"])
            new_val = _to_dec(ch["new"])
            if old_val is None or new_val is None or old_val == new_val:
                continue
            cat = ch.get("category") or ""
            label_prefix = f"{cat} " if cat else ""
            old_sum = _to_dec(ch["old_sum"]) if ch.get("old_sum") is not None else None
            new_sum = _to_dec(ch["new_sum"]) if ch.get("new_sum") is not None else None

            # Candidate anchor totals T > old_val > 0 (e.g., 180 seats, or old_sum)
            totals = {t for t in all_slide_nums if t > old_val and old_val > 0}
            if old_sum is not None and old_sum > old_val > 0:
                totals.add(old_sum)

            def add_hit(blk: dict, kind: str, found: str, reason: str, s_num: int = slide_num):
                key = (s_num, blk["location"], kind, found)
                if key in seen_keys:
                    return
                seen_keys.add(key)
                findings.append(
                    {
                        "slide": s_num,
                        "location": blk["location"],
                        "shape_id": blk["shape_id"],
                        "kind": kind,
                        "found": found,
                        "reason": reason,
                        "snippet": blk["text"].replace("\n", " ")[:72],
                    }
                )

            for blk in blocks:
                txt = blk["text"]
                nums = _extract_numbers(txt)
                pcts = _extract_percentages(txt)

                # 1. Direct old value reference
                for val, raw in nums:
                    if _match_value(val, old_val):
                        add_hit(
                            blk,
                            "direct_old_value",
                            raw,
                            f"{label_prefix}原值 {_fmt_num(old_val)} 已改为 {_fmt_num(new_val)}",
                        )

                # 2. Old series total reference
                if (
                    old_sum is not None
                    and new_sum is not None
                    and old_sum != new_sum
                    and old_sum != old_val
                ):
                    for val, raw in nums:
                        if _match_value(val, old_sum):
                            add_hit(
                                blk,
                                "derived_total",
                                raw,
                                f"系列合计原为 {_fmt_num(old_sum)}，现为 {_fmt_num(new_sum)}",
                            )

                # 3. Derived percentages and complements against anchor totals on the slide
                for total in sorted(totals):
                    if total <= 0:
                        continue
                    old_pct = (old_val / total) * Decimal("100")
                    new_pct = (new_val / total) * Decimal("100")
                    if abs(old_pct - new_pct) >= Decimal("0.05"):
                        for pval, praw in pcts:
                            # Tolerance based on decimal precision in the slide text
                            decimals = len(praw.split(".")[1].rstrip("% ")) if "." in praw else 0
                            tol = Decimal("0.55") if decimals == 0 else Decimal("0.06")
                            if _match_value(pval, old_pct, tol):
                                add_hit(
                                    blk,
                                    "derived_percentage",
                                    praw,
                                    (
                                        f"{_fmt_num(old_val)}/{_fmt_num(total)} ≈ {old_pct:.1f}%，"
                                        f"改为 {_fmt_num(new_val)} 后约 {new_pct:.1f}%"
                                    ),
                                )
                    comp_old = total - old_val
                    comp_new = total - new_val
                    if comp_old > 0 and comp_old != comp_new and comp_old != old_val:
                        for val, raw in nums:
                            if _match_value(val, comp_old):
                                add_hit(
                                    blk,
                                    "derived_complement",
                                    raw,
                                    (
                                        f"差值/余量 {_fmt_num(total)}−{_fmt_num(old_val)}={_fmt_num(comp_old)}，"
                                        f"变更后对应 {_fmt_num(comp_new)}"
                                    ),
                                )

                # 4. Pairwise difference against another point in the same series
                for other_cat, other_raw in ch.get("other_points", []):
                    other_val = _to_dec(other_raw)
                    if other_val is None or other_val == old_val:
                        continue
                    old_diff = abs(old_val - other_val)
                    new_diff = abs(new_val - other_val)
                    if old_diff > 0 and old_diff != new_diff and old_diff != old_val:
                        if re.search(r"差|净|增|减|高|低|余|距|diff|delta|gap", txt, re.I):
                            for val, raw in nums:
                                if _match_value(val, old_diff):
                                    add_hit(
                                        blk,
                                        "derived_diff",
                                        raw,
                                        (
                                            f"与 {other_cat} 差值原为 {_fmt_num(old_diff)}，"
                                            f"变更后为 {_fmt_num(new_diff)}"
                                        ),
                                    )
    return findings
