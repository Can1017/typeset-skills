"""Read-only review of data edits on changed and explicitly referenced slides."""

from __future__ import annotations

from decimal import Decimal, InvalidOperation, ROUND_HALF_UP, localcontext
import re
from unicodedata import normalize
from xml.etree import ElementTree as ET

from chart_review import matches_display, category_in, normal
from deck import NS, notes as read_notes, text_of

NUMBER = r"[-+]?(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?"
TOKEN = re.compile(r"(?<![a-zA-Z0-9_.])(" + NUMBER + r")(?![0-9_])(?:[ \t]*(%|‰))?")
SKIP = re.compile(
    r"(?:表|图|第|版本|(?<![a-zA-Z])[vV])\s*\d+(?:\.\d+)*(?![\d,])|\d{4}[-/.]\d{1,2}[-/.]\d{1,2}|https?://\S+|\d+\s*(?:年|月|日|页|号)|建议\s*\d+\s*秒|\d{1,2}:\d{2}"
)
BASE = re.compile(
    r"合计|总(?:数|计|座位?|量|容量|人数|计数)|容量|座位|席位|基数|满额|分母|共|[÷/]|total|capacity", re.I
)
REMAINDER = re.compile(r"差|余|剩|空位|空席|空缺|remaining|balance", re.I)
DIFF = re.compile(r"差|净|增|减|高|低|余|距|diff|delta|gap", re.I)


def normalized(text):
    return normalize("NFKC", str(text)).replace("−", "-")


def _to_dec(raw):
    if isinstance(raw, Decimal):
        return raw if raw.is_finite() else None
    match = re.fullmatch(
        r"(" + NUMBER + r")\s*(?:[a-zA-Z%‰°Ω\u3400-\u9fff/]+)?",
        re.sub(r"^([+-]?)[¥$€£]\s*", r"\1", normalized(raw).strip()),
    )
    if not match:
        return None
    try:
        value = Decimal(match[1].replace(",", ""))
        return value if value.is_finite() else None
    except InvalidOperation:
        return None


def _fmt_num(d):
    return format(d.normalize(), "f")


def _tokens(text):
    # Mask page numbers, dates and timing metadata without merging their neighbours.
    text = SKIP.sub(" ", normalized(text))
    for m in TOKEN.finditer(text):
        val = _to_dec(m[1])
        if val is not None:
            yield val, m[0], m[2], text[max(0, m.start() - 32) : m.start()], text[m.end() : m.end() + 12]


def _blocks(z, part):
    root = ET.fromstring(z.read(part))
    for tag, prefix in (("sp", "shape"), ("graphicFrame", "table")):
        for node in root.findall(".//p:" + tag, NS):
            ident = node.find("./*/p:cNvPr", NS)
            if ident is None:
                continue
            sid = int(ident.get("id", "0"))
            name = prefix + ":" + ident.get("name", f"#{sid}")
            if tag == "graphicFrame":
                for row, tr in enumerate(node.findall(".//a:tr", NS), 1):
                    for col, tc in enumerate(tr.findall("a:tc", NS), 1):
                        yield f"{name}[{row},{col}]", sid, text_of(tc)
            else:
                yield name, sid, text_of(node)
    yield "notes", None, read_notes(z, part)


def _legitimate_shift(change, value, before, label, scale):
    """A moved value must belong to the nearest explicit category in the same series."""
    others = change.get("other_points", [])
    current = change.get("category")
    if not current or not others:
        return False
    context = normal(label or re.split(r"[，,。；;！!？?\n]", before)[-1])
    old_index = context.rfind(normal(current)) if category_in(current, context) else -1
    matches = [(context.rfind(normal(cat)), updated) for cat, _, updated in others if cat and category_in(cat, context)]
    if not matches:
        return False
    latest = max(position for position, _ in matches)
    candidates = [number for position, number in matches if position == latest]
    return latest > old_index and len(candidates) == 1 and matches_display(value, candidates[0] * scale)


def scan_change_impact(z, pages, changes, *, watch=()):
    findings = []
    seen = set()
    by_slide = {}
    for change in changes:
        by_slide.setdefault(change["slide"], []).append(change)
    blocks_by_slide = {}
    anchors_by_slide = {}
    for page in pages:
        n = page["slide"]
        if n not in by_slide and n not in watch:
            continue
        blocks = [
            (name, sid, text, list(_tokens(text))) for name, sid, text in _blocks(z, page["part"]) if text.strip()
        ]
        blocks_by_slide[n] = blocks
        anchors_by_slide[n] = {
            value
            for _, _, _, tokens in blocks
            for value, _, pct, before, after in tokens
            if value > 0 and not pct and (BASE.search(before[-8:]) or re.match(r"\s*(?:个)?(?:座位|席位|席)", after))
        }
    for n, blocks in blocks_by_slide.items():
        labels = {name.removesuffix(" label"): text for name, _, text, _ in blocks if name.endswith(" label")}
        for ch in changes if n in watch else by_slide[n]:
            old, new = _to_dec(ch["old"]), _to_dec(ch["new"])
            if old is None or new is None or old == new:
                continue
            old_sum, new_sum = ch.get("old_sum"), ch.get("new_sum")
            cat = ch.get("category") or ""
            anchors = anchors_by_slide[n] | anchors_by_slide.get(ch["slide"], set())
            bases = [(t, t) for t in sorted(anchors) if t != old]
            if old_sum is not None and old_sum > 0 and old_sum != old and old_sum not in anchors:
                bases.append((old_sum, new_sum))
            direct_pct = normalized(ch["old"]).strip().endswith(("%", "‰")) or ch.get("percent", False)
            for name, sid, text, tokens in blocks:

                def hit(kind, raw, reason, key_base=(n, sid, name, cat, old, new), snippet=text):
                    key = (*key_base, kind, raw)
                    if key in seen:
                        return
                    seen.add(key)
                    findings.append(
                        dict(
                            slide=key_base[0],
                            shape_id=key_base[1],
                            location=key_base[2],
                            kind=kind,
                            found=raw,
                            reason=reason,
                            snippet=snippet.replace("\n", " ")[:100],
                        )
                    )

                label = labels.get(name.removesuffix(" value"), "") if name.endswith(" value") else ""
                for value, raw, pct, before, _ in tokens:
                    if not pct or direct_pct:
                        scales = (
                            (1, 100 if pct == "%" else 1000) if pct and ch.get("percent") and abs(old) <= 1 else (1,)
                        )
                        for scale in scales:
                            if matches_display(value, old * scale) and not matches_display(value, new * scale):
                                if not _legitimate_shift(ch, value, before, label, scale):
                                    hit(
                                        "direct_old_value",
                                        raw,
                                        f"{cat} 原值 {_fmt_num(old * scale)} 已改为 {_fmt_num(new * scale)}",
                                    )
                        if pct:
                            continue
                        if old_sum is not None and old_sum != old and value == old_sum and old_sum != new_sum:
                            hit("derived_total", raw, f"系列合计原为 {_fmt_num(old_sum)}，现为 {_fmt_num(new_sum)}")
                        if DIFF.search(text):
                            for other_label, other, updated in ch.get("other_points", []):
                                a, b = abs(old - other), abs(new - updated)
                                if a and value == a and a != b and a != old:
                                    hit(
                                        "derived_diff",
                                        raw,
                                        f"与 {other_label} 差值原为 {_fmt_num(a)}，变更后为 {_fmt_num(b)}",
                                    )
                    for total, updated in bases:
                        if pct:
                            scale = 100 if pct == "%" else 1000
                            if not matches_display(value, old * scale / total):
                                continue
                            if updated and matches_display(value, new * scale / updated):
                                continue
                            digits = max(0, -value.as_tuple().exponent)
                            result = "分母为零，需复核"
                            if updated:
                                with localcontext() as context:
                                    context.prec = max(34, new.adjusted() - updated.adjusted() + digits + 6)
                                    rounded = (new * scale / updated).quantize(
                                        Decimal(1).scaleb(-digits), rounding=ROUND_HALF_UP
                                    )
                                result = f"{_fmt_num(new)}/{_fmt_num(updated)} ≈ {rounded}{pct}"
                            if total == old_sum and updated == total and new_sum != old_sum:
                                result = "分母可能随系列变化，请核对口径"
                            hit(
                                "derived_percentage", raw, f"{_fmt_num(old)}/{_fmt_num(total)} ≈ {raw}，变更后 {result}"
                            )
                        # A constant series sum alone does not imply a capacity.
                        # Two categories can swap their values without either denoting the remainder.
                        elif (
                            total == updated
                            and total > old > 0
                            and value == total - old
                            and value != old
                            and (total in anchors or REMAINDER.search(text + label))
                        ):
                            hit(
                                "derived_complement",
                                raw,
                                f"差值/余量 {_fmt_num(total)}−{_fmt_num(old)}={raw}，变更后对应 {_fmt_num(total - new)}",
                            )
    return findings
