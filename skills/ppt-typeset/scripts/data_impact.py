"""Read-only review of data edits on changed and explicitly referenced slides."""

from __future__ import annotations

from decimal import Decimal, InvalidOperation, ROUND_HALF_UP, localcontext
import re
from unicodedata import normalize
from xml.etree import ElementTree as ET

from chart_review import matches_display
from deck import NS, notes as read_notes, text_of

NUMBER = r"[-+]?(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?"
TOKEN = re.compile(r"(?<![a-zA-Z0-9_.])(" + NUMBER + r")(?![0-9_])(?:[ \t]*(%|‰))?")
SKIP = re.compile(r"\d{4}[-/.]\d{1,2}[-/.]\d{1,2}|https?://\S+|\d+\s*(?:年|月|日|页|号)|建议\s*\d+\s*秒|\d{1,2}:\d{2}")
BASE = re.compile(r"总(?:数|计|座位?|量|容量|人数|计数)|容量|座位|席位|基数|满额|分母|共|[÷/]|total|capacity", re.I)
DIFF = re.compile(r"差|净|增|减|高|低|余|距|diff|delta|gap", re.I)


def normalized(text):
    return normalize("NFKC", str(text)).replace("−", "-")


def _to_dec(raw):
    if isinstance(raw, Decimal):
        return raw if raw.is_finite() else None
    match = re.fullmatch(r"(" + NUMBER + r")\s*(?:[a-zA-Z%‰\u3400-\u9fff/]+)?", normalized(raw).strip())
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
            yield val, m[0], m[2], text[max(0, m.start() - 8) : m.start()], text[m.end() : m.end() + 8]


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


def scan_change_impact(z, pages, changes, *, watch=()):
    findings = []
    seen = set()
    for page in pages:
        n = page["slide"]
        edits = [c for c in changes if c["slide"] == n or n in watch]
        if not edits:
            continue
        # Re-read every resulting cell and note, even if the edit touched that object.
        blocks = [
            (name, sid, text, list(_tokens(text))) for name, sid, text in _blocks(z, page["part"]) if text.strip()
        ]
        anchors = {
            value
            for _, _, _, tokens in blocks
            for value, _, pct, before, after in tokens
            if value > 0 and not pct and (BASE.search(before) or re.match(r"\s*(?:个)?(?:座位|席位)", after))
        }
        for ch in edits:
            old, new = _to_dec(ch["old"]), _to_dec(ch["new"])
            if old is None or new is None or old == new:
                continue
            old_sum, new_sum = ch.get("old_sum"), ch.get("new_sum")
            cat = ch.get("category") or ""
            bases = [(t, t) for t in sorted(anchors) if t != old]
            if old_sum is not None and old_sum > 0 and old_sum != old and old_sum not in anchors:
                bases.append((old_sum, new_sum))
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

                for value, raw, pct, _, _ in tokens:
                    direct_pct = normalized(ch["old"]).strip().endswith("%") or ch.get("percent", False)
                    if not pct or direct_pct:
                        if matches_display(value, old) and not matches_display(value, new):
                            hit("direct_old_value", raw, f"{cat} 原值 {_fmt_num(old)} 已改为 {_fmt_num(new)}")
                        if old_sum is not None and old_sum != old and value == old_sum and old_sum != new_sum:
                            hit("derived_total", raw, f"系列合计原为 {_fmt_num(old_sum)}，现为 {_fmt_num(new_sum)}")
                        if DIFF.search(text):
                            for label, other, updated in ch.get("other_points", []):
                                a, b = abs(old - other), abs(new - updated)
                                if a and value == a and a != b and a != old:
                                    hit(
                                        "derived_diff",
                                        raw,
                                        f"与 {label} 差值原为 {_fmt_num(a)}，变更后为 {_fmt_num(b)}",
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
                        elif total == updated and total > old > 0 and value == total - old and value != old:
                            hit(
                                "derived_complement",
                                raw,
                                f"差值/余量 {_fmt_num(total)}−{_fmt_num(old)}={raw}，变更后对应 {_fmt_num(total - new)}",
                            )
    return findings
