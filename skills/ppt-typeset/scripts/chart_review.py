"""Read cached category data, check local spreadsheet ranges and compare matched tables."""

from __future__ import annotations

import re
import unicodedata
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP, localcontext
from io import BytesIO
from xml.etree import ElementTree as ET
from zipfile import BadZipFile, ZipFile

from deck import RID, related, relationships, text_of


def same_number(a, b):
    """Ignore only the last representational digit of a numeric Excel cell."""
    a, b = Decimal(str(a)), Decimal(str(b))
    if not (a.is_finite() and b.is_finite()):
        return False
    if a == b:
        return True
    if a == a.to_integral_value() and b == b.to_integral_value():
        return False
    return abs(a - b) <= max(abs(a), abs(b)) * Decimal("2e-16")


def matches_display(shown, exact):
    if not (shown.is_finite() and exact.is_finite()):
        return False
    if same_number(shown, exact):
        return True
    with localcontext() as ctx:
        ctx.prec = max(34, min(1000, exact.adjusted() - shown.as_tuple().exponent + 4))
        try:
            return exact.quantize(Decimal(1).scaleb(shown.as_tuple().exponent), rounding=ROUND_HALF_UP) == shown
        except InvalidOperation:
            return False


def category_in(category, text):
    key = normal(category)
    if not key:
        return False
    left = r"(?<!\d)" if key[0].isdigit() else (r"(?<![a-z])" if key[0].isascii() else "")
    right = r"(?!\d)" if key[-1].isdigit() else (r"(?![a-z])" if key[-1].isascii() else "")
    return re.search(left + re.escape(key) + right, normal(text)) is not None


def points(series, name):
    element = series.find("{*}" + name)
    if element is None:
        return {}
    return {int(p.get("idx")): p.findtext("{*}v", "") for p in element.findall(".//{*}pt")}


def read_chart(z, part):
    if part not in z.NameToInfo:
        return {"part": part, "series": [], "problems": ["missing chart"]}
    root = ET.fromstring(z.read(part))
    result = {"part": part, "series": [], "problems": [], "title": ""}
    title = root.find("./{*}chart/{*}title")
    if title is not None:
        result["title"] = text_of(title)
    book = related(z, part, "package")
    if book and book.endswith(".xlsx") and book in z.NameToInfo:
        result["workbook"] = book
        try:
            with ZipFile(BytesIO(z.read(book))) as wb:
                compare_cache(wb, root, result["problems"])
        except (KeyError, ET.ParseError, BadZipFile, ValueError) as exc:
            result["problems"].append(f"Unreadable embedded workbook: {exc}")
    for ser in root.findall(".//{*}ser"):
        label = points(ser, "tx").get(0) or ser.findtext("{*}tx/{*}v", "")
        cat = points(ser, "cat") or points(ser, "xVal")
        val = points(ser, "val") or points(ser, "yVal")
        series = dict(label=label, points=[[cat.get(k), val.get(k)] for k in sorted(cat.keys() | val.keys())])
        fmt = ser.findtext("{*}val/{*}numRef/{*}numCache/{*}formatCode", "")
        if re.fullmatch(r"[0#]+(?:\.[0#]+)?[%‰]", fmt):
            series["rate_unit"] = fmt[-1]
        result["series"].append(series)
    return result


def compare_cache(wb, chart, problems):
    """Only handle simple one-column references. Do not evaluate workbook formulas."""
    links = relationships(wb, "xl/workbook.xml")
    sheets = {
        s.get("name"): links[s.attrib[RID]][1] for s in ET.fromstring(wb.read("xl/workbook.xml")).findall(".//{*}sheet")
    }
    strings = []
    if "xl/sharedStrings.xml" in wb.NameToInfo:
        strings = [
            "".join(t.text or "" for t in item.iter() if t.tag.endswith("}t"))
            for item in ET.fromstring(wb.read("xl/sharedStrings.xml"))
        ]
    loaded = {}
    for ref in chart.findall(".//{*}numRef") + chart.findall(".//{*}strRef"):
        expr = ref.findtext("{*}f", "")
        m = re.fullmatch(r"(.+)!\$?([A-Z]+)\$?(\d+)(?::\$?\2\$?(\d+))?", expr)
        if not m:
            continue
        sheet, col, start, end = m.groups()
        sheet = sheet.strip("'").replace("''", "'")
        if sheet not in sheets:
            continue
        if sheet not in loaded:
            cells = {}
            for c in ET.fromstring(wb.read(sheets[sheet])).findall(".//{*}c"):
                value = c.findtext("{*}v")
                if value is None:
                    continue
                if c.get("t") == "s":
                    if not value.isdigit() or int(value) >= len(strings):
                        raise ValueError("bad shared string")
                    value = strings[int(value)]
                cells[c.get("r")] = value
            loaded[sheet] = cells
        for pt in ref.findall(".//{*}pt"):
            coord = col + str(int(start) + int(pt.get("idx")))
            cached = pt.findtext("{*}v", "")
            actual = loaded[sheet].get(coord)
            if actual is not None and cached != actual:
                try:
                    if same_number(actual, cached):
                        continue
                except InvalidOperation:
                    pass
                problems.append(f"{sheet}!{coord}: workbook {actual}, cache {cached}")


def normal(s):
    return re.sub(r"\s+", "", unicodedata.normalize("NFKC", s)).casefold().replace("−", "-")


UNIT = {
    "毫秒": "ms",
    "秒": "s",
    "分钟": "min",
    "米": "m",
    "厘米": "cm",
    "毫米": "mm",
    "公里": "km",
    "千米": "km",
    "摄氏度": "°c",
    "华氏度": "°f",
    "人次": "人次",
    "‰": "‰",
    "千克": "kg",
    "公斤": "kg",
    "人": "人",
    "元": "元",
    "%": "%",
}


def unit(text):
    for key in sorted(set(UNIT) | set(UNIT.values()), key=len, reverse=True):
        if re.search(r"(?<![a-z])" + re.escape(key) + r"(?:\)|$)", normal(text)):
            return UNIT.get(key, key)
    return ""


def series_unit(series, title=""):
    return unit(series.get("label", "")) or series.get("rate_unit") or unit(title)


def check_tables(items, issue):
    tables = [item["rows"] for item in items if item.get("rows")]
    for obj in items:
        chart = obj.get("chart")
        if not chart:
            continue
        for problem in chart["problems"]:
            issue("CHART_WORKBOOK", problem, "error")
        for series in chart["series"]:
            label = normal(series["label"])
            labels = [normal(k) for k, v in series["points"] if k]
            if not label or len(labels) < 2 or len(set(labels)) != len(labels):
                continue
            candidates = []
            for table in tables:
                if len(table) < 3 or any(not row for row in table):
                    continue
                rows = {normal(row[0]): row for row in table[1:]}
                if len(rows) != len(table) - 1 or set(labels) != set(rows):
                    continue
                for i, header in enumerate(table[0][1:], 1):
                    title = re.sub(r"\([^)]*\)$", "", normal(header))
                    if title in (label, "示例" + label, "实测" + label) and all(len(row) > i for row in rows.values()):
                        candidates.append((rows, i, header))
            if len(candidates) != 1:
                continue
            rows, i, header = candidates[0]
            for category, value in series["points"]:
                if not category or not value:
                    continue
                original = rows[normal(category)][i]
                field = re.fullmatch(
                    r"[¥$€£]?([-+]?\d+(?:,\d{3})*(?:\.\d+)?)([a-z%‰°\u3400-\u9fff]*)", normal(original)
                )
                if not field:
                    continue
                a, b = unit(original) or unit(header), series_unit(series, chart["title"])
                if a and b and a != b:
                    issue("CHART_UNIT_REVIEW", f"{category}: {a} / {b}")
                    continue
                try:
                    x, y = Decimal(field[1].replace(",", "")), Decimal(value)
                    if not _match_quantity(x, y, a if a == b else ""):
                        issue(
                            "CHART_TABLE_MISMATCH",
                            f"{header} · {category}: table {original}, chart {value}",
                        )
                except InvalidOperation:
                    continue
    check_indicator_chart_consistency(items, issue)


def _extract_leading_number(text: str):
    m = re.match(
        r"^\s*([-+]?\d+(?:,\d{3})*(?:\.\d+)?)\s*([a-zA-Z%‰\u3400-\u9fff]*)",
        normal(text),
    )
    if not m:
        return None, ""
    try:
        return Decimal(m.group(1).replace(",", "")), m.group(2)
    except InvalidOperation:
        return None, ""


def check_indicator_chart_consistency(items, issue):
    """Flag same-slide KPI indicators whose labeled category conflicts with a native chart."""
    charts = [obj["chart"] for obj in items if obj.get("chart")]
    if not charts:
        return
    # Group Indicator <n> value / label / detail shapes (and Metric + Caption pairs)
    groups: dict[str, dict[str, str]] = {}
    for obj in items:
        name = obj.get("name", "")
        text = (obj.get("text") or "").strip()
        if not text:
            continue
        m = re.fullmatch(r"Indicator (\d+) (value|label|detail)", name)
        if m:
            groups.setdefault(f"ind_{m.group(1)}", {})[m.group(2)] = text
        elif name == "Metric":
            groups.setdefault("highlight", {})["value"] = text
        elif name == "Caption":
            groups.setdefault("highlight", {})["label"] = text
    if not groups:
        return

    for gid, parts in groups.items():
        val_txt = parts.get("value", "")
        label_txt = normal(parts.get("label", "") + " " + parts.get("detail", ""))
        if not val_txt or not label_txt:
            continue
        num, raw_unit = _extract_leading_number(val_txt)
        if num is None:
            continue
        # Skip indicators explicitly describing differences, totals, ratios, or counts
        if re.search(r"差|合计|总计|平均|占比|比例|余|空位|total|sum|avg|diff|gap", label_txt):
            continue
        ind_unit = unit(val_txt) or unit(parts.get("label", ""))
        for chart in charts:
            if len(chart.get("series", [])) != 1:
                continue
            series = chart["series"][0]
            chart_unit = series_unit(series, chart.get("title", ""))
            if raw_unit in ("%", "‰") and chart_unit != raw_unit:
                continue
            if ind_unit and chart_unit and ind_unit != chart_unit:
                continue
            pts = [(cat, val) for cat, val in series.get("points", []) if cat and val]
            matched = [(cat, val) for cat, val in pts if category_in(cat, label_txt)]
            # Only compare when exactly one category matches unambiguously
            if len(matched) != 1:
                continue
            cat, cval_raw = matched[0]
            try:
                cval = Decimal(str(cval_raw))
            except InvalidOperation:
                continue
            if not _match_quantity(num, cval, raw_unit):
                issue(
                    "CHART_INDICATOR_MISMATCH",
                    f"{parts.get('label', gid)} · {cat}: indicator {val_txt}, chart {cval_raw}",
                )


def _match_quantity(shown, exact, suffix):
    if not exact.is_finite():
        return False
    if suffix in ("%", "‰") and abs(exact) <= 1:
        if matches_display(shown, exact * (100 if suffix == "%" else 1000)):
            return True
    return matches_display(shown, exact)


# Accept only measured quantities with an unambiguous series and unit.
# In particular, distance and altitude may both use metres on the same slide.
def _measure(label, suffix):
    if suffix in ("人", "人次") or (not suffix and re.search("人数|人次|到场|出席|参加|报名|报到", label)):
        return ("人次" if "人次" in label else "人"), r"到场|报到|出席|参与|报名|参加|人数|人次|到场人数"
    if suffix in ("m", "mm", "cm", "km"):
        if re.search("航程|距离|里程", label):
            return suffix, r"飞行距离|水平距离|距离|航程|里程"
        if re.search("高度|海拔", label):
            return suffix, r"高度|海拔"
    if suffix in ("s", "min", "ms"):
        return suffix, r"耗时|用时|时间|时长|延迟|时延|飞行时间|飞行时长"
    if suffix in ("°c", "°f"):
        return suffix, r"温度变化|气温变化|温度|气温|温差"
    if suffix in ("%", "‰", "元"):
        key = re.sub(r"\([^()]*\)$", "", label)
        if key:
            return suffix, re.escape(key)
    return "", ""


def check_chart_statements(items, notes, issue):
    """Check explicit category measurements or named extrema in a single series."""
    charts = [obj["chart"] for obj in items if obj.get("chart")]
    if len(charts) != 1 or len(charts[0]["series"]) != 1:
        return
    series = charts[0]["series"][0]
    label = normal(series["label"])
    suffix, measure = _measure(label, series_unit(series, charts[0].get("title", "")))
    if not suffix:
        return
    aliases = [re.escape(k) for k, v in UNIT.items() if v == suffix]
    units = "|".join([re.escape(suffix), *aliases])
    quantity = re.compile(
        rf"(?:确认|实际|高峰期|累计|实测|的|有|为|共|约|达|达到|:|{measure}){{0,6}}"
        rf"([+-]?\d+(?:\.\d+)?)(?:{units})(?![a-z/次])"
    )
    extreme = re.compile(rf"(最大|最高|最长|最低|最小|最短)({measure})")
    points = []
    for cat, val in series["points"]:
        if not cat or val is None or not re.fullmatch(r"[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[Ee][+-]?\d+)?", str(val)):
            return
        points.append((cat, Decimal(str(val))))
    if not points:
        return
    for text in [o["text"] for o in items if o.get("kind") == "sp"] + [notes]:
        for part in re.split(r"[。；;！!？?\n]", text):
            normalized = re.sub(r"(?<=\d),(?=\d{3}(?!\d))", "", normal(part))
            for phrase in normalized.split(","):
                matches = [(c, v) for c, v in points if category_in(c, phrase)]
                if len(matches) == 1:
                    cat, val = matches[0]
                    after = phrase.partition(normal(cat))[2]
                elif not matches and (m := extreme.match(phrase)):
                    selector = max if m[1] in ("最大", "最高", "最长") else min
                    cat, val = m[0], selector(v for _, v in points)
                    after = phrase[m.end() :]
                else:
                    continue
                found = quantity.match(after)
                if found and not _match_quantity(Decimal(found[1]), val, suffix):
                    issue("CHART_INDICATOR_MISMATCH", f"{cat}: statement {found[1]} {suffix}, chart {val}")
                    return
