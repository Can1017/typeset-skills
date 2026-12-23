"""Read cached category data, check local spreadsheet ranges and compare matched tables."""

from __future__ import annotations

import re
import unicodedata
from decimal import Decimal, InvalidOperation
from io import BytesIO
from xml.etree import ElementTree as ET
from zipfile import BadZipFile, ZipFile

from deck import RID, related, relationships, text_of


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
        result["series"].append(
            dict(label=label, points=[[cat.get(k), val.get(k)] for k in sorted(cat.keys() | val.keys())])
        )
    return result


def compare_cache(wb, chart, problems):
    """Only handle simple one-column references. Do not evaluate workbook formulas."""
    links = relationships(wb, "xl/workbook.xml")
    sheets = {
        s.get("name"): links[s.attrib[RID]][1]
        for s in ET.fromstring(wb.read("xl/workbook.xml")).findall(".//{*}sheet")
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
                    if Decimal(actual) == Decimal(cached):
                        continue
                except InvalidOperation:
                    pass
                problems.append(f"{sheet}!{coord}: workbook {actual}, cache {cached}")


def normal(s):
    return re.sub(r"\s+", "", unicodedata.normalize("NFKC", s)).casefold()


UNIT = {
    "毫秒": "ms",
    "秒": "s",
    "分钟": "min",
    "米": "m",
    "厘米": "cm",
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
                    if title in (label, "示例" + label, "实测" + label) and all(
                        len(row) > i for row in rows.values()
                    ):
                        candidates.append((rows, i, header))
            if len(candidates) != 1:
                continue
            rows, i, header = candidates[0]
            for category, value in series["points"]:
                if not category or not value:
                    continue
                original = rows[normal(category)][i]
                field = re.fullmatch(
                    r"([-+]?\d+(?:,\d{3})*(?:\.\d+)?)([a-z%\u3400-\u9fff]*)", normal(original)
                )
                if not field:
                    continue
                a, b = unit(original) or unit(header), unit(series["label"]) or unit(chart["title"])
                if a and b and a != b:
                    issue("CHART_UNIT_REVIEW", f"{category}: {a} / {b}")
                    continue
                try:
                    x, y = Decimal(field[1].replace(",", "")), Decimal(value)
                    if a == "%" and b == "%" and x == 100 * y:
                        continue
                    if x != y and abs(x - y) >= Decimal("0.5").scaleb(x.as_tuple().exponent):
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
        if num is None or raw_unit in ("%", "‰"):
            continue
        # Skip indicators explicitly describing differences, totals, ratios, or counts
        if re.search(r"差|合计|总计|平均|占比|比例|余|空位|total|sum|avg|diff|gap", label_txt):
            continue
        ind_unit = unit(val_txt) or unit(parts.get("label", ""))
        for chart in charts:
            if len(chart.get("series", [])) != 1:
                continue
            series = chart["series"][0]
            chart_unit = unit(series.get("label", "")) or unit(chart.get("title", ""))
            if ind_unit and chart_unit and ind_unit != chart_unit:
                continue
            pts = [(cat, val) for cat, val in series.get("points", []) if cat and val]
            matched = [
                (cat, val)
                for cat, val in pts
                if normal(cat) and len(normal(cat)) >= 1 and normal(cat) in label_txt
            ]
            # Only compare when exactly one category matches unambiguously
            if len(matched) != 1:
                continue
            cat, cval_raw = matched[0]
            try:
                cval = Decimal(str(cval_raw))
            except InvalidOperation:
                continue
            if num != cval and abs(num - cval) >= Decimal("0.5").scaleb(num.as_tuple().exponent):
                issue(
                    "CHART_INDICATOR_MISMATCH",
                    f"{parts.get('label', gid)} · {cat}: indicator {val_txt}, chart {cval_raw}",
                )
