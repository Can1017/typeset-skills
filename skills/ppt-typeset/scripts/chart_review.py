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
