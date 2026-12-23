"""Edit selected native shapes in place. Validate cached chart data against literal workbook cells."""

from collections import Counter
from copy import copy
from decimal import Decimal, InvalidOperation
from io import BytesIO
from math import isfinite
import re
from zipfile import ZipFile

from lxml import etree as ET
from deck import NS, RID, relationships, text_of
from chart_review import compare_cache, same_number

C = "{http://schemas.openxmlformats.org/drawingml/2006/chart}"
X = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"


def parse(data):
    return ET.fromstring(data, ET.XMLParser(resolve_entities=False, no_network=True))


def encode(root):
    return ET.tostring(root, encoding="utf-8", xml_declaration=True, standalone=True)


def counts(z):
    inbound = Counter()
    for path in z.namelist():
        if not path.endswith(".rels"):
            continue
        owner = path.replace("/_rels/", "/").removesuffix(".rels")
        for _, target in relationships(z, owner).values():
            inbound[target] += 1
    return inbound


def locate(slide, number):
    if type(number) != int or number < 1:
        raise ValueError("Use a positive shape ID")
    matches = [e for e in slide.findall(".//p:cNvPr", NS) if e.get("id") == str(number)]
    if len(matches) != 1:
        raise ValueError(f"Missing or ambiguous shape ID {number}")
    return matches[0].getparent().getparent()


def decimal(value):
    try:
        result = Decimal(value)
    except (TypeError, InvalidOperation) as err:
        raise ValueError("Expected a literal numeric cell") from err
    if not result.is_finite():
        raise ValueError("Non-finite chart value")
    return result


def numbers(values):
    if (
        not isinstance(values, list)
        or not values
        or any(type(v) not in (int, float) or abs(v) > 1e308 or not isfinite(v) for v in values)
    ):
        raise ValueError("Provide a complete series of finite JSON numbers")
    return [decimal(str(v)) for v in values]


def coordinates(formula):
    m = re.fullmatch(r"(.+)!\$?([A-Z]{1,3})\$?([1-9]\d*)(?::\$?\2\$?([1-9]\d*))?", formula)
    if not m:
        raise ValueError("Expected a single column in a local workbook")
    name, col, first, last = m.groups()
    start, end = int(first), int(last or first)
    if end < start or end - start >= 100000:
        raise ValueError("Unsupported chart range")
    return name.strip("'").replace("''", "'"), col, start, end


def workbook(data, chart, ref, expected, values):
    name, col, start, end = coordinates(ref.findtext(C + "f", ""))
    if end - start + 1 != len(values):
        raise ValueError("Series size differs from workbook range")
    for other in chart.iter():
        if other is ref or other.tag not in {C + "numRef", C + "strRef"}:
            continue
        sheet, letter, lo, hi = coordinates(other.findtext(C + "f", ""))
        if name == sheet and col == letter and max(lo, start) <= min(hi, end):
            raise ValueError("Another series or category shares these cells")
    target = BytesIO()
    with ZipFile(BytesIO(data)) as wb:
        if len(wb.namelist()) != len(set(wb.namelist())):
            raise ValueError("Duplicate workbook parts")
        rels = relationships(wb, "xl/workbook.xml")
        sheets = [
            s for s in parse(wb.read("xl/workbook.xml")).iter(X + "sheet") if s.get("name") == name
        ]
        if len(sheets) != 1 or rels.get(sheets[0].get(RID), ("",))[0] != "worksheet":
            raise ValueError("Sheet name or relationship does not match")
        part = rels[sheets[0].get(RID)][1]
        root = parse(wb.read(part))
        cells = {c.get("r"): c for c in root.iter(X + "c")}
        if any(c.find(X + "f") is not None for c in cells.values()):
            raise ValueError("Formula-driven worksheets require recalculation in Excel")
        for i, (old, new) in enumerate(zip(expected, values), start):
            cell = cells.get(col + str(i))
            if cell is None or cell.get("t", "n") != "n" or cell.find(X + "f") is not None:
                raise ValueError("Only existing numeric cells without formulas can be edited")
            v = cell.find(X + "v")
            if v is None or not same_number(decimal(v.text), old):
                raise ValueError("Stale or missing workbook value")
            v.text = str(new)
        with ZipFile(target, "w") as out:
            for info in wb.infolist():
                out.writestr(copy(info), encode(root) if info.filename == part else wb.read(info))
    return target.getvalue()


def set_values(z, part, root, shape, op, updates, inbound):
    rel = shape.find(".//" + C + "chart")
    if rel is None:
        raise ValueError("Object is not a native chart")
    rid = rel.get(RID)
    kind, path = relationships(z, part).get(rid, ("", None))
    if (
        kind != "chart"
        or inbound[path] != 1
        or sum(n.get(RID) == rid for n in root.iter(C + "chart")) != 1
    ):
        raise ValueError("External or shared chart; use a separate native chart for each slide")
    tree = parse(updates[path] if path in updates else z.read(path))
    ext = tree.find(C + "externalData")
    if ext is None:
        raise ValueError("Missing embedded workbook")
    kind, book = relationships(z, path).get(ext.get(RID), ("", None))
    if kind != "package" or not book.endswith(".xlsx") or inbound[book] != 1:
        raise ValueError("Expected a private embedded XLSX workbook")
    series = tree.findall(".//" + C + "ser")
    number = op["series"]
    if type(number) != int or not 1 <= number <= len(series):
        raise ValueError("Series out of range")
    item = series[number - 1]
    if ET.QName(item.getparent()).localname not in (
        "barChart",
        "lineChart",
        "areaChart",
        "pieChart",
        "doughnutChart",
    ):
        raise ValueError("Only simple category charts are supported")
    old, values = numbers(op["expected"]), numbers(op["values"])
    if len(old) != len(values):
        raise ValueError("Series length cannot change")
    if ET.QName(item.getparent()).localname in ("pieChart", "doughnutChart") and (
        min(values) < 0 or not any(values)
    ):
        raise ValueError("Pie values must be nonnegative with a positive total")
    ref = item.find(C + "val/" + C + "numRef")
    cache = ref.find(C + "numCache") if ref is not None else None
    if cache is None:
        raise ValueError("Missing numeric reference cache")
    pts = sorted(cache.findall(C + "pt"), key=lambda n: int(n.get("idx", "-1")))
    if [int(p.get("idx")) for p in pts] != list(range(len(old))):
        raise ValueError("Sparse or stale cache")
    for p, o, n in zip(pts, old, values):
        v = p.find(C + "v")
        if v is None or not same_number(decimal(v.text), o):
            raise ValueError("Stale chart values")
        v.text = str(n)
    data = workbook(updates[book] if book in updates else z.read(book), tree, ref, old, values)
    issues = []
    with ZipFile(BytesIO(data)) as wb:
        compare_cache(wb, tree, issues)
    if issues:
        raise ValueError("Workbook and cache differ: " + str(issues[0]))
    updates[book] = data
    updates[path] = encode(tree)


def apply(z, part, root, operations, updates, inbound, replace):
    if not isinstance(operations, list) or not operations:
        raise ValueError("Expected object operations")
    seen = set()
    edited = False
    for op in operations:
        if not isinstance(op, dict) or "id" not in op:
            raise ValueError("An object operation needs a shape ID")
        shape = locate(root, op["id"])
        key = op["id"]
        if set(op) - {"alt"} == {"id", "series", "expected", "values"}:
            set_values(z, part, root, shape, op, updates, inbound)
            key = (key, op["series"])
            if "alt" in op:
                if not isinstance(op["alt"], str) or not op["alt"].strip():
                    raise ValueError("Supply a nonempty chart description")
                shape.find("./*/p:cNvPr", NS).set("descr", op["alt"])
                edited = True
        elif set(op) in ({"id", "old", "new"}, {"id", "cell", "old", "new"}):
            if "cell" in op:
                loc = op["cell"]
                if (
                    not isinstance(loc, list)
                    or len(loc) != 2
                    or any(type(i) != int or i < 1 for i in loc)
                ):
                    raise ValueError("Cell needs 1-based row and column")
                key = (key, *loc)
                table = shape.find(".//a:tbl", NS)
                if table is None:
                    raise ValueError("Not a table")
                try:
                    shape = table.findall("a:tr", NS)[loc[0] - 1].findall("a:tc", NS)[loc[1] - 1]
                except IndexError as exc:
                    raise ValueError("Cell out of range") from exc
                if text_of(shape) != op["old"]:
                    raise ValueError("Expected the complete original table cell value")
                if any(shape.get(k) in ("1", "true") for k in ("hMerge", "vMerge")):
                    raise ValueError("Select the merged cell anchor")
            elif not shape.tag.endswith("}sp"):
                raise ValueError("Select a text shape inside the group")
            if "cell" in op and op["old"] == "":
                if not isinstance(op["new"], str) or not op["new"] or set("\n\r") & set(op["new"]):
                    raise ValueError("Use single-line cell text")
                paras = shape.findall("./a:txBody/a:p", NS)
                if len(paras) != 1 or paras[0].find("a:fld", NS) is not None:
                    raise ValueError("Expected one empty paragraph")
                para = paras[0]
                run = ET.Element("{%s}r" % NS["a"])
                end = para.find("a:endParaRPr", NS)
                if end is not None:
                    fmt = copy(end)
                    fmt.tag = "{%s}rPr" % NS["a"]
                    run.append(fmt)
                    end.addprevious(run)
                else:
                    para.append(run)
                ET.SubElement(run, "{%s}t" % NS["a"]).text = op["new"]
            else:
                replace(shape, op["old"], op["new"])
            edited = True
        else:
            raise ValueError("Unknown native object operation")
        if key in seen:
            raise ValueError("Duplicate object operation")
        seen.add(key)
    return edited
