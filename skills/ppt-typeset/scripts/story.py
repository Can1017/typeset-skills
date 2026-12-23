"""Opt-in display choices. Never infer a chart's unit or promote arbitrary data to a KPI."""

import re
from math import isfinite


def chart_from_table(entry, kind):
    rows = entry.get("table", [])
    if len(rows) < 2 or not rows[0] or len(rows[0]) < 2 or any(len(r) != len(rows[0]) for r in rows):
        raise ValueError("Chart requires a rectangular table with a header and data")

    def numeric(s):
        raw = s.strip().replace("−", "-")
        if not re.fullmatch(r"[+-]?(?:\d+(?:\.\d*)?|\.\d+)", raw) or not isfinite(float(raw)):
            raise ValueError(f"Chart expects plain numeric cells, got {s!r}. Put units in the header.")
        return float(raw)

    labels = [row[0] for row in rows[1:]]
    names = rows[0][1:]
    for group in (names, labels):
        if len(set(group)) != len(group) or any(not v.strip() for v in group):
            raise ValueError("Use nonempty, unique series and category labels")
    if kind not in ("column", "bar", "line", "stacked", "area", "pie", "doughnut"):
        raise ValueError(f"Unknown chart kind {kind}")
    series = {name: [numeric(row[i]) for row in rows[1:]] for i, name in enumerate(names, 1)}
    entry["chart"] = dict(categories=labels, series=series, kind=kind, title=entry.get("caption", ""))
    entry["source_rows"] = entry.pop("table")


def configure(entries, plan):
    if not isinstance(plan, dict):
        raise ValueError("Plan must map slide numbers to objects")
    seen = set()
    for num, options in plan.items():
        if num not in {str(n + 1) for n in range(len(entries))} or not isinstance(options, dict):
            raise ValueError(f"Invalid slide plan at {num!r}")
        item = entries[int(num) - 1]
        if set(options) - {"chart", "section", "role", "notes", "credit", "seconds"}:
            raise ValueError("Unknown slide option")
        for key, value in options.items():
            if key == "seconds":
                if type(value) != int or value < 1:
                    raise ValueError("Seconds must be positive integers")
                seen.add(num)
                item["duration"] = value
                continue
            if not isinstance(value, str) or not value.strip():
                raise ValueError("Empty or invalid slide option")
            if key == "chart":
                chart_from_table(item, value)
            elif key == "notes":
                item["script"] = value
            else:
                item[key] = value
    if seen and len(seen) != len(entries):
        raise ValueError("Specify seconds for every page or none")
