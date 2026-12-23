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
        if set(options) - {
            "chart",
            "diagram",
            "section",
            "role",
            "notes",
            "credit",
            "seconds",
            "highlight",
            "indicators",
            "indicator_layout",
            "primary",
            "tone",
            "emphasize",
            "surface",
            "example",
            "keep_shapes",
            "visual",
            "region",
            "accent",
            "ink",
            "point",
        }:
            raise ValueError("Unknown slide option")
        for key, value in options.items():
            if key == "diagram":
                from diagrams import validate_diagram

                validate_diagram(value)
                item["diagram"] = value
                continue
            if key in ("primary", "indicators"):
                item[key] = value
                continue
            if key in {"highlight", "example", "keep_shapes", "region", "point"}:
                if key == "keep_shapes" and (
                    not isinstance(value, list)
                    or any(type(v) != int or v < 1 for v in value)
                    or len(set(value)) != len(value)
                ):
                    raise ValueError("Use a list of unique positive shape IDs")
                if key == "point" and not ("figure" in item or "gallery" in item):
                    raise ValueError("A focus point requires pictures")
                if key == "example" and (type(value) != int or value < 1):
                    raise ValueError("Use a 1-based example number")
                if key == "highlight" and (
                    not isinstance(value, list)
                    or len(value) != 2
                    or not all(isinstance(v, str) and v.strip() for v in value)
                ):
                    raise ValueError("Expected [value, label]")
                if key in ("region", "point") and (
                    not isinstance(value, list)
                    or len(value) != (4 if key == "region" else 2)
                    or not all(
                        type(n) in (float, int) and isfinite(n) and n >= 0 and (key != "point" or n <= 1)
                        for n in value
                    )
                ):
                    raise ValueError("Invalid content region or focus point")
                item[key] = value
                continue
            if key == "seconds":
                if type(value) != int or value < 1:
                    raise ValueError("Seconds must be positive integers")
                seen.add(num)
                item["duration"] = value
                continue
            if not isinstance(value, str) or not value.strip():
                raise ValueError("Empty or invalid slide option")
            if key in ("accent", "ink") and not re.fullmatch("[0-9a-fA-F]{6}", value):
                raise ValueError("Use six digit hex colors")
            if key == "visual" and value not in ["left", "right", "top", "compare", "auto"]:
                raise ValueError("Unknown visual arrangement")
            if key == "chart":
                chart_from_table(item, value)
            elif key == "notes":
                item["script"] = value
            else:
                item[key] = value
        from data_layout import validate

        validate(item)
    if seen and len(seen) != len(entries):
        raise ValueError("Specify seconds for every page or none")
