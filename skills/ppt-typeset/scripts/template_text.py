"""Inventory fixed text without importing sample slides. Edits are opt-in and exact."""

from deck import NS


def fixed_text(root):
    for shape in root.findall(".//p:sp", NS):
        if shape.find("./p:nvSpPr/p:nvPr/p:ph", NS) is not None:
            continue
        nv = shape.find("./p:nvSpPr/p:cNvPr", NS)
        for para in shape.findall("p:txBody/a:p", NS):
            if para.find("a:fld", NS) is not None:
                continue
            nodes = para.findall("a:r/a:t", NS)
            label = "".join(t.text or "" for t in nodes).strip()
            if label:
                yield label, nodes, nv.get("name", "") if nv is not None else ""


def update_master_text(prs, mapping):
    """Apply to all exact occurrences in masters and layouts. Skip fields and placeholders."""
    if not isinstance(mapping, dict) or not all(
        isinstance(k, str) and k.strip() and isinstance(v, str) and not any(c in v for c in "\n\r\t")
        for k, v in mapping.items()
    ):
        raise ValueError("Template text must map complete paragraph text to a single line")
    counts = {k: 0 for k in mapping}
    retained = set()
    for master in prs.slide_masters:
        for part in (master, *master.slide_layouts):
            for label, nodes, name in fixed_text(part._element):
                if label not in mapping:
                    retained.add(label)
                    continue
                if any(t.getparent().find(".//a:hlinkClick", NS) is not None for t in nodes):
                    raise ValueError("Review linked template text in PowerPoint")
                val = mapping[label]
                nodes[0].text = val
                for t in nodes[1:]:
                    t.text = ""
                counts[label] += 1
    unused = [k for k, n in counts.items() if not n]
    if unused:
        raise ValueError(f"Template text did not match: {unused}")
    return sorted(retained), counts
