"""Plain-text unit binding and rendered line checks shared by both skills."""

import re
from unicodedata import normalize

UNITS = (
    r"(?:cm|mm|km|kg|ms|min|kHz|MHz|GHz|Hz|KB|MB|GB|TB|px|pt|m|g|s|h|%|‰|"
    r"厘米|毫米|千米|公里|千克|分钟|米|克|秒|分|时|天|年|月|日|倍|人|个|次|元)"
)
UNIT_HEAD = re.compile("^" + UNITS + r"(?![A-Za-z0-9])")
SPACE = re.compile(r"(?<=\d) (?=" + UNITS + r"(?![A-Za-z0-9]))")


def bind_units(text):
    return SPACE.sub("\u00a0", text)


def split_units(blocks):
    """Allow adjacent PDF blocks only when consecutive lines share their left edge."""
    prev = None
    for i, block in enumerate(blocks):
        for line in block.get("lines", []):
            spans = line.get("spans", [])
            text = normalize("NFKC", "".join(s.get("text", "") for s in spans)).strip()
            if not text or any(re.search("math|mono|courier|menlo|consolas", s.get("font", ""), re.I) for s in spans):
                prev = None
                continue
            box = line.get("bbox")
            if prev and prev[0][-1].isdigit() and UNIT_HEAD.match(text):
                before, last, index = prev
                close = i == index
                if box and last:
                    dy = box[1] - last[1]
                    ht = max(last[3] - last[1], box[3] - box[1])
                    close = 0.48 * ht < dy < 2.6 * ht and abs(box[0] - last[0]) < max(2.5 * ht, 20)
                if close:
                    yield before[-10:] + " / " + text[:10]
            prev = text, box, i
