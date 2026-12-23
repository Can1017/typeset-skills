"""Line composition for native text and diagrams."""

import re

from unit_breaks import UNITS

_UNIT_TOKEN_RE = re.compile(r"\d+(?:\.\d+)?[ \u00A0]?" + UNITS + r"(?![A-Za-z0-9])")


def wrap_prose(text, width, size):
    """Break dense CJK lines at phrase boundaries without splitting number+unit or stranding punctuation."""
    import unicodedata

    def extent(s):
        return sum(1 if unicodedata.east_asian_width(c) in "WF" else 0.53 for c in s)

    limit = (width - 0.12) * 72 / size
    if not re.search(r"[\u3400-\u9fff]", text):
        return text
    lines = []
    while extent(text) > limit:
        protected = [(m.start(), m.end()) for m in _UNIT_TOKEN_RE.finditer(text)]

        def inside_protected(pos, spans=protected):
            return any(a < pos < b for a, b in spans)

        cuts = [
            m.end()
            for m in re.finditer(r"[。！？，；、]", text)
            if limit * 0.42 <= extent(text[: m.end()]) <= limit and not inside_protected(m.end())
        ]
        if not cuts:
            # Fallback: break before a protected number+unit token or safe character boundary
            pos = 0
            acc = 0.0
            for idx_c, ch in enumerate(text):
                acc += 1 if unicodedata.east_asian_width(ch) in "WF" else 0.53
                if acc > limit:
                    pos = idx_c
                    break
            if pos <= 0 or pos >= len(text) - 1:
                break
            for a, b in protected:
                if a < pos < b and a > 0:
                    pos = a
                    break
            while pos > 1 and text[pos] in "，。！？；：、）】》」』”’":
                pos -= 1
            if pos <= 1 or extent(text[pos:]) < 1.5:
                break
            lines.append(text[:pos])
            text = text[pos:]
            continue
        point = cuts[-1]
        if extent(text[point:]) < 3 and len(cuts) > 1:
            point = cuts[-2]
        lines.append(text[:point])
        text = text[point:]
    return "\n".join(lines + [text])
