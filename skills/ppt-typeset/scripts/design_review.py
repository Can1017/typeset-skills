"""Advisory visual checks on the rendered pages, independent of deck generation."""

from collections import Counter
from statistics import median


def luminance(rgb):
    def channel(v):
        x = v / 255
        return x / 12.92 if x <= 0.04045 else ((x + 0.055) / 1.055) ** 2.4

    return sum(c * channel(v) for c, v in zip((0.2126, 0.7152, 0.0722), rgb))


def review_page(page, im):
    w, h = page.rect.width, page.rect.height
    scale_x, scale_y = im.width / w, im.height / h

    def pixel(x, y):
        return im.getpixel(
            (max(0, min(int(x * scale_x), im.width - 1)), max(0, min(int(y * scale_y), im.height - 1)))
        )

    body = []
    titles = []
    small = 0
    low = []
    left = []
    bands = set()
    for block in page.get_text("dict", flags=0)["blocks"]:
        for line in block.get("lines", []):
            for span in line["spans"]:
                t = span["text"].strip()
                if len(t) < 2:
                    continue
                x, y, r, b = span["bbox"]
                if y > h * 0.90 or b < h * 0.095:
                    continue
                size = span["size"] * 540 / h
                if y < h * 0.28 and size >= 22:
                    titles.append(size)
                elif size >= 12:
                    body.append(size)
                if size < 12 and len(t) > 6:
                    small += 1
                left.append(x / w)
                bands.add(min(4, int(y / h * 5)))
                # Require a near-uniform background on both sides of the text.
                bg = [pixel(x + (r - x) * f, yy) for yy in [y - 1, b + 1] for f in (0.15, 0.5, 0.85)]
                color, votes = Counter(bg).most_common(1)[0]
                if votes < 5:
                    continue
                a = luminance(color)
                ink = span["color"]
                c = luminance(((ink >> 16) & 255, (ink >> 8) & 255, ink & 255))
                contrast = (max(a, c) + 0.05) / (min(a, c) + 0.05)
                if contrast < 3 and len(t) >= 4:
                    low.append(dict(sample=t[:26], contrast=round(contrast, 2)))
    factors = []
    ratio = round(max(titles) / median(body), 2) if titles and body else None
    if ratio and ratio < 1.2:
        factors.append("WEAK_HIERARCHY")
    if small >= 3:
        factors.append("SMALL_PROJECTED_TEXT")
    if low:
        factors.append("LOW_CONTRAST")
    return dict(
        title_body_ratio=ratio,
        small_runs=small,
        low_contrast=low[:4],
        left_edge_pct=round(min(left) * 100, 1) if left else None,
        text_bands=len(bands),
        background="dark" if luminance(pixel(2, 2)) < 0.3 else "light",
        review=factors,
    )


def overview(rows):
    signatures = [r["layout"] for r in rows]
    streak = longest = 0
    previous = None
    for name in signatures:
        streak = streak + 1 if name == previous else 1
        longest = max(longest, streak)
        previous = name
    review = ["REPEATED_LAYOUT"] if longest >= 4 else []
    lefts = [
        r["design"]["left_edge_pct"]
        for r in rows
        if r.get("design") and r["design"].get("left_edge_pct") is not None
    ]
    left_spread = round(max(lefts) - min(lefts), 1) if len(lefts) >= 3 else 0.0
    if left_spread >= 14.0:
        review.append("INCONSISTENT_MARGINS")
    overlap_slides = [
        r["slide"]
        for r in rows
        if r.get("design") and "RENDERED_TEXT_OVERLAP" in r["design"].get("review", [])
    ]
    if overlap_slides:
        review.append("RENDERED_TEXT_OVERLAP")
    return dict(
        distinct_layouts=len(set(signatures)),
        longest_repeat=longest,
        left_edge_spread_pct=left_spread,
        overlap_slides=overlap_slides,
        review=review,
    )
