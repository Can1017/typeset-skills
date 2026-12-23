"""Normalized source crop for new slides and native picture replacements."""


def window(image_ratio, frame_ratio, point):
    dx = max(0, 1 - frame_ratio / image_ratio)
    dy = max(0, 1 - image_ratio / frame_ratio)
    left = max(0, min(dx, point[0] - (1 - dx) / 2))
    top = max(0, min(dy, point[1] - (1 - dy) / 2))
    return left, top, dx - left, dy - top
