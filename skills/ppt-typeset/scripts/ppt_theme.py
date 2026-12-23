"""Curated PPT color palettes, theme-font locking, config loading, and template brand-color extraction."""

from __future__ import annotations

from collections import Counter
from pathlib import Path
import re
from typing import Optional
import xml.etree.ElementTree as ET
from zipfile import ZipFile

from pptx import Presentation
from pptx.dml.color import RGBColor

from typeset_config import load_typeset_config as _load_cfg

DRAWINGML_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
DEFAULT_SERIF = "Source Han Serif SC"
DEFAULT_SANS = "Source Han Sans SC"
DEFAULT_NUM = "Arial"

_BASE_NEUTRALS = {
    "dark": RGBColor(0x1F, 0x29, 0x37),
    "body": RGBColor(0x37, 0x41, 0x51),
    "muted": RGBColor(0x6B, 0x72, 0x80),
    "footer": RGBColor(0x8A, 0x94, 0xA6),
    "slate": RGBColor(0x2C, 0x4A, 0x6E),
    "slate_soft": RGBColor(0xEE, 0xF2, 0xF6),
    "jade": RGBColor(0x1E, 0x6B, 0x52),
    "jade_soft": RGBColor(0xEC, 0xF6, 0xF2),
    "amber": RGBColor(0xB4, 0x69, 0x0E),
    "rule": RGBColor(0xE5, 0xE7, 0xEB),
    "faint_rule": RGBColor(0xED, 0xEF, 0xF2),
    "white": RGBColor(0xFF, 0xFF, 0xFF),
    "canvas": RGBColor(0xFF, 0xFF, 0xFF),
}

PALETTES = {
    "crimson": {
        **_BASE_NEUTRALS,
        "primary": RGBColor(0x94, 0x07, 0x0A),  # PKU / Editorial Crimson
        "primary_soft": RGBColor(0xFA, 0xF0, 0xF0),
    },
    "swiss_slate": {
        **_BASE_NEUTRALS,
        "primary": RGBColor(0x1E, 0x3A, 0x5F),  # Swiss Editorial Slate Blue
        "primary_soft": RGBColor(0xEE, 0xF3, 0xF8),
        "slate": RGBColor(0x47, 0x55, 0x69),
        "slate_soft": RGBColor(0xF1, 0xF5, 0xF9),
    },
    "deep_navy": {
        **_BASE_NEUTRALS,
        "primary": RGBColor(0x0F, 0x29, 0x42),  # Executive Deep Navy
        "primary_soft": RGBColor(0xEB, 0xF1, 0xF7),
        "slate": RGBColor(0x0E, 0x74, 0x90),
        "slate_soft": RGBColor(0xEC, 0xF7, 0xF9),
    },
    "forest_jade": {
        **_BASE_NEUTRALS,
        "primary": RGBColor(0x16, 0x5B, 0x45),  # Botanical Research Jade
        "primary_soft": RGBColor(0xEC, 0xF6, 0xF2),
        "slate": RGBColor(0x2C, 0x4A, 0x6E),
        "slate_soft": RGBColor(0xEE, 0xF2, 0xF6),
    },
    "warm_paper": {
        **_BASE_NEUTRALS,
        "primary": RGBColor(0x7B, 0x32, 0x20),  # Humanities Terracotta
        "primary_soft": RGBColor(0xFA, 0xF2, 0xEE),
        "dark": RGBColor(0x29, 0x25, 0x24),
        "body": RGBColor(0x44, 0x40, 0x3C),
        "rule": RGBColor(0xE7, 0xE2, 0xDA),
        "faint_rule": RGBColor(0xF0, 0xEC, 0xE4),
        "canvas": RGBColor(0xFC, 0xFA, 0xF6),
    },
    "charcoal_amber": {
        **_BASE_NEUTRALS,
        "primary": RGBColor(0x18, 0x18, 0x1B),  # High-Contrast Editorial Charcoal
        "primary_soft": RGBColor(0xF4, 0xF4, 0xF5),
        "slate": RGBColor(0xB4, 0x53, 0x09),
        "slate_soft": RGBColor(0xFE, 0xF3, 0xC7),
    },
}

PALETTE_DEFAULT = PALETTES["crimson"]


def get_palette(name: str = "crimson") -> dict:
    """Return a named curated palette (crimson | swiss_slate | deep_navy | forest_jade | warm_paper | charcoal_amber)."""
    key = (name or "crimson").strip().lower().replace("-", "_")
    if key not in PALETTES:
        raise ValueError(f"Unknown palette {name!r}. Choose from: {', '.join(PALETTES)}")
    return dict(PALETTES[key])


def load_typeset_config(start_dir: Optional[Path] = None, section: str = "ppt") -> dict[str, str]:
    """Load optional ~/.config/typeset-skills/config.yaml and nearest project .typeset.yaml defaults."""
    return _load_cfg(start_dir, section=section)


def set_theme_fonts(
    prs: Presentation,
    major_font: str = DEFAULT_SERIF,
    minor_font: str = DEFAULT_SANS,
) -> int:
    """
    Update ppt/theme/theme*.xml majorFont/minorFont (latin, ea, cs, Hans, Hant) so PowerPoint
    does not fall back to Calibri/SimSun when users manually edit or insert textboxes.
    Returns the number of theme parts updated.
    """
    from lxml import etree as LET

    a_ns = f"{{{DRAWINGML_NS}}}"
    updated = 0
    for part in prs.part.package.iter_parts():
        partname = str(part.partname)
        if not (partname.startswith("/ppt/theme/") and partname.endswith(".xml")):
            continue
        root = LET.fromstring(part.blob, parser=LET.XMLParser(resolve_entities=False))
        changed = False
        for tag, face in (("majorFont", major_font), ("minorFont", minor_font)):
            for grp in root.findall(f".//{a_ns}{tag}"):
                for slot in ("latin", "ea", "cs"):
                    el = grp.find(f"{a_ns}{slot}")
                    if el is not None:
                        el.set("typeface", face)
                        changed = True
                for script in ("Hans", "Hant"):
                    el = grp.find(f"{a_ns}font[@script='{script}']")
                    if el is not None:
                        el.set("typeface", face)
                        changed = True
                    else:
                        new_el = LET.SubElement(grp, f"{a_ns}font")
                        new_el.set("script", script)
                        new_el.set("typeface", face)
                        changed = True
        if changed:
            part._blob = LET.tostring(root, encoding="UTF-8", xml_declaration=True, standalone=True)
            updated += 1
    return updated


_OFFICE_STOCK_ACCENTS = {"4472C4", "5B9BD5", "4F81BD", "156082", "0F9ED5"}


def _is_distinctive_accent(hex_val: str) -> bool:
    if not re.fullmatch(r"[0-9A-F]{6}", hex_val):
        return False
    r, g, b = int(hex_val[0:2], 16), int(hex_val[2:4], 16), int(hex_val[4:6], 16)
    hi, lo = max(r, g, b), min(r, g, b)
    sat = (hi - lo) / hi if hi else 0.0
    lum = 0.2126 * r + 0.7152 * g + 0.0722 * b
    return sat >= 0.35 and 22 <= lum <= 190


def _banner_colors(z, parts):
    """Only sample wide layout decorations, never a user's content photos."""
    from io import BytesIO
    from PIL import Image
    from deck import relationships, NS, box

    colors = Counter()
    seen = set()
    size = ET.fromstring(z.read("ppt/presentation.xml")).find("p:sldSz", NS)
    if size is None:
        return colors
    width = int(size.get("cx")) / 914400
    for part in parts:
        if not part.startswith("ppt/slideLayouts/"):
            continue
        links = relationships(z, part)
        for shape in ET.fromstring(z.read(part)).findall(".//p:pic", NS):
            region = box(shape)
            blip = shape.find("p:blipFill/a:blip", NS)
            if not region or region["w"] < width * 0.65 or blip is None:
                continue
            kind, path = links.get(blip.get("{%s}embed" % NS["r"]), ("", None))
            if kind != "image" or path in seen or len(seen) >= 8:
                continue
            seen.add(path)
            try:
                with Image.open(BytesIO(z.read(path))) as im:
                    if im.width * im.height > 16_000_000:
                        continue
                    pixels = im.convert("RGBA")
                    for y in (0.025, 0.055, 0.94, 0.975):
                        for i in range(1, 40):
                            r, g, b, a = pixels.getpixel((int(im.width * i / 40), int(im.height * y)))
                            value = f"{r:02X}{g:02X}{b:02X}"
                            if a > 210 and _is_distinctive_accent(value):
                                colors[value] += 1
            except (OSError, Image.DecompressionBombError):
                continue
    return colors


def dark_background(layout):
    """Return a known solid dark fill, or None for photo and scheme backgrounds."""
    import data_layout

    for obj in (layout, layout.slide_master):
        bg = obj._element.xpath("./p:cSld/p:bg")
        if bg:
            values = obj._element.xpath("./p:cSld/p:bg/p:bgPr/a:solidFill/a:srgbClr/@val")
            if values and re.fullmatch("[a-fA-F0-9]{6}", values[0]):
                value = RGBColor.from_string(values[0])
                if str(data_layout.contrast(value)) == "FFFFFF":
                    return value
            break
    return None


def extract_template_brand_color(template_path: Path) -> str | None:
    """Extract a template's true brand accent color (preferring non-stock theme accent1 or dominant brand shape fill)."""
    theme_accent = None
    shape_colors: Counter[str] = Counter()
    with ZipFile(template_path) as z:
        theme_parts = sorted(n for n in z.namelist() if n.startswith("ppt/theme/theme") and n.endswith(".xml"))
        for part in theme_parts:
            root = ET.fromstring(z.read(part))
            for tag in ("accent1", "dk2"):
                node = root.find(f".//{{{DRAWINGML_NS}}}{tag}")
                if node is None:
                    continue
                srgb = node.find(f"{{{DRAWINGML_NS}}}srgbClr")
                if srgb is not None:
                    val = (srgb.get("val") or "").upper()
                    if _is_distinctive_accent(val):
                        theme_accent = val
                        break
            if theme_accent:
                break
        if theme_accent and theme_accent not in _OFFICE_STOCK_ACCENTS:
            return theme_accent
        # Inspect master, layout, and first 2 sample slides for explicit brand-colored decorative fills
        scan_parts = [
            n
            for n in z.namelist()
            if (
                n.startswith(("ppt/slideMasters/slideMaster", "ppt/slideLayouts/slideLayout"))
                or n in ("ppt/slides/slide1.xml", "ppt/slides/slide2.xml")
            )
            and n.endswith(".xml")
        ]
        for part in scan_parts:
            root = ET.fromstring(z.read(part))
            for fill in root.findall(f".//{{*}}spPr/{{{DRAWINGML_NS}}}solidFill/{{{DRAWINGML_NS}}}srgbClr"):
                val = (fill.get("val") or "").upper()
                if _is_distinctive_accent(val) and val not in _OFFICE_STOCK_ACCENTS:
                    shape_colors[val] += 1
        if not shape_colors:
            colors = _banner_colors(z, scan_parts)
            if colors and colors.most_common(1)[0][1] >= 5:
                return colors.most_common(1)[0][0]
    if shape_colors:
        return shape_colors.most_common(1)[0][0]
    return theme_accent
