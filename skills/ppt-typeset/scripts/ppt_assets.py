"""Image rasterization, cover scrim compositing, watermark cleaning, and CJK matplotlib setup."""

from __future__ import annotations

import glob
from pathlib import Path
from typing import Optional, Tuple

from PIL import Image

from deck import atomic
from ppt_theme import DEFAULT_SANS, DEFAULT_SERIF

def ensure_raster_image(
    src_path: Path,
    out_dir: Optional[Path] = None,
    dpi: int = 300,
    page_index: int = 0,
) -> Path:
    """
    Ensure an image asset is a PowerPoint-safe raster format (.png/.jpg/.jpeg/.gif/.bmp).
    Automatically rasterizes .svg / .pdf via PyMuPDF (at `dpi`, preserving transparency)
    and converts .webp / .tif / .tiff / .ico via Pillow.
    """
    src = Path(src_path)
    if not src.exists():
        raise FileNotFoundError(f"Image asset not found: {src}")
    ext = src.suffix.lower()
    if ext in (".png", ".jpg", ".jpeg", ".gif", ".bmp"):
        return src
    dest_dir = Path(out_dir) if out_dir else (src.parent / ".raster_cache")
    dest_dir.mkdir(parents=True, exist_ok=True)
    dest = dest_dir / f"{src.stem}_{dpi}dpi.png"
    if ext in (".svg", ".pdf"):
        try:
            import pymupdf
        except ImportError as exc:
            raise RuntimeError(
                f"Rasterizing {ext} requires pymupdf (run with `uv run --with pymupdf ...`)."
            ) from exc
        with pymupdf.open(str(src)) as doc:
            if not (0 <= page_index < len(doc)):
                raise ValueError(f"Page {page_index} out of range for {src} ({len(doc)} pages)")
            page = doc[page_index]
            pix = page.get_pixmap(dpi=dpi, alpha=(ext == ".svg"))
            with atomic(dest, ".png", src) as tmp:
                pix.save(str(tmp))
        return dest
    if ext in (".webp", ".tif", ".tiff", ".ico"):
        with Image.open(src) as im:
            mode = "RGBA" if "A" in im.getbands() else "RGB"
            with atomic(dest, ".png", src) as tmp:
                im.convert(mode).save(tmp, format="PNG")
        return dest
    raise ValueError(f"Unsupported image asset format: {src.suffix}")



def composite_cover_scrim(
    src_image: Path,
    out_image: Path,
    rgb_left: Tuple[int, int, int] = (102, 6, 10),
    rgb_right: Tuple[int, int, int] = (126, 10, 14),
    size: Tuple[int, int] = (1920, 1080),
) -> Path:
    """Crop/resize a template photo to 16:9 and overlay a smooth horizontal dark scrim for text contrast."""
    src = Image.open(src_image).convert("RGBA")
    tw, th = size
    sw, sh = src.size
    scale = max(tw / sw, th / sh)
    nw, nh = int(sw * scale), int(sh * scale)
    src = src.resize((nw, nh), Image.Resampling.LANCZOS)
    left, top = (nw - tw) // 2, (nh - th) // 2
    base = src.crop((left, top, left + tw, top + th))

    overlay = Image.new("RGBA", (tw, th), (0, 0, 0, 0))
    px = overlay.load()
    for x in range(tw):
        t = x / max(1, tw - 1)
        alpha = int(238 * (1 - 0.36 * (t**1.25)))
        r = int(rgb_left[0] + (rgb_right[0] - rgb_left[0]) * t)
        g = int(rgb_left[1] + (rgb_right[1] - rgb_left[1]) * t)
        b = int(rgb_left[2] + (rgb_right[2] - rgb_left[2]) * t)
        for y in range(th):
            px[x, y] = (r, g, b, alpha)

    out_image.parent.mkdir(parents=True, exist_ok=True)
    with atomic(out_image, out_image.suffix, src_image) as tmp:
        Image.alpha_composite(base, overlay).convert("RGB").save(tmp, quality=92)
    return out_image


def clean_watermark_alpha(src_image: Path, out_image: Path, tint_rgb=(255, 255, 255)) -> Path:
    """Strip uniform translucent background haze and top seam edge from watermark PNGs."""
    im = Image.open(src_image).convert("RGBA")
    arr = im.load()
    w, h = im.size
    bg_a = arr[0, 0][3]
    for y in range(h):
        fade = min(1.0, y / max(1, h * 0.15))
        for x in range(w):
            _, _, _, a = arr[x, y]
            eff_a = max(0, a - bg_a - 6)
            eff_a = int(min(255, eff_a * 0.95) * fade)
            arr[x, y] = (tint_rgb[0], tint_rgb[1], tint_rgb[2], eff_a)
    out_image.parent.mkdir(parents=True, exist_ok=True)
    with atomic(out_image, out_image.suffix, src_image) as tmp:
        im.save(tmp)
    return out_image


def crop_white_bg(
    src_image: Path, out_image: Path, threshold: int = 240, alpha_scale: float = 0.85, pad: int = 8
) -> Path:
    """Convert near-white background to transparent and tight-crop around non-white artwork."""
    im = Image.open(src_image).convert("RGBA")
    datas = im.get_flattened_data() if hasattr(im, "get_flattened_data") else im.getdata()
    new_data = []
    min_x, min_y, max_x, max_y = im.width, im.height, 0, 0
    for idx, (r, g, b, a) in enumerate(datas):
        if r > threshold and g > threshold and b > threshold:
            new_data.append((255, 255, 255, 0))
        else:
            new_data.append((r, g, b, int(a * alpha_scale)))
            x = idx % im.width
            y = idx // im.width
            if x < min_x:
                min_x = x
            if x > max_x:
                max_x = x
            if y < min_y:
                min_y = y
            if y > max_y:
                max_y = y
    im.putdata(new_data)
    if max_x >= min_x and max_y >= min_y:
        box = (
            max(0, min_x - pad),
            max(0, min_y - pad),
            min(im.width, max_x + pad),
            min(im.height, max_y + pad),
        )
        im = im.crop(box)
    out_image.parent.mkdir(parents=True, exist_ok=True)
    with atomic(out_image, out_image.suffix, src_image) as tmp:
        im.save(tmp)
    return out_image


def configure_matplotlib_cjk(sans_font: str = DEFAULT_SANS, serif_font: str = DEFAULT_SERIF):
    """Register installed Source Han / Noto CJK fonts and configure STIX mathtext."""
    import matplotlib

    matplotlib.use("Agg")
    import matplotlib.font_manager as fm
    import matplotlib.pyplot as plt

    for pattern in (
        "/Library/Fonts/SourceHan*.otf",
        "/Library/Fonts/SourceHan*.ttf",
        str(Path.home() / "Library/Fonts/SourceHan*.otf"),
        "/usr/share/fonts/**/NotoSansCJK*.ttc",
        "/usr/share/fonts/**/NotoSerifCJK*.ttc",
    ):
        for fp in glob.glob(pattern, recursive=True):
            try:
                fm.fontManager.addfont(fp)
            except Exception:
                pass

    plt.rcParams.update(
        {
            "font.sans-serif": [
                sans_font,
                "Noto Sans CJK SC",
                "Hiragino Sans GB",
                "Heiti SC",
                "DejaVu Sans",
            ],
            "font.serif": [serif_font, "Noto Serif CJK SC", "Songti SC", "Georgia", "DejaVu Serif"],
            "axes.unicode_minus": False,
            "mathtext.fontset": "stix",
            "figure.facecolor": "white",
            "axes.facecolor": "white",
            "savefig.facecolor": "white",
            "savefig.dpi": 300,
        }
    )
    return plt, fm


