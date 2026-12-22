#!/usr/bin/env python3
# /// script
# requires-python = ">=3.10"
# dependencies = ["pymupdf>=1.24", "pypdfium2", "pillow"]
# ///
"""Scan pages for common layout issues and render selected previews."""

from __future__ import annotations
import argparse
import json
import math
import shutil
import subprocess
import sys
from pathlib import Path
from typing import List


def parse_pages(page_arg: str, total: int) -> List[int]:
    if page_arg in ("all", "auto"):
        return list(range(1, total + 1))
    out = []
    for tok in page_arg.split(","):
        tok = tok.strip()
        if not tok:
            continue
        if "-" in tok:
            parts = tok.split("-", 1)
            if parts[0].strip().isdigit() and parts[1].strip().isdigit():
                lo, hi = int(parts[0].strip()), int(parts[1].strip())
                if lo <= hi:
                    for n in range(max(1, lo), min(total, hi) + 1):
                        out.append(n)
        elif tok.isdigit():
            n = int(tok)
            if 1 <= n <= total:
                out.append(n)
    return sorted(set(out))


def inspect_macos(pdf_path: Path, out_dir: Path, page_arg: str, scale: float):
    swift_code = f"""
import PDFKit
import AppKit
import Foundation

let url = URL(fileURLWithPath: CommandLine.arguments[1])
guard let doc = PDFDocument(url: url) else {{
    fputs("ERROR: Cannot open PDF\\n", stderr)
    exit(1)
}}
let total = doc.pageCount
print("PDF Pages: \\(total)")

var totalLinks = 0
for i in 0..<total {{
    if let p = doc.page(at: i) {{
        let crop = p.bounds(for: .cropBox)
        let c = p.annotations.filter {{
            $0.type == "Link" && !$0.bounds.intersection(crop).isEmpty
        }}.count
        totalLinks += c
        if i < 4 && c > 0 {{
            print("  Page \\(i+1) clickable links: \\(c)")
        }}
    }}
}}
print("Total clickable links: \\(totalLinks)")

if let root = doc.outlineRoot {{
    print("Outline bookmarks:")
    func walk(_ n: PDFOutline, _ depth: Int) {{
        for i in 0..<n.numberOfChildren {{
            if let c = n.child(at: i) {{
                if let l = c.label, let d = c.destination, let pg = d.page {{
                    let idx = doc.index(for: pg) + 1
                    let pad = String(repeating: "  ", count: depth)
                    print("  \\(pad)p.\\(idx)  \\(l)")
                }}
                if depth < 2 {{ walk(c, depth + 1) }}
            }}
        }}
    }}
    walk(root, 0)
}}

let pageArg = CommandLine.arguments[2]
var targets: [Int] = []
if pageArg == "all" {{
    targets = Array(1...total)
}} else if pageArg == "auto" {{
    let s = Set<Int>([1, 2, 3, total])
    targets = s.filter {{ $0 >= 1 && $0 <= total }}.sorted()
}} else {{
    targets = pageArg.split(separator: ",").compactMap {{ Int($0.trimmingCharacters(in: .whitespaces)) }}.filter {{ $0 >= 1 && $0 <= total }}
}}

let scale: CGFloat = {scale}
for pNum in targets {{
    let page = doc.page(at: pNum - 1)!
    let rect = page.bounds(for: .mediaBox)
    let imgSize = NSSize(width: rect.width * scale, height: rect.height * scale)
    let img = NSImage(size: imgSize)
    img.lockFocus()
    NSColor.white.set()
    NSRect(origin: .zero, size: imgSize).fill()
    let ctx = NSGraphicsContext.current!.cgContext
    ctx.scaleBy(x: scale, y: scale)
    page.draw(with: .mediaBox, to: ctx)
    img.unlockFocus()
    if let tiff = img.tiffRepresentation,
       let rep = NSBitmapImageRep(data: tiff),
       let png = rep.representation(using: .png, properties: [:]) {{
        let out = CommandLine.arguments[3] + "/p" + String(format: "%02d", pNum) + ".png"
        try! png.write(to: URL(fileURLWithPath: out))
        print("Rendered: \\(out)")
    }}
}}
"""
    subprocess.run(
        ["swift", "-e", swift_code, str(pdf_path), page_arg, str(out_dir)], check=True
    )


def inspect_cross_platform(pdf_path: Path, out_dir: Path, page_arg: str, scale: float):
    try:
        import pymupdf
    except ImportError as exc:
        raise SystemExit("请使用 uv run scripts/inspect_pdf.py 载入 PyMuPDF") from exc

    from pdf_audit import visible_links

    with pymupdf.open(pdf_path) as reader:
        total = len(reader)
        print(f"PDF Pages: {total}")
        total_links = 0
        for i, pg in enumerate(reader):
            count = len(visible_links(pg))
            total_links += count
            if i < 4 and count:
                print(f"  Page {i + 1} clickable links: {count}")
        print(f"Total clickable links: {total_links}")
        outline = reader.get_toc()
        if outline:
            print("Outline bookmarks:")
            for level, title, page in outline:
                if level <= 3:
                    print(f"  {'  ' * (level - 1)}p.{page}  {title}")

    targets = parse_pages(page_arg, total)
    try:
        import pypdfium2 as pdfium

        pdf = pdfium.PdfDocument(str(pdf_path))
        for p_num in targets:
            page = pdf[p_num - 1]
            bitmap = page.render(scale=scale)
            pil_img = bitmap.to_pil()
            out_file = out_dir / f"p{p_num:02d}.png"
            pil_img.save(out_file)
            print(f"Rendered: {out_file}")
    except ImportError:
        print(
            "[Note] Install pypdfium2 + pillow (or run via uv --with pypdfium2 --with pillow) to render PNG previews."
        )


def build_contact_sheets(
    out_dir: Path,
    pages: List[int] | None = None,
    cols: int = 4,
    thumb_width: int = 420,
    max_per_sheet: int = 12,
) -> List[Path]:
    from PIL import Image, ImageDraw

    if pages:
        pngs = [out_dir / f"p{p:02d}.png" for p in pages if (out_dir / f"p{p:02d}.png").exists()]
    else:
        pngs = sorted(out_dir.glob("p[0-9][0-9]*.png"))
    if not pngs:
        return []

    sheets: List[Path] = []
    pad = 16
    header = 24
    for chunk_idx in range(0, len(pngs), max_per_sheet):
        chunk = pngs[chunk_idx : chunk_idx + max_per_sheet]
        with Image.open(chunk[0]) as sample:
            thumb_h = max(1, int(thumb_width * sample.height / sample.width))
        actual_cols = min(cols, len(chunk))
        rows = (len(chunk) + actual_cols - 1) // actual_cols
        width = actual_cols * thumb_width + (actual_cols + 1) * pad
        height = rows * (thumb_h + header) + (rows + 1) * pad
        canvas = Image.new("RGB", (width, height), (235, 238, 242))
        draw = ImageDraw.Draw(canvas)
        for idx, p in enumerate(chunk):
            r, c = divmod(idx, actual_cols)
            x = pad + c * (thumb_width + pad)
            y = pad + r * (thumb_h + header + pad)
            with Image.open(p) as raw:
                im = raw.convert("RGB").resize((thumb_width, thumb_h), Image.Resampling.LANCZOS)
            canvas.paste(im, (x, y + header))
            draw.rectangle(
                [x - 1, y + header - 1, x + thumb_width, y + header + thumb_h],
                outline=(180, 185, 195),
                width=1,
            )
            draw.text((x + 4, y + 4), p.stem, fill=(30, 35, 45))
        sheet_num = chunk_idx // max_per_sheet + 1
        out_path = out_dir / f"sheet_{sheet_num:02d}.jpg"
        canvas.save(out_path, format="JPEG", quality=82, optimize=True)
        print(f"Contact sheet: {out_path} ({width}x{height}, {out_path.stat().st_size // 1024} KB)")
        sheets.append(out_path)
    return sheets


def visual_changes(previous, current):
    """Compare rendered physical pages at 72 dpi, including pages added or removed."""
    import pymupdf
    from PIL import Image, ImageChops

    changed = []
    with pymupdf.open(previous) as old, pymupdf.open(current) as new:
        for index in range(max(len(old), len(new))):
            if index >= min(len(old), len(new)):
                reason = "added" if index >= len(old) else "removed"
                changed.append({"page": index + 1, "change": reason})
                continue
            a, b = (doc[index].get_pixmap(alpha=False) for doc in (old, new))
            if (a.width, a.height) != (b.width, b.height):
                changed.append({"page": index + 1, "change": "resized"})
                continue
            images = [Image.frombytes("RGB", (pix.width, pix.height), pix.samples) for pix in (a, b)]
            box = ImageChops.difference(*images).getbbox()
            if box:
                changed.append({"page": index + 1, "change": "pixels", "bbox": list(box)})
    return changed


def main():
    ap = argparse.ArgumentParser(
        description="跨平台核验 PDF 页数、书签大纲、可点击链接并渲染关键页 PNG"
    )
    ap.add_argument("pdf", help="PDF 文件路径")
    ap.add_argument(
        "--pages",
        default="auto",
        help="要渲染的页码，逗号分隔（如 1,2,5）或 auto（全页扫描后选择重点页）或 all",
    )
    ap.add_argument(
        "--out-dir",
        default="/tmp/pdf_inspect",
        help="PNG 输出目录（默认 /tmp/pdf_inspect）",
    )
    ap.add_argument("--scale", type=float, default=1.6, help="渲染倍率（默认 1.6）")
    ap.add_argument(
        "--backend",
        choices=("auto", "macos", "python"),
        default="auto",
        help="核验后端",
    )
    ap.add_argument("--baseline", type=Path, help="与旧 PDF 按物理页比较渲染结果，差异写入报告")
    ap.add_argument("--report", type=Path, help="保存全页检查报告 JSON")
    ap.add_argument("--strict", action="store_true", help="发现待复查项时返回退出码 2")
    ap.add_argument(
        "--require-internal-links",
        action="store_true",
        help="要求至少一个能解析到本文页面的跳转链接，缺少时返回退出码 2",
    )
    ap.add_argument(
        "--zh-lines", action="store_true", help="提示中文行首行尾的可疑标点"
    )
    ap.add_argument(
        "--sheet",
        action="store_true",
        help="将渲染页拼接为低分辨率 JPEG 缩略图拼图（sheet_01.jpg 等），减少视觉验收读图量",
    )
    ap.add_argument(
        "--sheet-cols", type=int, default=4, help="缩略图拼图每行列数（默认 4）"
    )
    ap.add_argument(
        "--sheet-thumb-width",
        type=int,
        default=420,
        help="缩略图拼图单页宽度像素（默认 420）",
    )
    args = ap.parse_args()
    if not math.isfinite(args.scale) or args.scale <= 0:
        ap.error("请提供正数渲染倍率")

    pdf_path = Path(args.pdf).resolve()
    out_dir = Path(args.out_dir).resolve()
    out_dir.mkdir(parents=True, exist_ok=True)

    flagged = []
    missing_links = False
    if (
        args.pages == "auto"
        or args.baseline
        or args.report
        or args.strict
        or args.require_internal_links
        or args.zh_lines
    ):
        from pdf_audit import audit

        try:
            result = audit(pdf_path, zh_lines=args.zh_lines)
        except ImportError:
            if (
                args.report or args.baseline
                or args.strict
                or args.require_internal_links
                or args.zh_lines
            ):
                ap.error("生成报告或严格检查请安装 pymupdf")
            print("未安装 pymupdf，将渲染所有页供人工复查")
            args.pages = "all"
        else:
            missing_links = args.require_internal_links and not result["internal_links"]
            if missing_links:
                print("未检测到有效的文内跳转链接，请检查目录或导出方式")
            for row in result["pages"]:
                if row["warnings"]:
                    flagged.append(row["page"])
                    print(f"第 {row['page']} 页待检查", "、".join(row["warnings"]))
            if args.baseline:
                changes = visual_changes(args.baseline, pdf_path)
                result["visual_changes"] = changes
                print("视觉差异页", ", ".join(str(c["page"]) for c in changes) or "无")
                result["preview"] = sorted(set(result["preview"]) |
                                           {c["page"] for c in changes if c["change"] != "removed"})
            if args.pages == "auto":
                args.pages = ",".join(map(str, result["preview"]))
            if args.report:
                if (
                    args.report.suffix.lower() != ".json"
                    or args.report.resolve() == pdf_path
                ):
                    ap.error("请指定 JSON 报告路径")
                args.report.write_text(
                    json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8"
                )

    use_macos = (args.backend == "macos") or (
        args.backend == "auto"
        and sys.platform == "darwin"
        and shutil.which("swift") is not None
    )
    page_arg_expanded = args.pages
    if args.pages not in ("all", "auto") and "-" in args.pages:
        import pymupdf

        with pymupdf.open(pdf_path) as _doc:
            page_arg_expanded = ",".join(map(str, parse_pages(args.pages, len(_doc))))
    if use_macos:
        inspect_macos(pdf_path, out_dir, page_arg_expanded, args.scale)
    else:
        inspect_cross_platform(pdf_path, out_dir, page_arg_expanded, args.scale)

    if args.sheet:
        rendered_pages = (
            [int(tok) for tok in page_arg_expanded.split(",") if tok.strip().isdigit()]
            if page_arg_expanded not in ("all", "auto")
            else None
        )
        build_contact_sheets(
            out_dir,
            pages=rendered_pages,
            cols=max(1, args.sheet_cols),
            thumb_width=max(160, args.sheet_thumb_width),
        )

    if missing_links or (flagged and args.strict):
        raise SystemExit(2)


if __name__ == "__main__":
    main()
