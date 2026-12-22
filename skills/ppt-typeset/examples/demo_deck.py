#!/usr/bin/env python3
# /// script
# requires-python = ">=3.10"
# dependencies = ["python-pptx>=1.0", "pillow"]
# ///
"""Minimal 3-slide runnable academic presentation demo for ppt-typeset."""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

from pptx import Presentation
from pptx.util import Inches

SKILL_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(SKILL_ROOT / "scripts"))

import ppt_kit as kit  # noqa: E402
from deck import save_deck


def build_demo(out_pptx: Path, palette: str = "crimson") -> Path:
    pal = kit.get_palette(palette)
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    kit.set_theme_fonts(prs)
    blank = prs.slide_layouts[6]

    # Slide 1: Minimal dark crimson cover
    s1 = prs.slides.add_slide(blank)
    kit.add_rule(s1, 0, 0, 13.333, h=7.5, color=pal["primary"])
    kit.add_textbox(
        s1,
        0.85,
        1.85,
        9.0,
        0.42,
        "学术课程汇报示例",
        size_pt=16,
        color=pal["primary_soft"],
        bold=True,
        font_mode="serif",
    )
    kit.add_textbox(
        s1,
        0.85,
        2.45,
        10.5,
        1.45,
        "面向中文学术汇报的\n可编辑 PPT 排版示例",
        size_pt=38,
        color=pal["white"],
        bold=True,
        font_mode="serif",
        line_spacing=1.2,
    )
    kit.add_rule(s1, 0.85, 4.35, 2.4, h=0.035, color=pal["primary_soft"])
    kit.add_textbox(
        s1,
        0.85,
        4.68,
        8.5,
        0.90,
        "汇报人：示例作者　　日期：2026 年 12 月",
        size_pt=15,
        color=pal["white"],
        font_mode="sans",
    )
    kit.add_notes(s1, "封面页备注：用 15 秒介绍汇报主题与整体结构。")

    # Slide 2: Open editorial two-column overview (no left-stripe cards)
    s2 = prs.slides.add_slide(blank)
    kit.add_chrome(s2, "01 · 汇报脉络", "开放式双栏排版示例", "02 / 03", primary=pal["primary"])
    kit.add_rule(s2, 0.65, 1.55, 5.70, h=0.04, color=pal["primary"])
    kit.add_textbox(s2, 0.65, 1.72, 5.70, 0.40, "设计原则", size_pt=18, color=pal["dark"], bold=True)
    kit.add_editorial_item(
        s2,
        0.65,
        2.35,
        5.70,
        "01",
        "双字段字体一致",
        "中文与混排段落同步写入 a:latin 与 a:ea，减少混排时的字体回退。",
        accent=pal["primary"],
        bottom_rule=True,
        item_h=1.45,
    )
    kit.add_editorial_item(
        s2,
        0.65,
        3.98,
        5.70,
        "02",
        "用留白区分层次",
        "用分隔线和编号区分同级内容，让读者能顺着两栏分别阅读。",
        accent=pal["slate"],
        bottom_rule=False,
        item_h=1.45,
    )

    kit.add_rule(s2, 6.66, 1.55, 0.014, h=4.95, color=pal["rule"])
    kit.add_rule(s2, 7.00, 1.55, 5.70, h=0.04, color=pal["slate"])
    kit.add_textbox(s2, 7.00, 1.72, 5.70, 0.40, "交付检查", size_pt=18, color=pal["slate"], bold=True)
    kit.add_editorial_item(
        s2,
        7.00,
        2.35,
        5.70,
        "03",
        "静态 XML 体检",
        "自动检测字体回退、未格式化的下标公式（如 C_{ij} 与 2^{-85}）以及演讲者备注。",
        accent=pal["jade"],
        bottom_rule=True,
        item_h=1.45,
    )
    kit.add_editorial_item(
        s2,
        7.00,
        3.98,
        5.70,
        "04",
        "视觉渲染复核",
        "调用本机 PowerPoint 或 LibreOffice 导出 PDF 并拼图检查，检查重叠与孤行。",
        accent=pal["primary"],
        bottom_rule=False,
        item_h=1.45,
    )
    kit.add_notes(
        s2, "建议 35 秒。先看左栏的字体和层次，再看右栏。请大家找出上标和下标，确认投影后仍能分辨。"
    )

    # Slide 3: Academic three-line table + unified CJK chart
    metrics = [
        ("基线方案", "O(n^{2})", 100.0),
        ("优化方案 A", "O(n log n)", 42.5),
        ("优化方案 B", "O(n)", 18.2),
    ]
    winner = min(metrics, key=lambda item: item[2])[0]
    s3 = prs.slides.add_slide(blank)
    kit.add_chrome(
        s3,
        "02 · 模拟数据",
        f"示例中，{winner} 的延迟最低",
        "03 / 03",
        footer_ref="来源：ppt-typeset 内置演示数据（demo_deck.py）",
        primary=pal["primary"],
    )
    kit.add_three_line_table(
        s3,
        0.65,
        1.55,
        5.55,
        2.15,
        rows=[
            ["方案", "复杂度", "示例延迟"],
            *[[name, cost, f"{value:.1f} ms"] for name, cost, value in metrics],
        ],
        col_widths=[1.95, 1.85, 1.75],
        highlight_rows=[1 + next(i for i, row in enumerate(metrics) if row[0] == winner)],
        center_cols=[1, 2],
        accent=pal["primary"],
        accent_soft=pal["primary_soft"],
    )
    kit.add_editorial_item(
        s3,
        0.65,
        4.10,
        5.55,
        "01",
        "怎样读这组数据",
        "复杂度描述工作量随输入规模的变化。图中只比较同一规模下的模拟延迟。",
        accent=pal["primary"],
        bottom_rule=False,
        item_h=1.55,
    )

    chart = kit.add_chart(
        s3,
        6.55,
        1.5,
        6.1,
        4.9,
        [name for name, _, _ in metrics],
        {"延迟": [value for _, _, value in metrics]},
        title="单次推理延迟（毫秒）",
        alt="模拟数据。" + "，".join(f"{name} {v:.1f} 毫秒" for name, _, v in metrics),
        colors=[pal["muted"], pal["slate"], pal["primary"]],
    )
    chart.value_axis.maximum_scale = 120
    kit.add_notes(
        s3,
        "建议 40 秒。请大家比较基线和方案 B 的延迟，再讨论改变输入规模后是否还能得到相同排序。来源为本示例的模拟数据。",
    )
    save_deck(prs, out_pptx)
    return out_pptx


def main() -> int:
    ap = argparse.ArgumentParser(description="Build a 3-slide demo deck using ppt_kit.")
    ap.add_argument("-o", "--output", type=Path, required=True, help="Output .pptx path")
    ap.add_argument("--palette", choices=tuple(kit.PALETTES.keys()), default="crimson")
    args = ap.parse_args()
    out = build_demo(args.output, palette=args.palette)
    print(f"Built demo deck: {out}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
