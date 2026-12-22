#!/usr/bin/env python3
# /// script
# requires-python = ">=3.10"
# dependencies = ["python-pptx>=1.0", "matplotlib>=3.8", "pillow"]
# ///
"""Minimal 3-slide runnable academic presentation demo for ppt-typeset."""

from __future__ import annotations

import argparse
import sys
from pathlib import Path
from pptx import Presentation
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches

SKILL_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(SKILL_ROOT / "scripts"))

import ppt_kit as kit  # noqa: E402


def build_demo_chart(out_png: Path) -> Path:
    plt, fm = kit.configure_matplotlib_cjk()
    fig, ax = plt.subplots(figsize=(5.8, 3.8))
    labels = ["基线方案", "优化方案 A", "优化方案 B"]
    vals = [100.0, 42.5, 18.2]
    cols = ["#9CA3AF", "#2C4A6E", "#94070A"]
    bars = ax.bar(labels, vals, width=0.48, color=cols, zorder=3)
    for b, v in zip(bars, vals):
        ax.text(b.get_x() + b.get_width() / 2, v + 2.5, f"{v:.1f} ms",
                ha="center", va="bottom", fontsize=10.5, fontweight="bold", color="#1F2937")
    ax.set_ylabel("单次推理延迟 (ms)", fontsize=10.5, fontweight="bold", color="#1F2937")
    ax.set_ylim(0, 118)
    ax.yaxis.grid(True, linestyle="--", alpha=0.4, color="#CBD5E1", zorder=0)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.set_title("端到端延迟对比示例（300 DPI）",
                 fontproperties=fm.FontProperties(family=kit.DEFAULT_SERIF, weight="bold"),
                 fontsize=12, color="#1F2937", pad=10)
    out_png.parent.mkdir(parents=True, exist_ok=True)
    plt.tight_layout()
    fig.savefig(out_png, dpi=300)
    plt.close(fig)
    return out_png


def build_demo(out_pptx: Path) -> Path:
    pal = kit.PALETTE_DEFAULT
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    # Slide 1: Minimal dark crimson cover
    s1 = prs.slides.add_slide(blank)
    kit.add_rule(s1, 0, 0, 13.333, h=7.5, color=pal["primary"])
    kit.add_textbox(s1, 0.85, 1.85, 9.0, 0.42, "学术课程汇报示例", size_pt=16,
                    color=pal["primary_soft"], bold=True, font_mode="serif")
    kit.add_textbox(s1, 0.85, 2.45, 10.5, 1.45, "面向中文学术汇报的\n可编辑 PPT 排版示例",
                    size_pt=38, color=pal["white"], bold=True, font_mode="serif", line_spacing=1.2)
    kit.add_rule(s1, 0.85, 4.35, 2.4, h=0.035, color=pal["primary_soft"])
    kit.add_textbox(s1, 0.85, 4.68, 8.5, 0.90, "汇报人：示例作者　　日期：2026 年 12 月",
                    size_pt=15, color=pal["white"], font_mode="sans")
    kit.add_notes(s1, "封面页备注：用 15 秒介绍汇报主题与整体结构。")

    # Slide 2: Open editorial two-column overview (no left-stripe cards)
    s2 = prs.slides.add_slide(blank)
    kit.add_chrome(s2, "01 · 汇报脉络", "开放式双栏排版示例", "02 / 03")
    kit.add_rule(s2, 0.65, 1.55, 5.70, h=0.04, color=pal["primary"])
    kit.add_textbox(s2, 0.65, 1.72, 5.70, 0.40, "设计原则", size_pt=18, color=pal["dark"], bold=True)
    kit.add_editorial_item(s2, 0.65, 2.35, 5.70, "01", "双字段字体一致",
                           "中文与混排段落同步写入 a:latin 与 a:ea，避免在 PowerPoint 中回退为西文字体。",
                           accent=pal["primary"], bottom_rule=True, item_h=1.45)
    kit.add_editorial_item(s2, 0.65, 3.98, 5.70, "02", "去框化高留白",
                           "用细分隔线、三线表与开放编号组织层次，摆脱左竖线灰卡片的模板感。",
                           accent=pal["slate"], bottom_rule=False, item_h=1.45)

    kit.add_rule(s2, 6.66, 1.55, 0.014, h=4.95, color=pal["rule"])
    kit.add_rule(s2, 7.00, 1.55, 5.70, h=0.04, color=pal["slate"])
    kit.add_textbox(s2, 7.00, 1.72, 5.70, 0.40, "验证闭环", size_pt=18, color=pal["slate"], bold=True)
    kit.add_editorial_item(s2, 7.00, 2.35, 5.70, "03", "静态 XML 体检",
                           "自动检测字体回退、未格式化的下标公式（如 C_{ij} 与 2^{-85}）以及演讲者备注。",
                           accent=pal["jade"], bottom_rule=True, item_h=1.45)
    kit.add_editorial_item(s2, 7.00, 3.98, 5.70, "04", "视觉渲染复核",
                           "调用本机 PowerPoint 或 LibreOffice 导出 PDF 并拼图检查，杜绝重叠与孤行。",
                           accent=pal["primary"], bottom_rule=False, item_h=1.45)
    kit.add_notes(s2, "目录与原则页备注：说明本模板强调低字密、双字段字体绑定与可视化验收。")

    # Slide 3: Academic three-line table + unified CJK chart
    s3 = prs.slides.add_slide(blank)
    kit.add_chrome(s3, "02 · 实测示例", "学术三线表与定制图表配合", "03 / 03",
                   footer_ref="来源：ppt-typeset 内置演示数据（demo_deck.py）")
    kit.add_three_line_table(
        s3, 0.65, 1.55, 5.55, 2.15,
        rows=[
            ["方案", "复杂度", "实测延迟"],
            ["基线方案", "O(n^{2})", "100.0 ms"],
            ["优化方案 A", "O(n log n)", "42.5 ms"],
            ["优化方案 B", "O(n)", "18.2 ms"],
        ],
        col_widths=[1.95, 1.85, 1.75],
        highlight_rows=[3],
        center_cols=[1, 2],
    )
    kit.add_editorial_item(s3, 0.65, 4.10, 5.55, "01", "三线表与图表互补",
                           "表格只保留核心指标与复杂度量级，具体趋势交由右侧高分辨率柱状图呈现。",
                           accent=pal["primary"], bottom_rule=False, item_h=1.55)

    chart_png = out_pptx.parent / "_demo_chart.png"
    build_demo_chart(chart_png)
    kit.add_image_fit(s3, chart_png, 6.45, 1.45, 6.25, 5.20)
    kit.add_notes(s3, "实验对比页备注：左侧三线表总结复杂度，右侧柱状图直观展示延迟下降幅度。")

    out_pptx.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out_pptx))
    return out_pptx


def main() -> int:
    ap = argparse.ArgumentParser(description="Build a 3-slide demo deck using ppt_kit.")
    ap.add_argument("-o", "--output", type=Path, required=True, help="Output .pptx path")
    args = ap.parse_args()
    out = build_demo(args.output)
    print(f"Built demo deck: {out}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
