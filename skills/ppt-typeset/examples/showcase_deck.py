#!/usr/bin/env python3
# /// script
# requires-python = ">=3.10"
# dependencies = ["python-pptx>=1.0.2", "pillow", "matplotlib", "numpy"]
# ///
"""
Flagship 6-slide editorial & technical keynote showcase for ppt-typeset.
Demonstrates all 6 curated palettes, frameless KPI strips, timeline columns,
academic three-line tables, publication-grade matplotlib figures, and native
editable SVG-to-DrawingML architecture diagrams (svg2pptx.py).
All benchmark figures are synthetic illustrative engineering data.
"""

from __future__ import annotations

import argparse
import sys
import tempfile
from pathlib import Path

import numpy as np
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches

SKILL_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(SKILL_ROOT / "scripts"))

import ppt_kit as kit  # noqa: E402
import svg2pptx  # noqa: E402
from deck import save_deck  # noqa: E402


def _make_dual_benchmark_fig(out_path: Path) -> Path:
    plt, fm = kit.configure_matplotlib_cjk()
    title_fp = fm.FontProperties(family=kit.DEFAULT_SERIF, weight="bold")
    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(6.55, 4.55), gridspec_kw={"height_ratios": [1.32, 0.92]})

    batch = np.array([1, 4, 8, 16, 32, 64])
    bf16 = np.array([42, 138, 226, 312, 365, 382])
    fp8 = np.array([58, 210, 385, 620, 890, 1080])
    spec_fp8 = np.array([96, 340, 610, 960, 1290, 1450])

    ax1.plot(batch, spec_fp8, "-o", color="#94070A", lw=2.4, ms=6, label="投机解码 + FP8 KV（本文方案）", zorder=4)
    ax1.plot(batch, fp8, "-s", color="#2C4A6E", lw=2.0, ms=5.5, label="PagedAttention + FP8 KV", zorder=3)
    ax1.plot(batch, bf16, "--^", color="#94A3B8", lw=1.8, ms=5.5, label="BF16 静态批处理基线", zorder=2)
    ax1.fill_between(batch, bf16, spec_fp8, color="#FAF0F0", alpha=0.55, zorder=1)
    ax1.annotate(
        "3.8× 吞吐提升\n（批大小 64，无 OOM）",
        xy=(64, 1450),
        xytext=(34, 1210),
        fontsize=9.6,
        fontweight="bold",
        color="#94070A",
        bbox=dict(boxstyle="round,pad=0.35", facecolor="#FAF0F0", edgecolor="#94070A", lw=1.0),
        arrowprops=dict(arrowstyle="->", color="#94070A", lw=1.4),
    )
    ax1.set_xticks(batch)
    ax1.set_ylabel("输出吞吐（tok/s）", fontsize=10.2, fontweight="bold", color="#1F2937")
    ax1.set_ylim(0, 1680)
    ax1.yaxis.grid(True, linestyle="--", alpha=0.38, color="#CBD5E1")
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)
    ax1.legend(frameon=False, loc="upper left", fontsize=9.2)
    ax1.set_title("长上下文（32K）并发吞吐扩展曲线（模拟评测）", fontproperties=title_fp, fontsize=11.4, color="#1F2937", pad=7)

    # Bottom stacked horizontal latency breakdown
    engines = ["本文方案", "FP8 分页", "BF16 基线"]
    prefill = np.array([14.2, 18.6, 41.5])
    kv_xfer = np.array([3.4, 4.2, 0.0])
    decode = np.array([22.8, 36.4, 88.0])
    y = np.arange(len(engines))[::-1]
    h = 0.50
    ax2.barh(y, prefill, height=h, color="#2C4A6E", label="首字 Prefill")
    ax2.barh(y, kv_xfer, left=prefill, height=h, color="#1E6B52", label="KV 迁移")
    ax2.barh(y, decode, left=prefill + kv_xfer, height=h, color="#94070A", label="Decode 解码")
    totals = prefill + kv_xfer + decode
    for yi, tot in zip(y, totals):
        ax2.text(tot + 2.5, yi, f"{tot:.1f} ms", va="center", ha="left", fontsize=9.6, fontweight="bold", color="#1F2937")
    ax2.set_yticks(y)
    ax2.set_yticklabels(engines, fontsize=10.0, fontweight="bold", color="#1F2937")
    ax2.set_xlim(0, 155)
    ax2.set_xlabel("单请求端到端延迟拆解（ms，越低越好）", fontsize=9.5, color="#4B5563")
    ax2.xaxis.grid(True, linestyle="--", alpha=0.38, color="#CBD5E1")
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)
    ax2.legend(frameon=False, loc="upper right", ncol=3, fontsize=8.8)
    ax2.set_title("端到端时延结构对比（Batch = 16，合成基准）", fontproperties=title_fp, fontsize=11.0, color="#1F2937", pad=5)

    plt.tight_layout(h_pad=0.95)
    fig.savefig(out_path, dpi=300)
    plt.close(fig)
    return out_path


def _make_pareto_fig(out_path: Path) -> Path:
    plt, fm = kit.configure_matplotlib_cjk()
    title_fp = fm.FontProperties(family=kit.DEFAULT_SERIF, weight="bold")
    fig, ax = plt.subplots(figsize=(6.15, 4.85))
    fig.patch.set_facecolor("#FCFAF6")
    ax.set_facecolor("#FCFAF6")

    # (name, throughput, ppl_delta_pct, mem_gb, color, offset)
    pts = [
        ("BF16 基线", 382, 0.00, 68, "#78716C", (12, 16)),
        ("W8A8 平滑量化", 640, 0.42, 40, "#2C4A6E", (-62, 30)),
        ("W4A16-AWQ", 830, 1.35, 29, "#B4690E", (14, 4)),
        ("FP8-KV + 分页", 1080, 0.31, 31, "#1E6B52", (-76, 68)),
        ("投机解码 + FP8-KV", 1450, 0.34, 26, "#7B3220", (-72, 22)),
    ]
    # Shaded sweet-spot region
    ax.axvspan(1000, 1620, ymin=0.0, ymax=0.34, color="#ECF6F2", alpha=0.75, zorder=0)
    ax.text(1320, 0.06, "推荐部署区（高吞吐 · 精度损失 < 0.5%）", ha="center", va="center",
            fontsize=9.1, fontweight="bold", color="#165B45")

    # Pareto frontier line
    fx = [382, 1080, 1450]
    fy = [0.00, 0.31, 0.34]
    ax.plot(fx, fy, "--", color="#7B3220", lw=1.6, alpha=0.8, zorder=2, label="帕累托前沿")

    for name, tp, ppl, mem, col, (dx, dy) in pts:
        ax.scatter([tp], [ppl], s=mem * 5.2, color=col, edgecolors="white", linewidth=1.8, zorder=4)
        ax.annotate(
            f"{name}\n({tp} tok/s, {mem} GB)",
            xy=(tp, ppl),
            xytext=(dx, dy),
            textcoords="offset points",
            fontsize=9.2,
            fontweight="bold" if "投机" in name else "normal",
            color=col,
            arrowprops=dict(arrowstyle="-", color=col, lw=0.9, alpha=0.7),
        )

    ax.set_xlabel("32K 长上下文输出吞吐（tok/s，气泡大小表示显存占用）", fontsize=10.0, fontweight="bold", color="#292524")
    ax.set_ylabel("相对困惑度退化 ΔPPL（%，越低越好）", fontsize=10.0, fontweight="bold", color="#292524")
    ax.set_xlim(250, 1620)
    ax.set_ylim(-0.12, 1.72)
    ax.grid(True, linestyle="--", alpha=0.35, color="#D6D3D1")
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.legend(frameon=False, loc="upper left", fontsize=9.5)
    ax.set_title("吞吐、显存与精度退化的帕累托前沿（模拟数据）", fontproperties=title_fp, fontsize=11.8, color="#292524", pad=10)

    plt.tight_layout()
    fig.savefig(out_path, dpi=300, facecolor="#FCFAF6")
    plt.close(fig)
    return out_path


ARCH_SVG = """<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1120 440">
  <!-- Tier 1: Ingress & Router -->
  <rect x="20" y="140" width="175" height="150" rx="12" fill="#EEF2F6" stroke="#2C4A6E" stroke-width="2.2"/>
  <text x="107" y="185" font-size="18" font-weight="bold" text-anchor="middle" fill="#1F2937">智能路由网关</text>
  <text x="107" y="218" font-size="13.5" text-anchor="middle" fill="#4B5563">前缀哈希亲和路由</text>
  <text x="107" y="242" font-size="13.5" text-anchor="middle" fill="#4B5563">SLO 延迟分级队列</text>
  <text x="107" y="266" font-size="12.5" font-weight="bold" text-anchor="middle" fill="#2C4A6E">TTFT &lt; 20 ms</text>

  <!-- Decision diamond: Prefix Cache Hit? -->
  <line x1="195" y1="215" x2="245" y2="215" stroke="#2C4A6E" stroke-width="2.2" marker-end="url(#a)"/>
  <polygon points="315,158 380,215 315,272 250,215" fill="#FDF6E7" stroke="#B4690E" stroke-width="2.2"/>
  <text x="315" y="207" font-size="14" font-weight="bold" text-anchor="middle" fill="#B4690E">前缀缓存</text>
  <text x="315" y="229" font-size="14" font-weight="bold" text-anchor="middle" fill="#B4690E">命中？</text>

  <!-- Tier 2: Prefill Cluster (Dashed Zone) -->
  <rect x="425" y="24" width="275" height="182" rx="14" fill="#ECF6F2" fill-opacity="0.72" stroke="#165B45" stroke-width="2" stroke-dasharray="6,4"/>
  <text x="442" y="52" font-size="14.5" font-weight="bold" fill="#165B45">计算密集区 · Prefill 集群</text>
  <rect x="442" y="68" width="240" height="54" rx="8" fill="#FFFFFF" stroke="#165B45" stroke-width="1.6"/>
  <text x="562" y="92" font-size="15" font-weight="bold" text-anchor="middle" fill="#1F2937">分块预填充（Chunked Prefill）</text>
  <text x="562" y="112" font-size="12.5" text-anchor="middle" fill="#4B5563">消除长请求阻塞 · 算力利用率 &gt; 78%</text>
  <rect x="442" y="136" width="240" height="54" rx="8" fill="#FFFFFF" stroke="#165B45" stroke-width="1.6"/>
  <text x="562" y="160" font-size="15" font-weight="bold" text-anchor="middle" fill="#1F2937">FP8-E4M3 量化 KV 块生成</text>
  <text x="562" y="180" font-size="12.5" text-anchor="middle" fill="#4B5563">显存占用压缩 62% · 逐块动态缩放</text>

  <!-- Miss path (Up to Prefill) -->
  <polyline points="315,158 315,112 422,112" fill="none" stroke="#165B45" stroke-width="2.2" marker-end="url(#a)"/>
  <text x="368" y="102" font-size="12.5" font-weight="bold" text-anchor="middle" fill="#165B45">未命中 · 计算</text>

  <!-- Tier 2B: Distributed Prefix Cache Store -->
  <rect x="425" y="236" width="275" height="150" rx="14" fill="#F4F6F9" stroke="#475569" stroke-width="1.8"/>
  <text x="442" y="264" font-size="14.5" font-weight="bold" fill="#2C4A6E">分层 KV 存储层（Radix Tree）</text>
  <rect x="442" y="282" width="114" height="84" rx="8" fill="#FFFFFF" stroke="#2C4A6E" stroke-width="1.4"/>
  <text x="499" y="315" font-size="14" font-weight="bold" text-anchor="middle" fill="#1F2937">HBM 热页</text>
  <text x="499" y="340" font-size="12" text-anchor="middle" fill="#4B5563">微秒级直读</text>
  <rect x="568" y="282" width="114" height="84" rx="8" fill="#FFFFFF" stroke="#64748B" stroke-width="1.4"/>
  <text x="625" y="315" font-size="14" font-weight="bold" text-anchor="middle" fill="#1F2937">NVMe 冷池</text>
  <text x="625" y="340" font-size="12" text-anchor="middle" fill="#4B5563">异步预取换入</text>

  <!-- Hit path (Down to Cache) -->
  <polyline points="315,272 315,318 422,318" fill="none" stroke="#B4690E" stroke-width="2.2" marker-end="url(#a)"/>
  <text x="368" y="340" font-size="12.5" font-weight="bold" text-anchor="middle" fill="#B4690E">命中 · 零重算</text>

  <!-- RDMA KV Transfer Connectors -->
  <polyline points="700,115 748,115 748,175 790,175" fill="none" stroke="#94070A" stroke-width="2.4" marker-end="url(#a)"/>
  <polyline points="700,315 748,315 748,255 790,255" fill="none" stroke="#2C4A6E" stroke-width="2.2" marker-end="url(#a)"/>
  <rect x="712" y="198" width="72" height="34" rx="6" fill="#94070A"/>
  <text x="748" y="220" font-size="12" font-weight="bold" text-anchor="middle" fill="#FFFFFF">RDMA</text>

  <!-- Tier 3: Decode & Speculative Verification Pool -->
  <rect x="795" y="50" width="305" height="336" rx="14" fill="#FAF0F0" fill-opacity="0.78" stroke="#94070A" stroke-width="2.2"/>
  <text x="814" y="80" font-size="15" font-weight="bold" fill="#94070A">带宽密集区 · Decode 集群</text>
  <rect x="814" y="98" width="268" height="72" rx="8" fill="#FFFFFF" stroke="#94070A" stroke-width="1.6"/>
  <text x="948" y="126" font-size="15" font-weight="bold" text-anchor="middle" fill="#1F2937">轻量草稿模型（Draft Tree）</text>
  <text x="948" y="150" font-size="12.5" text-anchor="middle" fill="#4B5563">单步并行猜想 k = 5 候选词元</text>
  <line x1="948" y1="170" x2="948" y2="202" stroke="#94070A" stroke-width="2" marker-end="url(#a)"/>
  <rect x="814" y="206" width="268" height="76" rx="8" fill="#FFFFFF" stroke="#94070A" stroke-width="1.6"/>
  <text x="948" y="236" font-size="15" font-weight="bold" text-anchor="middle" fill="#1F2937">目标模型单次前向无损核验</text>
  <text x="948" y="260" font-size="12.5" text-anchor="middle" fill="#4B5563">拒绝采样保持严格分布等价</text>
  <rect x="814" y="302" width="268" height="64" rx="8" fill="#165B45"/>
  <text x="948" y="329" font-size="15" font-weight="bold" text-anchor="middle" fill="#FFFFFF">流式输出词元 · 平均接受 3.4 tok/步</text>
  <text x="948" y="352" font-size="12" text-anchor="middle" fill="#ECF6F2">TPOT 降至 11.4 ms · 精度零漂移</text>

  <!-- Bottom Legend Note -->
  <text x="560" y="420" font-size="13.5" text-anchor="middle" fill="#6B7280">本页全套架构框、菱形决策节点、分层虚线域与折线箭头均由 svg2pptx.py 编译为原生可编辑 PowerPoint 形状</text>
</svg>"""


def build_showcase(out_pptx: Path) -> Path:
    prs = Presentation()
    prs.slide_width = Inches(13.333333)
    prs.slide_height = Inches(7.5)
    kit.set_theme_fonts(prs)
    blank = prs.slide_layouts[6]

    with tempfile.TemporaryDirectory() as td:
        td_p = Path(td)
        fig_bench = _make_dual_benchmark_fig(td_p / "bench.png")
        fig_pareto = _make_pareto_fig(td_p / "pareto.png")

        # ------------------------------------------------------------------
        # Slide 1: Layered Editorial Dark Cover (deep_navy)
        # ------------------------------------------------------------------
        pal1 = kit.get_palette("deep_navy")
        s1 = prs.slides.add_slide(blank)
        kit.add_cover_editorial(
            s1,
            "系统架构技术专题报告 · 示例样张",
            "面向长上下文大模型的\n推理引擎量化与分层调度优化",
            "从 FP8 KV-Cache 压缩、分离式预填充到无损投机解码",
            "汇报团队：系统架构与编译优化组　　日　期：2026 年 12 月\n"
            "适用场景：32K–128K 长上下文高并发在线推理服务（全稿为合成评测示例）",
            palette=pal1,
        )
        # Right architectural highlight badges on the dark navy band
        for idx, (num, tag) in enumerate([("3.8×", "32K 输出吞吐"), ("-62%", "KV 显存占用"), ("14.2 ms", "首字延迟 TTFT")]):
            by = 1.90 + idx * 1.48
            kit.add_textbox(s1, 10.12, by, 2.75, 0.56, num, size_pt=30, color=pal1["white"], bold=True, font_mode="num")
            kit.add_textbox(s1, 10.12, by + 0.56, 2.75, 0.34, tag, size_pt=12.5, color=pal1["primary_soft"], font_mode="sans")
            if idx < 2:
                kit.add_rule(s1, 10.12, by + 1.12, 1.85, h=0.015, color=RGBColor(0x2E, 0x5A, 0x7E))
        kit.add_notes(s1, "建议 15 秒。介绍长上下文推理面临的显存带宽墙问题，以及本报告的三条优化路线。")

        # ------------------------------------------------------------------
        # Slide 2: KPI Strip + Dual-Panel Matplotlib Chart + 01/02/03 (crimson)
        # ------------------------------------------------------------------
        pal2 = kit.get_palette("crimson")
        s2 = prs.slides.add_slide(blank)
        kit.add_chrome(
            s2,
            "01 · 核心实测结论",
            "分离式调度叠加 FP8 投机解码，32K 吞吐提升 3.8 倍",
            "02 / 06",
            footer_ref="来源：ppt-typeset 合成基准示例（Batch 1–64，上下文长度 32K，模拟数据）",
            primary=pal2["primary"],
        )
        kit.add_kpi_strip(
            s2,
            0.65,
            1.28,
            12.05,
            [
                ("3.8×", "32K 并发输出吞吐提升（vs BF16 基线）", pal2["primary"]),
                ("-62%", "FP8-E4M3 动态缩放降低 KV 显存", pal2["slate"]),
                ("14.2 ms", "分块预填充消除长请求队头阻塞", pal2["jade"]),
                ("99.4%", "投机核验保持目标模型精度等价", pal2["dark"]),
            ],
            palette=pal2,
        )
        kit.add_image_fit(s2, fig_bench, 0.56, 2.28, 6.62, 4.62)
        kit.add_editorial_item(
            s2,
            7.42,
            2.38,
            5.28,
            "01",
            "打破显存容量与带宽双重上限",
            "32K 上下文下 BF16 基线在 Batch=32 即逼近显存墙；FP8-E4M3 配合分页块管理将可并发批大小扩至 64 以上",
            accent=pal2["primary"],
            bottom_rule=True,
            item_h=1.42,
        )
        kit.add_editorial_item(
            s2,
            7.42,
            3.92,
            5.28,
            "02",
            "分离计算密集与带宽密集阶段",
            "Prefill 与 Decode 解耦部署，跨节点仅增 3.4 ms 传输，彻底消除长输入队头阻塞",
            accent=pal2["slate"],
            bottom_rule=True,
            item_h=1.42,
        )
        kit.add_editorial_item(
            s2,
            7.42,
            5.46,
            5.28,
            "03",
            "拒绝采样确保分布严格一致",
            "草稿模型每步提出 5 个候选词元，目标模型单次前向核验；平均每步接受 3.4 词元，无损加速解码",
            accent=pal2["jade"],
            bottom_rule=False,
            item_h=1.38,
        )
        kit.add_notes(s2, "建议 50 秒。先扫顶部 4 项关键指标，再结合左侧双联图解释吞吐扩展与延迟拆解。")

        # ------------------------------------------------------------------
        # Slide 3: 3-Column Technical Evolution Timeline + Callout (swiss_slate)
        # ------------------------------------------------------------------
        pal3 = kit.get_palette("swiss_slate")
        s3 = prs.slides.add_slide(blank)
        kit.add_chrome(
            s3,
            "02 · 技术演进脉络",
            "从静态批处理到分离式投机引擎：三代推理架构演进",
            "03 / 06",
            footer_ref="参考：连续批处理（OSDI 2022）· PagedAttention（SOSP 2023）· 分离式调度（OSDI 2024）",
            primary=pal3["primary"],
        )
        kit.add_timeline_columns(
            s3,
            0.65,
            1.40,
            12.05,
            [
                (
                    "2022",
                    "静态与连续批处理",
                    "第一代 · 解决请求级空闲填充",
                    "突破：迭代级动态插入新请求",
                    "按词元步粒度动态拼批，消除整批等待最长序列造成的 GPU 空转浪费",
                    "痛点：KV 仍按最大长度预留，显存碎片超 60%",
                ),
                (
                    "2024",
                    "分页注意力与低比特",
                    "第二代 · 解决显存碎片与容量墙",
                    "突破：虚拟分页块 + FP8/INT4 量化",
                    "借鉴操作系统页表非连续管理 KV 块，并引入逐通道/逐块量化降低访存字节",
                    "痛点：Prefill 与 Decode 混部仍互相争抢算力",
                ),
                (
                    "2026",
                    "分离式架构 + 投机核验",
                    "第三代 · 算力与带宽协同最优",
                    "突破：PD 解耦 + 树状无损投机解码",
                    "独立扩缩预填充与解码池，结合前缀树缓存与多步并行核验拉满硬件算术强度",
                    "实测：32K 长文吞吐 3.8×，TTFT 稳态 < 15 ms",
                ),
            ],
            palette=pal3,
        )
        kit.add_callout_strip(
            s3,
            0.65,
            5.86,
            12.05,
            "架构演化本质",
            "推理瓶颈已从单纯的 FLOPs 转向 HBM 显存带宽与跨阶段干扰；只有同时压缩 KV 体积、解耦计算阶段并提升单步输出词元数，才能在长上下文下兼顾成本与体验",
            palette=pal3,
        )
        kit.add_notes(s3, "建议 45 秒。按 2022、2024、2026 三个节点交代推理架构演进，最后落到核心带宽取舍。")

        # ------------------------------------------------------------------
        # Slide 4: Complex Native Architecture Diagram via svg2pptx (forest_jade)
        # ------------------------------------------------------------------
        pal4 = kit.get_palette("forest_jade")
        s4 = prs.slides.add_slide(blank)
        kit.add_chrome(
            s4,
            "03 · 系统架构图解",
            "分离式预填充与投机核验流水线（SVG 原生编译）",
            "04 / 06",
            footer_ref="架构说明：本页所有方框、菱形决策节点与折线箭头均由 svg2pptx.py 生成，可在 PowerPoint 中直接拖拽编辑",
            primary=pal4["primary"],
        )
        kit.add_textbox(
            s4,
            0.65,
            1.28,
            12.05,
            0.46,
            "前缀命中直接复用分层 Radix 缓存跳过重算；未命中经分块预填充生成 FP8 KV，再经 RDMA 推送至解码池做多步并行核验",
            size_pt=13.5,
            color=pal4["dark"],
            font_mode="sans",
        )
        svg2pptx.add_svg_diagram(s4, ARCH_SVG, 0.52, 1.82, 12.28, 5.05)
        kit.add_notes(s4, "建议 55 秒。顺着从左到右的数据流讲清前缀缓存分流、Prefill/Decode 解耦与 RDMA 迁移链路。")

        # ------------------------------------------------------------------
        # Slide 5: Warm Paper Academic 3-Line Table + Pareto Plot (warm_paper)
        # ------------------------------------------------------------------
        pal5 = kit.get_palette("warm_paper")
        s5 = prs.slides.add_slide(blank)
        # Soft warm paper canvas background
        kit.add_rule(s5, 0, 0, 13.333333, h=7.5, color=pal5["canvas"])
        kit.add_chrome(
            s5,
            "04 · 量化与调度对比",
            "FP8-KV 叠加投机解码处于吞吐与精度的帕累托前沿",
            "05 / 06",
            footer_ref="数据口径：70B 级模型 32K 上下文合成对照评测；ΔPPL 以 BF16 为 0% 基线",
            primary=pal5["primary"],
        )
        kit.add_textbox(
            s5,
            0.65,
            1.34,
            5.75,
            0.34,
            "五种代表性优化方案的综合指标对照（学术三线表）",
            size_pt=13.2,
            color=pal5["dark"],
            bold=True,
        )
        kit.add_three_line_table(
            s5,
            0.65,
            1.78,
            5.85,
            2.70,
            rows=[
                ["优化方案", "吞吐 (tok/s)", "显存 (GB)", "ΔPPL"],
                ["BF16 静态批基线", "382", "68", "0.00%"],
                ["W8A8 SmoothQuant", "640", "40", "+0.42%"],
                ["W4A16-AWQ", "830", "29", "+1.35%"],
                ["FP8-KV + Paged", "1,080", "31", "+0.31%"],
                ["投机解码 + FP8-KV", "1,450", "26", "+0.34%"],
            ],
            col_widths=[2.35, 1.25, 1.15, 1.10],
            highlight_rows=[5],
            center_cols=[1, 2, 3],
            font_size=11.4,
            accent=pal5["primary"],
            accent_soft=pal5["primary_soft"],
        )
        kit.add_editorial_item(
            s5,
            0.65,
            4.72,
            5.85,
            "01",
            "为何不优先选 4-bit 权重量化",
            "W4A16 虽压低静态权重显存，但在 32K 长上下文下精度退化达 +1.35%，且主要瓶颈已转为动态 KV-Cache",
            accent=pal5["slate"],
            bottom_rule=True,
            item_h=1.02,
            head_size=13.2,
            body_size=11.4,
        )
        kit.add_editorial_item(
            s5,
            0.65,
            5.82,
            5.85,
            "02",
            "组合方案的工程甜点",
            "FP8-KV 精度损失仅 0.35%，叠加投机核验吞吐再提 34%、显存降 5 GB",
            accent=pal5["primary"],
            bottom_rule=False,
            item_h=1.02,
            head_size=13.2,
            body_size=11.4,
        )
        kit.add_image_fit(s5, fig_pareto, 6.62, 1.32, 6.12, 5.48)
        kit.add_notes(s5, "建议 50 秒。对比左侧三线表与右侧帕累托图，说明长上下文下压缩 KV 比激进压缩权重更划算。")

        # ------------------------------------------------------------------
        # Slide 6: High-Contrast Dark Editorial Closing (charcoal_amber)
        # ------------------------------------------------------------------
        pal6 = kit.get_palette("charcoal_amber")
        s6 = prs.slides.add_slide(blank)
        kit.add_rule(s6, 0, 0, 13.333333, h=7.5, color=pal6["primary"])
        kit.add_rule(s6, 0, 0, 13.333333, h=0.07, color=RGBColor(0xD9, 0x77, 0x06))
        kit.add_textbox(
            s6,
            0.78,
            0.46,
            8.0,
            0.34,
            "05 · 工程落地建议与适用边界",
            size_pt=13.5,
            color=RGBColor(0xFB, 0xBF, 0x24),
            bold=True,
            font_mode="serif",
        )
        kit.add_textbox(
            s6,
            0.78,
            0.86,
            11.8,
            0.72,
            "按上下文长度与延迟 SLO 分层启用优化，避免无差别量化",
            size_pt=27,
            color=pal6["white"],
            bold=True,
            font_mode="serif",
        )
        kit.add_rule(s6, 0.78, 1.72, 11.78, h=0.015, color=RGBColor(0x3F, 0x3F, 0x46))

        tiers = [
            (
                "场景 A · < 8K 短对话",
                "单池连续批处理 + 前缀缓存",
                "通信收益小于 RDMA 切换成本，保持同卡部署即可满足 < 10 ms 首字延迟",
                "优先项：PagedAttention + Radix Cache",
            ),
            (
                "场景 B · 8K–64K 在线 RAG",
                "PD 分离 + FP8-KV + 投机解码",
                "高前缀复用率叠加长上下文带宽压力，全套组合可获 3.2×–3.8× 性价比收益",
                "优先项：本文完整架构方案",
            ),
            (
                "场景 C · > 64K 离线批处理",
                "FP8-KV + NVMe 异步换入",
                "对 TTFT 不敏感，优先最大化单卡批容量与冷热分级显存复用，降低单位 token 成本",
                "优先项：分层 KV 卸载 + 大批吞吐",
            ),
        ]
        tw, tg = 3.65, 0.41
        for idx, (head, sub, desc, act) in enumerate(tiers):
            tx = 0.78 + idx * (tw + tg)
            kit.add_rule(s6, tx, 2.15, tw, h=0.036, color=RGBColor(0xF5, 0x9E, 0x0B) if idx == 1 else RGBColor(0x52, 0x52, 0x5B))
            kit.add_textbox(s6, tx, 2.34, tw, 0.36, head, size_pt=14, color=RGBColor(0xFB, 0xBF, 0x24), bold=True)
            kit.add_textbox(s6, tx, 2.74, tw, 0.40, sub, size_pt=17, color=pal6["white"], bold=True)
            kit.add_textbox(s6, tx, 3.26, tw, 1.35, desc, size_pt=12.4, color=RGBColor(0xD4, 0xD4, 0xD8), line_spacing=1.38)
            kit.add_rule(s6, tx, 4.74, 1.35, h=0.014, color=RGBColor(0x52, 0x52, 0x5B))
            kit.add_textbox(s6, tx, 4.90, tw, 0.42, act, size_pt=11.8, color=RGBColor(0xFE, 0xF3, 0xC7), bold=True)

        kit.add_rule(s6, 0.78, 5.78, 11.78, h=0.014, color=RGBColor(0x3F, 0x3F, 0x46))
        kit.add_textbox(
            s6,
            0.78,
            5.96,
            11.78,
            0.72,
            "边界说明：投机解码加速比强依赖草稿模型与目标领域的词元分布匹配度；在强随机采样（T > 1.0）或极短输出场景下应自动旁路回退至常规解码",
            size_pt=12.2,
            color=RGBColor(0xA1, 0xA1, 0xAA),
            line_spacing=1.36,
        )
        kit.add_textbox(
            s6,
            0.78,
            6.94,
            9.5,
            0.28,
            "示例脚本：skills/ppt-typeset/examples/showcase_deck.py（全稿原生可编辑）",
            size_pt=9.8,
            color=RGBColor(0x71, 0x71, 0x7A),
        )
        kit.add_textbox(
            s6,
            11.2,
            6.94,
            1.36,
            0.28,
            "06 / 06",
            size_pt=10,
            color=RGBColor(0xFB, 0xBF, 0x24),
            bold=True,
            font_mode="num",
            align=PP_ALIGN.RIGHT,
        )
        kit.add_notes(s6, "建议 40 秒。给出按上下文长度分层的工程落地矩阵，并明确投机解码的适用边界与自动旁路策略。")

        save_deck(prs, out_pptx)
    return out_pptx


def main() -> int:
    ap = argparse.ArgumentParser(description="Build the 6-slide flagship showcase deck for ppt-typeset.")
    ap.add_argument("-o", "--output", type=Path, required=True, help="Output .pptx path")
    args = ap.parse_args()
    out = build_showcase(args.output)
    print(f"Built flagship showcase deck: {out}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
