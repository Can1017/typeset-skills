"""Tests for data change-impact scanning, smart template auto-adaptation, rendered QA, Hero KPIs, and native diagrams."""

from pathlib import Path
import sys

import pymupdf
import pytest
from PIL import Image
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))
import ppt_kit as kit
from build_slides import build
from check_pptx import audit_pptx
from inspect_pptx import render_pdf_previews
from office_check import check
from revise import revise
from sources import drafts
from story import configure


def test_data_change_impact_and_indicator_mismatch(tmp_path):
    """Reproduce the 128 -> 126 Tuesday attendance scenario and verify impact scan + delivery check."""
    src = tmp_path / "seats.md"
    src.write_text(
        "# 图书馆座位统计\n共 180 个座位，周二最紧张。\n\n"
        "| 星期 | 到场人数 |\n|---|---|\n| 周一 | 110 |\n| 周二 | 128 |\n| 周三 | 95 |",
        encoding="utf-8",
    )
    entries = drafts(src)
    configure(
        entries,
        {
            "1": {
                "chart": "column",
                "emphasize": "周二",
                "indicators": [
                    {"value": "128 人", "label": "周二到场", "detail": "总座 180"},
                    {"value": "71.1%", "label": "周二上座率"},
                    {"value": "52 个", "label": "剩余空位"},
                ],
                "primary": 1,
                "notes": "建议 40 秒。周二到场 128 人，总计 180 个座位，上座率 71.1%，剩余 52 个空位。",
            }
        },
    )
    deck = tmp_path / "seats.pptx"
    build(entries, deck, source=src, tone="vivid")
    assert not audit_pptx(deck, set())["issues"]

    prs = Presentation(deck)
    chart_id = next(s.shape_id for s in prs.slides[0].shapes if s.has_chart)

    # 1. Edit ONLY the chart (128 -> 126)
    edited = tmp_path / "seats_edited.pptx"
    summary = revise(
        deck,
        edited,
        objects={"1": [{"id": chart_id, "series": 1, "expected": [110, 128, 95], "values": [110, 126, 95]}]},
        visual=False,
    )
    impacts = summary["impact_review"]
    kinds = {h["kind"] for h in impacts}
    locs = {h["location"] for h in impacts}
    assert "direct_old_value" in kinds
    assert "derived_percentage" in kinds
    assert "derived_complement" in kinds
    assert "notes" in locs
    assert any("71.1%" in h["found"] for h in impacts)
    assert any("52" in h["found"] for h in impacts)

    # 2. Strict impact mode blocks unreviewed stale linked values
    with pytest.raises(ValueError, match="stale linked value"):
        revise(
            deck,
            tmp_path / "strict_fail.pptx",
            objects={"1": [{"id": chart_id, "series": 1, "expected": [110, 128, 95], "values": [110, 126, 95]}]},
            visual=False,
            strict_impact=True,
        )

    # 3. Independent delivery audit catches CHART_INDICATOR_MISMATCH
    audit = audit_pptx(edited, set())
    codes = {i["code"] for i in audit["issues"]}
    assert "CHART_INDICATOR_MISMATCH" in codes


def test_smart_template_auto_art_and_collision_avoidance(tmp_path):
    """Verify automatic cover+edge artwork preservation, missing-art audit, and layout overlap avoidance."""
    bg = tmp_path / "cover_bg.png"
    logo = tmp_path / "logo.png"
    Image.new("RGB", (600, 340), "#8B1E24").save(bg)
    Image.new("RGB", (120, 60), "#94070A").save(logo)

    tpl = Presentation()
    # Slide 1: cover artwork (large background photo + corner logo)
    s1 = tpl.slides.add_slide(tpl.slide_layouts[0])
    s1.shapes.add_picture(str(bg), Inches(0), Inches(0), width=tpl.slide_width, height=tpl.slide_height)
    s1.shapes.add_picture(str(logo), Inches(8.6), Inches(0.2), width=Inches(1.1))
    # Slides 2-3: recurring corner logo
    for _ in range(2):
        sc = tpl.slides.add_slide(tpl.slide_layouts[1])
        sc.shapes.add_picture(str(logo), Inches(8.6), Inches(0.2), width=Inches(1.1))
    tpl_path = tmp_path / "school_tpl.pptx"
    tpl.save(tpl_path)

    src = tmp_path / "talk.md"
    src.write_text("# 课程汇报\n副标题。\n# 实验结论\n数据表明精度显著提升。\n", encoding="utf-8")

    # Auto mode (default) preserves cover artwork on slide 1 and recurring logo on slide 2
    auto_out = tmp_path / "auto.pptx"
    build(drafts(src), auto_out, source=src, template=tpl_path)
    assert not check(auto_out)
    prs_auto = Presentation(auto_out)
    assert any(sh.name.startswith("Template art ") for sh in prs_auto.slides[0].shapes)
    assert any(sh.name.startswith("Template art ") for sh in prs_auto.slides[1].shapes)
    assert not any(
        i["code"] == "MISSING_TEMPLATE_ART"
        for i in audit_pptx(auto_out, set(), template_path=tpl_path)["issues"]
    )

    # Explicitly disabling with example="none" triggers MISSING_TEMPLATE_ART when audited against template
    plain_out = tmp_path / "plain.pptx"
    build(drafts(src), plain_out, source=src, template=tpl_path, example="none")
    codes = {i["code"] for i in audit_pptx(plain_out, set(), template_path=tpl_path)["issues"]}
    assert "MISSING_TEMPLATE_ART" in codes


def test_rendered_qa_catches_standalone_punct_split_unit_and_overlap(tmp_path):
    """Verify inspect_pptx catches standalone '？', split '10 / m', and rendered text collisions."""
    doc = pymupdf.open()
    page = doc.new_page(width=960, height=540)
    # 1. Standalone closing punctuation line
    page.insert_text((80, 120), "这是一句完整的问题吗", fontsize=18, fontname="china-ss")
    page.insert_text((80, 145), "？", fontsize=18, fontname="china-ss")
    # 2. Split number + unit across lines
    page.insert_text((80, 210), "飞行高度达到 10", fontsize=18, fontname="china-ss")
    page.insert_text((80, 234), "m 并稳定悬停", fontsize=18, fontname="china-ss")
    # 3. Real rendered text overlap between two blocks
    page.insert_text((460, 120), "主标题文字发生碰撞测试", fontsize=24, fontname="china-ss")
    page.insert_text((465, 126), "正文第一行直接盖在标题上", fontsize=18, fontname="china-ss")
    pdf_path = tmp_path / "qa_faults.pdf"
    doc.save(pdf_path)
    doc.close()

    rep = render_pdf_previews(pdf_path, tmp_path / "out", make_sheet=False)
    warn_codes = {w["code"] for w in rep["warnings"]}
    assert "CJK_LINE_PUNCT" in warn_codes
    assert "SPLIT_NUMBER_UNIT" in warn_codes
    assert "RENDERED_TEXT_OVERLAP" in warn_codes
    assert "RENDERED_TEXT_OVERLAP" in rep["pages_detail"][0]["design"]["review"]


def test_hero_kpi_and_four_native_diagrams(tmp_path):
    """Verify Hero KPI visual hierarchy and all 4 native editable PowerPoint diagram primitives."""
    src = tmp_path / "rich.md"
    src.write_text(
        "# 第四次飞行创下 266 米纪录\n主数字一眼可见。\n\n"
        "| 次序 | 航程（米） |\n|---|---|\n| 第一次 | 0 |\n| 第二次 | 4 |\n| 第三次 | 100 |\n| 第四次 | 266 |\n| 第五次 | 129 |\n"
        "# 处理流程\n四阶段端到端流水线。\n"
        "# 技术演进\n关键年份里程碑。\n"
        "# 系统分层架构\n三层解耦设计。\n"
        "# 方案多维对比\n核心指标对照。\n",
        encoding="utf-8",
    )
    entries = drafts(src)
    configure(
        entries,
        {
            "1": {
                "chart": "bar",
                "emphasize": "第四次",
                "indicator_layout": "hero",
                "primary": 1,
                "indicators": [
                    {"value": "266 米", "label": "第四次飞行航程", "detail": "占前五次总航程 53.3%"},
                    {"value": "117 秒", "label": "飞行时长"},
                    {"value": "499 米", "label": "五次累计"},
                ],
            },
            "2": {
                "diagram": {
                    "kind": "flow",
                    "nodes": [
                        {"title": "文本抽取", "detail": "解析结构与公式"},
                        {"title": "版式匹配", "detail": "几何防撞与装饰保留"},
                        {"title": "原生绘制", "detail": "可编辑图表与图形", "highlight": True},
                        {"title": "渲染验收", "detail": "像素与标点复核"},
                    ],
                }
            },
            "3": {
                "diagram": {
                    "kind": "timeline",
                    "events": [
                        {"date": "2017", "title": "SafetyNets", "detail": "首次交互式推理验证"},
                        {"date": "2021", "title": "zkCNN", "detail": "FFT 加速卷积 Sumcheck"},
                        {"date": "2024", "title": "zkLLM", "detail": "面向大模型的零知识推理"},
                        {"date": "2026", "title": "Ziv+Sumcheck", "detail": "精确浮点舍入证明", "highlight": True},
                    ],
                }
            },
            "4": {
                "diagram": {
                    "kind": "layers",
                    "layers": [
                        {"name": "表达与交互层", "items": ["Hero 指标", "原生图示", "演讲者备注"], "highlight": True},
                        {"name": "版式与编译层", "items": ["模板适配", "SVG 编译", "有界自愈"], "note": "不覆盖原稿"},
                        {"name": "验收与回归层", "items": ["OOXML 校验", "变更影响", "渲染审计"]},
                    ],
                }
            },
            "5": {
                "diagram": {
                    "kind": "compare",
                    "columns": [
                        {"title": "传统截图方案", "tag": "基线", "points": ["整页图片无法微调", "改数据需重绘", "字体易发虚"]},
                        {"title": "原生可编辑方案", "tag": "推荐", "highlight": True, "points": ["每个形状与图表可改", "修改数据自动影响扫描", "双字体锁防回退"]},
                    ],
                }
            },
        },
    )
    out = tmp_path / "rich.pptx"
    plan = build(entries, out, source=src, tone="vivid", auto_fit=True)
    assert plan[0]["indicator_layout"] == "hero"
    assert not check(out)
    audit = audit_pptx(out, set())
    assert audit["errors"] == 0, audit["issues"]

    prs = Presentation(out)
    # Hero value font size must be substantially larger than secondary values
    s0_ind1 = next(sh for sh in prs.slides[0].shapes if sh.name == "Indicator 1 value")
    s0_ind2 = next(sh for sh in prs.slides[0].shapes if sh.name == "Indicator 2 value")
    assert s0_ind1.text_frame.paragraphs[0].runs[0].font.size.pt >= s0_ind2.text_frame.paragraphs[0].runs[0].font.size.pt * 1.8
    # Native shapes exist on diagram slides
    assert any(sh.name.startswith("Diagram Flow Node") for sh in prs.slides[1].shapes)
    assert any(sh.name.startswith("Diagram Milestone") for sh in prs.slides[2].shapes)
    assert any(sh.name.startswith("Diagram Layer") for sh in prs.slides[3].shapes)
    assert any(sh.name.startswith("Diagram Compare Highlight") for sh in prs.slides[4].shapes)
