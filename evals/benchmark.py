#!/usr/bin/env python3
# /// script
# requires-python = ">=3.10"
# dependencies = ["python-pptx>=1.0.2","python-docx>=1.2","typst","pymupdf","pillow","defusedxml","pypandoc-binary"]
# ///
"""Deterministic cross-skill comparisons. Run each checkout in a fresh interpreter."""

from __future__ import annotations

import argparse
import json
import os
import subprocess
import sys
from hashlib import sha256
from pathlib import Path
from zipfile import ZipFile

from docx import Document
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.util import Inches

ROOT = Path(__file__).resolve().parents[1]
EX = ROOT / "skills/doc-typeset/examples"
SUITE = 4
EXTENDED = {
    "slides/impact-scan","slides/indicator-mismatch","slides/template-auto-art",
    "slides/rendered-qa-gaps","slides/hero-and-diagrams","word/unit-binding-and-audit","word/template-balance",
}


def measure(repo, folder, external):
    d = repo / "skills/doc-typeset"
    p = repo / "skills/ppt-typeset"
    sys.path[:0] = [str(d / "scripts"), str(p / "scripts")]
    from build_slides import build
    from check_pptx import audit_pptx
    from content_check import snapshot
    from inspect_style import inspect_slides
    from office_check import check
    from review_writing import review
    from sources import drafts

    scores = {}

    def put(name, data):
        path = folder / name
        path.write_text(data, encoding="utf8")
        return path

    def run(log, *args):
        result = subprocess.run(
            [sys.executable, *args], check=False, capture_output=True, text=True, timeout=90, cwd=folder
        )
        put(log, result.stdout + result.stderr)
        return result.returncode

    def validate(path):
        scores["package/" + path.name] = not check(path)
        if external:
            validator = external / "skills" / path.suffix[1:] / "scripts/office/validate.py"
            scores["external/" + path.name] = run(path.name + ".log", validator, path) == 0

    for name in ("research", "lesson", "practice_exam", "decision_memo", "tech_proposal"):
        opts = ["--crossrefs", "--bibliography", EX / "sample.bib"] if name == "research" else []
        dest = folder / (name + ".docx")
        if run(
            name + ".build.log",
            d / "scripts/build_doc.py",
            EX / (name + ".md"),
            "--format",
            "docx",
            *opts,
            "-o",
            dest,
        ):
            raise ValueError(f"{name} build failed, see {folder}")
        validate(dest)

    for name, old, new, code in (
        ("units", "测得 12 米。", "测得 12 厘米。", "numbers-changed"),
        ("groups", "甲组 12 人，乙组 18 人。", "乙组 12 人，甲组 18 人。", "attribution-changed"),
        ("negation", "尚未通过验收。", "通过验收。", "qualifiers-changed"),
        ("plain-negative", "该项未通过验收。", "该项通过验收。", "qualifiers-changed"),
        ("number", "总数为 12 人。", "总数为 13 人。", "numbers-changed"),
        ("spacing", "总数为 12 人。", "总数为12人。", None),
        ("unchanged", "甲组 12 人，乙组 18 人。", "甲组 12 人，乙组 18 人。", None),
    ):
        rep = review(put(name + "-new.md", new), against=put(name + "-old.md", old))
        codes = [i["code"] for i in rep["issues"]]
        scores["review/" + name] = code in codes if code else not codes

    put("source.txt", "记录到 12 人。")
    brief = put(
        "brief.json", json.dumps({"evidence": [dict(source="source.txt", claim="12 人", quote="12 人")]})
    )
    for n in (12, 112):
        rep = review(put(f"claim{n}.md", f"实到 {n} 人。"), brief=brief)
        scores[f"review/claim{n}"] = bool(rep["issues"]) == (n != 12) and rep["excerpts_found"] == int(
            n == 12
        )
    doc = Document()
    tbl = doc.add_table(2, 3)
    for cell, value in zip(tbl.rows[0].cells, ["楼层", "空座", "占用"]):
        cell.text = value
    tbl.cell(1, 1).text = "12"
    doc.save(folder / "original.docx")
    tbl.cell(1, 1).text = ""
    tbl.cell(1, 2).text = "12"
    doc.save(folder / "moved.docx")
    scores["review/table-position"] = snapshot(folder / "original.docx") != snapshot(
        folder / "moved.docx"
    )

    original = folder / "demo.pptx"
    if run("demo.log", p / "examples/demo_deck.py", "-o", original):
        raise ValueError("Demo failed")
    validate(original)
    for case, code in [
        ("demo", None),
        ("missing-workbook", "INVALID_PACKAGE"),
        ("wrong-chart", "CHART_TABLE_MISMATCH"),
        ("off-page", "OUT_OF_BOUNDS"),
    ]:
        deck = folder / (case + ".pptx")
        if case == "missing-workbook":
            with ZipFile(original) as z, ZipFile(deck, "w") as target:
                for part in z.namelist():
                    if not part.endswith(".xlsx"):
                        target.writestr(part, z.read(part))
        elif case == "wrong-chart":
            prs = Presentation(original)
            chart = next(s.chart for s in prs.slides[2].shapes if s.has_chart)
            data = CategoryChartData()
            data.categories = ["基线方案", "优化方案 A", "优化方案 B"]
            data.add_series("延迟", [100.0, 42.5, 81.2])
            chart.replace_data(data)
            prs.save(deck)
            scores["slides/readback"] = "81.2" in json.dumps(inspect_slides(deck))
        elif case == "off-page":
            prs = Presentation(original)
            prs.slides[1].shapes[-1].left = Inches(16)
            prs.save(deck)
        report = audit_pptx(deck, {"Georgia", "Calibri"})
        codes = [i["code"] for i in report["issues"]]
        scores["slides/" + case] = code in codes if code else not codes

    src = put(
        "scope.md",
        "## 观察结果\n试点在周二进行。平均用时 8 分钟。此前为 10 分钟。仅观察 2 次，不能推广到其他时段。",
    )
    for name, path in [("scope", src), ("transfer", EX / "research.md")]:
        out = folder / (name + ".pptx")
        build(drafts(path), out, source=path)
        validate(out)
        text = "".join(
            obj.text for page in Presentation(out).slides for obj in page.shapes if obj.has_text_frame
        )
        if name == "scope":
            scores["slides/limits"] = "仅观察 2 次" in text and "不能推广" in text
        else:
            scores["slides/references"] = (
                "式（1）" in text and "表 1" in text and "{{" not in text and "[!NOTE]" not in text
            )
            with ZipFile(out) as z:
                scores["slides/math"] = any(
                    b"<m:oMath" in z.read(n) for n in z.namelist() if n.startswith("ppt/slides/slide")
                )
    # Keep fixtures identical across versions, including checkers with no new CLI flags.
    from PIL import Image

    for color in ("blue", "green"):
        Image.new("RGB", (240, 180), color).save(folder / (color + ".png"))
    pair = put("pair.md", "# 影像判读\n比较同一地标。\n![早](blue.png)\n![晚](green.png)")
    images = drafts(pair)
    comparison = folder / "pair.pptx"
    build(images, comparison, source=pair)
    slides = Presentation(comparison).slides
    scores["slides/image-pair"] = (
        len(slides) == 1 and sum(bool(s._element.xpath(".//a:blip")) for s in slides[0].shapes) == 2
    )
    long = put("long.md", "# 观察\n![现场](blue.png)\n" + "仅适用于本次观察。" * 36)
    parts = drafts(long, "reading")
    scores["slides/no-implicit-repeat"] = len(parts) > 1 and sum("figure" in e for e in parts) == 1
    report = Presentation()
    for _ in range(3):
        slide = report.slides.add_slide(report.slide_layouts[6])
        pic = slide.shapes.add_picture(str(folder / "blue.png"), Inches(1), Inches(2), width=Inches(1))
        pic._element.xpath(".//p:cNvPr")[0].set("descr", "图像证据")
    repeated = folder / "repeated.pptx"
    report.save(repeated)
    problems = {i["code"] for i in audit_pptx(repeated, set(), require_notes=False)["issues"]}
    for code in ("SMALL_FIGURE", "REPEATED_FIGURE"):
        scores["slides/" + code] = code in problems
    zero = Document()
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    sp = OxmlElement("w:spacing")
    sp.set(qn("w:line"), "0")
    sp.set(qn("w:lineRule"), "atLeast")
    zero.add_paragraph(
        "仅为测试提供一段正文，用于验证零行距不会阻碍下一次构建。"
    )._p.get_or_add_pPr().append(sp)
    zero.save(folder / "zero.docx")
    scores["word/zero-spacing"] = not run(
        "zero.log",
        d / "scripts/build_doc.py",
        EX / "lesson.md",
        "--format",
        "docx",
        "--template",
        folder / "zero.docx",
        "-o",
        folder / "zero-out.docx",
    )

    # Old baselines have no --example none or diagram/impact API. Do not
    # report an unsupported check as a pass or hide a failure on a current build.
    import inspect
    if "auto_fit" not in inspect.signature(build).parameters:
        return scores
    # Suite 3 additions: data impact scan, indicator mismatch, auto template art, rendered QA, hero/diagrams, unit binding, template balance
    import pymupdf
    from inspect_pptx import render_pdf_previews
    from pdf_audit import audit as audit_pdf
    from revise import revise as revise_pptx
    from story import configure as configure_slides

    # 1. Data change-impact scan & indicator-chart mismatch
    seats_md = put(
        "seats.md",
        "# 座位统计\n共 180 个座位。\n\n| 日期 | 人数 |\n|---|---|\n| 周一 | 110 |\n| 周二 | 128 |\n",
    )
    s_entries = drafts(seats_md)
    configure_slides(
        s_entries,
        {
            "1": {
                "chart": "column",
                "emphasize": "周二",
                "indicators": [
                    {"value": "128 人", "label": "周二到场", "detail": "总座 180"},
                    {"value": "71.1%", "label": "上座率"},
                    {"value": "52 个", "label": "空位"},
                ],
                "notes": "建议 30 秒。周二 128 人，占比 71.1%，空位 52 个。",
            }
        },
    )
    seats_pptx = folder / "seats.pptx"
    build(s_entries, seats_pptx, source=seats_md, tone="vivid")
    cid = next(sh.shape_id for sh in Presentation(seats_pptx).slides[0].shapes if sh.has_chart)
    seats_edited = folder / "seats_edited.pptx"
    rev_sum = revise_pptx(
        seats_pptx,
        seats_edited,
        objects={"1": [{"id": cid, "series": 1, "expected": [110, 128], "values": [110, 126]}]},
        visual=False,
    )
    imp_kinds = {h["kind"] for h in rev_sum.get("impact_review", [])}
    scores["slides/impact-scan"] = {
        "direct_old_value",
        "derived_percentage",
        "derived_complement",
    } <= imp_kinds and any(h["location"] == "notes" for h in rev_sum.get("impact_review", []))
    scores["slides/indicator-mismatch"] = "CHART_INDICATOR_MISMATCH" in {
        i["code"] for i in audit_pptx(seats_edited, set())["issues"]
    }

    # 2. Smart template auto-art preservation & missing-art audit
    tpl_prs = Presentation()
    s1 = tpl_prs.slides.add_slide(tpl_prs.slide_layouts[0])
    s1.shapes.add_picture(str(folder / "blue.png"), 0, 0, width=tpl_prs.slide_width, height=tpl_prs.slide_height)
    for _ in range(2):
        sc = tpl_prs.slides.add_slide(tpl_prs.slide_layouts[1])
        sc.shapes.add_picture(str(folder / "green.png"), Inches(8.5), Inches(0.15), width=Inches(1.0))
    tpl_file = folder / "branded_tpl.pptx"
    tpl_prs.save(tpl_file)
    brief_md = put("branded.md", "# 汇报题目\n副标题。\n# 核心结论\n结论摘要。\n")
    auto_branded = folder / "auto_branded.pptx"
    build(drafts(brief_md), auto_branded, source=brief_md, template=tpl_file)
    none_branded = folder / "none_branded.pptx"
    build(drafts(brief_md), none_branded, source=brief_md, template=tpl_file, example="none")
    scores["slides/template-auto-art"] = (
        not check(auto_branded)
        and any(sh.name.startswith("Template art ") for sh in Presentation(auto_branded).slides[1].shapes)
        and any(sh.name.startswith("Template art ") for sh in Presentation(auto_branded).slides[0].shapes)
        and "MISSING_TEMPLATE_ART"
        in {i["code"] for i in audit_pptx(none_branded, set(), template_path=tpl_file)["issues"]}
    )

    # 3. Rendered QA catches standalone '？', split '10 / m', and text overlap
    qa_doc = pymupdf.open()
    qpage = qa_doc.new_page(width=960, height=540)
    qpage.insert_text((80, 120), "这是一个问题吗", fontsize=18, fontname="china-ss")
    qpage.insert_text((80, 144), "？", fontsize=18, fontname="china-ss")
    qpage.insert_text((80, 210), "高度达到 10", fontsize=18, fontname="china-ss")
    qpage.insert_text((80, 234), "m 且稳定", fontsize=18, fontname="china-ss")
    qpage.insert_text((440, 120), "标题发生碰撞", fontsize=22, fontname="china-ss")
    qpage.insert_text((444, 125), "正文覆盖在标题上", fontsize=18, fontname="china-ss")
    qa_pdf = folder / "qa_check.pdf"
    qa_doc.save(qa_pdf)
    qa_doc.close()
    qrep = render_pdf_previews(qa_pdf, folder / "qa_out", make_sheet=False)
    qcodes = {w["code"] for w in qrep["warnings"]}
    scores["slides/rendered-qa-gaps"] = {
        "CJK_LINE_PUNCT",
        "SPLIT_NUMBER_UNIT",
        "RENDERED_TEXT_OVERLAP",
    } <= qcodes

    # 4. Hero KPI + 4 native editable diagrams package validation
    diag_md = put(
        "diag.md",
        "# 焦点指标\n说明。\n\n| 组别 | 航程 |\n|---|---|\n| A | 100 |\n| B | 266 |\n"
        "# 流程\n步骤。\n# 演进\n节点。\n# 架构\n分层。\n# 对比\n维度。\n",
    )
    d_entries = drafts(diag_md)
    configure_slides(
        d_entries,
        {
            "1": {
                "chart": "bar",
                "emphasize": "B",
                "indicator_layout": "hero",
                "indicators": [{"value": "266 米", "label": "B 组"}, {"value": "100 米", "label": "A 组"}],
            },
            "2": {"diagram": {"kind": "flow", "nodes": [{"title": "输入"}, {"title": "计算", "highlight": True}, {"title": "输出"}]}},
            "3": {"diagram": {"kind": "timeline", "events": [{"date": "2024", "title": "基线"}, {"date": "2026", "title": "升级"}]}},
            "4": {"diagram": {"kind": "layers", "layers": [{"name": "接口层", "items": ["CLI", "Plan"]}, {"name": "引擎层", "items": ["布局", "校验"]}]}},
            "5": {"diagram": {"kind": "compare", "columns": [{"title": "旧版", "points": ["无扫描"]}, {"title": "新版", "highlight": True, "points": ["自动扫描"]}]}},
        },
    )
    diag_pptx = folder / "diag.pptx"
    d_plan = build(d_entries, diag_pptx, source=diag_md, tone="vivid", auto_fit=True)
    scores["slides/hero-and-diagrams"] = (
        d_plan[0]["indicator_layout"] == "hero"
        and not check(diag_pptx)
        and len(Presentation(diag_pptx).slides)==5
        and all(any(sh.name.startswith(prefix) for sh in slide.shapes) for slide, prefix in
                zip(Presentation(diag_pptx).slides, ("Indicator 1 value", "Diagram Flow Node", "Diagram Milestone", "Diagram Layer", "Diagram Compare Highlight")))
        and audit_pptx(diag_pptx, set())["errors"] == 0
    )

    # 5. Doc unit binding & PDF audit for standalone '？' and split '10 / m'
    doc_qa = audit_pdf(qa_pdf, zh_lines=True)["pages"][0]["warnings"]
    unit_md = put("unit_doc.md", "---\ntitle: 单位测试\n---\n\n实测 10 m 与 21.8 s。\n")
    unit_ok = not run("unit_doc.log", d / "scripts/build_doc.py", unit_md, "--format", "docx", "-o", folder / "unit_doc.docx")
    unit_txt = "\n".join(p.text for p in Document(folder / "unit_doc.docx").paragraphs) if unit_ok else ""
    scores["word/unit-binding-and-audit"] = (
        unit_ok
        and "10\u00A0m" in unit_txt
        and any("行首行尾标点" in w for w in doc_qa)
        and any("数字与单位跨行" in w for w in doc_qa)
    )

    # 6. Doc bounded template balance
    balance_sample = put("balanced.md","---\ntitle: Pagination\ntoc: false\n---\n\n" +
                         "\n\n".join("Record %d. Verify the paragraph." % n for n in range(1,27)))
    scores["word/template-balance"] = not run(
        "tpl_bal.log",
        d / "scripts/build_doc.py",
        balance_sample,
        "--template",
        EX / "journal.json",
        "--format",
        "pdf",
        "--balance",
        "--target-pages",
        "1",
        "-o",
        folder / "tpl_bal.pdf",
    )
    if scores["word/template-balance"]:
        with pymupdf.open(folder / "tpl_bal.pdf") as rendered:
            spans = [s for b in rendered[0].get_text("dict")["blocks"] for line in b.get("lines",[]) for s in line["spans"] if "Record" in s["text"]]
            scores["word/template-balance"] = (len(rendered)==1 and bool(spans) and
                all(abs(s["size"]-11)<.2 for s in spans) and
                abs(rendered[0].rect.width-612)<.5 and
                "26." in rendered[0].get_text() and "分页优化通过" in (folder/"tpl_bal.log").read_text(encoding="utf-8"))
    return scores


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--repo", type=Path, default=ROOT)
    ap.add_argument("--baseline", type=Path, help="Earlier checkout of typeset-skills")
    ap.add_argument("--external", type=Path, help="Trusted local Anthropic skills checkout, optional")
    ap.add_argument("--out", type=Path, required=True)
    ap.add_argument("--worker", action="store_true", help=argparse.SUPPRESS)
    args = ap.parse_args()
    folder = args.out.resolve()
    folder.mkdir(parents=True)
    if not os.environ.get("PANDOC_BIN"):
        import shutil

        if not shutil.which("pandoc"):
            import pypandoc

            os.environ["PANDOC_BIN"] = pypandoc.get_pandoc_path()
    if args.worker:
        # The reference checker is part of the measuring instrument, identical for both builds.
        sys.path.insert(0, str(ROOT / "skills/doc-typeset/scripts"))
        import office_check

        assert office_check.__file__
        scores = measure(args.repo.resolve(), folder, args.external)
        (folder / "scores.json").write_text(json.dumps(scores, indent=2))
        return
    subprocess.run([sys.executable,str(ROOT/"scripts/sync_shared.py"),"--check"],check=True)
    report = {
        "suite": SUITE,
        "samples": {f.name: sha256(f.read_bytes()).hexdigest() for f in sorted(EX.glob("*.md"))},
    }
    report["runtime"] = dict(
        python=sys.version.split()[0],
        pandoc=subprocess.check_output(
            [os.environ.get("PANDOC_BIN") or "pandoc", "--version"], text=True
        ).splitlines()[0],
    )
    if args.external:
        report["external_commit"] = (
            subprocess.run(
                ["git", "rev-parse", "HEAD"], check=False, cwd=args.external, capture_output=True, text=True
            ).stdout.strip()
            or "unversioned"
        )
    for name, root in [("baseline", args.baseline), ("candidate", args.repo)]:
        if not root:
            continue
        path = folder / name
        cmd = [sys.executable, __file__, "--worker", "--repo", root.resolve(), "--out", path]
        if args.external:
            cmd.extend(["--external", args.external.resolve()])
        subprocess.run(cmd, check=True)
        scores = json.loads((path / "scores.json").read_text())
        version = subprocess.run(
            ["git", "rev-parse", "HEAD"], check=False, capture_output=True, text=True, cwd=root
        ).stdout.strip()
        dirty = subprocess.run(
            ["git", "status", "--porcelain"], check=False, capture_output=True, text=True, cwd=root
        ).stdout
        unsupported = sorted(EXTENDED - scores.keys())
        if name == "candidate" and unsupported:
            raise ValueError(f"Candidate missing required checks: {unsupported}")
        report[name] = {
            "unsupported": unsupported,
            "commit": version or "snapshot",
            "dirty": bool(dirty),
            "passed": sum(scores.values()),
            "total": len(scores),
            "failed": [k for k, v in scores.items() if not v],
        }
        print(name, report[name])
    if args.baseline:
        before = set(report["baseline"]["failed"])
        after = set(report["candidate"]["failed"])
        common = set(json.loads((folder/"baseline/scores.json").read_text())) & set(scores)
        report.update(common=len(common),fixed=sorted((before-after) & common), regressed=sorted((after-before) & common))
    (folder / "report.json").write_text(json.dumps(report, indent=2))
    if report["candidate"]["failed"]:
        raise SystemExit(2)


if __name__ == "__main__":
    main()
