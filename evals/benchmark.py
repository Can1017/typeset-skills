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
SUITE = 2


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
            [sys.executable, *args], capture_output=True, text=True, timeout=90, cwd=folder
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
    if (ROOT / "skills/doc-typeset/scripts/office_check.py").read_bytes() != (
        ROOT / "skills/ppt-typeset/scripts/office_check.py"
    ).read_bytes():
        raise ValueError("Standalone validators diverged")
    if (ROOT / "skills/doc-typeset/scripts/crossrefs.lua").read_bytes() != (
        ROOT / "skills/ppt-typeset/scripts/crossrefs.lua"
    ).read_bytes():
        raise ValueError("Reference filters diverged")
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
                ["git", "rev-parse", "HEAD"], cwd=args.external, capture_output=True, text=True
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
            ["git", "rev-parse", "HEAD"], capture_output=True, text=True, cwd=root
        ).stdout.strip()
        dirty = subprocess.run(
            ["git", "status", "--porcelain"], capture_output=True, text=True, cwd=root
        ).stdout
        report[name] = {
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
        report.update(fixed=sorted(before - after), regressed=sorted(after - before))
    (folder / "report.json").write_text(json.dumps(report, indent=2))
    if report["candidate"]["failed"]:
        raise SystemExit(2)


if __name__ == "__main__":
    main()
