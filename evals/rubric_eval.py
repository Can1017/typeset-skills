#!/usr/bin/env python3
# /// script
# requires-python = ">=3.10"
# dependencies = ["python-pptx>=1.0.2", "python-docx>=1.2", "pymupdf>=1.24", "pillow", "typst", "lxml", "defusedxml"]
# ///
"""Model-agnostic rubric evaluation harness for doc-typeset and ppt-typeset.

Supports three commands:
  - run-local: Build all benchmark cases in evals/cases/ with our local skills.
  - prepare:   Measure objective metrics, render blinded PNGs, generate PPTEval / WritingBench
               judge prompts, score templates, and an interactive HTML comparison viewer.
  - score:     Unblind one or more judge score JSONs and aggregate a comparative Markdown scorecard.
"""

from __future__ import annotations

import argparse
from collections import defaultdict
import html
import json
from pathlib import Path
import random
import shutil
from statistics import mean
import subprocess
import sys

ROOT = Path(__file__).resolve().parents[1]
CASES_DIR = Path(__file__).resolve().parent / "cases"

PPT_DIMENSIONS = ("content", "design", "coherence", "editability")
DOC_DIMENSIONS = ("structure", "accuracy", "typography", "audience_fit")


def _load_manifest() -> list[dict]:
    data = json.loads((CASES_DIR / "manifest.json").read_text(encoding="utf-8"))
    return data["cases"]


def run_local(out_dir: Path, ppt_engine: str = "auto") -> dict:
    """Build all 6 cross-domain benchmark cases using local skills."""
    out_dir.mkdir(parents=True, exist_ok=True)
    cases = _load_manifest()
    built = []
    for case in cases:
        cid = case["id"]
        src = (CASES_DIR / case["source"]).resolve()
        if case["kind"] == "ppt":
            out_pptx = out_dir / f"{cid}.pptx"
            cmd = [
                sys.executable,
                str(ROOT / "skills/ppt-typeset/scripts/build_slides.py"),
                str(src),
                *case.get("args", []),
                "-o",
                str(out_pptx),
            ]
            if case.get("plan"):
                cmd.extend(["--plan", str((CASES_DIR / case["plan"]).resolve())])
            subprocess.run(cmd, check=True, cwd=ROOT / "skills/ppt-typeset")
            pdf_path = out_dir / f"{cid}.pdf"
            if ppt_engine != "none":
                prev_dir = out_dir / f".render_{cid}"
                r = subprocess.run(
                    [
                        sys.executable,
                        str(ROOT / "skills/ppt-typeset/scripts/inspect_pptx.py"),
                        str(out_pptx),
                        "--engine",
                        ppt_engine,
                        "--out-dir",
                        str(prev_dir),
                    ],
                    check=False,
                    capture_output=True,
                    text=True,
                )
                rendered_pdf = prev_dir / f"{cid}.pdf"
                if r.returncode == 0 and rendered_pdf.is_file():
                    shutil.copy2(rendered_pdf, pdf_path)
            built.append({"id": cid, "kind": "ppt", "artifact": str(out_pptx), "pdf": str(pdf_path) if pdf_path.is_file() else None})
        else:
            out_base = out_dir / cid
            resolved_args = []
            args_list = list(case.get("args", []))
            i = 0
            while i < len(args_list):
                tok = args_list[i]
                if tok == "--template" and i + 1 < len(args_list):
                    resolved_args.extend([tok, str((CASES_DIR / args_list[i + 1]).resolve())])
                    i += 2
                else:
                    resolved_args.append(tok)
                    i += 1
            cmd = [
                sys.executable,
                str(ROOT / "skills/doc-typeset/scripts/build_doc.py"),
                str(src),
                *resolved_args,
                "-o",
                str(out_base),
            ]
            subprocess.run(cmd, check=True, cwd=ROOT / "skills/doc-typeset")
            built.append(
                {
                    "id": cid,
                    "kind": "doc",
                    "artifact": str(out_dir / f"{cid}.docx"),
                    "pdf": str(out_dir / f"{cid}.pdf"),
                }
            )
    manifest = {"source": "local", "cases": built}
    (out_dir / "run_manifest.json").write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")
    return manifest


def _measure_ppt(pptx_path: Path, pdf_path: Path | None) -> dict:
    sys.path.insert(0, str(ROOT / "skills/ppt-typeset/scripts"))
    from pptx import Presentation
    from check_pptx import audit_pptx
    from office_check import check as pkg_check

    prs = Presentation(str(pptx_path))
    charts = sum(1 for s in prs.slides for sh in s.shapes if sh.has_chart)
    tables = sum(1 for s in prs.slides for sh in s.shapes if sh.has_table)
    pics = sum(1 for s in prs.slides for sh in s.shapes if sh._element.xpath(".//a:blip"))
    text_shapes = sum(1 for s in prs.slides for sh in s.shapes if sh.has_text_frame)
    audit = audit_pptx(pptx_path, {"Georgia", "Calibri"})
    metrics = {
        "slides": len(prs.slides),
        "package_errors": len(pkg_check(pptx_path)),
        "audit_errors": audit["errors"],
        "audit_warnings": audit["warnings"],
        "native_charts": charts,
        "native_tables": tables,
        "text_shapes": text_shapes,
        "pictures": pics,
        "notes_coverage": round(
            sum(1 for s in audit["slides"] if s["has_notes"]) / max(1, len(audit["slides"])), 2
        ),
        "rendered_warnings": 0,
    }
    if pdf_path and pdf_path.is_file():
        import pymupdf
        from inspect_pptx import cjk_line_punct_warnings, rendered_overlap_warnings, split_unit_warnings

        warn_cnt = 0
        with pymupdf.open(str(pdf_path)) as doc:
            for idx, page in enumerate(doc, 1):
                warn_cnt += len(cjk_line_punct_warnings(page, idx))
                warn_cnt += len(split_unit_warnings(page, idx))
                warn_cnt += len(rendered_overlap_warnings(page, idx))
        metrics["rendered_warnings"] = warn_cnt
    return metrics


def _measure_doc(docx_path: Path | None, pdf_path: Path | None) -> dict:
    sys.path.insert(0, str(ROOT / "skills/doc-typeset/scripts"))
    from office_check import check as pkg_check
    from pdf_audit import audit as audit_pdf

    metrics = {
        "pages": 0,
        "package_errors": 0,
        "pdf_warnings": 0,
        "equations": 0,
        "tables": 0,
        "internal_links": 0,
    }
    if docx_path and docx_path.is_file():
        from docx import Document

        metrics["package_errors"] = len(pkg_check(docx_path))
        d = Document(str(docx_path))
        metrics["tables"] = len(d.tables)
        metrics["equations"] = len(d.element.xpath("//m:oMath"))
    if pdf_path and pdf_path.is_file():
        rep = audit_pdf(pdf_path, zh_lines=True)
        metrics["pages"] = rep["total"]
        metrics["internal_links"] = rep["internal_links"]
        metrics["pdf_warnings"] = sum(len(p["warnings"]) for p in rep["pages"])
    return metrics


def _render_pdf_pages(pdf_path: Path, out_dir: Path, dpi: int = 120) -> list[str]:
    import pymupdf

    out_dir.mkdir(parents=True, exist_ok=True)
    files = []
    with pymupdf.open(str(pdf_path)) as doc:
        for i, page in enumerate(doc, 1):
            p = out_dir / f"page_{i:02d}.png"
            page.get_pixmap(dpi=dpi).save(str(p))
            files.append(p.name)
    return files


def _build_html_viewer(blind_dir: Path, payload: list[dict]) -> None:
    cards = []
    for entry in payload:
        cid = entry["case_id"]
        title = html.escape(entry["title"])
        cols = []
        for cand in entry["candidates"]:
            aid = html.escape(cand["anon_id"])
            imgs = "".join(
                f'<img src="{html.escape(cid)}/{aid}/{html.escape(fn)}" loading="lazy" alt="{aid} {html.escape(fn)}">'
                for fn in cand["pages"]
            )
            stats = html.escape(json.dumps(cand["objective"], ensure_ascii=False))
            cols.append(
                f'<div class="col"><h3>方案 {aid}</h3><pre class="stats">{stats}</pre><div class="pages">{imgs or "<p>（无渲染 PDF）</p>"}</div></div>'
            )
        cards.append(f'<section class="case"><h2>{html.escape(cid)} · {title}</h2><div class="grid">{"".join(cols)}</div></section>')
    doc = f"""<!doctype html>
<html lang="zh-CN"><head><meta charset="utf-8"><title>typeset-skills 匿名盲评对照</title>
<style>
body{{margin:0;padding:24px;background:#f4f5f7;color:#1f2937;font:14px/1.6 -apple-system,"PingFang SC",sans-serif}}
h1{{margin:0 0 8px}} .meta{{color:#6b7280;margin-bottom:20px}}
.case{{background:#fff;border-radius:8px;padding:18px;margin-bottom:24px;box-shadow:0 1px 4px rgba(0,0,0,.08)}}
.grid{{display:grid;grid-template-columns:repeat(auto-fit,minmax(320px,1fr));gap:16px}}
.col{{border:1px solid #e5e7eb;border-radius:6px;padding:12px;background:#fafafa}}
.stats{{font-size:12px;background:#f3f4f6;padding:8px;border-radius:4px;white-space:pre-wrap;word-break:break-all}}
.pages img{{width:100%;height:auto;border:1px solid #d1d5db;margin-top:8px;display:block;cursor:zoom-in}}
</style></head><body>
<h1>typeset-skills 匿名盲评对照包</h1>
<p class="meta">每个案例内的方案字母（A/B/C）均独立随机打乱，仅依据渲染页与客观指标填写 scores_template.json。</p>
{"".join(cards)}
</body></html>"""
    (blind_dir / "compare.html").write_text(doc, encoding="utf-8")


def _build_judge_prompt(blind_dir: Path, payload: list[dict]) -> None:
    lines = [
        "# 匿名排版与演示质量评审指南（模型无关 / 人工通用）",
        "",
        "请对本目录下 `blind/<case_id>/<方案字母>/page_*.png` 渲染图和客观指标进行严格盲评，并将评分结果填入 `scores_template.json`（每项 1–5 分整数，必须附简短扣分/加分证据，禁止编造未看到的细节）。",
        "",
        "## 评分量表（1 = 不可用，3 = 需局部人工调整，5 = 可直接交付）",
        "",
        "### PPT 类案例（参考 PPTEval 四维）",
        "- `content`：结论准确度、数字/单位/来源完整性、信息密度是否适合现场讲解",
        "- `design`：视觉层级（5 秒能否抓住主结论）、留白、对齐、对比度、无重叠/裁切/AI 味模板框",
        "- `coherence`：页间节奏与逻辑衔接、配色与版式一致性",
        "- `editability`：结合客观指标评估原生图表/表格/矢量形状的可编辑性与结构清洁度",
        "",
        "### 文档类案例（参考 WritingBench 与中文印刷规范）",
        "- `structure`：标题层级、目录/分节、结论与依据组织、分页收敛度",
        "- `accuracy`：数据/公式/引用/条款完整无损、无缺字或断链",
        "- `typography`：中文避头尾、数字与单位不跨行、三线表/公式/代码/参考文献排版精细度",
        "- `audience_fit`：是否匹配目标读者与文体（论文/讲义/审批简报）",
        "",
        "## 待评案例清单",
    ]
    for item in payload:
        cands = ", ".join(c["anon_id"] for c in item["candidates"])
        focus = "；".join(item.get("rubric_focus", []))
        lines.append(f"- **{item['case_id']}**（{item['kind']}）— {item['title']} | 方案：{cands} | 重点：{focus}")
    (blind_dir / "JUDGE_PROMPT.md").write_text("\n".join(lines) + "\n", encoding="utf-8")


def prepare(candidates: dict[str, Path], out_dir: Path, seed: int = 42) -> dict:
    """Create a blinded, model-agnostic evaluation bundle with objective metrics, PNGs, judge prompt, and HTML viewer."""
    out_dir.mkdir(parents=True, exist_ok=True)
    blind_dir = out_dir / "blind"
    blind_dir.mkdir(parents=True, exist_ok=True)
    rng = random.Random(seed)
    cases = _load_manifest()
    key_map: dict[str, dict[str, str]] = {}
    objective_all: dict[str, dict[str, dict]] = {}
    viewer_payload: list[dict] = []
    score_template: dict[str, dict] = {"judge": "MODEL_OR_REVIEWER_NAME", "cases": {}}

    for case in cases:
        cid = case["id"]
        kind = case["kind"]
        available: list[tuple[str, Path | None, Path | None]] = []
        for cname, cdir in candidates.items():
            art = cdir / f"{cid}.{'pptx' if kind == 'ppt' else 'docx'}"
            pdf = cdir / f"{cid}.pdf"
            if art.is_file() or pdf.is_file():
                available.append((cname, art if art.is_file() else None, pdf if pdf.is_file() else None))
        if not available:
            continue

        order = list(available)
        rng.shuffle(order)
        letters = [chr(ord("A") + i) for i in range(len(order))]
        key_map[cid] = {}
        objective_all[cid] = {}
        cand_rows = []
        dims = PPT_DIMENSIONS if kind == "ppt" else DOC_DIMENSIONS
        score_template["cases"][cid] = {}

        for letter, (cname, art, pdf) in zip(letters, order):
            key_map[cid][letter] = cname
            obj = _measure_ppt(art, pdf) if (kind == "ppt" and art) else _measure_doc(art, pdf)
            objective_all[cid][cname] = obj
            pages = _render_pdf_pages(pdf, blind_dir / cid / letter) if pdf else []
            cand_rows.append({"anon_id": letter, "pages": pages, "objective": obj})
            score_template["cases"][cid][letter] = {
                "scores": {d: None for d in dims},
                "notes": "",
            }

        viewer_payload.append(
            {
                "case_id": cid,
                "kind": kind,
                "title": case["title"],
                "rubric_focus": case.get("rubric_focus", []),
                "candidates": cand_rows,
            }
        )

    if not viewer_payload:
        raise ValueError("No matching case artifacts found in candidate directories")

    (out_dir / "private_key.json").write_text(json.dumps(key_map, ensure_ascii=False, indent=2), encoding="utf-8")
    (out_dir / "objective.json").write_text(json.dumps(objective_all, ensure_ascii=False, indent=2), encoding="utf-8")
    (blind_dir / "scores_template.json").write_text(
        json.dumps(score_template, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    _build_judge_prompt(blind_dir, viewer_payload)
    _build_html_viewer(blind_dir, viewer_payload)
    return {"cases": len(viewer_payload), "blind_dir": str(blind_dir), "key": str(out_dir / "private_key.json")}


def score(bundle_dir: Path, score_files: list[Path], out_md: Path) -> dict:
    """Unblind judge score JSONs and generate comparative Markdown + JSON scorecards."""
    key_map = json.loads((bundle_dir / "private_key.json").read_text(encoding="utf-8"))
    objective = json.loads((bundle_dir / "objective.json").read_text(encoding="utf-8"))

    by_cand_dim: dict[str, dict[str, list[float]]] = defaultdict(lambda: defaultdict(list))
    by_case_cand: dict[str, dict[str, list[float]]] = defaultdict(lambda: defaultdict(list))
    judges: list[str] = []

    for sf in score_files:
        data = json.loads(sf.read_text(encoding="utf-8"))
        judges.append(str(data.get("judge", sf.stem)))
        for cid, entries in data.get("cases", {}).items():
            if cid not in key_map:
                continue
            for letter, item in entries.items():
                cname = key_map[cid].get(letter)
                if not cname:
                    continue
                vals = []
                for dim, val in (item.get("scores") or {}).items():
                    if isinstance(val, (int, float)) and 1 <= val <= 5:
                        by_cand_dim[cname][dim].append(float(val))
                        vals.append(float(val))
                if vals:
                    by_case_cand[cid][cname].append(mean(vals))

    summary: dict[str, dict] = {}
    for cname in sorted(by_cand_dim.keys()):
        dims_avg = {d: round(mean(vs), 2) for d, vs in sorted(by_cand_dim[cname].items())}
        all_vals = [v for vs in by_cand_dim[cname].values() for v in vs]
        pkg_errs = sum(
            objective[cid][cname].get("package_errors", 0)
            for cid in objective
            if cname in objective[cid]
        )
        summary[cname] = {
            "overall": round(mean(all_vals), 2) if all_vals else None,
            "dimensions": dims_avg,
            "total_package_errors": pkg_errs,
        }

    md_lines = [
        "# typeset-skills 盲评汇总报告",
        "",
        f"- 评审数：{len(judges)}（{', '.join(judges)}）",
        f"- 覆盖案例数：{len(by_case_cand)}",
        "",
        "## 综合得分对比",
        "",
        "| 参评方案 | 综合均分 (1–5) | 包结构错误总数 | 各维度均分 |",
        "|---|---:|---:|---|",
    ]
    for cname, row in sorted(summary.items(), key=lambda kv: kv[1]["overall"] or 0, reverse=True):
        dim_str = " · ".join(f"{k}: {v}" for k, v in row["dimensions"].items())
        md_lines.append(f"| `{cname}` | **{row['overall']}** | {row['total_package_errors']} | {dim_str} |")

    md_lines.extend(["", "## 分案例得分", "", "| 案例 | " + " | ".join(sorted(summary)) + " |"])
    md_lines.append("|---|" + "|".join("---:" for _ in summary) + "|")
    for cid in sorted(by_case_cand):
        cells = [
            f"{mean(by_case_cand[cid][c]):.2f}" if by_case_cand[cid].get(c) else "-"
            for c in sorted(summary)
        ]
        md_lines.append(f"| `{cid}` | " + " | ".join(cells) + " |")

    out_md.write_text("\n".join(md_lines) + "\n", encoding="utf-8")
    out_json = out_md.with_suffix(".json")
    result = {"judges": judges, "summary": summary, "objective": objective}
    out_json.write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")
    return result


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__)
    sub = ap.add_subparsers(dest="cmd", required=True)

    p_run = sub.add_parser("run-local", help="Run all 6 evals/cases tasks using local skills")
    p_run.add_argument("--out", type=Path, required=True)
    p_run.add_argument("--ppt-engine", choices=("auto", "powerpoint", "libreoffice", "none"), default="auto")

    p_prep = sub.add_parser("prepare", help="Build blinded evaluation packet, judge prompt, and HTML viewer")
    p_prep.add_argument("--candidate", action="append", required=True, help="name=dir pair (repeatable)")
    p_prep.add_argument("--out", type=Path, required=True)
    p_prep.add_argument("--seed", type=int, default=42)

    p_score = sub.add_parser("score", help="Unblind and aggregate judge score JSONs")
    p_score.add_argument("--bundle", type=Path, required=True)
    p_score.add_argument("--scores", type=Path, action="append", required=True)
    p_score.add_argument("--out", type=Path, required=True)

    args = ap.parse_args()
    if args.cmd == "run-local":
        res = run_local(args.out.resolve(), ppt_engine=args.ppt_engine)
        print(f"Built {len(res['cases'])} benchmark case(s) -> {args.out}")
    elif args.cmd == "prepare":
        cands: dict[str, Path] = {}
        for raw in args.candidate:
            if "=" not in raw:
                ap.error("--candidate must be in name=dir format")
            name, folder = raw.split("=", 1)
            cands[name.strip()] = Path(folder).resolve()
        res = prepare(cands, args.out.resolve(), seed=args.seed)
        print(f"Prepared blinded bundle ({res['cases']} cases) -> {res['blind_dir']}")
    elif args.cmd == "score":
        res = score(args.bundle.resolve(), [p.resolve() for p in args.scores], args.out.resolve())
        print(f"Wrote scorecard -> {args.out}")
        for cname, row in res["summary"].items():
            print(f"  {cname:16s} overall={row['overall']} pkg_errors={row['total_package_errors']}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
