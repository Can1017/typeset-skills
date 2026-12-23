"""Tests for the model-agnostic rubric evaluation harness (evals/rubric_eval.py)."""

import pytest
import json
from pathlib import Path
import shutil
import sys

sys.path.insert(0, str(Path(__file__).resolve().parent))
import rubric_eval


def test_rubric_eval_end_to_end(tmp_path):
    cand_a = tmp_path / "cand_ours"
    manifest = rubric_eval.run_local(cand_a, ppt_engine="auto")
    assert len(manifest["cases"]) == 6
    assert (cand_a / "ppt_01_hero_data.pptx").is_file()
    assert (cand_a / "doc_01_bilingual_journal.pdf").is_file()

    # Duplicate as a second synthetic candidate to test blinding & unblinding pipeline
    cand_b = tmp_path / "cand_baseline"
    shutil.copytree(cand_a, cand_b)

    bundle = tmp_path / "bundle"
    prep = rubric_eval.prepare({"ours": cand_a, "baseline": cand_b}, bundle, seed=7, control=True)
    assert prep["cases"] == 6
    assert (cand_a / "revision-probe.changes.json").exists()
    assert all(d["pdf"] for d in manifest["cases"])
    key = json.loads((bundle / "private_key.json").read_text())
    assert sum(opts["A"] == "ours" for opts in key.values()) == 3
    assert not any(f.name in {"ours", "baseline", "private_key.json"} for f in (bundle / "blind").rglob("*"))
    assert all(
        s["timing_conflicts"] == 0
        for cid, group in json.loads((bundle / "objective.json").read_text()).items()
        if cid.startswith("ppt_")
        for s in group.values()
    )
    assert all(
        row["excess_pages"] == 0
        for row in json.loads((bundle / "objective.json").read_text())["doc_01_bilingual_journal"].values()
    )
    assert not list((bundle / "blind").glob("*/*.json"))
    assert len(list((bundle / "blind").glob("*/task.md"))) == 6
    for path in (bundle / "blind").rglob("*"):
        if path.is_file() and path.suffix != ".png":
            for key_name in ("typeset-skills", "indicator_layout", "font_pack:", "callout_style:", "preset:"):
                assert key_name not in path.read_text(encoding="utf-8")
    assert (bundle / "blind" / "JUDGE_PROMPT.md").is_file()
    assert (bundle / "blind" / "compare.html").is_file()
    tpl_path = bundle / "blind" / "scores_template.json"
    assert tpl_path.is_file()

    # Simulate an independent model/human judge filling scores_template.json
    filled = json.loads(tpl_path.read_text(encoding="utf-8"))
    filled["judge"] = "independent-reviewer-1"
    for cid, entries in filled["cases"].items():
        for idx, (_letter, payload) in enumerate(entries.items()):
            for dim in payload["scores"]:
                payload["scores"][dim] = 5 if idx == 0 else 4
            payload["notes"] = f"Reviewed {cid}"
    filled_path = tmp_path / "judge1.json"
    filled_path.write_text(json.dumps(filled, ensure_ascii=False, indent=2), encoding="utf-8")

    out_md = tmp_path / "scorecard.md"
    result = rubric_eval.score(bundle, [filled_path], out_md)
    assert out_md.is_file() and out_md.with_suffix(".json").is_file()
    assert set(result["summary"].keys()) == {"ours", "baseline"}
    assert all(row["total_package_errors"] == 0 for row in result["summary"].values())

    assert result["summary"]["ours"]["overall"] == result["summary"]["baseline"]["overall"] == 4.5
    assert result["control"]
    with pytest.raises(FileExistsError):
        rubric_eval.score(bundle, [filled_path], out_md)
    with pytest.raises(FileExistsError):
        rubric_eval.score(bundle, [filled_path], tmp_path / "judge1.md")
    with pytest.raises(ValueError, match="Duplicate judge"):
        rubric_eval.score(bundle, [filled_path, filled_path], tmp_path / "duplicate.md")
    with pytest.raises(ValueError):
        rubric_eval.score(bundle, [tpl_path], tmp_path / "empty.md")
    for name in ("fraction", "bool", "extra", "partial", "wrong_bundle", "blank", "missing_candidate"):
        bad = json.loads(filled_path.read_text(encoding="utf-8"))
        group = bad["cases"]["ppt_01_hero_data"]
        if name == "fraction":
            group["A"]["scores"]["content"] = 4.99
        if name == "bool":
            group["A"]["scores"]["content"] = True
        if name == "extra":
            group["A"]["scores"]["bonus"] = 5
        if name == "partial":
            bad["cases"].pop("doc_02_course_handbook")
        if name == "blank":
            group["B"]["notes"] = " "
        if name == "wrong_bundle":
            bad["bundle_id"] = "another"
        if name == "missing_candidate":
            group.pop("B")
        invalid = tmp_path / (name + ".json")
        invalid.write_text(json.dumps(bad), encoding="utf-8")
        with pytest.raises(ValueError):
            rubric_eval.score(bundle, [invalid], tmp_path / "invalid.md")
    assert not (tmp_path / "invalid.md").exists()
    with pytest.raises(ValueError, match="Identical Office"):
        rubric_eval.prepare({"a": cand_a, "b": cand_b}, tmp_path / "clones")
    with pytest.raises(FileExistsError):
        rubric_eval.prepare({"a": cand_a, "b": cand_b}, bundle, control=True)
    missing = cand_b / "ppt_01_hero_data.pptx"
    # Resaving either half of a pair must not bypass the other half's digest.
    import pymupdf
    from pptx import Presentation

    pdf = missing.with_suffix(".pdf")
    with pymupdf.open(pdf) as doc:
        doc.set_metadata({"producer": "another tool"})
        resaved = doc.tobytes()
    pdf.write_bytes(resaved)
    with pytest.raises(ValueError, match="Identical Office"):
        rubric_eval.prepare({"a": cand_a, "b": cand_b}, tmp_path / "resaved")
    shutil.copyfile(cand_a / pdf.name, pdf)
    prs = Presentation(missing)
    prs.core_properties.author = "other"
    prs.save(missing)
    with pytest.raises(ValueError, match="Identical PDF"):
        rubric_eval.prepare({"a": cand_a, "b": cand_b}, tmp_path / "other")
    # Even if both files were repackaged, changing only author metadata is not independent work.
    from zipfile import ZipFile

    with ZipFile(cand_a / missing.name) as original, ZipFile(missing, "w") as edited:
        for key_name in reversed(original.namelist()):
            blob = original.read(key_name)
            edited.writestr(key_name, blob + b" " if key_name == "docProps/core.xml" else blob)
    pdf.write_bytes(resaved)
    with pytest.raises(ValueError, match="Identical Office content"):
        rubric_eval.prepare({"a": cand_a, "b": cand_b}, tmp_path / "repacked")
    missing.unlink()
    with pytest.raises(ValueError, match="Missing pair"):
        rubric_eval.prepare({"a": cand_a, "b": cand_b}, tmp_path / "partial", control=True)
    shutil.copyfile(cand_a / missing.name, missing)
    shutil.copyfile(cand_b / "doc_03_decision_memo.pdf", missing.with_suffix(".pdf"))
    with pytest.raises(ValueError, match="count differs|content mismatch"):
        rubric_eval.prepare({"a": cand_a, "b": cand_b}, tmp_path / "mismatched", control=True)
    for i, judge in enumerate(("Claude 3.7 (Sonnet)", "GPT-5 / VLM", "../outside", "x\n", "x|y", "x[link]")):
        filled["judge"] = judge
        filled_path.write_text(json.dumps(filled), encoding="utf-8")
        if i < 2:
            assert rubric_eval.score(bundle, [filled_path], tmp_path / f"ok{i}.md")["judges"] == [judge]
        else:
            with pytest.raises(ValueError, match="invalid judge"):
                rubric_eval.score(bundle, [filled_path], tmp_path / "bad.md")
    (bundle / "objective.json").write_text("{}", encoding="utf8")
    with pytest.raises(ValueError, match="changed review bundle"):
        rubric_eval.score(bundle, [filled_path], tmp_path / "tamper.md")


def test_missing_renderer_fails(tmp_path, monkeypatch):
    original = rubric_eval.subprocess.run

    def fail(cmd, **kwargs):
        if any(str(token).endswith("inspect_pptx.py") for token in cmd):
            return rubric_eval.subprocess.CompletedProcess(cmd, 2, stderr="no engine")
        return original(cmd, **kwargs)

    monkeypatch.setattr(rubric_eval.subprocess, "run", fail)
    with pytest.raises(RuntimeError, match="rendering failed"):
        rubric_eval.run_local(tmp_path / "failed")
    assert not (tmp_path / "failed/run_manifest.json").exists()


@pytest.mark.parametrize("table", [True, False])
def test_pair_only_nested_groups_and_tables(tmp_path, table):
    import pymupdf
    from pptx import Presentation
    from pptx.util import Inches

    prs = Presentation()
    shapes = prs.slides.add_slide(prs.slide_layouts[6]).shapes
    box = (0, 0, Inches(8), Inches(1))
    if table:
        target = shapes.add_table(1, 1, *box).table.cell(0, 0)
    else:
        target = shapes.add_group_shape().shapes.add_group_shape().shapes.add_textbox(*box)
    target.text = "Completely Unique Grouped Diagram Title Alpha Beta Gamma 999"
    prs.slides.add_slide(prs.slide_layouts[6])._element.set("show", "0")
    art, pdf = tmp_path / "test.pptx", tmp_path / "test.pdf"
    prs.save(art)
    with pymupdf.open() as doc:
        doc.new_page().insert_text((10, 50), target.text)
        doc.save(pdf)
    rubric_eval._check_pair(art, pdf, "ppt")
