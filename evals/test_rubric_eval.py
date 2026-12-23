"""Tests for the model-agnostic rubric evaluation harness (evals/rubric_eval.py)."""

import json
from pathlib import Path
import shutil
import sys

sys.path.insert(0, str(Path(__file__).resolve().parent))
import rubric_eval


def test_rubric_eval_end_to_end(tmp_path):
    cand_a = tmp_path / "cand_ours"
    manifest = rubric_eval.run_local(cand_a, ppt_engine="none")
    assert len(manifest["cases"]) == 6
    assert (cand_a / "ppt_01_hero_data.pptx").is_file()
    assert (cand_a / "doc_01_bilingual_journal.pdf").is_file()

    # Duplicate as a second synthetic candidate to test blinding & unblinding pipeline
    cand_b = tmp_path / "cand_baseline"
    shutil.copytree(cand_a, cand_b)

    bundle = tmp_path / "bundle"
    prep = rubric_eval.prepare({"ours": cand_a, "baseline": cand_b}, bundle, seed=7)
    assert prep["cases"] == 6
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
