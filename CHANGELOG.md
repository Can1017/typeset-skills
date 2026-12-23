# Changelog

All notable changes to `typeset-skills` are documented in this file.
Versioning follows [Semantic Versioning](https://semver.org/).

## Unreleased (1.0.0-rc.3)

- Stage PowerPoint revisions, backups, change logs and visual comparisons together. Retry the same path after a blocked revision. Use `--impact-report` to retain a separate diagnostic on a strict data check failure.
- Review moved chart values, fractional percentages, currency cells, explicit denominators on related pages and measured statements. Avoid treating figure numbers and version labels as data.
- Adapt native tables to solid dark backgrounds, reflow narrow automatic layouts, balance Chinese diagram labels and check rendered lines against neighbouring text frames.
- Support read-only manuscript directories, preserve template indentation in saved profiles and protect engineering units in Word notes and nested tables. Keep paired TeX norm scripts distinct from parallel relations.
- Reject duplicate Office or PDF entries in normal comparisons, omit implementation plans from blind packets and accept native tables and nested slide groups as text evidence.
- Collect both skill suites with pytest. Check installer action conflicts and exercise Windows PowerShell 5.1 and PowerShell 7 in CI.

## Development baseline (1.0.0-rc.2)

- Stage fresh outputs and protect existing artifacts, including trial decks, evaluation inputs and non-owned installation links. Ship each skill with its own license, version and diagnostics.
- Keep the accepted Word document together with its PDF. Add spacing policies, strict page ceilings, inline code protection and CJK unit handling.
- Review edited notes and table cells, optional related pages, decimal rounding, changing denominators and numeric chart caches. Detect additional mismatched indicators.
- Preserve split photo covers, check template artwork per page, avoid vertical layouts during automatic selection and offer optional pre-publication rendering. Improve dark backgrounds, long labels and bound flow connectors.
- Add Suite 4 comparisons, strict paired evaluation bundles, interactive page review, reproducible controls and Windows junction tests. New builds require unused output paths. See the two skill guides for limits.

## [1.0.0-rc.1] - 2026-12-23

### Added
- **Cross-Object Data Change-Impact Engine (`ppt-typeset`)**: `data_impact.py` + `revise.py` automatically scan shapes, KPI cards, tables, and speaker notes after native chart/table edits for stale direct values, totals, complements, and derived percentages (`--strict-impact` optional gate); `check_pptx.py --delivery` flags `CHART_INDICATOR_MISMATCH`.
- **Smart Template Auto-Adaptation & Auto-Fit (`ppt-typeset`)**: `--example auto` default conservatively preserves cover artwork and recurring edge branding (`--example none` opt-out); `ppt_theme.extract_template_brand_color()` extracts real brand accent colors from external templates; `slide_layouts.py` scores placeholder overlap/clearance and auto-fits long external titles; `--auto-fit` runs bounded layout reflow; `check_pptx.py --template` flags `MISSING_TEMPLATE_ART`.
- **Hero Visual Hierarchy & 4 Native Editable Diagrams (`ppt-typeset`)**: `indicator_layout: "hero"` for commanding presentation headline figures with tall charts; `diagrams.py` provides native editable DrawingML `flow`, `timeline`, `layers`, and `compare` primitives.
- **Bounded Template Pagination & Unit Break Protection (`doc-typeset`)**: `--balance [--target-pages N]` now supports `--template` mode while locking template fonts, font sizes, and margins; Typst `#show regex` + Word cross-run NBSP (`\u00A0`) prevent number+unit/date splits (`10 m`, `21.8 s`, `846 MB`, `12 日`).
- **Rendered QA Upgrades (Both Skills)**: Catches standalone CJK closing punctuation (`？`), split number+unit lines (`SPLIT_NUMBER_UNIT`), rendered text-line collisions (`RENDERED_TEXT_OVERLAP`), and cross-slide left-margin jitter (`INCONSISTENT_MARGINS`).
- **Standard Packaging & Evaluation**: MIT `LICENSE`, `pyproject.toml` (`ruff` + `pytest` gates), `shared/` single-source sync (`scripts/sync_shared.py`), self-contained `doctor.py` in each skill, `install.sh` (`--update` / `--uninstall` / `--doctor`), Windows `install.ps1`, standalone sandbox verification (`scripts/test_standalone.py`), Suite 3 benchmark (38 checks), and model-agnostic `evals/rubric_eval.py` + `evals/cases/`.

### Changed
- Refactored `skills/doc-typeset/scripts/build_doc.py` (2,831 lines -> 446 lines) into `doc_config.py`, `md_preprocess.py`, `typst_render.py`, `docx_render.py`, and `build_doc.py` with the original builder functions re-exported.
- Refactored `skills/ppt-typeset/scripts/ppt_kit.py` into `ppt_theme.py`, `ppt_assets.py`, and `ppt_kit.py` with the public helpers re-exported.
- Fixed all `B023` closure-capture, `PLW1510`, `F401`, and `F841` lint findings across the repository.
