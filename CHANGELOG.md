# Changelog

All notable changes to this project are documented here.

## 0.2.0 — 2026-12-07

- Added `DESIGN.md`: typography, layout, color, motion, copy and worst-case data rules for the native engine.
- Added `references/05-design-review.md` and `templates/design-review.md`: G2 intent, `Before | After | Why` review, pressure tests, delivery checklist.
- `qa_inspect` now checks text-box overlap, off-slide text, explicit orphan punctuation, no-wrap clipping and duplicate top labels; unreadable images become warnings.
- `qa-report.md` gains a `版式设计` (`DESIGN`) row; design warnings do not change QA pass/fail.
- Fixed cover layout: `panel_label` (“AT A GLANCE”) no longer overlaps the right `top_meta` block.
- Fixed a Python 3.14 `cannot access free variable` error in `pptflow.py` QA aggregation.
- Added `tests/test_qa_design.py` (6 deterministic design-check tests).
- G2 now includes a worst-case data pressure test; docs describe what deterministic checks cannot see.

## 0.1.0 — 2026-12-07

- Initial public preview.
- One workspace and one state machine: `initialized → ingested → planned → sourced → built → checked → packed`.
- Commands: `init`, `ingest`, `plan`, `source`, `build`, `qa`, `pack`, `status`.
- Two human gates: storyboard and two-page visual sample.
- Native baseline renderer with six editable layouts: `cover-split`, `statement-rows`, `architecture-cols`, `flow-steps`, `compare-two`, `closing`.
- QA aggregation over `ppt-director` (`deck_lint`), `ppt-effect-studio` (`deck_intake`) and local `qa_inspect`.
- Portable path resolution via `PPT_STUDIO_HOME`, `PPT_DIRECTOR_HOME`, `PPT_EFFECT_STUDIO_HOME`, `PPT_MASTER_HOME`, or a gitignored `local_paths.json`.
- Windows PowerPoint COM preview export.
- Delivery packaging from `checked` only, with SHA-256 recorded in `run.json`.

[0.2.0]: https://github.com/daotu-123/ppt-studio/releases/tag/v0.2.0
[0.1.0]: https://github.com/daotu-123/ppt-studio/releases/tag/v0.1.0
