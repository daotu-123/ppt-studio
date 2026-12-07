# Agent Notes

Repository-specific instructions for coding agents. Read this before changing behavior.

## Read first

1. `SKILL.md` — the user-facing contract and hard rules.
2. `DESIGN.md` — type, layout, color, motion and copy rules for the native renderer.
3. `references/01-workflow.md` — four stages and their exit conditions.
4. `references/02-workspace.md` — `run.json` and `deck.json` shapes.
5. `references/04-quality-gates.md` — what `qa` and `pack` enforce.
6. `references/05-design-review.md` — G2 and pre-delivery design review.

## Non-negotiables

- Do not auto-sign `run.json.gates.storyboard` or `run.json.gates.sample`. Only an explicit user confirmation sets them.
- Do not let `pack` accept a workspace that has not passed `qa` and reached `checked`.
- A skipped `deck_lint` or `deck_intake` is a warning, never a pass.
- Do not invent facts, numbers, logos, screenshots or quotes to fill a page. Missing evidence stays missing.
- `native` is a baseline renderer. Do not present it as high-end design.

## Portability

- No absolute drive-letter paths in tracked files.
- Resolve paths through `_path_cfg()` / `default_root()` in `scripts/pptflow.py`.
- Machine-local overrides belong in `local_paths.json`, which is gitignored.
- Docs assume the repository root as the working directory.
- Keep tracked text LF.

## Verification

Run before committing:

```bash
python -m compileall -q scripts
python tests/test_qa_design.py
python tests/smoke_test.py
python scripts/pptflow.py --version
```

The smoke test must exercise `init → build --sample → build → qa → pack` on a temporary workspace. Do not replace it with a help-text check.

## Scope discipline

- Pipeline/state-machine changes belong here.
- Deep PPTX generation belongs in `ppt-master`.
- Visual effects and visual QA belong in `ppt-effect-studio`.
- Quality gates and deck contract belong in `ppt-director`.
