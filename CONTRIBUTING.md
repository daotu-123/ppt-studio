# Contributing

## Before you open a PR

```bash
python -m pip install python-pptx
python -m compileall -q scripts
python tests/test_qa_design.py
python tests/smoke_test.py
python scripts/pptflow.py --version
```

CI runs the same smoke test on Linux and Windows. Keep it green.

## What belongs here

- Pipeline behavior: workspace, state machine, build/QA/pack.
- The `native` baseline engine and its six layouts.
- Quality checks that can be automated without guessing.
- Documentation that makes the pipeline easier to operate.

What does not belong here:

- A second copy of `ppt-master` or `ppt-effect-studio` internals.
- Auto-signing G1/G2.
- Vendor logos, private decks, client screenshots or real personal data.
- Machine-specific paths. Use the environment variables or `local_paths.json`.

## Portability rules

- No absolute drive-letter paths in tracked files.
- `local_paths.json` is gitignored; never commit it.
- New filesystem settings go through `_path_cfg()` or `default_root()`, not a hardcoded path.
- Keep text files LF. `.gitattributes` enforces it.
- Commands in docs run from the repository root: `python scripts/pptflow.py ...`.

## Quality rules

- A missing `deck_lint` / `deck_intake` is a warning, not a pass. Do not hide skips.
- `qa` must have zero errors before packaging. Warnings need a written disposition in `qa-report.md`.
- Do not fabricate facts, logos, screenshots or quotes to make a page look complete.
- Do not make `pack` accept `built` or `planned`; delivery starts at `checked`.

## Commits

Use short imperative subjects. One concern per commit. If behavior changes, update `CHANGELOG.md` and the relevant reference page.

## Security

Do not report vulnerabilities in a public issue. See `SECURITY.md`.
