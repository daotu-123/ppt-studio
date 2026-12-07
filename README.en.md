# PPT Studio

**Treat a deck like a project, not a single generation.**

PPT Studio is an agent skill for producing editable PowerPoint decks through one pipeline: understand → source → build → QA. Two human gates keep visual judgment out of the automation.

```text
material → understand → G1 storyboard → source → build → G2 sample → full deck → QA → delivery
```

It is deliberately not a one-prompt deck generator. The agent writes the brief, fact ledger, storyboard and `deck.json`; the CLI owns the workspace, state machine, baseline renderer, checks and packaging.

## Requirements

- Python 3.10+
- `python-pptx`
- Optional: `ppt-director` for `deck_lint`, `ppt-effect-studio` for `deck_intake`, `ppt-master` for complex editable decks
- Optional: Windows + PowerPoint + `pywin32` for PNG preview export

## Install

```bash
git clone https://github.com/daotu-123/ppt-studio.git <skills-root>/ppt-studio
python -m pip install python-pptx
```

## Quick start

```bash
cd ppt-studio
python scripts/pptflow.py init \
  --title "PPT Studio demo" --slug demo --root ./workspaces
python scripts/pptflow.py build \
  --workspace ./workspaces/demo --engine native --sample
python scripts/pptflow.py build --workspace ./workspaces/demo --engine native
python scripts/pptflow.py qa    --workspace ./workspaces/demo
python scripts/pptflow.py pack  --workspace ./workspaces/demo
```

`init` creates the workspace and a six-page skeleton. Replace the brief, fact ledger, storyboard and `deck.json` with real content before delivery.

## Commands

| Command | Purpose |
|---|---|
| `init` | Create workspace from templates |
| `ingest` | Copy a source and normalize its text to `source.md` |
| `plan` | Check storyboard, fact ledger and deck contract |
| `source` | Scan `assets/` and write the asset ledger |
| `build` | Render `deck.json` to editable PPTX, or write an engine handoff |
| `qa` | Run lint, intake and overflow inspection; write `qa-report.md` |
| `pack` | Zip a `checked` deck with its ledgers, storyboard and QA report |
| `status` | Show state, artifact index and QA summary |

## Gates

- **G1 storyboard**: page order, one claim per page, F-id evidence, visual anchor. No page building before sign-off.
- **G2 sample**: cover plus one content page. Confirm type, whitespace, hierarchy and color, and run a worst-case data pressure test before building the full deck.

Only explicit user approval counts. Internal QA, the model's own taste, or “continue” do not set a gate. `pack` does not sign gates for you.

## Quality checks

| Check | Source | Covers |
|---|---|---|
| `deck_lint` | `ppt-director` | Structure, evidence, page count, motion rhythm |
| `deck_intake` | `ppt-effect-studio` | Slides, shapes, text, placeholders |
| `qa_inspect` | this repo | Empty slides, repeated titles, estimated text overflow, text-box overlap/off-slide, explicit orphans, duplicate labels, images |

Missing optional checkers are reported as warnings, not silently treated as passes. `qa_inspect`'s layout checks are deterministic: they catch text-box overlap, off-slide text, explicit orphans and duplicate labels, but not auto-wrapped orphans, column imbalance or text covering images. Export full-page PNGs and inspect before packing.

## Paths

Environment variables take precedence over an optional, gitignored `local_paths.json`:

| Variable | Purpose | Default |
|---|---|---|
| `PPT_STUDIO_HOME` | Workspace root | `./workspaces` |
| `PPT_DIRECTOR_HOME` | `ppt-director` directory | sibling `../ppt-director` |
| `PPT_EFFECT_STUDIO_HOME` | `ppt-effect-studio` directory | sibling `../ppt-effect-studio` |
| `PPT_MASTER_HOME` | `ppt-master` directory | sibling `../ppt-master` |

See `README.md` for the full Chinese guide, workspace layout and limitations.

## License

MIT. See `LICENSE`.
