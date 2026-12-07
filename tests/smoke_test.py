#!/usr/bin/env python3
"""End-to-end smoke test: init -> plan -> build -> qa -> pack.

Runs in a temporary directory so it never touches a real workspace. Optional
checkers (deck_lint / deck_intake) are absent in a clean checkout; qa must
still pass with warnings rather than hide the missing checks.
"""

from __future__ import annotations

import hashlib
import json
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
PPTFLOW = ROOT / "scripts" / "pptflow.py"


def run(*args: str) -> subprocess.CompletedProcess:
    proc = subprocess.run(
        [sys.executable, str(PPTFLOW), *args],
        cwd=str(ROOT),
        text=True,
        encoding="utf-8",
        errors="replace",
        capture_output=True,
    )
    if proc.returncode != 0:
        print(proc.stdout)
        print(proc.stderr, file=sys.stderr)
        raise SystemExit(f"command failed ({proc.returncode}): {' '.join(args)}")
    return proc


def write_deck(ws: Path) -> None:
    deck = {
        "meta": {
            "title": "Smoke Test",
            "audience": "CI",
            "occasion": "automated test",
            "language": "en",
            "deliverable": "editable-pptx",
            "page_count": 3,
        },
        "visual": {
            "system_id": "V11",
            "theme": "paper-editorial",
            "motion_rhythm": "waves",
            "transition": "fade 0.5",
        },
        "pages": [
            {
                "id": "P01",
                "role": "cover",
                "claim": "Smoke test: the pipeline runs end to end.",
                "evidence": ["F01"],
                "anchor": "title + parameter panel",
                "layout": "cover-split",
                "motion": "waves",
                "notes": "",
                "content": {
                    "eyebrow": "SMOKE / TEST",
                    "title": "Smoke test\nThe pipeline runs",
                    "subtitle": "Temporary workspace, real PPTX.",
                    "meta": "CI / v0.1",
                    "metrics": [
                        {"value": "3", "label": "pages"},
                        {"value": "2", "label": "gates"},
                        {"value": "1", "label": "pipeline"},
                    ],
                },
            },
            {
                "id": "P02",
                "role": "thesis",
                "claim": "Build the structure before the slides.",
                "evidence": ["F01"],
                "anchor": "three rows",
                "layout": "statement-rows",
                "motion": "waves",
                "notes": "",
                "content": {
                    "eyebrow": "THESIS",
                    "title": "Build the structure before the slides.",
                    "rows": [
                        {"num": "01", "title": "Understand", "body": "Audience, occasion, throughline."},
                        {"num": "02", "title": "Build", "body": "Editable PPTX, one visual system."},
                        {"num": "03", "title": "Check", "body": "Structure, evidence, overflow."},
                    ],
                },
            },
            {
                "id": "P03",
                "role": "closing",
                "claim": "Ship only what passed the checks.",
                "evidence": [],
                "anchor": "one line + three chips",
                "layout": "closing",
                "motion": "waves",
                "notes": "",
                "content": {
                    "eyebrow": "CLOSING",
                    "title": "Ship only what passed the checks.",
                    "chips": ["editable", "evidence", "checked"],
                },
            },
        ],
    }
    (ws / "deck.json").write_text(
        json.dumps(deck, ensure_ascii=False, indent=2) + "\n", encoding="utf-8"
    )


def write_ledgers(ws: Path) -> None:
    (ws / "fact-ledger.md").write_text(
        "# Fact Ledger — Smoke Test\n\n"
        "| id | claim | value | source | checked |\n"
        "|---|---|---|---|---|\n"
        "| F01 | pipeline exists | n/a | fixture | 2026-12-07 |\n",
        encoding="utf-8",
    )
    (ws / "storyboard.md").write_text(
        "# Storyboard — Smoke Test\n\n"
        "## P01 Cover\n"
        "- claim: Smoke test: the pipeline runs end to end.\n"
        "- evidence: F01\n"
        "- role: cover\n"
        "- layout: cover-split\n"
        "\n"
        "## P02 Thesis\n"
        "- claim: Build the structure before the slides.\n"
        "- evidence: F01\n"
        "- role: thesis\n"
        "- layout: statement-rows\n"
        "\n"
        "## P03 Closing\n"
        "- claim: Ship only what passed the checks.\n"
        "- evidence:\n"
        "- role: closing\n"
        "- layout: closing\n",
        encoding="utf-8",
    )


def main() -> int:
    with tempfile.TemporaryDirectory(prefix="ppt-studio-smoke-") as tmp:
        root = Path(tmp) / "workspaces"
        run("init", "--title", "Smoke Test", "--slug", "smoke", "--root", str(root), "--pages", "3")
        ws = root / "smoke"

        write_ledgers(ws)
        write_deck(ws)

        run("plan", "--workspace", str(ws))
        run("build", "--workspace", str(ws), "--engine", "native", "--sample")
        run("build", "--workspace", str(ws), "--engine", "native")
        run("qa", "--workspace", str(ws))
        run("pack", "--workspace", str(ws))

        run_json = json.loads((ws / "run.json").read_text(encoding="utf-8"))
        assert run_json["status"] == "packed", run_json["status"]
        assert "版式设计" in (ws / "qa-report.md").read_text(encoding="utf-8")

        zip_path = ws / "deliver" / "smoke-v0.2.0.zip"
        assert zip_path.is_file(), zip_path
        with zipfile.ZipFile(zip_path) as z:
            bad = z.testzip()
            assert bad is None, f"corrupt zip entry: {bad}"
            names = set(z.namelist())
            assert "deck/smoke.pptx" in names, names
            assert "qa-report.md" in names, names
            archived_run = json.loads(z.read("run.json"))
            assert archived_run["status"] == "packed"
            assert "deliver" not in archived_run

        digest = hashlib.sha256(zip_path.read_bytes()).hexdigest()
        assert digest == run_json["deliver"]["sha256"]
        print(f"smoke ok: {zip_path.name} {zip_path.stat().st_size} bytes")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
