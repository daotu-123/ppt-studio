#!/usr/bin/env python3
"""Export every slide of a PPTX to PNG via PowerPoint COM (Windows).

Run with a Python that has pywin32 and a working PowerPoint install, e.g. the
system Python. Do not use the ppt-master virtualenv for this: it normally has
python-pptx but not pywin32.

Example:
  python scripts/export_preview.py \
    --pptx <ws>/deck/<slug>.pptx --out <ws>/preview/full --clean
"""

from __future__ import annotations

import argparse
import sys
from pathlib import Path


def main() -> int:
    ap = argparse.ArgumentParser(description="Export PPTX slides to PNG via PowerPoint COM")
    ap.add_argument("--pptx", required=True, help="path to the .pptx file")
    ap.add_argument("--out", required=True, help="output directory for PNG files")
    ap.add_argument("--width", type=int, default=1600)
    ap.add_argument("--height", type=int, default=900)
    ap.add_argument("--clean", action="store_true", help="delete existing .png/.PNG in --out first")
    args = ap.parse_args()

    pptx = Path(args.pptx).expanduser().resolve()
    out = Path(args.out).expanduser().resolve()
    if not pptx.exists():
        print(f"ERROR: pptx not found: {pptx}", file=sys.stderr)
        return 2
    out.mkdir(parents=True, exist_ok=True)
    if args.clean:
        for pattern in ("*.png", "*.PNG"):
            for f in out.glob(pattern):
                f.unlink()

    try:
        import win32com.client as win32  # type: ignore
    except Exception as exc:
        print(f"ERROR: pywin32 unavailable: {exc}", file=sys.stderr)
        print("Run this script with the system Python that has pywin32.", file=sys.stderr)
        return 2

    app = None
    pres = None
    try:
        app = win32.Dispatch("PowerPoint.Application")
        app.Visible = 1
        pres = app.Presentations.Open(str(pptx), WithWindow=False)
        count = int(pres.Slides.Count)
        pres.Export(str(out), "PNG", args.width, args.height)
        files = sorted([p.name for p in out.glob("*.PNG")] + [p.name for p in out.glob("*.png")])
        print(f"exported {count} slides -> {out}")
        print(f"files={len(files)}")
        for name in files:
            print(name)
        return 0
    finally:
        if pres is not None:
            try:
                pres.Close()
            except Exception:
                pass
        if app is not None:
            try:
                app.Quit()
            except Exception:
                pass


if __name__ == "__main__":
    raise SystemExit(main())
