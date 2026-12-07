#!/usr/bin/env python3
"""PPTX structure and text-overflow inspection for ppt-studio.

This is a fast, deterministic check. It does not replace opening the deck in
PowerPoint; it catches the expensive mistakes early: wrong page count, empty
slides, leftover placeholders, and text frames that are very likely to spill.
"""

from __future__ import annotations

import argparse
import json
import math
import re
import sys
from pathlib import Path
from typing import Any

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.util import Emu

PLACEHOLDER_RE = re.compile(r"(\{\{|TODO|TBD|Lorem ipsum|待补|占位|XXX|xxxx)", re.I)


def _run_size(run) -> float:
    if run.font.size is not None:
        return float(run.font.size.pt)
    return 0.0


def _text_width_pt(text: str, size: float) -> float:
    """Approximate rendered width in points (CJK ~ 1em, ASCII ~ 0.55em)."""
    if size <= 0:
        return 0.0
    w = 0.0
    for ch in text:
        if ord(ch) > 0x2E80:
            w += size * 0.98
        elif ch in "il.,:;'|!":
            w += size * 0.30
        elif ch in "MW@#%&":
            w += size * 0.85
        else:
            w += size * 0.55
    return w


def _paragraph_need_in(p, box_w_in: float, default_size: float) -> tuple[float, float]:
    text = "".join(r.text for r in p.runs)
    if not text:
        return 0.0, 0.0
    sizes = [_run_size(r) for r in p.runs if _run_size(r) > 0]
    size = max(sizes) if sizes else default_size
    if size <= 0:
        size = 18.0
    width_pt = max(1.0, box_w_in * 72.0)
    text_w = _text_width_pt(text, size)
    lines = max(1, math.ceil(text_w / width_pt))
    # line spacing: explicit float, or 1.2 default
    ls = p.line_spacing if isinstance(p.line_spacing, float) else 1.2
    need = lines * size * ls / 72.0
    max_size = size
    return need, max_size


def inspect(pptx_path: str, deck_path: str | None = None) -> dict[str, Any]:
    pptx_path = Path(pptx_path)
    errors: list[str] = []
    warnings: list[str] = []
    pages: list[dict[str, Any]] = []

    prs = Presentation(str(pptx_path))
    slides = list(prs.slides)
    if not slides:
        errors.append("PPTX has 0 slides")

    expected = None
    if deck_path:
        try:
            deck = json.loads(Path(deck_path).read_text(encoding="utf-8"))
            expected = int(deck.get("meta", {}).get("page_count", 0)) or None
        except Exception as exc:
            errors.append(f"cannot parse deck.json: {exc}")

    if expected is not None and expected != len(slides):
        errors.append(f"page_count mismatch: deck.json={expected}, pptx={len(slides)}")

    titles: list[str] = []
    for idx, slide in enumerate(slides, 1):
        shapes = list(slide.shapes)
        text_frames = 0
        pictures = 0
        chars = 0
        big_texts: list[str] = []
        page_warnings: list[str] = []
        page_errors: list[str] = []

        for sh in shapes:
            if sh.shape_type == MSO_SHAPE_TYPE.PICTURE:
                pictures += 1
            if getattr(sh, "has_text_frame", False) and sh.has_text_frame:
                tf = sh.text_frame
                text = tf.text or ""
                if text.strip():
                    text_frames += 1
                    chars += len(text)
                    if PLACEHOLDER_RE.search(text):
                        page_errors.append(f"placeholder text found: {text[:60]!r}")
                    if len(text) >= 6:
                        big_texts.append(text.strip().splitlines()[0][:80])
                    # overflow estimate per paragraph
                    try:
                        box_w_in = float(sh.width) / 914400.0
                        box_h_in = float(sh.height) / 914400.0
                    except Exception:
                        continue
                    needs = []
                    max_size = 0.0
                    for p in tf.paragraphs:
                        need, size = _paragraph_need_in(p, box_w_in, 18.0)
                        needs.append(need)
                        max_size = max(max_size, size)
                    total_need = sum(needs) if needs else 0.0
                    # only warn on substantial blocks, generous 1.25x threshold
                    if total_need > box_h_in * 1.25 and chars > 8 and max_size >= 9:
                        page_warnings.append(
                            f"possible overflow: need≈{total_need:.2f}in > box={box_h_in:.2f}in "
                            f"({max_size:.0f}pt, {len(text)} chars)"
                        )

        if text_frames == 0 and pictures == 0:
            page_errors.append("empty slide: no text and no picture")
        if text_frames == 0 and pictures > 0:
            page_warnings.append("image-only slide: editable text is absent")
        if big_texts:
            # heuristic: first text with >= 20 chars is most likely the title
            title = next((t for t in big_texts if len(t) >= 6), big_texts[0])
            titles.append(title)

        for e in page_errors:
            errors.append(f"P{idx:02d}: {e}")
        for w in page_warnings:
            warnings.append(f"P{idx:02d}: {w}")
        pages.append({
            "page": idx,
            "shapes": len(shapes),
            "text_frames": text_frames,
            "pictures": pictures,
            "chars": chars,
            "errors": page_errors,
            "warnings": page_warnings,
        })

    # duplicate title warning
    seen = {}
    for i, t in enumerate(titles, 1):
        if t in seen:
            warnings.append(f"duplicate title text: P{seen[t]:02d} and P{i:02d}: {t!r}")
        else:
            seen[t] = i

    return {
        "pptx": str(pptx_path),
        "slides": len(slides),
        "expected_pages": expected,
        "errors": errors,
        "warnings": warnings,
        "pages": pages,
        "stats": {
            "slides": len(slides),
            "shapes": sum(len(list(s.shapes)) for s in slides),
            "pictures": sum(p["pictures"] for p in pages),
            "text_frames": sum(p["text_frames"] for p in pages),
        },
    }


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="Inspect PPTX structure and likely text overflow")
    ap.add_argument("pptx")
    ap.add_argument("--deck")
    ap.add_argument("--json")
    ap.add_argument("--strict", action="store_true")
    args = ap.parse_args(argv)
    try:
        report = inspect(args.pptx, args.deck)
    except Exception as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 2
    if args.json:
        Path(args.json).write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"slides={report['slides']} errors={len(report['errors'])} warnings={len(report['warnings'])}")
    for e in report["errors"]:
        print(f"ERROR {e}")
    for w in report["warnings"]:
        print(f"WARN  {w}")
    if report["errors"] or (args.strict and report["warnings"]):
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
