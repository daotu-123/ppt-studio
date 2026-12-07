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
ORPHAN_RE = re.compile(r"^[，。、；：！？,.!?;:…—\-]+$")
EMU_PER_IN = 914400.0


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


def _bbox_in(shape) -> tuple[float, float, float, float] | None:
    """Shape box in inches: (left, top, right, bottom). None if unset."""
    try:
        left = float(shape.left) / EMU_PER_IN
        top = float(shape.top) / EMU_PER_IN
        width = float(shape.width) / EMU_PER_IN
        height = float(shape.height) / EMU_PER_IN
    except (TypeError, ValueError):
        return None
    return left, top, left + width, top + height


def _overlap(a: tuple[float, float, float, float],
             b: tuple[float, float, float, float]) -> tuple[float, float, float]:
    """Intersection area and width/height of two boxes, in inches."""
    x1 = max(a[0], b[0])
    y1 = max(a[1], b[1])
    x2 = min(a[2], b[2])
    y2 = min(a[3], b[3])
    if x2 <= x1 or y2 <= y1:
        return 0.0, 0.0, 0.0
    return (x2 - x1) * (y2 - y1), x2 - x1, y2 - y1


def _norm_label(value: Any) -> str:
    return re.sub(r"[\s\|/·•:：\-—_]+", "", str(value or "")).casefold()


def _design_checks(slide, prs, deck_page: dict[str, Any] | None) -> tuple[list[str], list[str]]:
    """Deterministic layout checks that do not need a rendered preview.

    These are warnings, not proof: only PowerPoint knows how a paragraph
    actually wraps. They catch the expensive, repeatable mistakes before a
    human opens every page.
    """
    warnings: list[str] = []
    errors: list[str] = []
    page_w = float(prs.slide_width) / EMU_PER_IN
    page_h = float(prs.slide_height) / EMU_PER_IN
    boxes: list[tuple[str, tuple[float, float, float, float], str]] = []
    seen: set[str] = set()

    for shape in slide.shapes:
        if not getattr(shape, "has_text_frame", False) or not shape.has_text_frame:
            continue
        text = (shape.text_frame.text or "").strip()
        if not text:
            continue
        bbox = _bbox_in(shape)
        if bbox is None:
            continue
        boxes.append((shape.name, bbox, text))

        if bbox[0] < -0.05 or bbox[1] < -0.05 or bbox[2] > page_w + 0.05 or bbox[3] > page_h + 0.05:
            key = f"off-slide:{shape.name}"
            if key not in seen:
                warnings.append(
                    f"design: text box {shape.name!r} leaves the slide "
                    f"({bbox[0]:.2f},{bbox[1]:.2f})-({bbox[2]:.2f},{bbox[3]:.2f}) "
                    f"vs {page_w:.2f}x{page_h:.2f}in"
                )
                seen.add(key)

        for paragraph in shape.text_frame.paragraphs:
            for line in (paragraph.text or "").splitlines():
                token = line.strip()
                if token and len(token) <= 3 and ORPHAN_RE.fullmatch(token):
                    key = f"orphan:{shape.name}:{token}"
                    if key not in seen:
                        warnings.append(
                            f"design: orphan punctuation line {token!r} in {shape.name!r}"
                        )
                        seen.add(key)

            if shape.text_frame.word_wrap is False:
                text = "".join(run.text for run in paragraph.runs)
                sizes = [_run_size(run) for run in paragraph.runs if _run_size(run) > 0]
                size = max(sizes) if sizes else 18.0
                if text and size > 0:
                    box_w_pt = (bbox[2] - bbox[0]) * 72.0
                    if _text_width_pt(text, size) > box_w_pt * 1.05:
                        key = f"no-wrap:{shape.name}:{text[:30]}"
                        if key not in seen:
                            warnings.append(
                                f"design: word_wrap=False text is wider than {shape.name!r}; "
                                "it will clip horizontally"
                            )
                            seen.add(key)

    for i, (name_a, box_a, text_a) in enumerate(boxes):
        area_a = max(0.0, (box_a[2] - box_a[0]) * (box_a[3] - box_a[1]))
        for name_b, box_b, text_b in boxes[i + 1:]:
            area_b = max(0.0, (box_b[2] - box_b[0]) * (box_b[3] - box_b[1]))
            if area_a <= 0 or area_b <= 0:
                continue
            overlap, ow, oh = _overlap(box_a, box_b)
            # Ignore a one-line clip at the edge; flag a real collision.
            if overlap > 0.15 * min(area_a, area_b) and ow > 0.08 and oh > 0.08:
                if len(text_a) > 4 and len(text_b) > 4:
                    warnings.append(
                        f"design: text boxes {name_a!r} and {name_b!r} overlap "
                        f"({ow:.2f}x{oh:.2f}in)"
                    )

    if isinstance(deck_page, dict):
        content = deck_page.get("content")
        if isinstance(content, dict):
            labels = [
                (key, str(content.get(key)).strip())
                for key in ("eyebrow", "doc_label", "kicker")
                if str(content.get(key) or "").strip()
            ]
            for i, (key_a, val_a) in enumerate(labels):
                for key_b, val_b in labels[i + 1:]:
                    a, b = _norm_label(val_a), _norm_label(val_b)
                    if len(a) >= 2 and len(b) >= 2 and (a == b or a in b or b in a):
                        warnings.append(
                            f"design: duplicate top label {key_a}={val_a!r} / {key_b}={val_b!r}"
                        )

    return errors, warnings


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
    deck_data: dict[str, Any] | None = None
    if deck_path:
        try:
            deck_data = json.loads(Path(deck_path).read_text(encoding="utf-8"))
            expected = int(deck_data.get("meta", {}).get("page_count", 0)) or None
        except Exception as exc:
            errors.append(f"cannot parse deck.json: {exc}")
    deck_pages = deck_data.get("pages", []) if isinstance(deck_data, dict) else []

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
                try:
                    _ = sh.image
                except Exception as exc:
                    page_warnings.append(f"unreadable/unsupported picture: {exc}")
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

        deck_page = deck_pages[idx - 1] if idx - 1 < len(deck_pages) else None
        design_errors, design_warnings = _design_checks(slide, prs, deck_page)
        page_errors.extend(design_errors)
        page_warnings.extend(design_warnings)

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
