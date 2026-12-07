#!/usr/bin/env python3
"""Native baseline engine for ppt-studio.

Reads a deck.json that is compatible with ppt-director's lint contract and
renders a clean, editable 16:9 PPTX using six layouts.

This is deliberately a *baseline*: structure, hierarchy, editable text and a
consistent visual system. High-end visual work belongs to ppt-effect-studio /
ppt-master, then comes back through pptflow qa.
"""

from __future__ import annotations

import json
import os
import sys
from pathlib import Path
from typing import Any

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt
from pptx.oxml.xmlchemy import OxmlElement

# ---- tokens ---------------------------------------------------------------

PAPER = RGBColor(0xF4, 0xF0, 0xE6)
INK = RGBColor(0x17, 0x17, 0x17)
PURPLE = RGBColor(0x6C, 0x4C, 0xF1)
WHITE = RGBColor(0xFB, 0xF9, 0xF3)
MUTED = RGBColor(0x7A, 0x74, 0x68)
LINE = RGBColor(0xD8, 0xD1, 0xC2)
DARK_MUTED = RGBColor(0xB8, 0xB1, 0xA2)
DARK_LINE = RGBColor(0x34, 0x33, 0x2D)

SERIF = "Noto Serif SC"
SANS = "Microsoft YaHei"
MONO = "Consolas"
NUM = "Bahnschrift"

SW, SH = 13.333, 7.5


# ---- primitives -----------------------------------------------------------

def _set_run_font(run, name: str, size: float, color: RGBColor, bold=False, spacing=None):
    run.font.name = name
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color
    rPr = run._r.get_or_add_rPr()
    for tag in ("a:ea", "a:cs"):
        el = rPr.find(qn(tag))
        if el is None:
            el = OxmlElement(tag)
            rPr.append(el)
        el.set("typeface", name)
    if spacing is not None:
        rPr.set("spc", str(int(spacing)))


def add_text(slide, x, y, w, h, s, size=14, color=INK, font=SANS, bold=False,
             align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, line=None, spacing=None):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = 0
    tf.margin_right = 0
    tf.margin_top = 0
    tf.margin_bottom = 0
    tf.vertical_anchor = anchor
    lines = str(s).split("\n") if s is not None else [""]
    for i, line_text in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.space_before = Pt(0)
        p.space_after = Pt(0)
        if line is not None:
            p.line_spacing = line
        run = p.add_run()
        run.text = line_text
        _set_run_font(run, font, size, color, bold, spacing)
    return tb


def add_rect(slide, x, y, w, h, color, line=None, line_w=0.75, shape=MSO_SHAPE.RECTANGLE):
    sp = slide.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
    sp.fill.solid()
    sp.fill.fore_color.rgb = color
    if line is None:
        sp.line.fill.background()
    else:
        sp.line.color.rgb = line
        sp.line.width = Pt(line_w)
    sp.shadow.inherit = False
    return sp


def add_line(slide, x1, y1, x2, y2, color=LINE, width=1.0):
    ln = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1), Inches(x2), Inches(y2))
    ln.line.color.rgb = color
    ln.line.width = Pt(width)
    return ln


def blank(prs: Presentation):
    return prs.slides.add_slide(prs.slide_layouts[6])


def bg(slide, color: RGBColor):
    add_rect(slide, 0, 0, SW, SH, color)


def top_meta(slide, left, right, dark=False):
    c = DARK_MUTED if dark else MUTED
    add_text(slide, 0.78, 0.38, 5.0, 0.22, left, 8, c, MONO, spacing=100)
    add_text(slide, 8.3, 0.38, 4.3, 0.22, right, 8, c, MONO, align=PP_ALIGN.RIGHT, spacing=100)


def page_no(slide, n, dark=False, y=7.08, x=12.15):
    add_text(slide, x, y, 0.45, 0.2, f"{n:02d}", 8, DARK_MUTED if dark else MUTED,
             MONO, align=PP_ALIGN.RIGHT)


def eyebrow(slide, s, y=0.95, color=PURPLE):
    add_text(slide, 0.78, y, 8.0, 0.22, s, 9, color, MONO, bold=True, spacing=120)


def source(slide, s, dark=False):
    add_text(slide, 0.78, 6.95, 9.0, 0.22, s, 8, DARK_MUTED if dark else MUTED, SANS)


def _metrics(slide, metrics, x, y, w, gap=1.45, dark=True):
    for i, m in enumerate(metrics):
        yy = y + i * gap
        add_text(slide, x, yy, w, 0.5, str(m.get("value", "")), 30,
                 WHITE if dark else INK, NUM, bold=True)
        add_text(slide, x, yy + 0.52, w, 0.24, str(m.get("label", "")), 9.5,
                 DARK_MUTED if dark else MUTED, SANS)
        add_line(slide, x, yy + 1.13, x + w, yy + 1.13, DARK_LINE if dark else LINE, 0.6)


# ---- layouts --------------------------------------------------------------

def layout_cover_split(slide, page, meta):
    c = page.get("content", {})
    bg(slide, PAPER)
    top_meta(slide, c.get("doc_label", "DECK / PPT-STUDIO"), f"V11 / {meta.get('page_count', 0):02d}")
    add_rect(slide, 8.95, 0, 4.383, SH, INK)
    add_rect(slide, 8.95, 0, 0.055, SH, PURPLE)

    eyebrow(slide, c.get("eyebrow", "PPT STUDIO / 0.1"), 0.95)
    add_text(slide, 0.78, 1.45, 7.6, 1.9, c.get("title", page.get("claim", "")),
             48, INK, SERIF, bold=False, line=1.06)
    if c.get("subtitle"):
        add_text(slide, 0.78, 3.42, 7.4, 0.6, c["subtitle"], 14.5, MUTED, SANS, line=1.5)
    add_text(slide, 0.78, 6.02, 6.8, 0.3, c.get("meta", ""), 8.5, MUTED, MONO, spacing=100)
    add_text(slide, 0.78, 6.62, 7.2, 0.3, c.get("kicker", "可编辑 PPTX · 16:9 · 结构先于装饰"),
             9.5, INK, SANS)

    add_text(slide, 9.43, 0.95, 3.42, 0.22, c.get("panel_label", "AT A GLANCE"), 8,
             DARK_MUTED, MONO, bold=True, spacing=100)
    _metrics(slide, c.get("metrics", [
        {"value": "4", "label": "阶段"},
        {"value": "2", "label": "闸门"},
        {"value": "1", "label": "流水线"},
    ]), 9.43, 1.55, 3.42, gap=1.55)
    if c.get("panel_note"):
        add_text(slide, 9.43, 5.98, 3.42, 0.22, c["panel_note"], 8, DARK_MUTED, SANS)
    page_no(slide, int(page.get("id", "P01")[1:]), dark=True, y=6.58, x=12.4)


def layout_statement_rows(slide, page, meta):
    c = page.get("content", {})
    bg(slide, INK)
    top_meta(slide, c.get("doc_label", "DECK / WORKFLOW"), "STATEMENT", dark=True)
    eyebrow(slide, c.get("eyebrow", "THESIS"), 1.0)
    add_text(slide, 0.78, 1.45, 11.4, 1.1, c.get("title", page.get("claim", "")),
             40, WHITE, SERIF, line=1.08)
    rows = c.get("rows", [])
    y = 2.65
    for i, row in enumerate(rows):
        add_text(slide, 0.78, y, 0.75, 0.35, str(row.get("num", f"{i+1:02d}")), 18,
                 PURPLE, MONO, bold=True)
        add_text(slide, 1.55, y - 0.04, 2.6, 0.42, str(row.get("title", "")), 17,
                 WHITE, SERIF)
        add_text(slide, 4.35, y - 0.02, 8.15, 0.42, str(row.get("body", "")), 11.5,
                 DARK_MUTED, SANS, line=1.35)
        y += 0.95
        add_line(slide, 0.78, y - 0.25, 12.55, y - 0.25, DARK_LINE, 0.6)
    if c.get("note"):
        add_text(slide, 0.78, 6.58, 10.8, 0.28, c["note"], 8.5, DARK_MUTED, SANS)
    page_no(slide, int(page.get("id", "P02")[1:]), dark=True)


def layout_architecture_cols(slide, page, meta):
    c = page.get("content", {})
    bg(slide, PAPER)
    top_meta(slide, c.get("doc_label", "DECK / SYSTEM"), "SYSTEM / LAYERS")
    eyebrow(slide, c.get("eyebrow", "ARCHITECTURE"), 0.95)
    add_text(slide, 0.72, 1.35, 11.5, 0.95, c.get("title", page.get("claim", "")),
             34, INK, SERIF, line=1.08)
    cols = c.get("columns", [])
    x = 0.78
    for col in cols:
        add_rect(slide, x, 2.75, 3.68, 0.035, PURPLE)
        add_text(slide, x, 2.95, 3.5, 0.22, str(col.get("tag", "")), 8,
                 PURPLE, MONO, bold=True, spacing=100)
        add_text(slide, x, 3.28, 3.5, 0.45, str(col.get("title", "")), 19,
                 INK, SERIF)
        add_text(slide, x, 3.86, 3.65, 1.55, str(col.get("body", "")), 11.0,
                 MUTED, SANS, line=1.55)
        x += 4.0
    if c.get("note"):
        add_text(slide, 0.75, 6.3, 10.8, 0.3, c["note"], 8.5, MUTED, SANS)
    page_no(slide, int(page.get("id", "P03")[1:]))


def layout_flow_steps(slide, page, meta):
    c = page.get("content", {})
    bg(slide, PAPER)
    top_meta(slide, c.get("doc_label", "DECK / PIPELINE"), "PIPELINE")
    eyebrow(slide, c.get("eyebrow", "FLOW"), 0.95)
    add_text(slide, 0.72, 1.35, 11.5, 0.95, c.get("title", page.get("claim", "")),
             34, INK, SERIF, line=1.08)
    steps = c.get("steps", [])
    n = max(1, len(steps))
    gap = 11.9 / n
    for i, step in enumerate(steps):
        x = 0.78 + i * gap
        circle = add_rect(slide, x, 2.85, 0.56, 0.56, PURPLE, shape=MSO_SHAPE.OVAL)
        add_text(slide, x, 2.96, 0.56, 0.3, str(step.get("num", f"{i+1:02d}")), 10,
                 WHITE, MONO, bold=True, align=PP_ALIGN.CENTER)
        add_text(slide, x, 3.62, gap - 0.35, 0.32, str(step.get("title", "")), 14,
                 INK, SERIF)
        add_text(slide, x, 3.98, gap - 0.35, 0.9, str(step.get("body", "")), 10,
                 MUTED, SANS, line=1.45)
        if i < n - 1:
            add_line(slide, x + 0.66, 3.13, x + gap - 0.12, 3.13, LINE, 0.9)
    if c.get("note"):
        add_text(slide, 0.75, 6.25, 10.8, 0.3, c["note"], 8.5, MUTED, SANS)
    page_no(slide, int(page.get("id", "P04")[1:]))


def layout_compare_two(slide, page, meta):
    c = page.get("content", {})
    bg(slide, INK)
    top_meta(slide, c.get("doc_label", "DECK / DELIVERY"), "BEFORE / AFTER", dark=True)
    eyebrow(slide, c.get("eyebrow", "COMPARE"), 0.95)
    add_text(slide, 0.72, 1.35, 11.5, 0.95, c.get("title", page.get("claim", "")),
             36, WHITE, SERIF, line=1.08)
    left = c.get("left", {})
    right = c.get("right", {})
    add_text(slide, 0.95, 2.75, 4.6, 1.5, str(left.get("value", "")), 86, WHITE, NUM, bold=True)
    add_text(slide, 1.0, 4.35, 4.4, 0.4, str(left.get("label", "")), 12, DARK_MUTED, SANS)
    add_line(slide, 6.55, 2.6, 6.55, 5.3, DARK_LINE, 1.0)
    add_text(slide, 7.1, 2.75, 4.9, 1.5, str(right.get("value", "")), 86, PURPLE, NUM, bold=True)
    add_text(slide, 7.15, 4.35, 4.7, 0.4, str(right.get("label", "")), 12, DARK_MUTED, SANS)
    if c.get("note"):
        add_text(slide, 0.95, 5.7, 11.4, 0.55, c["note"], 10, DARK_MUTED, SANS, line=1.45)
    page_no(slide, int(page.get("id", "P05")[1:]), dark=True)


def layout_closing(slide, page, meta):
    c = page.get("content", {})
    bg(slide, INK)
    top_meta(slide, c.get("doc_label", "DECK / END"), "END / START", dark=True)
    eyebrow(slide, c.get("eyebrow", "CLOSING"), 1.0)
    add_text(slide, 0.72, 1.55, 11.2, 2.2, c.get("title", page.get("claim", "")),
             50, WHITE, SERIF, line=1.05)
    chips = c.get("chips", [])
    n = max(1, len(chips))
    gap = 0.25
    w = min(3.6, (11.8 - gap * (n - 1)) / n)
    x = 0.78
    for chip in chips:
        sp = add_rect(slide, x, 4.9, w, 0.62, INK, line=PURPLE, line_w=1.0,
                      shape=MSO_SHAPE.ROUNDED_RECTANGLE)
        add_text(slide, x + 0.12, 5.04, w - 0.24, 0.3, str(chip), 11, WHITE, SANS,
                 align=PP_ALIGN.CENTER)
        x += w + gap
    if c.get("note"):
        add_text(slide, 0.85, 6.15, 10.5, 0.3, c["note"], 8.5, DARK_MUTED, SANS)
    page_no(slide, int(page.get("id", "P06")[1:]), dark=True)


LAYOUTS = {
    "cover-split": layout_cover_split,
    "statement-rows": layout_statement_rows,
    "architecture-cols": layout_architecture_cols,
    "flow-steps": layout_flow_steps,
    "compare-two": layout_compare_two,
    "closing": layout_closing,
}


# ---- entry ----------------------------------------------------------------

def build_deck(spec_path: str, out_path: str, sample: bool = False) -> str:
    spec_path = Path(spec_path)
    deck = json.loads(spec_path.read_text(encoding="utf-8"))
    meta = deck.get("meta", {})
    pages = deck.get("pages", [])
    if not isinstance(pages, list) or not pages:
        raise ValueError("deck.json: pages must be a non-empty array")

    prs = Presentation()
    prs.slide_width = Inches(SW)
    prs.slide_height = Inches(SH)
    prs.core_properties.title = str(meta.get("title", "PPT Studio deck"))
    prs.core_properties.author = "PPT Studio"
    prs.core_properties.subject = str(meta.get("occasion", ""))

    use = pages[:2] if sample else pages
    for i, page in enumerate(use, 1):
        layout = str(page.get("layout", ""))
        if layout not in LAYOUTS:
            raise ValueError(
                f"pages[{i}].layout='{layout}' is not supported by native engine. "
                f"Supported: {', '.join(sorted(LAYOUTS))}"
            )
        slide = blank(prs)
        LAYOUTS[layout](slide, page, meta)
        notes = page.get("notes")
        if notes:
            slide.notes_slide.notes_text_frame.text = str(notes)

    out = Path(out_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out))
    return str(out)


def main(argv=None) -> int:
    import argparse
    ap = argparse.ArgumentParser(description="Render a deck.json with the native ppt-studio engine")
    ap.add_argument("deck_json")
    ap.add_argument("--out", required=True)
    ap.add_argument("--sample", action="store_true")
    args = ap.parse_args(argv)
    try:
        path = build_deck(args.deck_json, args.out, sample=args.sample)
    except Exception as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 1
    print(path)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
