#!/usr/bin/env python3
"""Unit tests for the deterministic design checks in qa_inspect."""

from __future__ import annotations

import json
import sys
import tempfile
import unittest
from pathlib import Path

from pptx import Presentation
from pptx.util import Inches

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))

import qa_inspect  # noqa: E402


def _deck(path: Path, page_count: int = 1, content: dict | None = None) -> Path:
    deck = {
        "meta": {"page_count": page_count},
        "pages": [{"content": content or {}} for _ in range(page_count)],
    }
    path.write_text(json.dumps(deck, ensure_ascii=False), encoding="utf-8")
    return path


def _box(slide, left: float, top: float, width: float, height: float, text: str):
    shape = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    shape.text_frame.text = text
    return shape


class DesignChecksTest(unittest.TestCase):
    def setUp(self) -> None:
        self.tmp = tempfile.TemporaryDirectory(prefix="qa-design-")
        self.root = Path(self.tmp.name)

    def tearDown(self) -> None:
        self.tmp.cleanup()

    def test_overlapping_text_boxes_warn(self) -> None:
        prs = Presentation()
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        _box(slide, 1, 1, 4, 1, "第一段文字，足够长")
        _box(slide, 1, 1, 4, 1, "第二段文字，也足够长")
        pptx = self.root / "overlap.pptx"
        prs.save(pptx)
        report = qa_inspect.inspect(str(pptx), str(_deck(self.root / "deck.json")))
        self.assertTrue(
            any("design: text boxes" in item and "overlap" in item for item in report["warnings"]),
            report["warnings"],
        )

    def test_orphan_punctuation_warns(self) -> None:
        prs = Presentation()
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        _box(slide, 1, 1, 4, 2, "有效内容\n。")
        pptx = self.root / "orphan.pptx"
        prs.save(pptx)
        report = qa_inspect.inspect(str(pptx), str(_deck(self.root / "deck.json")))
        self.assertTrue(
            any("orphan punctuation" in item for item in report["warnings"]),
            report["warnings"],
        )

    def test_text_leaving_slide_warns(self) -> None:
        prs = Presentation()
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        _box(slide, 9.5, 1, 2, 1, "超出右边界的文字")
        pptx = self.root / "offslide.pptx"
        prs.save(pptx)
        report = qa_inspect.inspect(str(pptx), str(_deck(self.root / "deck.json")))
        self.assertTrue(
            any("leaves the slide" in item for item in report["warnings"]),
            report["warnings"],
        )

    def test_duplicate_top_label_warns(self) -> None:
        prs = Presentation()
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        _box(slide, 1, 1, 4, 1, "正文")
        pptx = self.root / "label.pptx"
        prs.save(pptx)
        deck = _deck(self.root / "deck.json", content={"eyebrow": "G1", "doc_label": "G1"})
        report = qa_inspect.inspect(str(pptx), str(deck))
        self.assertTrue(
            any("duplicate top label" in item for item in report["warnings"]),
            report["warnings"],
        )

    def test_no_wrap_clipping_warns(self) -> None:
        prs = Presentation()
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        shape = _box(slide, 1, 1, 1.2, 0.4, "This line is deliberately much too long")
        shape.text_frame.word_wrap = False
        pptx = self.root / "nowrap.pptx"
        prs.save(pptx)
        report = qa_inspect.inspect(str(pptx), str(_deck(self.root / "deck.json")))
        self.assertTrue(
            any("word_wrap=False" in item for item in report["warnings"]),
            report["warnings"],
        )

    def test_clean_deck_has_no_design_warnings(self) -> None:
        prs = Presentation()
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        _box(slide, 1, 1, 4, 0.6, "标题")
        _box(slide, 1, 2, 4, 0.6, "正文")
        pptx = self.root / "clean.pptx"
        prs.save(pptx)
        report = qa_inspect.inspect(str(pptx), str(_deck(self.root / "deck.json")))
        self.assertFalse(
            [item for item in report["warnings"] if "design:" in item],
            report["warnings"],
        )


if __name__ == "__main__":
    unittest.main()
