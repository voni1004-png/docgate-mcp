"""Regression tests for the low_contrast warning (v0.1.1).

Before v0.1.1 the ink detector only counted pixels that differ from the background by more than
60 gray levels, so faint or invisible text was never measured and low_contrast never fired.
All documents here are synthetic and generated inside the test.
"""
from __future__ import annotations

import sys
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))

from docgate_mcp import engine  # noqa: E402

pytest.importorskip("pptx")
pytest.importorskip("docx")


def _slide(path: Path, fg: tuple[int, int, int], bg: tuple[int, int, int] | None = None) -> Path:
    from pptx import Presentation
    from pptx.dml.color import RGBColor
    from pptx.util import Inches, Pt

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    if bg is not None:
        fill = slide.background.fill
        fill.solid()
        fill.fore_color.rgb = RGBColor(*bg)
    box = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(9), Inches(1))
    box.text_frame.text = "Contrast sample text"
    for run in box.text_frame.paragraphs[0].runs:
        run.font.color.rgb = RGBColor(*fg)
        run.font.size = Pt(24)
    prs.save(path)
    return path


def _docx(path: Path, fg: str) -> Path:
    from docx import Document
    from docx.shared import Pt, RGBColor

    doc = Document()
    run = doc.add_paragraph().add_run("Faint text sample")
    run.font.color.rgb = RGBColor.from_string(fg)
    run.font.size = Pt(14)
    doc.save(path)
    return path


def _lint(path: Path, **kw) -> dict:
    res = engine.lint(str(path.resolve()), max_crops=0, **kw)
    assert res["ok"], res
    return res


def _codes(path: Path, **kw) -> dict:
    return _lint(path, **kw)["summary"]["by_code"]


def test_white_text_on_white_slide_warns(tmp_path):
    assert _codes(_slide(tmp_path / "white.pptx", (255, 255, 255))).get("low_contrast") == 1


def test_black_text_on_black_slide_warns(tmp_path):
    assert _codes(_slide(tmp_path / "black.pptx", (0, 0, 0), (0, 0, 0))).get("low_contrast") == 1


def test_dark_gray_text_on_dark_slide_warns(tmp_path):
    assert _codes(_slide(tmp_path / "dark.pptx", (0x30, 0x30, 0x30), (0, 0, 0))).get("low_contrast") == 1


def test_faint_gray_text_in_docx_warns(tmp_path):
    assert _codes(_docx(tmp_path / "faint.docx", "DDDDDD")).get("low_contrast") == 1
    assert _codes(_docx(tmp_path / "white.docx", "FFFFFF")).get("low_contrast") == 1


def test_normal_text_has_no_low_contrast_warning(tmp_path):
    assert "low_contrast" not in _codes(_slide(tmp_path / "black_on_white.pptx", (0, 0, 0)))
    assert "low_contrast" not in _codes(_slide(tmp_path / "white_on_dark.pptx", (0xF0, 0xF0, 0xF0), (0x10, 0x10, 0x10)))
    assert "low_contrast" not in _codes(_docx(tmp_path / "normal.docx", "000000"))


def test_check_contrast_false_disables_warning(tmp_path):
    assert "low_contrast" not in _codes(_slide(tmp_path / "white.pptx", (255, 255, 255)), check_contrast=False)


def test_low_contrast_is_warning_only(tmp_path):
    res = _lint(_slide(tmp_path / "white.pptx", (255, 255, 255)))
    assert res["gate_passed"] is True
    assert all(i["severity"] == "warning" for i in res["issues"] if i["code"] == "low_contrast")


def _slide_sized(path: Path, fg, bg, size_pt: int, text: str = "OK") -> Path:
    from pptx import Presentation
    from pptx.dml.color import RGBColor
    from pptx.util import Inches, Pt

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(*bg)
    box = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(8), Inches(1))
    box.text_frame.text = text
    for run in box.text_frame.paragraphs[0].runs:
        run.font.color.rgb = RGBColor(*fg)
        run.font.size = Pt(size_pt)
    prs.save(path)
    return path


def test_small_dark_text_above_threshold_is_not_flagged(tmp_path):
    # Review finding: anti-aliased edges made 12 pt text with real contrast 1.87-2.19:1 measure below 1.8:1.
    assert "low_contrast" not in _codes(_slide_sized(tmp_path / "a.pptx", (0x55,) * 3, (0x20,) * 3, 12))
    assert "low_contrast" not in _codes(_slide_sized(tmp_path / "b.pptx", (0x3C,) * 3, (0, 0, 0), 12))
    assert "low_contrast" not in _codes(_slide_sized(tmp_path / "c.pptx", (0, 0, 0), (0x3B,) * 3, 12))


def test_very_faint_small_text_is_flagged(tmp_path):
    assert _codes(_slide_sized(tmp_path / "f.pptx", (0xF0,) * 3, (255,) * 3, 16)).get("low_contrast") == 1


def test_tiny_black_text_is_not_flagged(tmp_path):
    assert "low_contrast" not in _codes(_slide_sized(tmp_path / "t.pptx", (0, 0, 0), (255,) * 3, 6, "tiny black text"))


def test_sparse_small_black_glyphs_are_not_flagged(tmp_path):
    # Review finding: sparse glyphs (7 pt '...') cover < 5% of their box and were misread as low contrast.
    assert "low_contrast" not in _codes(_slide_sized(tmp_path / "dots.pptx", (0, 0, 0), (255,) * 3, 7, "..."))
    assert "low_contrast" not in _codes(
        _slide_sized(tmp_path / "spaced.pptx", (0x55,) * 3, (0x20,) * 3, 7, "A                    B"))
