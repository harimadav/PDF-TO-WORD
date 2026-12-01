"""Targeted unit tests for Phase 3: Heading Classification, Typography Fidelity, and Paragraph Reconstruction."""

from pathlib import Path
import docx
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT
import pymupdf
import pytest

from app.services.engine.extractor import TextLineData, TextSpanData
from app.services.engine.fonts import apply_run_formatting, int_to_rgb, validate_docx_fonts
from app.services.engine.layout import (
    ElementType,
    classify_line_heading,
    group_lines_into_paragraphs,
)
from app.services.engine.lists import detect_list_item


def make_span(text: str, size: float = 11.0, is_bold: bool = False, is_italic: bool = False, color: int = 0) -> TextSpanData:
    return TextSpanData(
        text=text,
        font="Calibri",
        size=size,
        flags=16 if is_bold else 0,
        is_bold=is_bold,
        is_italic=is_italic,
        color=color,
        bbox=(50.0, 100.0, 50.0 + len(text) * 6.0, 114.0),
        origin=(50.0, 112.0),
    )


def make_line(text: str, spans=None, is_bullet: bool = False, block_idx: int = 0, y0: float = 100.0, h: float = 14.0) -> TextLineData:
    if spans is None:
        spans = [make_span(text)]
    return TextLineData(
        spans=spans,
        bbox=(50.0, y0, 500.0, y0 + h),
        text=text,
        is_bullet=is_bullet,
        block_idx=block_idx,
    )


def test_heading_classification_hierarchy():
    """Verify Heading 1, 2, and 3 are accurately distinguished by font hierarchy and structural cues."""
    body_size = 10.5

    # 1. Major Title / Chapter Header -> Heading 1
    h1_spans = [make_span("CHAPTER 1: INTRODUCTION TO DEEP LEARNING", size=15.5)]
    h1_line = make_line("CHAPTER 1: INTRODUCTION TO DEEP LEARNING", spans=h1_spans, y0=70.0)
    is_h, lvl = classify_line_heading(h1_line, body_font_size=body_size, is_first_line_on_page=True)
    assert is_h is True
    assert lvl == 1

    # 2. Section Header -> Heading 2
    h2_spans = [make_span("Clinical science: Overview", size=12.8, is_bold=True)]
    h2_line = make_line("Clinical science: Overview", spans=h2_spans, y0=120.0)
    is_h, lvl = classify_line_heading(h2_line, body_font_size=body_size)
    assert is_h is True
    assert lvl == 2

    # 3. Numbered Subsection -> Heading 3
    h3_spans = [make_span("1.2.1 Parameter Tuning", size=11.2, is_bold=True)]
    h3_line = make_line("1.2.1 Parameter Tuning", spans=h3_spans, y0=200.0)
    is_h, lvl = classify_line_heading(h3_line, body_font_size=body_size)
    assert is_h is True
    assert lvl == 3


def test_heading_false_positives_filtered():
    """Verify body text, formulas, single characters, and bullet items are NEVER classified as headings."""
    body_size = 10.5

    # A. Regular body sentence ending in a period
    para_spans = [make_span("On a personal level, everyone can relate to better healthcare outcomes.")]
    para_line = make_line("On a personal level, everyone can relate to better healthcare outcomes.", spans=para_spans)
    is_h, _ = classify_line_heading(para_line, body_font_size=body_size)
    assert is_h is False

    # B. Single character or formula variable
    eq_spans = [make_span("e", size=16.0)]
    eq_line = make_line("e", spans=eq_spans)
    is_h, _ = classify_line_heading(eq_line, body_font_size=body_size)
    assert is_h is False

    # C. Mathematical formula
    formula_spans = [make_span("Sn = TP / (TP + FN)", size=14.0)]
    formula_line = make_line("Sn = TP / (TP + FN)", spans=formula_spans)
    is_h, _ = classify_line_heading(formula_line, body_font_size=body_size)
    assert is_h is False

    # D. Bullet line
    bullet_spans = [make_span("Optimizing hospital workflows", size=11.0)]
    bullet_line = make_line("Optimizing hospital workflows", spans=bullet_spans, is_bullet=True)
    is_h, _ = classify_line_heading(bullet_line, body_font_size=body_size, is_list=True)
    assert is_h is False


def test_character_weighted_font_size_jitter_protection():
    """Verify that a single stray large OCR span in an otherwise normal sentence does NOT trigger a heading."""
    body_size = 10.2

    # Sentence has 13 normal spans of size 10.2, but word 'We ' has size 13.5 due to OCR jitter
    spans = [
        make_span("On a personal level, everyone can relate to better healthcare outcomes. ", size=10.2),
        make_span("We ", size=13.5),
        make_span("yearn for better outcomes in our own lives.", size=10.2),
    ]
    full_text = "".join(s.text for s in spans)
    line = make_line(full_text, spans=spans)

    is_h, _ = classify_line_heading(line, body_font_size=body_size)
    assert is_h is False


def test_list_detection_comprehensive():
    """Verify bullet glyphs, dashes, letter 'o' bullets, and numbered items are correctly identified."""
    # Standard bullet
    is_list, ltype, marker, content = detect_list_item("• High availability clustering")
    assert is_list is True
    assert ltype == "bullet"

    # Dash bullet
    is_list, ltype, marker, content = detect_list_item("- Optimizing hospital workflows")
    assert is_list is True
    assert ltype == "bullet"
    assert content == "Optimizing hospital workflows"

    # Double dash bullet
    is_list, ltype, marker, content = detect_list_item("-- In 2020, computers and mobile phones")
    assert is_list is True
    assert ltype == "bullet"

    # Letter 'o' bullet common in PowerPoint
    is_list, ltype, marker, content = detect_list_item("o Access to hardware and software")
    assert is_list is True
    assert ltype == "bullet"
    assert content == "Access to hardware and software"

    # Numbered list
    is_list, ltype, marker, content = detect_list_item("1. First step in data preprocessing")
    assert is_list is True
    assert ltype == "numbered"
    assert content == "First step in data preprocessing"


def test_paragraph_line_wrapping_reconstruction():
    """Verify wrapped lines of a continuous sentence merge into a single FlowParagraph."""
    line1 = make_line(
        "On a personal level, everyone can relate to better healthcare outcomes. We yearn for better",
        y0=100.0,
        h=12.0,
        block_idx=1,
    )
    line2 = make_line(
        "outcomes in our own lives whenever we visit a doctor or a hospital.",
        y0=114.0,
        h=12.0,
        block_idx=1,
    )

    paragraphs = group_lines_into_paragraphs([line1, line2], body_font_size=10.5)
    assert len(paragraphs) == 1
    assert paragraphs[0].element_type == ElementType.PARAGRAPH
    assert len(paragraphs[0].lines) == 2


def test_typography_preservation_and_color(tmp_path):
    """Verify font family mapping, bold, italic, and non-black color are faithfully written into Word runs."""
    doc = docx.Document()
    p = doc.add_paragraph()
    run = p.add_run("Highlighted Warning Text")

    # Hex 0xFF0000 = Red (255, 0, 0)
    color_red = 0xFF0000
    rgb = int_to_rgb(color_red)
    assert rgb == (255, 0, 0)

    apply_run_formatting(
        run,
        font_name="Arial-BoldMT",
        font_size_pt=12.5,
        is_bold=True,
        is_italic=True,
        color_rgb=rgb,
    )

    assert run.font.name == "Arial"
    assert run.bold is True
    assert run.italic is True
    assert run.font.size.pt == 12.5
    assert run.font.color.rgb == docx.shared.RGBColor(255, 0, 0)

    # Verify no invalid font names
    invalid = validate_docx_fonts(doc)
    assert len(invalid) == 0
