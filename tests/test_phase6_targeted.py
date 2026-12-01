"""Targeted unit tests for Phase 6 — Column Layout, Pagination, Margins, and Section Fidelity."""

from pathlib import Path
import docx
from docx.enum.section import WD_ORIENT, WD_SECTION_START
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT
from docx.oxml.ns import qn
import pymupdf
import pytest

from app.services.engine.analyzer import analyze_page
from app.services.engine.docx_writer import write_pdf_to_docx
from app.services.engine.extractor import extract_page_text_lines
from app.services.engine.headers_footers import (
    apply_document_headers_footers,
    detect_document_headers_footers,
    is_header_footer_line,
)
from app.services.engine.layout import ElementType, assemble_page_flow, group_lines_into_paragraphs

SAMPLES_DIR = Path("tests/samples")
OUTPUT_DIR = SAMPLES_DIR / "_temp_eval_outputs"
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)


def test_running_header_footer_detection():
    """Verify cross-page detection of repeating header titles and page number footers."""
    sample_i = SAMPLES_DIR / "sample_i_multipage_headers.pdf"
    assert sample_i.exists(), "sample_i_multipage_headers.pdf required"

    doc = pymupdf.open(str(sample_i))
    try:
        hf_info = detect_document_headers_footers(doc)
        assert hf_info.has_headers, "Should detect repeating header pattern"
        assert hf_info.has_footers, "Should detect repeating footer pattern"
        assert "CONFIDENTIAL" in (hf_info.header_text or "")
        assert "27001" in (hf_info.footer_text or "")

        # Verify is_header_footer_line returns True for top header
        page0 = doc[0]
        lines = extract_page_text_lines(page0)
        header_lines = [
            l for l in lines if is_header_footer_line(l.text, l.bbox, page0.rect.height, hf_info)
        ]
        assert len(header_lines) >= 1, "Should filter out the running header line"
        assert "CONFIDENTIAL" in header_lines[0].text
    finally:
        doc.close()


def test_running_header_footer_native_word_placement():
    """Verify running headers/footers are placed in Word section.header/footer and excluded from body."""
    sample_i = SAMPLES_DIR / "sample_i_multipage_headers.pdf"
    out_docx = OUTPUT_DIR / "test_phase6_headers.docx"

    docx_doc = write_pdf_to_docx(sample_i, out_docx)
    sec = docx_doc.sections[0]

    # Verify native Word header
    header_texts = [p.text for p in sec.header.paragraphs if p.text.strip()]
    assert any("CONFIDENTIAL" in txt for txt in header_texts), f"Header missing: {header_texts}"

    # Verify native Word footer
    footer_texts = [p.text for p in sec.footer.paragraphs if p.text.strip()]
    assert any("27001" in txt for txt in footer_texts), f"Footer missing: {footer_texts}"

    # Verify that in document body, CONFIDENTIAL is NOT repeated as a Heading 1
    body_headings = [p.text for p in docx_doc.paragraphs if p.style.name.startswith("Heading")]
    assert not any("CONFIDENTIAL" in h for h in body_headings), (
        f"Repeating header leaked into body headings: {body_headings}"
    )


def test_multi_column_gutter_crossing_and_reading_order():
    """Verify two-column reading order and full-width header detection crossing gutters."""
    sample_g = SAMPLES_DIR / "sample_g_two_column.pdf"
    assert sample_g.exists(), "sample_g_two_column.pdf required"

    doc = pymupdf.open(str(sample_g))
    try:
        page = doc[0]
        structure = analyze_page(page)
        assert structure.column_layout.num_columns >= 2, "Should detect 2 columns"

        lines = extract_page_text_lines(page)
        flow = assemble_page_flow(
            lines=lines,
            columns=structure.column_layout,
            tables_count=0,
            images_count=0,
            table_bboxes=[],
            image_bboxes=[],
            body_font_size=structure.body_font_size,
            page_width=structure.width,
            page_height=structure.height,
        )

        # First element should be the spanning title crossing the gutter
        first_el = flow[0]
        assert first_el.element_type == ElementType.HEADING
        assert first_el.column_index is None, "Spanning title must have column_index=None"
        assert "Two-Column" in first_el.paragraph.lines[0].text

        # Column elements should have column_index 0 and 1
        col0_elements = [e for e in flow if e.column_index == 0]
        col1_elements = [e for e in flow if e.column_index == 1]
        assert len(col0_elements) >= 2, "Column 0 should contain heading and paragraph"
        assert len(col1_elements) >= 2, "Column 1 should contain heading and paragraph"

        # The first element of Column 1 must have is_column_break == True
        assert col1_elements[0].is_column_break, "Column 1 start must have is_column_break=True"
    finally:
        doc.close()


def test_multi_column_native_word_sections():
    """Verify Word document uses native continuous section breaks with w:cols for multi-column content."""
    sample_g = SAMPLES_DIR / "sample_g_two_column.pdf"
    out_docx = OUTPUT_DIR / "test_phase6_columns.docx"

    docx_doc = write_pdf_to_docx(sample_g, out_docx)

    # Document should have at least 2 sections (full-width header section and 2-column section)
    assert len(docx_doc.sections) >= 2, f"Expected >= 2 sections, got {len(docx_doc.sections)}"

    # Check for section with 2 columns
    has_2col_section = False
    for sec in docx_doc.sections:
        cols = sec._sectPr.find(qn("w:cols"))
        if cols is not None and cols.get(qn("w:num")) == "2":
            has_2col_section = True
            break
    assert has_2col_section, "Expected section with w:num='2'"

    # Verify column break run exists in paragraph
    col_break_found = False
    for p in docx_doc.paragraphs:
        for r in p.runs:
            brs = r._r.findall(qn("w:br"))
            for br in brs:
                if br.get(qn("w:type")) == "column":
                    col_break_found = True
                    break
    assert col_break_found, "Expected OpenXML column break run in Column 2 start"


def test_page_orientation_and_dimensions():
    """Verify dynamic page dimensions and orientation changes with NEW_PAGE section break."""
    doc = pymupdf.open()
    try:
        p0 = doc.new_page(width=612, height=792)
        p0.insert_text((72, 72), "Portrait Content")
        p1 = doc.new_page(width=792, height=612)
        p1.insert_text((72, 72), "Landscape Content")

        tmp_pdf = OUTPUT_DIR / "test_mixed_orient.pdf"
        tmp_docx = OUTPUT_DIR / "test_mixed_orient.docx"
        doc.save(str(tmp_pdf))

        docx_doc = write_pdf_to_docx(tmp_pdf, tmp_docx)
        assert len(docx_doc.sections) == 2, f"Expected 2 sections for orientation change, got {len(docx_doc.sections)}"

        sec0 = docx_doc.sections[0]
        sec1 = docx_doc.sections[1]

        assert sec0.orientation == WD_ORIENT.PORTRAIT
        assert round(sec0.page_width.pt) == 612
        assert round(sec0.page_height.pt) == 792

        assert sec1.orientation == WD_ORIENT.LANDSCAPE
        assert round(sec1.page_width.pt) == 792
        assert round(sec1.page_height.pt) == 612
        assert sec1.start_type == WD_SECTION_START.NEW_PAGE
    finally:
        doc.close()


def test_text_alignment_and_block_quotes():
    """Verify justified alignment and block quote left/right indentation."""
    sample_e = SAMPLES_DIR / "sample_e_alignments.pdf"
    assert sample_e.exists(), "sample_e_alignments.pdf required"

    out_docx = OUTPUT_DIR / "test_phase6_alignments.docx"
    docx_doc = write_pdf_to_docx(sample_e, out_docx)

    # Check for justified paragraph
    justified_paras = [p for p in docx_doc.paragraphs if p.alignment == WD_PARAGRAPH_ALIGNMENT.JUSTIFY]
    assert len(justified_paras) >= 1, "Expected at least 1 justified paragraph"
    assert "Justified text" in justified_paras[0].text

    # Check for block quote with left indentation
    indented_paras = [
        p for p in docx_doc.paragraphs
        if p.paragraph_format.left_indent is not None and p.paragraph_format.left_indent.pt >= 15.0
    ]
    assert len(indented_paras) >= 1, "Expected at least 1 indented block quote paragraph"
    assert "Good engineering" in indented_paras[0].text
    assert indented_paras[0].paragraph_format.right_indent is not None
    assert indented_paras[0].paragraph_format.right_indent.pt >= 15.0


def test_dynamic_margin_clamping():
    """Verify margins are dynamically calculated and clamped between 28.8 and 72.0 pt."""
    sample_g = SAMPLES_DIR / "sample_g_two_column.pdf"
    out_docx = OUTPUT_DIR / "test_phase6_margins.docx"

    docx_doc = write_pdf_to_docx(sample_g, out_docx)
    for sec in docx_doc.sections:
        assert 28.0 <= sec.left_margin.pt <= 72.5, f"Left margin out of bounds: {sec.left_margin.pt}"
        assert 28.0 <= sec.right_margin.pt <= 72.5, f"Right margin out of bounds: {sec.right_margin.pt}"
        assert 28.0 <= sec.top_margin.pt <= 72.5, f"Top margin out of bounds: {sec.top_margin.pt}"
        assert 28.0 <= sec.bottom_margin.pt <= 72.5, f"Bottom margin out of bounds: {sec.bottom_margin.pt}"
