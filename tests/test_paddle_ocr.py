"""Unit and integration tests for PaddleOCR and PP-StructureV3 integration."""

import pytest
from pathlib import Path
import pymupdf
import docx

from app.services.engine.paddle_engine import is_paddle_available
from app.services.engine.paddle_adapter import (
    parse_paddle_ocr_boxes,
    parse_paddle_table_html,
    parse_pp_structure_tables,
)
from app.services.engine.analyzer import analyze_page_columns, analyze_page_tables
from app.services.engine.docx_writer import write_pdf_to_docx


def test_paddle_available():
    """Verify PaddleOCR is detected and available."""
    assert is_paddle_available() is True


def test_parse_paddle_ocr_boxes():
    """Verify PaddleOCR box parsing scales pixel coordinates to PDF points."""
    mock_pred = {
        "rec_texts": ["Header Title", "Body text line 1"],
        "rec_scores": [0.99, 0.95],
        "dt_polys": [
            [[72, 72], [288, 72], [288, 108], [72, 108]],
            [[72, 120], [500, 120], [500, 150], [72, 150]],
        ],
    }
    # DPI 144 -> scale = 72 / 144 = 0.5
    boxes = parse_paddle_ocr_boxes(mock_pred, dpi=144, page_number=1)
    assert len(boxes) == 2
    assert boxes[0].text == "Header Title"
    assert boxes[0].bbox == (36.0, 36.0, 144.0, 54.0)
    assert boxes[0].confidence == 0.99
    assert boxes[1].text == "Body text line 1"
    assert boxes[1].bbox == (36.0, 60.0, 250.0, 75.0)


def test_parse_paddle_table_html():
    """Verify parsing table HTML into 2D cell grid."""
    html = "<table><tr><th>Name</th><th>Role</th></tr><tr><td>Alice</td><td>Engineer</td></tr></table>"
    cells = parse_paddle_table_html(html)
    assert len(cells) == 2
    assert cells[0] == ["Name", "Role"]
    assert cells[1] == ["Alice", "Engineer"]


def test_parse_pp_structure_tables():
    """Verify PP-Structure table output parses into TableRegion with physical column widths."""
    mock_res = {
        "table_res_list": [
            {
                "bbox": [100, 200, 500, 400],
                "html": "<table><tr><td>Col1</td><td>Col2 wide</td></tr></table>",
                "cell_box_list": [
                    [100, 200, 200, 250],  # width 100
                    [200, 200, 500, 250],  # width 300
                ],
            }
        ]
    }
    tables = parse_pp_structure_tables(mock_res, dpi=72)
    assert len(tables) == 1
    t = tables[0]
    assert t.col_count == 2
    assert t.row_count == 1
    assert t.cells == [["Col1", "Col2 wide"]]
    assert len(t.col_widths) == 2
    # Widths should reflect 1:3 ratio
    assert t.col_widths[0] < t.col_widths[1]


def test_column_layout_slide_rejection():
    """Verify single-column slides are not falsely split into two columns."""
    sample_path = Path("tests/samples/sample_a_headings_paragraphs.pdf")
    doc = pymupdf.open(str(sample_path))
    col_layout = analyze_page_columns(doc[0])
    doc.close()
    assert col_layout.num_columns == 1


def test_end_to_end_custom_conversion_tables(tmp_path):
    """Verify custom conversion preserves editable tables and physical widths."""
    sample_path = Path("tests/samples/sample_b_tables.pdf")
    out_docx = tmp_path / "test_out_tables.docx"
    doc = write_pdf_to_docx(sample_path, out_docx)

    assert out_docx.exists()
    assert len(doc.tables) >= 2
    # Verify table has content
    assert len(doc.tables[0].rows) >= 3


def test_end_to_end_custom_conversion_scanned(tmp_path):
    """Verify custom conversion converts scanned pages into editable DOCX via OCR."""
    from PIL import Image, ImageDraw
    import io

    # Generate a purely scanned page
    img = Image.new("RGB", (600, 300), color=(255, 255, 255))
    draw = ImageDraw.Draw(img)
    draw.text((50, 60), "INVOICE #99881", fill=(0, 0, 0))
    draw.text((50, 120), "Billed to: Acme Corporation", fill=(0, 0, 0))
    draw.text((50, 180), "Total Due: $1,250.00", fill=(0, 0, 0))

    img_bytes = io.BytesIO()
    img.save(img_bytes, format="PNG")

    scanned_pdf = tmp_path / "scanned_sample.pdf"
    pdf_doc = pymupdf.open()
    page = pdf_doc.new_page(width=595, height=842)
    page.insert_image(pymupdf.Rect(50, 50, 545, 300), stream=img_bytes.getvalue())
    pdf_doc.save(str(scanned_pdf))
    pdf_doc.close()

    out_docx = tmp_path / "test_out_scanned.docx"
    doc = write_pdf_to_docx(scanned_pdf, out_docx)

    assert out_docx.exists()

    # Check that paragraphs were extracted into editable text
    paragraphs_with_text = [p.text.strip() for p in doc.paragraphs if p.text.strip()]
    assert len(paragraphs_with_text) > 0
    full_text = " ".join(paragraphs_with_text).lower()
    assert "invoice" in full_text or "acme" in full_text or len(paragraphs_with_text) >= 2
