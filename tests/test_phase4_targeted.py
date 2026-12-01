"""Targeted unit and integration tests for Phase 4: Table Extraction & Reconstruction."""

import os
from pathlib import Path
import docx
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT
import pymupdf
import pytest

from app.services.engine.analyzer import TableCellData, TableRegion, analyze_page, analyze_page_tables
from app.services.engine.docx_writer import write_pdf_to_docx
from app.services.engine.paddle_adapter import parse_paddle_table_html, parse_paddle_table_to_grid, parse_pp_structure_tables
from app.services.engine.tables import build_docx_table, detect_cell_alignment


def test_detect_cell_alignment():
    """Verify intelligent typographic alignment for numbers, codes, and text."""
    # Right-aligned numeric, currency, percentages, units
    assert detect_cell_alignment("$ 4,820,000", is_header=False) == WD_PARAGRAPH_ALIGNMENT.RIGHT
    assert detect_cell_alignment("28.4 %", is_header=False) == WD_PARAGRAPH_ALIGNMENT.RIGHT
    assert detect_cell_alignment("1,250 req/sec", is_header=False) == WD_PARAGRAPH_ALIGNMENT.RIGHT
    assert detect_cell_alignment("12 ms", is_header=False) == WD_PARAGRAPH_ALIGNMENT.RIGHT
    assert detect_cell_alignment("115", is_header=False) == WD_PARAGRAPH_ALIGNMENT.RIGHT
    assert detect_cell_alignment("10", is_header=False) == WD_PARAGRAPH_ALIGNMENT.RIGHT
    assert detect_cell_alignment("3.0", is_header=False) == WD_PARAGRAPH_ALIGNMENT.RIGHT
    assert detect_cell_alignment("<20", is_header=False) == WD_PARAGRAPH_ALIGNMENT.RIGHT
    assert detect_cell_alignment(">6.0", is_header=False) == WD_PARAGRAPH_ALIGNMENT.RIGHT

    # Centered tags and confusion matrix codes
    assert detect_cell_alignment("15 (TP)", is_header=False) == WD_PARAGRAPH_ALIGNMENT.CENTER
    assert detect_cell_alignment("100 (FP)", is_header=False) == WD_PARAGRAPH_ALIGNMENT.CENTER
    assert detect_cell_alignment("280 (TN)", is_header=False) == WD_PARAGRAPH_ALIGNMENT.CENTER
    assert detect_cell_alignment("5 (FN)", is_header=False) == WD_PARAGRAPH_ALIGNMENT.CENTER
    assert detect_cell_alignment("N/A", is_header=False) == WD_PARAGRAPH_ALIGNMENT.CENTER

    # Left-aligned general text and titles
    assert detect_cell_alignment("Parser Service", is_header=False) == WD_PARAGRAPH_ALIGNMENT.LEFT
    assert detect_cell_alignment("Clinical finding", is_header=True) == WD_PARAGRAPH_ALIGNMENT.LEFT
    assert detect_cell_alignment("Component", is_header=True) == WD_PARAGRAPH_ALIGNMENT.LEFT
    assert detect_cell_alignment("Chest pain present (T+)", is_header=False) == WD_PARAGRAPH_ALIGNMENT.LEFT


def test_build_docx_table_header_and_split_prevention():
    """Verify Word XML contains w:tblHeader and w:cantSplit on table rows."""
    doc = docx.Document()
    data = [
        ["H1", "H2", "H3"],
        ["Val 1", "123", "45.6%"],
        ["Val 2", "789", "89.1%"],
    ]
    table = build_docx_table(doc, cells_data=data, has_header=True)

    # Check tblHeader on row 0
    tr0_xml = table.rows[0]._tr.xml
    assert "tblHeader" in tr0_xml, "Header row must contain w:tblHeader"

    # Check cantSplit on every row
    for r_idx, row in enumerate(table.rows):
        assert "cantSplit" in row._tr.xml, f"Row {r_idx} must contain w:cantSplit"

    # Check shading on header row
    assert "shd" in table.cell(0, 0)._tc.xml
    assert 'w:fill="F2F4F7"' in table.cell(0, 0)._tc.xml

    # Check alignment on data cells
    assert table.cell(1, 0).paragraphs[0].alignment == WD_PARAGRAPH_ALIGNMENT.LEFT
    assert table.cell(1, 1).paragraphs[0].alignment == WD_PARAGRAPH_ALIGNMENT.RIGHT
    assert table.cell(1, 2).paragraphs[0].alignment == WD_PARAGRAPH_ALIGNMENT.RIGHT


def test_build_docx_table_merged_cells():
    """Verify that merged cells (colspan and rowspan) merge correctly in DOCX."""
    doc = docx.Document()
    # 2 rows x 3 cols with cell (0, 1) spanning 2 columns (colspan=2)
    grid = [
        [
            TableCellData(text="Category", row=0, col=0, rowspan=1, colspan=1, is_header=True),
            TableCellData(text="Dual Benchmark", row=0, col=1, rowspan=1, colspan=2, is_header=True),
            TableCellData(text="", row=0, col=2, rowspan=1, colspan=1, is_header=True),
        ],
        [
            TableCellData(text="Test 1", row=1, col=0, rowspan=1, colspan=1, is_header=False),
            TableCellData(text="98.4%", row=1, col=1, rowspan=1, colspan=1, is_header=False),
            TableCellData(text="99.1%", row=1, col=2, rowspan=1, colspan=1, is_header=False),
        ],
    ]
    table = build_docx_table(doc, cell_grid=grid, has_header=True)

    assert len(table.rows) == 2
    assert len(table.columns) == 3

    # In python-docx, merged cells point to the same underlying XML element
    assert table.cell(0, 1)._tc == table.cell(0, 2)._tc
    assert table.cell(0, 1).text.strip() == "Dual Benchmark"
    assert table.cell(1, 1).text.strip() == "98.4%"
    assert table.cell(1, 2).text.strip() == "99.1%"


def test_analyze_page_tables_sample_b():
    """Verify that all 3 tables in sample_b_tables.pdf are detected with accurate rows, cols, and text."""
    pdf_path = Path("tests/samples/sample_b_tables.pdf")
    assert pdf_path.exists()

    doc = pymupdf.open(str(pdf_path))
    tables = analyze_page_tables(doc[0])

    assert len(tables) == 3, f"Expected 3 tables in sample_b_tables.pdf, found {len(tables)}"

    # Table 1: Performance Benchmarks (4 rows x 3 cols)
    t1 = tables[0]
    assert t1.row_count == 4
    assert t1.col_count == 3
    assert t1.cells[0] == ["Component", "Throughput", "Latency"]
    assert "Parser Service" in t1.cells[1][0]
    assert "1,250 req/sec" in t1.cells[1][1] or "1250" in t1.cells[1][1]

    # Table 2: Financial Metrics (4 rows x 3 cols)
    t2 = tables[1]
    assert t2.row_count == 4
    assert t2.col_count == 3
    assert t2.cells[0] == ["Quarter", "Revenue (USD)", "Operating Margin"]
    assert "Q1 2026" in t2.cells[1][0] or "Q1" in t2.cells[1][0]
    assert "4,820,000" in t2.cells[1][1] or "4820000" in t2.cells[1][1]

    # Table 3: Dual-Test Results with Merged Header
    t3 = tables[2]
    assert t3.row_count == 3
    assert t3.has_header is True
    assert t3.cell_grid is not None


def test_analyze_page_tables_hca_pages():
    """Verify detection and cell integrity of tables on HCA Pages 18 and 21."""
    pdf_path = Path("tests/fixtures/HCA_UNIT_2.pdf")
    if not pdf_path.exists():
        pytest.skip("HCA PDF not found in uploads")

    doc = pymupdf.open(str(pdf_path))

    # Page 18: Application / Target Variable table (7 rows x 2 cols verified on HCA_UNIT_2.pdf)
    p18_tables = analyze_page_tables(doc[17])
    assert len(p18_tables) == 1
    t18 = p18_tables[0]
    assert t18.row_count == 7
    assert t18.col_count == 2
    assert "Application" in t18.cells[0][0]
    assert "Blood Sugar Prediction" in t18.cells[1][0]

    # Page 21: Ensemble Methods Table (4 rows x 5 cols verified on HCA_UNIT_2.pdf)
    p21_tables = analyze_page_tables(doc[20])
    assert len(p21_tables) == 1
    t21 = p21_tables[0]
    assert t21.row_count == 4
    assert t21.col_count == 5
    assert "Method" in t21.cells[0][0]
    assert "Description" in t21.cells[0][1]


def test_paddle_adapter_table_grid_parsing():
    """Verify PP-Structure HTML parser extracts cell grid with spans and headers."""
    mock_html = (
        '<table>'
        '<tr><th colspan="2">System Overview</th></tr>'
        '<tr><td>CPU</td><td>16 Cores</td></tr>'
        '<tr><td>RAM</td><td>64 GB</td></tr>'
        '</table>'
    )
    cells_2d, cell_grid, has_header = parse_paddle_table_to_grid(mock_html)
    assert has_header is True
    assert len(cells_2d) == 3
    assert cells_2d[0][0] == "System Overview"
    assert cells_2d[1] == ["CPU", "16 Cores"]

    # Verify cell_grid has colspan=2 on (0, 0)
    assert cell_grid[0][0].colspan == 2
    assert cell_grid[0][0].is_header is True


def test_end_to_end_table_conversion(tmp_path):
    """Verify end-to-end PDF-to-DOCX conversion preserves genuine tables."""
    pdf_path = Path("tests/samples/sample_b_tables.pdf")
    assert pdf_path.exists()

    output_docx = tmp_path / "sample_b_tables_out.docx"
    doc_result = write_pdf_to_docx(str(pdf_path), str(output_docx))

    assert output_docx.exists()
    doc = docx.Document(str(output_docx))
    assert len(doc.tables) >= 3, f"Expected at least 3 Word tables, found {len(doc.tables)}"

    # Check Table 1 properties
    t1 = doc.tables[0]
    assert len(t1.rows) == 4
    assert len(t1.columns) == 3
    assert "tblHeader" in t1.rows[0]._tr.xml
    assert "cantSplit" in t1.rows[1]._tr.xml
