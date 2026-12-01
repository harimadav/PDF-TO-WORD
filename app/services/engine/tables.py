"""Word table builder and styler using OOXML."""

import logging
import re
from typing import Any, List, Optional
import docx
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor

from app.services.engine.fonts import apply_run_formatting

logger = logging.getLogger(__name__)

NUMERIC_RE = re.compile(
    r"^[<>]?\s*[\$€£¥₹]?\s*-?\d+(?:[,\.]\d+)*(?:\s*%)?$|^\(?\d+(?:[,\.]\d+)*\)?$"
)
UNIT_VALUE_RE = re.compile(
    r"^\s*[\$€£¥₹]?\s*-?\d+(?:[,\.]\d+)*\s*(?:req/sec|ms|s|sec|kg|g|mg|cm|mm|m|km|pts?|points?|pages?|min|hrs?|hours?)\s*$",
    re.IGNORECASE,
)
CODE_OR_TAG_RE = re.compile(
    r"^\s*(?:\(?\s*(?:TP|FP|TN|FN|D\+|D\-|T\+|T\-)\s*\)?|[\+\-–—]|\d+\s*\((?:TP|FP|TN|FN)\)|N/A|NA|Yes|No)\s*$",
    re.IGNORECASE,
)


def detect_cell_alignment(text: str, is_header: bool = False) -> WD_PARAGRAPH_ALIGNMENT:
    """Detect natural typographic alignment for cell content: numbers right, codes center, text left."""
    text_clean = text.strip()
    if not text_clean:
        return WD_PARAGRAPH_ALIGNMENT.LEFT

    if CODE_OR_TAG_RE.match(text_clean):
        return WD_PARAGRAPH_ALIGNMENT.CENTER

    if NUMERIC_RE.match(text_clean) or UNIT_VALUE_RE.match(text_clean):
        return WD_PARAGRAPH_ALIGNMENT.RIGHT

    if is_header:
        return WD_PARAGRAPH_ALIGNMENT.LEFT

    return WD_PARAGRAPH_ALIGNMENT.LEFT


def set_table_borders(
    table,
    border_color: str = "D0D5DD",
    border_sz: str = "4",
    visible_borders: bool = True,
) -> None:
    """Set clean single borders or borderless styling on a Word table via OOXML."""
    tblPr = table._element.xpath("w:tblPr")
    if not tblPr:
        return
    if visible_borders:
        tblBorders = parse_xml(
            f'<w:tblBorders xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            f'<w:top w:val="single" w:sz="{border_sz}" w:space="0" w:color="{border_color}"/>'
            f'<w:left w:val="single" w:sz="{border_sz}" w:space="0" w:color="{border_color}"/>'
            f'<w:bottom w:val="single" w:sz="{border_sz}" w:space="0" w:color="{border_color}"/>'
            f'<w:right w:val="single" w:sz="{border_sz}" w:space="0" w:color="{border_color}"/>'
            f'<w:insideH w:val="single" w:sz="{border_sz}" w:space="0" w:color="{border_color}"/>'
            f'<w:insideV w:val="single" w:sz="{border_sz}" w:space="0" w:color="{border_color}"/>'
            f'</w:tblBorders>'
        )
    else:
        tblBorders = parse_xml(
            '<w:tblBorders xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            '<w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
            '<w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
            '<w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
            '<w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
            '<w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
            '<w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
            '</w:tblBorders>'
        )
    for existing in tblPr[0].findall(qn("w:tblBorders")):
        tblPr[0].remove(existing)
    tblPr[0].append(tblBorders)


def set_cell_margins(cell, top: int = 80, bottom: int = 80, left: int = 140, right: int = 140) -> None:
    """Set inner cell padding in dxa (twips)."""
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = parse_xml(
        f'<w:tcMar xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        f'<w:top w:w="{top}" w:type="dxa"/>'
        f'<w:bottom w:w="{bottom}" w:type="dxa"/>'
        f'<w:left w:w="{left}" w:type="dxa"/>'
        f'<w:right w:w="{right}" w:type="dxa"/>'
        f'</w:tcMar>'
    )
    tcPr.append(tcMar)


def build_docx_table(
    doc: docx.Document,
    cells_data: Optional[List[List[str]]] = None,
    col_widths_pt: Optional[List[float]] = None,
    font_name: str = "Arial",
    font_size_pt: float = 10.0,
    has_header: bool = True,
    cell_grid: Optional[List[List[Any]]] = None,
    visible_borders: bool = True,
) -> docx.table.Table:
    """Create and format a native Word table with clean alignment, cell borders, spans, and padding."""
    if cell_grid and len(cell_grid) > 0:
        num_rows = len(cell_grid)
        num_cols = max(len(row) for row in cell_grid)
    elif cells_data and len(cells_data) > 0:
        num_rows = len(cells_data)
        num_cols = max(len(row) for row in cells_data)
    else:
        return doc.add_table(rows=0, cols=0)

    if num_rows == 0 or num_cols == 0:
        return doc.add_table(rows=0, cols=0)

    table = doc.add_table(rows=num_rows, cols=num_cols)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False

    # Apply borders (or explicit borderless OpenXML markup)
    set_table_borders(table, visible_borders=visible_borders)

    # Multi-page support: Repeat header row on every page
    if has_header and num_rows > 0:
        tr0_pr = table.rows[0]._tr.get_or_add_trPr()
        tr0_pr.append(OxmlElement("w:tblHeader"))

    # Multi-page support: Prevent individual rows from splitting across page breaks
    for row in table.rows:
        tr_pr = row._tr.get_or_add_trPr()
        tr_pr.append(OxmlElement("w:cantSplit"))

    # Merged cells pass (colspans and rowspans)
    merged_covered = set()
    if cell_grid:
        for r in range(num_rows):
            for c in range(min(num_cols, len(cell_grid[r]))):
                item = cell_grid[r][c]
                if not item:
                    continue
                rs = item.get("rowspan", 1) if isinstance(item, dict) else getattr(item, "rowspan", 1)
                cs = item.get("colspan", 1) if isinstance(item, dict) else getattr(item, "colspan", 1)
                item_r = item.get("row", r) if isinstance(item, dict) else getattr(item, "row", r)
                item_c = item.get("col", c) if isinstance(item, dict) else getattr(item, "col", c)

                # Only initiate merge from the declared origin cell
                if item_r == r and item_c == c:
                    if rs > 1 or cs > 1:
                        max_r = min(num_rows - 1, r + rs - 1)
                        max_c = min(num_cols - 1, c + cs - 1)
                        c_start = table.cell(r, c)
                        c_end = table.cell(max_r, max_c)
                        if c_start != c_end:
                            c_start.merge(c_end)
                        for dr in range(max_r - r + 1):
                            for dc in range(max_c - c + 1):
                                if (dr, dc) != (0, 0):
                                    merged_covered.add((r + dr, c + dc))

    # Populate cells
    for r_idx in range(num_rows):
        row = table.rows[r_idx]
        is_header_row = (r_idx == 0 and has_header)

        for c_idx in range(num_cols):
            if (r_idx, c_idx) in merged_covered:
                continue

            cell = row.cells[c_idx]
            set_cell_margins(cell)

            item = None
            if cell_grid and r_idx < len(cell_grid) and c_idx < len(cell_grid[r_idx]):
                item = cell_grid[r_idx][c_idx]

            if item:
                cell_text = item.get("text", "") if isinstance(item, dict) else getattr(item, "text", "")
                is_th = item.get("is_header", is_header_row) if isinstance(item, dict) else getattr(item, "is_header", is_header_row)
            else:
                cell_text = cells_data[r_idx][c_idx] if (cells_data and r_idx < len(cells_data) and c_idx < len(cells_data[r_idx])) else ""
                is_th = is_header_row

            is_bold = is_th or is_header_row

            # Header shading if applicable (only for bordered tables; borderless keeps clean background)
            if is_bold and visible_borders:
                shd = parse_xml(
                    '<w:shd xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
                    'w:fill="F2F4F7"/>'
                )
                cell._tc.get_or_add_tcPr().append(shd)

            # Alignment detection: Right for numeric/units, Center for tags/codes, Left for text
            alignment = detect_cell_alignment(cell_text, is_header=is_th)

            # Format cell paragraph
            p = cell.paragraphs[0]
            p.alignment = alignment
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(1)
            p.paragraph_format.line_spacing = 1.05

            if cell_text:
                run = p.add_run(cell_text)
                apply_run_formatting(
                    run,
                    font_name=font_name,
                    font_size_pt=font_size_pt,
                    is_bold=is_bold,
                )

    # Apply column widths if provided
    if col_widths_pt and len(col_widths_pt) == num_cols:
        for c_idx, w_pt in enumerate(col_widths_pt):
            table.columns[c_idx].width = Inches(w_pt / 72.0)
        for r in table.rows:
            for c_idx, w_pt in enumerate(col_widths_pt):
                r.cells[c_idx].width = Inches(w_pt / 72.0)

    # Add spacing after table
    p_spacer = doc.add_paragraph()
    p_spacer.paragraph_format.space_before = Pt(0)
    p_spacer.paragraph_format.space_after = Pt(4)

    return table
