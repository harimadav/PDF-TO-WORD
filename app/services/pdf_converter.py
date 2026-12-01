"""Universal PDF analysis, inspection, and PDF-to-DOCX conversion service.

Converts PDF documents into genuinely editable Word documents (.docx)
with faithful layout, formatting, tables, typography, and content preservation.
"""

import logging
import os
import re
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Dict, List, Optional

import docx
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn
from docx.shared import Inches, Pt
from pdf2docx import Converter
import pymupdf

logger = logging.getLogger(__name__)

# Minimum thresholds to classify a page as containing meaningful text
MIN_PAGE_CHARS = 10
MIN_PAGE_WORDS = 3

# Universal bullet matching pattern (standard bullets, symbols, wingdings codepoints, numbered lists)
BULLET_PREFIX_PATTERN = re.compile(
    r"^[\u2022\u00B7\u25E6\u25AA\u25AB\u25CF\u2013\u2014\uF0B7\uF0A7\uF0D8\-*]\s*|^\d+[\.\)]\s+|^[a-zA-Z][\.\)]\s+"
)

# Field label pattern (e.g., 'Email:', 'Phone:', 'LinkedIn:', 'Address:')
FIELD_LABEL_PATTERN = re.compile(r"^[A-Za-z0-9\s]{2,18}:")


class PDFProcessingError(Exception):
    """Base exception for PDF processing errors."""


class CorruptedPDFError(PDFProcessingError):
    """Raised when PDF cannot be opened or parsed by PyMuPDF."""


class EmptyPDFError(PDFProcessingError):
    """Raised when PDF contains no pages or zero extractable content."""


class ScannedPDFError(PDFProcessingError):
    """Raised when PDF is purely scanned/image-based without extractable text."""


class MixedPDFError(PDFProcessingError):
    """Raised when PDF has a mixture of native text and scanned pages."""


class EncryptedPDFError(PDFProcessingError):
    """Raised when PDF is password-protected or encrypted."""


class PDFPageLimitExceededError(PDFProcessingError):
    """Raised when PDF page count exceeds maximum allowable limit."""


class ConversionError(PDFProcessingError):
    """Raised when the PDF-to-DOCX conversion fails or outputs invalid DOCX."""


@dataclass
class PageAnalysis:
    """Analysis results for a single PDF page."""

    page_number: int
    char_count: int
    word_count: int
    image_count: int
    has_meaningful_text: bool
    is_image_only: bool
    drawing_count: int = 0


@dataclass
class PDFDocumentAnalysis:
    """Document-wide structural and content analysis."""

    total_pages: int
    pages_with_text: int
    pages_image_only: int
    total_chars: int
    total_words: int
    total_images: int
    page_details: List[PageAnalysis]
    total_drawings: int = 0


def analyze_pdf_content(pdf_path: Path) -> PDFDocumentAnalysis:
    """Inspect PDF pages using PyMuPDF and analyze text/image distribution."""
    try:
        doc = pymupdf.open(str(pdf_path))
    except Exception as exc:
        raise CorruptedPDFError(f"Failed to read or parse PDF file: {exc}") from exc

    try:
        if getattr(doc, "is_encrypted", False) or getattr(doc, "needs_pass", False):
            raise EncryptedPDFError("The PDF document is password-protected or encrypted.")

        total_pages = len(doc)
        if total_pages == 0:
            raise EmptyPDFError("The uploaded PDF document contains 0 pages.")

        from app import config
        if total_pages > config.MAX_PAGES:
            raise PDFPageLimitExceededError(
                f"Document contains {total_pages} pages, which exceeds the maximum allowable limit of {config.MAX_PAGES} pages."
            )

        page_analyses: List[PageAnalysis] = []
        total_chars = 0
        total_words = 0
        total_images = 0
        total_drawings = 0
        pages_with_text = 0
        pages_image_only = 0

        for page_idx in range(total_pages):
            page = doc[page_idx]
            raw_text = page.get_text() or ""
            words = re.findall(r"\b\w+\b", raw_text)
            char_count = sum(len(w) for w in words)
            word_count = len(words)
            images = page.get_images()
            image_count = len(images)
            drawings = page.get_drawings()
            drawing_count = len(drawings) if drawings else 0

            has_meaningful_text = (
                char_count >= MIN_PAGE_CHARS and word_count >= MIN_PAGE_WORDS
            )
            is_image_only = (not has_meaningful_text) and (image_count > 0 or drawing_count > 0)

            if has_meaningful_text:
                pages_with_text += 1
            elif is_image_only:
                pages_image_only += 1

            total_chars += char_count
            total_words += word_count
            total_images += image_count
            total_drawings += drawing_count

            page_analyses.append(
                PageAnalysis(
                    page_number=page_idx + 1,
                    char_count=char_count,
                    word_count=word_count,
                    image_count=image_count,
                    has_meaningful_text=has_meaningful_text,
                    is_image_only=is_image_only,
                    drawing_count=drawing_count,
                )
            )

        return PDFDocumentAnalysis(
            total_pages=total_pages,
            pages_with_text=pages_with_text,
            pages_image_only=pages_image_only,
            total_chars=total_chars,
            total_words=total_words,
            total_images=total_images,
            page_details=page_analyses,
            total_drawings=total_drawings,
        )
    finally:
        doc.close()


def validate_pdf_for_phase2(pdf_path: Path) -> PDFDocumentAnalysis:
    """Validate that the PDF contains extractable native text suitable for conversion.

    Rejects:
    - Scanned PDFs without native text (if OCR is disabled)
    - Mixed PDFs (native text + scanned image pages, if OCR is disabled)
    - Truly empty PDFs (no text, images, or drawings)
    """
    analysis = analyze_pdf_content(pdf_path)
    from app import config

    # 1. Completely empty PDF (no text, no images, and no drawings)
    if analysis.total_chars == 0 and analysis.total_images == 0 and analysis.total_drawings == 0:
        raise EmptyPDFError("The uploaded PDF does not contain extractable text, images, or graphical content.")

    # 2. Purely scanned PDF (no pages have meaningful text, and images/drawings are present)
    if analysis.pages_with_text == 0 and (analysis.total_images > 0 or analysis.total_drawings > 0):
        if not config.OCR_ENABLED:
            raise ScannedPDFError(
                "Scanned or image-based PDF detected without extractable native text. "
                "OCR-based conversion is not enabled."
            )

    # 3. Completely empty of both text, images, and drawings
    if analysis.pages_with_text == 0 and analysis.total_images == 0 and analysis.total_drawings == 0:
        raise EmptyPDFError("The uploaded PDF does not contain meaningful extractable text or content.")

    # 4. Mixed PDF (some pages have text, but other pages are purely scanned/image-only)
    if analysis.pages_image_only > 0:
        if not config.OCR_ENABLED:
            raise MixedPDFError(
                f"The document contains a mixture of native text pages ({analysis.pages_with_text}) "
                f"and scanned/image-only pages ({analysis.pages_image_only}). "
                "Mixed PDF processing with OCR is disabled."
            )

    return analysis


def preprocess_pdf_for_conversion(input_pdf_path: Path, temp_pdf_path: Path) -> Path:
    """Safely redact decorative perimeter page borders before conversion.

    When a PDF page has an outer bounding rectangle (spanning >70% of page width/height
    near the page margins), pdf2docx misidentifies it as a giant 1x1 table cell, trapping
    all page contents inside a table and causing staircase nesting, image clipping, and
    misalignment. Redacting these outer perimeter line arts produces clean native paragraphs
    and top-level tables.
    """
    try:
        doc = pymupdf.open(str(input_pdf_path))
    except Exception:
        return input_pdf_path

    try:
        modified = False
        for page in doc:
            page_rect = page.rect
            drawings = page.get_drawings()
            border_rects = []

            for d in drawings:
                r = d["rect"]
                is_horiz_border = (
                    r.width > page_rect.width * 0.7
                    and r.height <= 8
                    and (r.y0 < 45 or r.y1 > page_rect.height - 45)
                )
                is_vert_border = (
                    r.height > page_rect.height * 0.7
                    and r.width <= 8
                    and (r.x0 < 45 or r.x1 > page_rect.width - 45)
                )
                if is_horiz_border or is_vert_border:
                    border_rects.append(r)

            # Only redact when at least 2 perimeter lines form an enclosing border frame
            if len(border_rects) >= 2:
                modified = True
                for r in border_rects:
                    pad_rect = pymupdf.Rect(r.x0 - 1, r.y0 - 1, r.x1 + 1, r.y1 + 1)
                    page.add_redact_annot(pad_rect)
                page.apply_redactions(
                    images=0,
                    text=0,
                    graphics=pymupdf.PDF_REDACT_LINE_ART_REMOVE_IF_TOUCHED,
                )

        if modified:
            doc.save(str(temp_pdf_path))
            return temp_pdf_path
        return input_pdf_path
    except Exception as exc:
        logger.warning("Perimeter border preprocessing failed: %s; using original PDF", exc)
        return input_pdf_path
    finally:
        doc.close()


def flatten_nested_column_tables(table) -> bool:
    """Detect and repair multi-column containers where each column's cell contains stacked

    nested sub-tables (a common pdf2docx failure mode for double-bordered tables).
    Transforms it into a single clean N-row x M-col native Word table with unified borders.
    """
    target_table = table
    if len(table.rows) == 1 and len(table.columns) == 1:
        nested = table.cell(0, 0).tables
        if len(nested) == 1:
            target_table = nested[0]

    if len(target_table.rows) == 1 and len(target_table.columns) > 1:
        cols_subtables = [cell.tables for cell in target_table.rows[0].cells]
        num_rows_per_col = [len(st) for st in cols_subtables]
        max_rows = max(num_rows_per_col) if num_rows_per_col else 0

        if max_rows > 1 and all(n > 0 for n in num_rows_per_col):
            num_cols = len(target_table.columns)

            tbl = OxmlElement("w:tbl")
            tblPr = OxmlElement("w:tblPr")
            tblW = OxmlElement("w:tblW")
            tblW.set(qn("w:w"), "0")
            tblW.set(qn("w:type"), "auto")
            tblPr.append(tblW)

            jc = OxmlElement("w:jc")
            jc.set(qn("w:val"), "center")
            tblPr.append(jc)

            tblBorders = OxmlElement("w:tblBorders")
            for border_name in ["top", "left", "bottom", "right", "insideH", "insideV"]:
                b = OxmlElement(f"w:{border_name}")
                b.set(qn("w:val"), "single")
                b.set(qn("w:sz"), "4")
                b.set(qn("w:space"), "0")
                b.set(qn("w:color"), "000000")
                tblBorders.append(b)
            tblPr.append(tblBorders)
            tbl.append(tblPr)

            tblGrid = OxmlElement("w:tblGrid")
            for _ in range(num_cols):
                gridCol = OxmlElement("w:gridCol")
                gridCol.set(qn("w:w"), "3500")
                tblGrid.append(gridCol)
            tbl.append(tblGrid)

            for r_idx in range(max_rows):
                tr = OxmlElement("w:tr")
                for c_idx in range(num_cols):
                    tc = OxmlElement("w:tc")
                    if r_idx < len(cols_subtables[c_idx]):
                        sub_t = cols_subtables[c_idx][r_idx]
                        paragraphs = sub_t._element.xpath(".//w:p")
                        for p in paragraphs:
                            pPr = p.find(qn("w:pPr"))
                            if pPr is None:
                                pPr = OxmlElement("w:pPr")
                                p.insert(0, pPr)
                            p_jc = pPr.find(qn("w:jc"))
                            if p_jc is None:
                                p_jc = OxmlElement("w:jc")
                                pPr.append(p_jc)
                            p_jc.set(qn("w:val"), "center")
                            tc.append(p)
                    else:
                        tc.append(OxmlElement("w:p"))
                    tr.append(tc)
                tbl.append(tr)

            parent = table._element.getparent()
            if parent is not None:
                try:
                    parent.replace(table._element, tbl)
                    return True
                except (ValueError, Exception):
                    pass
    return False


def repair_ragged_tables(doc: docx.Document) -> None:
    """Repair tables where double vertical borders created a phantom duplicate column.

    In pdf2docx, double vertical borders often cause row 0 to have 2 cells [A, B]
    while subsequent rows have 3 cells [X, phantom_vMerge, Y] where cell 1 has <w:vMerge/>.
    Removing this phantom duplicate cell and updating w:tblGrid restores the table to a clean 2-column grid.
    """
    for tbl in doc.tables:
        has_phantom = False
        for r in tbl.rows:
            try:
                tcs = r._tr.findall(qn("w:tc"))
                if len(tcs) == 3:
                    tcPr = tcs[1].find(qn("w:tcPr"))
                    if tcPr is not None and tcPr.find(qn("w:vMerge")) is not None:
                        if tcs[1].getparent() == r._tr:
                            r._tr.remove(tcs[1])
                            has_phantom = True
            except (ValueError, Exception):
                pass

        if has_phantom:
            try:
                tblGrid = tbl._element.find(qn("w:tblGrid"))
                if tblGrid is not None:
                    gridCols = tblGrid.findall(qn("w:gridCol"))
                    if len(gridCols) == 3 and gridCols[1].getparent() == tblGrid:
                        tblGrid.remove(gridCols[1])
            except (ValueError, Exception):
                pass


def combine_adjacent_split_tables(doc: docx.Document) -> None:
    """Detect and stitch consecutive broken tables that belong together.

    Handles pdf2docx failure patterns for double-bordered tables:
    1. Preceding split header cells (e.g. two 1-cell tables before a 2-col table).
    2. Trailing split footer cells (interrupted by spacer or displaced section text).
    """
    changed = True
    iteration = 0
    while changed and iteration < 150:
        changed = False
        iteration += 1

        tables = list(doc.tables)

        # 1. Preceding split header cells (T_h1, T_h2 before a 2-col table)
        for i in range(len(tables)):
            t_curr = tables[i]
            if len(t_curr.rows) == 0:
                continue

            tcs_0 = t_curr.rows[0]._tr.findall(qn("w:tc"))
            if len(tcs_0) != 2:
                continue

            if i >= 2:
                t_prev1 = tables[i - 2]
                t_prev2 = tables[i - 1]

                tcs_p1 = [r._tr.findall(qn("w:tc")) for r in t_prev1.rows]
                tcs_p2 = [r._tr.findall(qn("w:tc")) for r in t_prev2.rows]

                if (
                    all(len(tcs) == 1 for tcs in tcs_p1)
                    and all(len(tcs) == 1 for tcs in tcs_p2)
                    and len(tcs_p1) == len(tcs_p2)
                    and len(tcs_p1) > 0
                ):
                    p1 = t_prev1._element
                    p2 = t_prev2._element
                    p_curr = t_curr._element

                    between_1_2 = []
                    cur = p1.getnext()
                    while cur is not None and cur != p2:
                        between_1_2.append(cur)
                        cur = cur.getnext()

                    between_2_curr = []
                    cur = p2.getnext()
                    while cur is not None and cur != p_curr:
                        between_2_curr.append(cur)
                        cur = cur.getnext()

                    text_between = [
                        "".join(e.xpath(".//w:t/text()")).strip()
                        for e in between_1_2 + between_2_curr
                    ]

                    if not any(text_between):
                        txt1 = [r.cells[0].text.strip() for r in t_prev1.rows]
                        txt2 = [r.cells[0].text.strip() for r in t_prev2.rows]

                        for r_idx in reversed(range(len(txt1))):
                            new_tr = OxmlElement("w:tr")

                            tc0 = OxmlElement("w:tc")
                            p0 = OxmlElement("w:p")
                            r0 = OxmlElement("w:r")
                            t0 = OxmlElement("w:t")
                            t0.text = txt1[r_idx]
                            r0.append(t0)
                            p0.append(r0)
                            tc0.append(p0)
                            new_tr.append(tc0)

                            tc1 = OxmlElement("w:tc")
                            p1_elem = OxmlElement("w:p")
                            r1 = OxmlElement("w:r")
                            t1 = OxmlElement("w:t")
                            t1.text = txt2[r_idx]
                            r1.append(t1)
                            p1_elem.append(r1)
                            tc1.append(p1_elem)
                            new_tr.append(tc1)

                            first_tr = t_curr._element.find(qn("w:tr"))
                            if first_tr is not None:
                                t_curr._element.insert(t_curr._element.index(first_tr), new_tr)
                            else:
                                t_curr._element.append(new_tr)

                        for e in between_1_2 + [p2] + between_2_curr + [p1]:
                            parent = e.getparent()
                            if parent is not None:
                                try:
                                    parent.remove(e)
                                except (ValueError, Exception):
                                    pass

                        changed = True
                        break

        if changed:
            continue

        # 2. Following split footer cells (T_f1, T_f2 following a 2-col table)
        tables = list(doc.tables)
        for i in range(len(tables)):
            t_curr = tables[i]
            if len(t_curr.rows) == 0:
                continue

            tcs_0 = t_curr.rows[0]._tr.findall(qn("w:tc"))
            if len(tcs_0) != 2:
                continue

            if i + 2 < len(tables):
                t_next1 = tables[i + 1]
                t_next2 = tables[i + 2]

                tcs_n1 = [r._tr.findall(qn("w:tc")) for r in t_next1.rows]
                tcs_n2 = [r._tr.findall(qn("w:tc")) for r in t_next2.rows]

                if (
                    all(len(tcs) == 1 for tcs in tcs_n1)
                    and all(len(tcs) == 1 for tcs in tcs_n2)
                    and len(tcs_n1) == len(tcs_n2)
                    and len(tcs_n1) > 0
                ):
                    p_curr = t_curr._element
                    p1 = t_next1._element
                    p2 = t_next2._element

                    between_curr_1 = []
                    cur = p_curr.getnext()
                    while cur is not None and cur != p1:
                        between_curr_1.append(cur)
                        cur = cur.getnext()

                    between_1_2 = []
                    cur = p1.getnext()
                    while cur is not None and cur != p2:
                        between_1_2.append(cur)
                        cur = cur.getnext()

                    text_curr_1 = [
                        "".join(e.xpath(".//w:t/text()")).strip()
                        for e in between_curr_1
                    ]
                    has_tables_curr_1 = any(e.tag.endswith("tbl") for e in between_curr_1)
                    has_tables_1_2 = any(e.tag.endswith("tbl") for e in between_1_2)
                    displaced_p = [
                        e
                        for e in between_1_2
                        if e.tag.endswith("p") and "".join(e.xpath(".//w:t/text()")).strip()
                    ]

                    # between_curr_1 must not contain displaced section text or tables
                    if (
                        not has_tables_curr_1
                        and not any(text_curr_1)
                        and not has_tables_1_2
                        and len(displaced_p) <= 15
                    ):
                        txt1 = [r.cells[0].text.strip() for r in t_next1.rows]
                        txt2 = [r.cells[0].text.strip() for r in t_next2.rows]

                        for r_idx in range(len(txt1)):
                            new_tr = OxmlElement("w:tr")

                            tc0 = OxmlElement("w:tc")
                            p0 = OxmlElement("w:p")
                            r0 = OxmlElement("w:r")
                            t0 = OxmlElement("w:t")
                            t0.text = txt1[r_idx]
                            r0.append(t0)
                            p0.append(r0)
                            tc0.append(p0)
                            new_tr.append(tc0)

                            tc1 = OxmlElement("w:tc")
                            p1_elem = OxmlElement("w:p")
                            r1 = OxmlElement("w:r")
                            t1 = OxmlElement("w:t")
                            t1.text = txt2[r_idx]
                            r1.append(t1)
                            p1_elem.append(r1)
                            tc1.append(p1_elem)
                            new_tr.append(tc1)

                            t_curr._element.append(new_tr)

                        # Move displaced paragraphs to immediately after the unified table
                        insert_target = t_curr._element
                        for dp in displaced_p:
                            insert_target.addnext(dp)
                            insert_target = dp

                        for e in between_curr_1 + [p1] + between_1_2 + [p2]:
                            if e not in displaced_p:
                                parent = e.getparent()
                                if parent is not None:
                                    try:
                                        parent.remove(e)
                                    except (ValueError, Exception):
                                        pass

                        changed = True
                        break


def clean_table_structures(doc: docx.Document) -> None:
    """Clean and unify tables in the generated DOCX.

    1. Flattens nested column subtables (staircase bug).
    2. Combines adjacent broken tables (split headers and split rows).
    3. Strips completely empty spacer rows and columns caused by double borders.
    """
    # 1. Repair ragged tables with phantom duplicate middle column
    try:
        repair_ragged_tables(doc)
    except Exception:
        pass

    # 2. Flatten nested column subtables
    for table in list(doc.tables):
        try:
            flatten_nested_column_tables(table)
        except Exception:
            pass

    # 3. Combine adjacent split tables (split headers and continuation rows)
    try:
        combine_adjacent_split_tables(doc)
    except Exception:
        pass

    # 3. Remove empty spacer rows and columns safely
    for table in list(doc.tables):
        try:
            if len(table.rows) > 1 and len(table.columns) > 1:
                # Remove empty rows
                for r in list(table.rows):
                    try:
                        if not any(c.text.strip() for c in r.cells):
                            if r._tr.getparent() == table._element:
                                table._element.remove(r._tr)
                    except Exception:
                        pass

                # Remove completely empty columns safely
                if len(table.rows) > 0:
                    tblGrid = table._element.find(qn("w:tblGrid"))
                    for c_i in reversed(range(len(table.columns))):
                        try:
                            col_has_text = any(
                                table.cell(r_i, c_i).text.strip() for r_i in range(len(table.rows))
                            )
                            if not col_has_text:
                                for r in table.rows:
                                    if c_i < len(r.cells):
                                        tc = r.cells[c_i]._tc
                                        if tc is not None and tc.getparent() == r._tr:
                                            r._tr.remove(tc)
                                if tblGrid is not None:
                                    gridCols = tblGrid.findall(qn("w:gridCol"))
                                    if c_i < len(gridCols) and gridCols[c_i].getparent() == tblGrid:
                                        tblGrid.remove(gridCols[c_i])
                        except Exception:
                            pass
        except Exception:
            pass


def fix_bullet_points_and_fonts(doc: docx.Document) -> None:
    """Normalize bullet characters and fix font mappings.

    When pdf2docx assigns Symbol/Wingdings font to Unicode • (0x2022), Microsoft Word
    cannot resolve the glyph and falls back to an empty square checkbox □.
    Resetting font to standard Unicode font renders a crisp solid round bullet •.
    """
    for r in doc._element.xpath(".//w:r"):
        rFonts = r.xpath(".//w:rFonts")
        t_elems = r.xpath(".//w:t")
        for t in t_elems:
            txt = t.text or ""
            if any(c in txt for c in ["•", "\uf0b7", "□", "\u25aa", "\u25cf", "\u2219", "\u25e6"]):
                cleaned_txt = txt.replace("\uf0b7", "•").replace("□", "•")
                t.text = cleaned_txt
                for rf in rFonts:
                    for attr in ["w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"]:
                        val = rf.get(qn(attr))
                        if val in (
                            "Symbol",
                            "SymbolMT",
                            "Wingdings",
                            "Wingdings 2",
                            "Wingdings 3",
                        ):
                            rf.set(qn(attr), "Arial")


def enhance_converted_docx(docx_path: Path, source_pdf: Optional[Path] = None) -> None:
    """Post-process the generated DOCX to restore accurate document layout, clean formatting,

    and fix OpenXML discrepancies introduced during raw PDF parsing.
    Operates purely through dynamic structural and geometric detection without hardcoded text.
    """
    try:
        doc = docx.Document(str(docx_path))
    except Exception as exc:
        logger.warning("Could not open DOCX for post-processing: %s", exc)
        return

    # 1. Clean and reconstruct tables (flatten nested ladders, remove spacer rows/columns)
    clean_table_structures(doc)

    # 2. Fix bullet points and missing glyphs (Symbol font -> Arial/Unicode)
    fix_bullet_points_and_fonts(doc)

    # 3. Inspect source PDF dimensions and graphical divider lines if available
    has_pdf_divider_lines = False
    if source_pdf and source_pdf.exists():
        try:
            pdf_doc = pymupdf.open(str(source_pdf))
            first_page = pdf_doc[0]
            page_w, page_h = first_page.rect.width, first_page.rect.height

            # Detect horizontal separator lines from drawing vector objects on single-page documents
            if len(pdf_doc) == 1:
                h_line_count = 0
                for d in first_page.get_drawings():
                    r = d["rect"]
                    if r.height <= 3.0 and r.width >= page_w * 0.35:
                        h_line_count += 1
                has_pdf_divider_lines = (h_line_count > 0)

                # Sync page dimensions to matching Word sections for single-page documents
                for sec in doc.sections:
                    sec.page_width = Pt(page_w)
                    sec.page_height = Pt(page_h)
                    sec.top_margin = Inches(0.4)
                    sec.bottom_margin = Inches(0.4)
                    sec.left_margin = Inches(0.45)
                    sec.right_margin = Inches(0.45)

            pdf_doc.close()
        except Exception as exc:
            logger.debug("Could not inspect PDF geometry for styling: %s", exc)

    # 4. Fix Hyperlink OpenXML structure (re-parent <w:hyperlink> from <w:r> to <w:p>)
    for p in doc.paragraphs:
        p_elem = p._p
        for r_elem in list(p_elem.findall(qn("w:r"))):
            for hl in list(r_elem.findall(qn("w:hyperlink"))):
                try:
                    if hl.getparent() == r_elem:
                        r_elem.remove(hl)
                        r_elem.addnext(hl)
                except Exception:
                    pass

    # 4b. Fix bogus multi-column sections that squash text into vertical letters
    for sectPr in doc._element.xpath(".//w:sectPr"):
        try:
            cols = sectPr.find(qn("w:cols"))
            if cols is not None:
                col_elems = cols.findall(qn("w:col"))
                has_narrow = any(int(c.get(qn("w:w"), 9999)) < 2500 for c in col_elems)
                if has_narrow:
                    cols.clear()
                    for attr in list(cols.attrib.keys()):
                        del cols.attrib[attr]
            type_elem = sectPr.find(qn("w:type"))
            if type_elem is not None and type_elem.get(qn("w:val")) == "nextColumn":
                if type_elem.getparent() == sectPr:
                    sectPr.remove(type_elem)
        except Exception:
            pass

    # 5. Normalize excessive paragraph right indents (w:ind w:right) that crush text
    for p in doc.paragraphs:
        pPr = p._p.find(qn("w:pPr"))
        if pPr is not None:
            ind = pPr.find(qn("w:ind"))
            if ind is not None:
                r = ind.get(qn("w:right"))
                if r is not None and int(r) > 2500:
                    ind.set(qn("w:right"), "0")

    # 6. Remove completely empty paragraphs with no text and no visual shapes (PRESERVING sectPr!)
    i = 0
    while i < len(doc.paragraphs):
        p = doc.paragraphs[i]
        if not p.text.strip() and not p._p.findall(qn("w:drawing")):
            # PRESERVE paragraphs containing section properties (sectPr)!
            pPr = p._p.find(qn("w:pPr"))
            has_sectPr = pPr is not None and pPr.find(qn("w:sectPr")) is not None
            if has_sectPr:
                i += 1
                continue
            parent = p._p.getparent()
            if parent is not None:
                try:
                    parent.remove(p._p)
                except Exception:
                    i += 1
            else:
                i += 1
        else:
            i += 1

    # 7. Normalize private-use font bullet glyphs and prefixes
    for p in doc.paragraphs:
        for r in p.runs:
            if any(c in r.text for c in ["\uf0b7", "\uf0a7", "\uf0d8"]):
                r.text = re.sub(r"[\uf0b7\uf0a7\uf0d8]", "• ", r.text)
            if r.text.startswith("•") and not r.text.startswith("• "):
                r.text = r.text.replace("•", "• ", 1)

    # 8. Apply clean typography, hanging indents, and dynamic heading borders
    for p in doc.paragraphs:
        t = p.text.strip()
        pf = p.paragraph_format

        # Section Headings: detected dynamically on 1-page resumes with divider lines
        is_heading = t.isupper() and 2 <= len(t) <= 40 and len(t.split()) <= 6 and not t.startswith("•")

        if is_heading:
            pf.space_before = Pt(6)
            pf.space_after = Pt(2)
            pf.line_spacing = 1.0

            if has_pdf_divider_lines:
                pPr = p._p.get_or_add_pPr()
                for old in pPr.findall(qn("w:pBdr")):
                    pPr.remove(old)
                pBdr = parse_xml(
                    '<w:pBdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
                    '<w:bottom w:val="single" w:sz="6" w:space="1" w:color="000000"/>'
                    '</w:pBdr>'
                )
                pPr.append(pBdr)

        # Bullet Points: hanging indent and compact spacing
        elif t.startswith("•") or bool(BULLET_PREFIX_PATTERN.match(t)):
            pf.left_indent = Pt(14)
            pf.first_line_indent = Pt(-14)
            pf.space_before = Pt(0)
            pf.space_after = Pt(1.5)
            pf.line_spacing = 1.05

        # Regular text lines
        elif len(t) > 0:
            pf.space_before = Pt(1)
            pf.space_after = Pt(1)
            pf.line_spacing = 1.05

    # 9. Tables formatting: center alignment and padding
    for table in doc.tables:
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        for row in table.rows:
            for cell in row.cells:
                tcPr = cell._tc.get_or_add_tcPr()
                tcMar = parse_xml(
                    '<w:tcMar xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
                    '<w:top w:w="50" w:type="dxa"/>'
                    '<w:bottom w:w="50" w:type="dxa"/>'
                    '<w:left w:w="100" w:type="dxa"/>'
                    '<w:right w:w="100" w:type="dxa"/>'
                    '</w:tcMar>'
                )
                tcPr.append(tcMar)
                for cell_p in cell.paragraphs:
                    cell_p.paragraph_format.space_before = Pt(1)
                    cell_p.paragraph_format.space_after = Pt(1)
                    cell_p.paragraph_format.line_spacing = 1.0

    # Save enhanced document
    try:
        doc.save(str(docx_path))
    except Exception as exc:
        logger.warning("Could not save enhanced DOCX: %s", exc)


from collections import OrderedDict
import threading

_LATEST_REPORTS: OrderedDict[str, Any] = OrderedDict()
_MAX_CACHED_REPORTS: int = 200
_CACHE_LOCK = threading.Lock()


def _store_report(key: str, report: Any) -> None:
    """Store conversion report with genuine LRU eviction to prevent unbounded memory growth."""
    with _CACHE_LOCK:
        if key in _LATEST_REPORTS:
            _LATEST_REPORTS.move_to_end(key)
        elif len(_LATEST_REPORTS) >= _MAX_CACHED_REPORTS:
            _LATEST_REPORTS.popitem(last=False)
        _LATEST_REPORTS[key] = report


def get_last_conversion_report(key: str) -> Optional[Any]:
    """Retrieve the latest conversion report by path or file identifier with LRU access-order update."""
    with _CACHE_LOCK:
        if key in _LATEST_REPORTS:
            _LATEST_REPORTS.move_to_end(key)
            return _LATEST_REPORTS[key]
        return None


def convert_pdf_to_docx(source_pdf: Path, dest_docx: Path, layout_mode: str = "exact") -> Path:
    """Convert a validated text-based PDF to an editable Word document (.docx).

    Routes through the modular engine router with automatic fallback to enhanced pdf2docx.
    """
    if not source_pdf.exists():
        raise FileNotFoundError(f"Source PDF file does not exist: {source_pdf}")

    from app import config
    from app.services.engine.router import convert_document

    try:
        report = convert_document(
            source_pdf=source_pdf,
            dest_docx=dest_docx,
            engine_mode=config.ENGINE_MODE,
            quality_gate_enabled=config.QUALITY_GATE_ENABLED,
            layout_mode=layout_mode,
        )
        _store_report(str(dest_docx), report)
        _store_report(dest_docx.name, report)
        _store_report(dest_docx.stem, report)
        # Also map by prefix if dest_docx starts with file_id
        parts = dest_docx.stem.split("_")
        if parts:
            _store_report(parts[0], report)

        logger.info(
            "Converted '%s' with engine '%s' (verdict: %s, score: %.1f)",
            source_pdf.name,
            report.engine_used,
            report.quality_verdict,
            report.quality_score,
        )
    except Exception as exc:
        if dest_docx.exists():
            try:
                dest_docx.unlink()
            except OSError:
                pass
        raise ConversionError(f"PDF-to-DOCX conversion failed: {exc}") from exc

    # Verify that the generated DOCX file exists and is non-empty
    if not dest_docx.exists() or dest_docx.stat().st_size == 0:
        if dest_docx.exists():
            try:
                dest_docx.unlink()
            except OSError:
                pass
        raise ConversionError("Conversion completed but produced an empty or missing DOCX file.")

    # Validate generated document with python-docx
    try:
        doc = docx.Document(str(dest_docx))
        _ = len(doc.paragraphs)
    except Exception as exc:
        if dest_docx.exists():
            try:
                dest_docx.unlink()
            except OSError:
                pass
        raise ConversionError(f"Generated DOCX file is corrupted or cannot be read: {exc}") from exc

    return dest_docx
