"""Targeted unit tests for Phase 2: Classification, OCR Routing, Deduplication, and DOCX Integration."""

import io
from pathlib import Path
from PIL import Image, ImageDraw
import pymupdf
import pytest

from app.services.engine.classifier import (
    PageType,
    classify_page,
    is_background_image,
)
from app.services.engine.docx_writer import merge_and_deduplicate_lines, write_pdf_to_docx
from app.services.engine.extractor import TextLineData, TextSpanData


def test_page_classification_digital_native():
    """Verify clean digital text PDF is classified as NATIVE_TEXT without OCR."""
    doc = pymupdf.open()
    page = doc.new_page(width=612, height=792)
    page.insert_text((72, 72), "Modern Software Architecture and Design Patterns for High Availability.")
    
    p_class = classify_page(page)
    doc.close()

    assert p_class.page_type == PageType.NATIVE_TEXT
    assert p_class.ocr_required is False


def test_page_classification_scanned_canvas():
    """Verify page with full-page image and minimal text is classified as SCANNED."""
    doc = pymupdf.open()
    page = doc.new_page(width=612, height=792)
    img = Image.new("RGB", (600, 800), color=(240, 240, 240))
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    page.insert_image(page.rect, stream=buf.getvalue())

    p_class = classify_page(page)
    doc.close()

    assert p_class.page_type == PageType.SCANNED
    assert p_class.ocr_required is True


def test_page_classification_mixed_embedded_diagram():
    """Verify page with native text AND an embedded diagram sub-image is classified as MIXED."""
    doc = pymupdf.open()
    page = doc.new_page(width=612, height=792)
    # Native text
    page.insert_text((72, 72), "Figure 1 illustrates the high-level workflow architecture of our pipeline.")
    # Embedded diagram sub-image (not a background canvas)
    img = Image.new("RGB", (300, 200), color=(100, 150, 200))
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    page.insert_image(pymupdf.Rect(72, 100, 372, 300), stream=buf.getvalue())

    p_class = classify_page(page)
    doc.close()

    assert p_class.page_type == PageType.MIXED
    assert p_class.ocr_required is True


def test_deduplication_exact_and_near_duplicates():
    """Verify merge_and_deduplicate_lines removes overlapping duplicate text while keeping new text."""
    span_native = TextSpanData(
        text="Introduction to Neural Networks",
        font="Calibri",
        size=12.0,
        flags=0,
        color=0,
        bbox=(50.0, 50.0, 300.0, 65.0),
        origin=(50.0, 62.0),
        is_bold=False,
        is_italic=False,
    )
    native_lines = [
        TextLineData(
            text="Introduction to Neural Networks",
            bbox=(50.0, 50.0, 300.0, 65.0),
            spans=[span_native],
            block_idx=0,
        )
    ]

    # OCR produces an overlapping duplicate line, plus a new diagram label
    span_ocr_dup = TextSpanData(
        text="Introduction to Neural Networks",
        font="Calibri",
        size=12.0,
        flags=0,
        color=0,
        bbox=(49.5, 50.2, 301.0, 65.5),
        origin=(49.5, 62.2),
        is_bold=False,
        is_italic=False,
    )
    span_ocr_new = TextSpanData(
        text="Figure 1: Architecture Block Diagram",
        font="Calibri",
        size=10.0,
        flags=0,
        color=0,
        bbox=(50.0, 320.0, 280.0, 335.0),
        origin=(50.0, 332.0),
        is_bold=False,
        is_italic=False,
    )

    ocr_lines = [
        TextLineData(
            text="Introduction to Neural Networks",
            bbox=(49.5, 50.2, 301.0, 65.5),
            spans=[span_ocr_dup],
            block_idx=0,
        ),
        TextLineData(
            text="Figure 1: Architecture Block Diagram",
            bbox=(50.0, 320.0, 280.0, 335.0),
            spans=[span_ocr_new],
            block_idx=1,
        ),
    ]

    merged, dup_count = merge_and_deduplicate_lines(native_lines, ocr_lines)

    assert dup_count == 1
    assert len(merged) == 2
    merged_texts = [l.text for l in merged]
    assert "Introduction to Neural Networks" in merged_texts
    assert "Figure 1: Architecture Block Diagram" in merged_texts


def test_docx_writer_page_stats_tracking(tmp_path):
    """Verify write_pdf_to_docx correctly populates page_stats records."""
    doc = pymupdf.open()
    page = doc.new_page(width=612, height=792)
    page.insert_text((72, 72), "Verification of page statistics tracking.")
    pdf_path = tmp_path / "stats_test.pdf"
    doc.save(str(pdf_path))
    doc.close()

    out_docx = tmp_path / "stats_test.docx"
    page_stats = []
    write_pdf_to_docx(pdf_path, out_docx, page_stats=page_stats)

    assert out_docx.exists()
    assert len(page_stats) == 1
    stat = page_stats[0]
    assert stat["page_number"] == 1
    assert stat["classification"] == "native_text"
    assert stat["native_text_status"] == "EXTRACTED"
    assert stat["final_text_blocks"] >= 1

