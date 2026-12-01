"""Unit tests for OCR engine, page classification, and document intelligence."""

import io
from pathlib import Path
from PIL import Image, ImageDraw, ImageFont
import pymupdf
import pytest

from app.services.engine.classifier import (
    PageType,
    classify_page,
    detect_corrupted_text,
    is_background_image,
)
from app.services.engine.extractor import extract_page_images
from app.services.engine.ocr import OCRTextBox, get_ocr_engine, run_ocr_on_page
from app.services.engine.ocr_layout import convert_ocr_boxes_to_lines


def make_test_pdf_with_image(text_on_image: str = "INVOICE #10293") -> Path:
    """Create a temporary PDF with a raster image containing rendered text."""
    img = Image.new("RGB", (600, 300), color=(255, 255, 255))
    draw = ImageDraw.Draw(img)
    draw.text((50, 80), text_on_image, fill=(0, 0, 0))
    draw.text((50, 150), "Total Amount: $450.00", fill=(0, 0, 0))

    img_bytes = io.BytesIO()
    img.save(img_bytes, format="PNG")
    img_data = img_bytes.getvalue()

    doc = pymupdf.open()
    page = doc.new_page(width=595, height=842)
    # Insert image at top of page
    rect = pymupdf.Rect(50, 50, 545, 300)
    page.insert_image(rect, stream=img_data)

    tmp_pdf = Path("scratch/test_ocr_sample.pdf")
    tmp_pdf.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(tmp_pdf))
    doc.close()
    return tmp_pdf


def test_rapid_ocr_singleton():
    """Verify RapidOCR engine is initialized as a functioning singleton."""
    engine = get_ocr_engine()
    assert engine is not None
    engine2 = get_ocr_engine()
    assert engine is engine2


def test_page_classification_scanned():
    """Verify that a page with an image and no native text is classified as SCANNED."""
    pdf_path = make_test_pdf_with_image("SCANNED PAGE TEXT")
    doc = pymupdf.open(str(pdf_path))
    try:
        p_class = classify_page(doc[0])
        assert p_class.page_type == PageType.SCANNED
        assert p_class.ocr_required is True
        assert p_class.image_count >= 1
    finally:
        doc.close()


def test_ocr_text_recognition_on_scanned_page():
    """Verify RapidOCR detects text, coordinates, and high confidence on a scanned page."""
    pdf_path = make_test_pdf_with_image("ACCOUNT STATEMENT 2026")
    doc = pymupdf.open(str(pdf_path))
    try:
        boxes = run_ocr_on_page(doc[0], dpi=150)
        assert len(boxes) >= 1
        recognized_texts = [b.text for b in boxes]
        joined = " ".join(recognized_texts)
        assert "ACCOUNT" in joined or "STATEMENT" in joined or "2026" in joined or "Total" in joined
        assert any(b.confidence >= 0.70 for b in boxes)
        for b in boxes:
            assert len(b.bbox) == 4
            assert b.bbox[2] > b.bbox[0]
            assert b.bbox[3] > b.bbox[1]
    finally:
        doc.close()


def test_ocr_layout_conversion_to_lines():
    """Verify OCRTextBox list converts to TextLineData with bullet and heading flags."""
    sample_boxes = [
        OCRTextBox(text="1. Executive Summary", bbox=(50, 50, 300, 75), confidence=0.98),
        OCRTextBox(text="• First bullet point with information", bbox=(50, 85, 400, 105), confidence=0.95),
        OCRTextBox(text="Regular body text paragraph continuing.", bbox=(50, 115, 450, 135), confidence=0.99),
    ]

    lines, tables = convert_ocr_boxes_to_lines(sample_boxes, body_font_size=11.0)
    assert len(lines) == 3
    assert lines[0].is_bullet is True
    assert lines[1].is_bullet is True
    assert lines[2].is_bullet is False


def test_background_canvas_image_detection():
    """Verify full-page canvas image has is_background=True and is not treated as a content image."""
    doc = pymupdf.open()
    page = doc.new_page(width=595, height=842)

    # Insert a full-page canvas image (595x842)
    img = Image.new("RGB", (595, 842), color=(240, 240, 240))
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    page.insert_image(page.rect, stream=buf.getvalue())

    images = extract_page_images(doc, page)
    assert len(images) == 1
    assert images[0].is_background is True
    doc.close()


def test_corrupted_text_detection():
    """Verify corrupted CMap / PUA character detection."""
    clean_text = "This is a normal English sentence about speech analytics."
    assert detect_corrupted_text(clean_text) is False

    corrupted_text = "\ue001\ue002\ue003\ue004\ue005\ue006\ue007\ue008\ue009 corrupted text"
    assert detect_corrupted_text(corrupted_text) is True
