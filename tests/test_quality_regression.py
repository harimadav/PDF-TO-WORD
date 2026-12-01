"""Regression tests ensuring zero fidelity regressions against the test corpus."""

import json
from pathlib import Path
import docx
import pytest
from fastapi.testclient import TestClient

from app.main import app
from app.quality.metrics import evaluate_quality
from app.services.pdf_converter import convert_pdf_to_docx

client = TestClient(app)
SAMPLES_DIR = Path("tests/samples")


def test_quality_sample_two_column(tmp_path):
    """sample_g_two_column must not interleave text and must achieve >= 95% similarity."""
    pdf = SAMPLES_DIR / "sample_g_two_column.pdf"
    out_docx = tmp_path / "sample_g.docx"
    convert_pdf_to_docx(pdf, out_docx)

    assert out_docx.exists()
    assert out_docx.stat().st_size > 0

    item = evaluate_quality(pdf, out_docx)
    assert item.text_similarity >= 0.95
    assert item.verdict != "FAIL"


def test_quality_sample_images_preserved(tmp_path):
    """sample_f_images must preserve all embedded raster images."""
    pdf = SAMPLES_DIR / "sample_f_images.pdf"
    out_docx = tmp_path / "sample_f.docx"
    convert_pdf_to_docx(pdf, out_docx)

    item = evaluate_quality(pdf, out_docx)
    assert item.docx_images == 2
    assert item.image_match is True
    assert item.text_similarity >= 0.95


def test_quality_real_notes_p4(tmp_path):
    """sample_real_notes_p4 must preserve table, diagram image, and reach >= 95% similarity."""
    pdf = SAMPLES_DIR / "sample_real_notes_p4.pdf"
    out_docx = tmp_path / "sample_p4.docx"
    convert_pdf_to_docx(pdf, out_docx)

    item = evaluate_quality(pdf, out_docx)
    assert item.text_similarity >= 0.95
    assert item.table_match is True
    assert item.image_match is True
    assert item.verdict != "FAIL"


def test_quality_tables_structure(tmp_path):
    """sample_b_tables must preserve tables with >= 95% similarity."""
    pdf = SAMPLES_DIR / "sample_b_tables.pdf"
    out_docx = tmp_path / "sample_b.docx"
    convert_pdf_to_docx(pdf, out_docx)

    item = evaluate_quality(pdf, out_docx)
    assert item.text_similarity >= 0.95
    assert item.verdict != "FAIL"


def test_api_report_endpoint():
    """Verify /api/report/{file_id} returns valid conversion quality metadata."""
    pdf = SAMPLES_DIR / "sample_a_headings_paragraphs.pdf"
    with open(pdf, "rb") as f:
        resp = client.post("/api/convert", files={"file": ("sample_a.pdf", f, "application/pdf")})
    assert resp.status_code == 200
    data = resp.json()
    file_id = data["file_id"]

    # Verify custom headers
    assert "x-conversion-engine" in resp.headers
    assert "x-quality-score" in resp.headers
    assert "x-quality-verdict" in resp.headers

    # Query report endpoint
    rep_resp = client.get(f"/api/report/{file_id}")
    assert rep_resp.status_code == 200
    rep_data = rep_resp.json()
    assert rep_data["file_id"] == file_id
    assert "quality_score" in rep_data
    assert "quality_verdict" in rep_data
    assert "engine_used" in rep_data


def test_api_encrypted_pdf_rejection(tmp_path):
    """Encrypted PDFs must return HTTP 422 with informative detail."""
    import pymupdf
    enc_pdf = tmp_path / "encrypted.pdf"
    doc = pymupdf.open()
    page = doc.new_page()
    page.insert_text((50, 50), "Classified confidential text")
    # Save with user and owner passwords
    doc.save(str(enc_pdf), encryption=pymupdf.PDF_ENCRYPT_AES_256, user_pw="secret123", owner_pw="admin123")
    doc.close()

    with open(enc_pdf, "rb") as f:
        resp = client.post("/api/convert", files={"file": ("secret.pdf", f, "application/pdf")})
    assert resp.status_code == 422
    assert "encrypted" in resp.json()["detail"].lower() or "password" in resp.json()["detail"].lower()


def test_quality_browser_printed_ui_design(tmp_path):
    """Browser-printed PDF (Type3/variable fonts) must produce valid fonts, headings, and lists."""
    pdf = SAMPLES_DIR / "sample_ui_design_short.pdf"
    out_docx = tmp_path / "sample_ui_design.docx"
    convert_pdf_to_docx(pdf, out_docx)

    item = evaluate_quality(pdf, out_docx)
    assert item.invalid_font_count == 0
    assert item.tiny_image_count == 0
    assert item.docx_headings > 0
    assert item.docx_numpr_lists > 0
    assert item.text_similarity >= 0.95
    assert item.verdict != "FAIL"

