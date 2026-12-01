"""Targeted quality assurance, security, edge-case, and production readiness tests for Phase 7."""

import io
from pathlib import Path
import zipfile
import docx
from fastapi import HTTPException, Response, UploadFile
import pymupdf
import pytest

from app import config
from app.main import create_application
from app.routes.conversion import (
    convert_pdf,
    download_document,
    get_conversion_report_endpoint,
)
from app.services.pdf_converter import (
    CorruptedPDFError,
    EmptyPDFError,
    EncryptedPDFError,
    _MAX_CACHED_REPORTS,
    _store_report,
    analyze_pdf_content,
    convert_pdf_to_docx,
    get_last_conversion_report,
    validate_pdf_for_phase2,
)
from app.utils.file_handler import (
    find_output_document,
    format_content_disposition,
    generate_file_id,
    get_download_filename,
    sanitize_filename,
    save_file_metadata,
    validate_file_extension,
    validate_file_id,
)

SAMPLES_DIR = Path("tests/samples")
OUTPUT_DIR = SAMPLES_DIR / "_temp_eval_outputs"
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)


def test_empty_pdf_rejection():
    """Verify that completely empty PDFs (no text/drawings/images) are rejected gracefully."""
    doc = pymupdf.open()
    doc.new_page(width=612, height=792)
    empty_pdf = OUTPUT_DIR / "test_empty_blank_page.pdf"
    doc.save(str(empty_pdf))
    doc.close()

    with pytest.raises(EmptyPDFError):
        validate_pdf_for_phase2(empty_pdf)


def test_corrupted_pdf_rejection():
    """Verify that malformed or non-PDF data is rejected as corrupted."""
    corrupt_pdf = OUTPUT_DIR / "test_corrupt.pdf"
    corrupt_pdf.write_bytes(b"%PDF-1.4\nJUNK_DATA_NOT_A_VALID_OBJECT_CORRUPTED_EOF")

    with pytest.raises(CorruptedPDFError):
        validate_pdf_for_phase2(corrupt_pdf)


def test_encrypted_pdf_rejection():
    """Verify that password-protected/encrypted PDFs are rejected with EncryptedPDFError."""
    doc = pymupdf.open()
    page = doc.new_page(width=612, height=792)
    page.insert_text((72, 72), "Confidential Secret Text")

    enc_pdf = OUTPUT_DIR / "test_encrypted.pdf"
    doc.save(
        str(enc_pdf),
        encryption=pymupdf.PDF_ENCRYPT_AES_256,
        user_pw="secret123",
        owner_pw="master456",
    )
    doc.close()

    with pytest.raises(EncryptedPDFError):
        validate_pdf_for_phase2(enc_pdf)


def test_path_traversal_sanitization():
    """Verify that malicious directory traversal filenames are strictly sanitized to basename."""
    malicious_names = [
        "../../../../etc/passwd.pdf",
        "..\\..\\..\\Windows\\System32\\cmd.pdf",
        "/var/log/secret.pdf",
        "C:\\Users\\Admin\\Desktop\\malicious.pdf",
    ]
    for name in malicious_names:
        sanitized = sanitize_filename(name)
        assert "/" not in sanitized
        assert "\\" not in sanitized
        assert ".." not in sanitized
        assert sanitized.endswith(".pdf")


def test_filename_special_characters_and_rfc5987():
    """Verify that filenames with spaces, unicode characters, and symbols generate valid RFC 5987 headers."""
    test_filenames = [
        "Annual Report (Q3 & Q4) — 2026.docx",
        "Résumé_Hélène_Müller_2026.docx",
        "論文_機械学習_Final.docx",
    ]
    for name in test_filenames:
        header = format_content_disposition(name)
        assert "attachment;" in header
        assert 'filename="' in header
        assert "filename*=UTF-8''" in header


def test_file_id_validation_prevents_injection():
    """Verify file_id validator rejects non-alphanumeric or path traversal tokens."""
    assert validate_file_id("valid_id_12345") == "valid_id_12345"
    assert validate_file_id("file-abc-987") == "file-abc-987"

    invalid_ids = [
        "../../etc",
        "id;rm -rf",
        "id with spaces",
        "id*special?",
        "",
        "a" * 100,  # too long
    ]
    for bad_id in invalid_ids:
        with pytest.raises(HTTPException) as exc_info:
            validate_file_id(bad_id)
        assert exc_info.value.status_code == 400


def test_report_cache_lru_bounded_and_access_order():
    """Verify that in-memory report cache stays bounded and updates access order on access (genuine LRU)."""
    # 1. Store frequent_key first
    _store_report("frequent_key", "frequent_data")
    for i in range(_MAX_CACHED_REPORTS - 1):
        _store_report(f"seq_key_{i}", f"data_{i}")

    # 2. Access 'frequent_key' -> moves it to the most-recently-used position
    val = get_last_conversion_report("frequent_key")
    assert val == "frequent_data"

    # 3. Add a new item at capacity -> should evict the oldest unaccessed item (seq_key_0), NOT frequent_key!
    _store_report("new_key", "new_data")

    # seq_key_0 was evicted
    assert get_last_conversion_report("seq_key_0") is None
    # frequent_key was preserved because accessing it updated its LRU order
    assert get_last_conversion_report("frequent_key") == "frequent_data"


def test_fastapi_app_initialization_and_routes():
    """Verify FastAPI application initializes correctly with all required endpoints."""
    app = create_application()
    paths = list(app.openapi().get("paths", {}).keys())

    assert "/" in paths
    assert "/health" in paths
    assert "/api/convert" in paths
    assert "/api/report/{file_id}" in paths
    assert "/api/download/{file_id}" in paths


def test_end_to_end_single_page_conversion():
    """Verify end-to-end conversion workflow on a sample document."""
    sample_a = SAMPLES_DIR / "sample_a_headings_paragraphs.pdf"
    assert sample_a.exists(), "sample_a_headings_paragraphs.pdf required"

    out_docx = OUTPUT_DIR / "test_phase7_sample_a.docx"
    result_docx = convert_pdf_to_docx(sample_a, out_docx)

    assert result_docx.exists()
    assert result_docx.stat().st_size > 0

    doc = docx.Document(str(result_docx))
    assert len(doc.paragraphs) >= 5, "Expected reconstructed paragraphs"


def test_complete_conversion_workflow_and_docx_relationships():
    """Verify complete conversion workflow: conversion, report retrieval, download mapping, and OpenXML relationship integrity."""
    sample_a = SAMPLES_DIR / "sample_a_headings_paragraphs.pdf"
    assert sample_a.exists()

    file_id = generate_file_id()
    dest_docx = config.OUTPUT_DIR / f"{file_id}_sample_a.docx"

    # 1. Execute conversion
    out_path = convert_pdf_to_docx(sample_a, dest_docx)
    assert out_path.exists()
    assert out_path.stat().st_size > 0

    # 2. Verify report retrieval from cache and metadata
    report = get_last_conversion_report(file_id)
    assert report is not None
    assert report.quality_score >= 80.0
    assert report.quality_verdict in ("PASS", "WARN")

    # 3. Simulate file metadata save and download resolution
    save_file_metadata(file_id, "sample_a.pdf", out_path)
    found_output = find_output_document(file_id)
    assert found_output == out_path

    download_name = get_download_filename(file_id, out_path)
    assert download_name == "sample_a.docx"
    header = format_content_disposition(download_name)
    assert 'filename="sample_a.docx"' in header

    # 4. Confirm that the generated DOCX opens successfully and contains valid document relationships
    doc = docx.Document(str(out_path))
    assert len(doc.paragraphs) >= 5

    # Verify OpenXML package relationships
    with zipfile.ZipFile(out_path, "r") as zf:
        namelist = zf.namelist()
        assert "[Content_Types].xml" in namelist
        assert "_rels/.rels" in namelist
        assert "word/document.xml" in namelist
        assert "word/_rels/document.xml.rels" in namelist

        rels_xml = zf.read("word/_rels/document.xml.rels").decode("utf-8")
        assert "http://schemas.openxmlformats.org/package/2006/relationships" in rels_xml
        assert "styles.xml" in rels_xml or "settings.xml" in rels_xml

