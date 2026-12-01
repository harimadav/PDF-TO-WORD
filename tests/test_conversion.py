"""Automated test suite for Phase 2: Normal PDF to Word conversion and downloads."""

import io
from pathlib import Path
import docx
from PIL import Image
import pymupdf
import pytest
from fastapi.testclient import TestClient

from app import config
from app.main import app


@pytest.fixture
def client():
    """Create a FastAPI TestClient instance."""
    with TestClient(app) as test_client:
        yield test_client


def make_sample_text_pdf(text: str = "This is a normal text-based document for testing conversion.") -> bytes:
    """Generate in-memory bytes for a normal text-based PDF."""
    doc = pymupdf.open()
    page = doc.new_page()
    page.insert_text((72, 72), text)
    pdf_bytes = doc.tobytes()
    doc.close()
    return pdf_bytes


def make_sample_scanned_pdf() -> bytes:
    """Generate in-memory bytes for a purely image-based (scanned) PDF without text."""
    doc = pymupdf.open()
    page = doc.new_page()
    # Insert a synthetic 200x200 RGB image
    img = Image.new("RGB", (200, 200), color=(73, 109, 137))
    img_buffer = io.BytesIO()
    img.save(img_buffer, format="PNG")
    page.insert_image(pymupdf.Rect(50, 50, 250, 250), stream=img_buffer.getvalue())
    pdf_bytes = doc.tobytes()
    doc.close()
    return pdf_bytes


def make_sample_mixed_pdf() -> bytes:
    """Generate in-memory bytes for a mixed PDF (Page 1 text, Page 2 image only)."""
    doc = pymupdf.open()
    # Page 1: Native text
    p1 = doc.new_page()
    p1.insert_text((72, 72), "Page 1: Extractable native text content in document.")
    # Page 2: Scanned image only
    p2 = doc.new_page()
    img = Image.new("RGB", (150, 150), color=(200, 50, 50))
    img_buffer = io.BytesIO()
    img.save(img_buffer, format="PNG")
    p2.insert_image(pymupdf.Rect(50, 50, 200, 200), stream=img_buffer.getvalue())
    pdf_bytes = doc.tobytes()
    doc.close()
    return pdf_bytes


def make_blank_page_pdf() -> bytes:
    """Generate in-memory bytes for an empty/blank PDF page."""
    doc = pymupdf.open()
    doc.new_page()
    pdf_bytes = doc.tobytes()
    doc.close()
    return pdf_bytes


# ---------------------------------------------------------------------------
# Test Cases
# ---------------------------------------------------------------------------


def test_convert_valid_text_pdf_success(client):
    """Test converting a valid normal text PDF returns 200 and expected metadata."""
    pdf_bytes = make_sample_text_pdf("Software Engineering Design Principles for PDF Conversion.")
    files = {"file": ("report.pdf", pdf_bytes, "application/pdf")}

    response = client.post("/api/convert", files=files)
    assert response.status_code == 200
    data = response.json()

    assert data["status"] == "success"
    assert data["message"] == "PDF converted successfully"
    assert data["original_filename"] == "report.pdf"
    assert "report.docx" in data["output_filename"]
    assert "file_id" in data
    assert data["download_url"] == f"/api/download/{data['file_id']}"

    # Verify output file exists on disk and is non-empty
    output_path = config.OUTPUT_DIR / data["output_filename"]
    assert output_path.exists()
    assert output_path.stat().st_size > 0

    # Verify generated document is a valid readable DOCX with python-docx
    word_doc = docx.Document(str(output_path))
    full_text = " ".join([p.text for p in word_doc.paragraphs])
    assert "Software Engineering" in full_text


def test_download_generated_docx_success(client):
    """Test downloading the generated DOCX file returns 200, valid DOCX binary, and clean filename."""
    pdf_bytes = make_sample_text_pdf("Testing file download endpoint.")
    files = {"file": ("download_test.pdf", pdf_bytes, "application/pdf")}

    convert_res = client.post("/api/convert", files=files)
    assert convert_res.status_code == 200
    file_id = convert_res.json()["file_id"]

    download_res = client.get(f"/api/download/{file_id}")
    assert download_res.status_code == 200
    assert "application/vnd.openxmlformats-officedocument.wordprocessingml.document" in download_res.headers["content-type"]
    assert len(download_res.content) > 0

    # Verify user-facing download filename has NO random ID prefix
    cd_header = download_res.headers.get("content-disposition", "")
    assert "download_test.docx" in cd_header
    assert file_id not in cd_header

    # Validate that downloaded content can be read by python-docx
    stream = io.BytesIO(download_res.content)
    word_doc = docx.Document(stream)
    full_text = " ".join([p.text for p in word_doc.paragraphs])
    assert "Testing file download" in full_text


def test_download_filename_with_spaces_preserved(client):
    """Test that original filenames with spaces like 'IVA UNIT 1.pdf' download as 'IVA UNIT 1.docx'."""
    pdf_bytes = make_sample_text_pdf("Lecture notes for IVA Unit 1.")
    files = {"file": ("IVA UNIT 1.pdf", pdf_bytes, "application/pdf")}

    convert_res = client.post("/api/convert", files=files)
    assert convert_res.status_code == 200
    data = convert_res.json()
    file_id = data["file_id"]
    assert data["original_filename"] == "IVA UNIT 1.pdf"

    download_res = client.get(f"/api/download/{file_id}")
    assert download_res.status_code == 200
    cd_header = download_res.headers.get("content-disposition", "")
    import urllib.parse
    decoded_cd = urllib.parse.unquote(cd_header)
    assert "IVA UNIT 1.docx" in decoded_cd
    assert file_id not in decoded_cd


def test_missing_file_upload(client):
    """Test uploading request without file field returns 422."""
    response = client.post("/api/convert")
    assert response.status_code == 422


def test_upload_non_pdf_file_extension(client):
    """Test uploading a non-PDF file by extension returns 415 Unsupported Media Type."""
    files = {"file": ("notes.txt", b"Plain text file content", "text/plain")}
    response = client.post("/api/convert", files=files)
    assert response.status_code == 415
    assert "Unsupported file type" in response.json()["detail"]


def test_upload_spoofed_non_pdf_content(client):
    """Test uploading a non-PDF file disguised as .pdf fails magic bytes verification."""
    files = {"file": ("fake.pdf", b"This is not a real PDF file header", "application/pdf")}
    response = client.post("/api/convert", files=files)
    assert response.status_code == 415
    assert "valid PDF signature" in response.json()["detail"]


def test_empty_zero_byte_pdf(client):
    """Test uploading a 0-byte PDF returns 400 Bad Request."""
    files = {"file": ("empty.pdf", b"", "application/pdf")}
    response = client.post("/api/convert", files=files)
    assert response.status_code == 400
    assert "empty" in response.json()["detail"].lower()


def test_blank_page_pdf(client):
    """Test uploading a PDF with blank pages (no text/images) returns 400 Bad Request."""
    blank_bytes = make_blank_page_pdf()
    files = {"file": ("blank.pdf", blank_bytes, "application/pdf")}
    response = client.post("/api/convert", files=files)
    assert response.status_code == 400
    assert "extractable text" in response.json()["detail"].lower()


def test_corrupted_pdf_file(client):
    """Test uploading a corrupted PDF file returns 400 Bad Request."""
    corrupted_bytes = b"%PDF-1.4\n%corrupted data\x00\xff\xfe random garbage that cannot be parsed"
    files = {"file": ("corrupt.pdf", corrupted_bytes, "application/pdf")}
    response = client.post("/api/convert", files=files)
    assert response.status_code == 400


def test_scanned_pdf_converted_with_ocr(client):
    """Test purely scanned image-based PDF is converted with OCR when OCR is enabled."""
    scanned_bytes = make_sample_scanned_pdf()
    files = {"file": ("scanned_invoice.pdf", scanned_bytes, "application/pdf")}
    response = client.post("/api/convert", files=files)
    assert response.status_code == 200
    data = response.json()
    assert "file_id" in data
    assert data["status"] == "success"


def test_scanned_pdf_rejected_when_ocr_disabled(client, monkeypatch):
    """Test purely scanned image-based PDF is rejected with 422 when OCR is disabled."""
    import app.config as cfg
    monkeypatch.setattr(cfg, "OCR_ENABLED", False)
    scanned_bytes = make_sample_scanned_pdf()
    files = {"file": ("scanned_invoice.pdf", scanned_bytes, "application/pdf")}
    response = client.post("/api/convert", files=files)
    assert response.status_code == 422
    assert "scanned" in response.json()["detail"].lower()
    assert "ocr" in response.json()["detail"].lower()


def test_mixed_pdf_converted_with_ocr(client):
    """Test mixed PDF is converted successfully using hybrid extraction."""
    mixed_bytes = make_sample_mixed_pdf()
    files = {"file": ("mixed_doc.pdf", mixed_bytes, "application/pdf")}
    response = client.post("/api/convert", files=files)
    assert response.status_code == 200
    data = response.json()
    assert "file_id" in data
    assert data["status"] == "success"


def test_mixed_pdf_rejected_when_ocr_disabled(client, monkeypatch):
    """Test mixed PDF (native text + scanned image pages) is rejected with 422 when OCR is disabled."""
    import app.config as cfg
    monkeypatch.setattr(cfg, "OCR_ENABLED", False)
    mixed_bytes = make_sample_mixed_pdf()
    files = {"file": ("mixed_doc.pdf", mixed_bytes, "application/pdf")}
    response = client.post("/api/convert", files=files)
    assert response.status_code == 422
    assert "mixture" in response.json()["detail"].lower()


def test_download_unknown_file_id(client):
    """Test downloading a non-existent file ID returns 404 Not Found."""
    response = client.get("/api/download/nonexistent123")
    assert response.status_code == 404
    assert "not found" in response.json()["detail"].lower()


def test_download_invalid_file_id_format(client):
    """Test malformed file ID returns 400 Bad Request."""
    response = client.get("/api/download/invalid!id@special#")
    assert response.status_code == 400
    assert "invalid" in response.json()["detail"].lower()


def test_download_encoded_traversal_returns_client_error(client):
    """Test URL-encoded path traversal attempt is caught."""
    response = client.get("/api/download/%2e%2e%2fpasswd")
    assert response.status_code in (400, 404)


def test_phase1_health_endpoints_remain_functional(client):
    """Verify that existing Phase 1 root and health endpoints remain functional."""
    root_res = client.get("/")
    assert root_res.status_code == 200
    assert root_res.json()["status"] == "success"

    health_res = client.get("/health")
    assert health_res.status_code == 200
    assert health_res.json()["status"] == "healthy"


def test_resume_conversion_quality(client):
    """Regression test: verify conversion quality on real resume if available."""
    resume_path = Path("uploads/1b3c34cff12f_S_HARI_SHANKAR_RESUME.pdf")
    if not resume_path.exists():
        pytest.skip("Sample resume PDF not found in uploads")

    with open(resume_path, "rb") as f:
        pdf_bytes = f.read()

    files = {"file": ("resume_test.pdf", pdf_bytes, "application/pdf")}
    res = client.post("/api/convert", files=files)
    assert res.status_code == 200
    data = res.json()

    output_path = config.OUTPUT_DIR / data["output_filename"]
    assert output_path.exists()

    # Open DOCX and verify quality metrics
    word_doc = docx.Document(str(output_path))

    # 1. Table count should be exactly 1 (no fake borderless tables)
    assert len(word_doc.tables) == 1
    table = word_doc.tables[0]
    assert len(table.rows) == 4
    assert len(table.columns) == 5

    # 2. Verify hyperlinks were restored into text
    full_text = "\n".join(p.text for p in word_doc.paragraphs)
    assert "harishankarism@gmail.com" in full_text
    assert "linkedin.com/in/harishankar2803" in full_text
    assert "github.com/harimadav" in full_text

    # 3. Verify section headings remain intact
    for heading in [
        "SUMMARY", "EDUCATIONAL QUALIFICATION", "INTERNSHIP EXPERIENCE",
        "PROJECTS", "CERTIFICATIONS", "ACHIEVEMENTS", "SOFT SKILLS"
    ]:
        assert heading in full_text

    # 4. Verify no raw Wingdings \uf0b7 symbols exist
    assert "\uf0b7" not in full_text

    # 5. Verify bullet items exist with clean bullet formatting
    bullet_paragraphs = [p.text for p in word_doc.paragraphs if p.text.startswith("•")]
    assert len(bullet_paragraphs) >= 10


def test_batch_convert_multiple_pdfs_returns_zip(client):
    """Test converting multiple PDFs in a single request returns a valid ZIP archive."""
    import zipfile
    pdf1_bytes = make_sample_text_pdf("Document 1: Content for testing first PDF file.")
    pdf2_bytes = make_sample_text_pdf("Document 2: Content for testing second PDF file.")

    files = [
        ("files", ("lecture1.pdf", pdf1_bytes, "application/pdf")),
        ("files", ("lecture2.pdf", pdf2_bytes, "application/pdf")),
    ]

    response = client.post("/api/convert", files=files)
    assert response.status_code == 200
    data = response.json()

    assert data["status"] == "success"
    assert "ZIP archive" in data["message"]
    assert data["output_filename"].endswith(".zip")
    assert len(data["files_converted"]) == 2

    # Download the ZIP file
    download_res = client.get(data["download_url"])
    assert download_res.status_code == 200
    assert download_res.headers["content-type"] == "application/zip"

    # Verify ZIP contents
    zip_buffer = io.BytesIO(download_res.content)
    with zipfile.ZipFile(zip_buffer, "r") as zf:
        namelist = zf.namelist()
        assert "lecture1.docx" in namelist
        assert "lecture2.docx" in namelist

        # Verify inner docx can be parsed
        doc1_bytes = zf.read("lecture1.docx")
        doc1 = docx.Document(io.BytesIO(doc1_bytes))
        assert "Document 1" in " ".join(p.text for p in doc1.paragraphs)


def test_notes_page4_table_and_bullet_quality(client):
    """Test that page 4 of the notes PDF converts with complete table structure and clean bullets."""
    page4_path = Path("tests/test_page4.pdf")
    if not page4_path.exists():
        pytest.skip("tests/test_page4.pdf not found")

    with open(page4_path, "rb") as f:
        pdf_bytes = f.read()

    files = {"file": ("notes_p4.pdf", pdf_bytes, "application/pdf")}
    res = client.post("/api/convert", files=files)
    assert res.status_code == 200
    data = res.json()

    out_file = config.OUTPUT_DIR / data["output_filename"]
    assert out_file.exists()

    doc = docx.Document(str(out_file))

    # 1. Verify table presence and structure
    assert len(doc.tables) >= 1
    # Find the table containing Word and Role
    target_table = None
    for t in doc.tables:
        t_text = " ".join(c.text for row in t.rows for c in row.cells)
        if "Word" in t_text and "Role" in t_text:
            target_table = t
            break

    assert target_table is not None, "Target table with Word and Role was not found"
    assert len(target_table.rows) == 4, f"Expected 4 rows, found {len(target_table.rows)}"

    row0 = [c.text.strip() for c in target_table.rows[0].cells]
    row1 = [c.text.strip() for c in target_table.rows[1].cells]
    row2 = [c.text.strip() for c in target_table.rows[2].cells]
    row3 = [c.text.strip() for c in target_table.rows[3].cells]

    assert "Word" in row0 and "Role" in row0
    assert "Ram" in row1 and "Subject" in row1
    assert "eats" in row2 and "Verb" in row2
    assert "apple" in row3 and "Object" in row3

    # 2. Verify bullets are solid dots and no □ glyphs
    full_text = "\n".join(p.text for p in doc.paragraphs)
    assert "□" not in full_text
    bullet_lines = [p.text for p in doc.paragraphs if "•" in p.text]
    assert len(bullet_lines) >= 3

