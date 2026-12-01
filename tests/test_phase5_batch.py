"""Phase 5 API tests: multi-file ZIP, manifest.json, 50-page limit, pre-checks, temp cleanup."""
import glob
import hashlib
import io
import json
import tempfile
import zipfile
from pathlib import Path

import pymupdf
from fastapi.testclient import TestClient

from app.main import app


def _make_pdf(pages: int = 2, prefix: str = "Page") -> bytes:
    doc = pymupdf.open()
    for i in range(pages):
        p = doc.new_page(width=595, height=842)
        p.insert_text((72, 100), f"{prefix} {i + 1} content line", fontsize=12)
    data = doc.tobytes()
    doc.close()
    return data


def _make_encrypted_pdf() -> bytes:
    doc = pymupdf.open()
    p = doc.new_page(width=595, height=842)
    p.insert_text((72, 100), "Secret", fontsize=12)
    data = doc.tobytes(
        encryption=pymupdf.PDF_ENCRYPT_AES_256,
        owner_pw="owner123",
        user_pw="user123",
    )
    doc.close()
    return data


def test_phase5_zip_three_multipage_pdfs():
    client = TestClient(app)
    files = [
        ("files", ("doc1.pdf", io.BytesIO(_make_pdf(2, "DocOne")), "application/pdf")),
        ("files", ("doc2.pdf", io.BytesIO(_make_pdf(3, "DocTwo")), "application/pdf")),
        ("files", ("doc3.pdf", io.BytesIO(_make_pdf(2, "DocThree")), "application/pdf")),
    ]
    resp = client.post("/api/convert", files=files)
    assert resp.status_code == 200
    assert resp.headers["content-type"].startswith("application/zip")
    assert "converted_files.zip" in resp.headers.get("content-disposition", "")

    zf = zipfile.ZipFile(io.BytesIO(resp.content))
    names = zf.namelist()
    assert "manifest.json" in names
    for expected in ("doc1.docx", "doc2.docx", "doc3.docx"):
        assert expected in names

    hashes = {hashlib.sha256(zf.read(n)).hexdigest() for n in ("doc1.docx", "doc2.docx", "doc3.docx")}
    assert len(hashes) == 3

    manifest = json.loads(zf.read("manifest.json").decode("utf-8"))
    assert len(manifest) == 3
    assert [m["pages_in"] for m in manifest] == [2, 3, 2]
    assert all(m["pages_out"] == m["pages_in"] for m in manifest)
    assert all(m["status"] == "done" for m in manifest)


def test_phase5_corrupt_and_encrypted_and_duplicate_names():
    client = TestClient(app)
    files = [
        ("files", ("a.pdf", io.BytesIO(_make_pdf(1, "FirstA")), "application/pdf")),
        ("files", ("a.pdf", io.BytesIO(_make_pdf(1, "SecondA")), "application/pdf")),
        ("files", ("bad.pdf", io.BytesIO(b"not a pdf at all"), "application/pdf")),
        ("files", ("enc.pdf", io.BytesIO(_make_encrypted_pdf()), "application/pdf")),
    ]
    resp = client.post("/api/convert", files=files)
    assert resp.status_code == 200
    zf = zipfile.ZipFile(io.BytesIO(resp.content))
    names = zf.namelist()
    assert "a.docx" in names
    assert "a (2).docx" in names
    assert "bad.docx" not in names
    assert "enc.docx" not in names

    manifest = json.loads(zf.read("manifest.json").decode("utf-8"))
    by_orig = {m["original_name"]: m for m in manifest if m["original_name"] in ("bad.pdf", "enc.pdf")}
    assert by_orig["bad.pdf"]["status"] == "failed"
    assert by_orig["bad.pdf"]["error"] == "corrupt"
    assert by_orig["enc.pdf"]["status"] == "failed"
    assert by_orig["enc.pdf"]["error"] == "encrypted"


def test_phase5_page_limit_50_vs_51():
    client = TestClient(app)
    files = [
        ("files", ("p50.pdf", io.BytesIO(_make_pdf(50, "Fifty")), "application/pdf")),
        ("files", ("p51.pdf", io.BytesIO(_make_pdf(51, "FiftyOne")), "application/pdf")),
    ]
    resp = client.post("/api/convert", files=files)
    assert resp.status_code == 200
    zf = zipfile.ZipFile(io.BytesIO(resp.content))
    names = zf.namelist()
    assert "p50.docx" in names
    assert "p51.docx" not in names

    manifest = json.loads(zf.read("manifest.json").decode("utf-8"))
    by_name = {m["original_name"]: m for m in manifest}
    assert by_name["p50.pdf"]["status"] == "done"
    assert by_name["p50.pdf"]["pages_in"] == 50
    assert by_name["p51.pdf"]["status"] == "failed"
    assert "too_many_pages" in by_name["p51.pdf"]["error"]


def test_phase5_output_json_and_temp_cleanup():
    client = TestClient(app)
    files = [
        ("files", ("j1.pdf", io.BytesIO(_make_pdf(1, "JsonOne")), "application/pdf")),
        ("files", ("j2.pdf", io.BytesIO(_make_pdf(1, "JsonTwo")), "application/pdf")),
    ]
    resp = client.post("/api/convert", files=files, data={"output": "json"})
    assert resp.status_code == 200
    body = resp.json()
    assert body["zip_url"].startswith("/api/batch/")
    assert len(body["results"]) == 2
    assert all(r["status"] == "done" for r in body["results"])

    tmp_root = Path(tempfile.gettempdir())
    leftovers = list(tmp_root.glob("pdf2word_job_*")) + list(tmp_root.glob("pdf2word_manifest_*"))
    assert leftovers == []
