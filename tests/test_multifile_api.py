import hashlib
import io
import pymupdf
from fastapi.testclient import TestClient
from app.main import app


def _make_pdf_bytes(text: str) -> bytes:
    doc = pymupdf.open()
    page = doc.new_page(width=594, height=792)
    page.insert_text((72, 100), text, fontsize=14)
    buf = doc.tobytes()
    doc.close()
    return buf


def test_multifile_upload_three_distinct_pdfs():
    client = TestClient(app)
    files = [
        ("files", ("alpha.pdf", io.BytesIO(_make_pdf_bytes("Alpha document content")), "application/pdf")),
        ("files", ("beta.pdf", io.BytesIO(_make_pdf_bytes("Beta document content")), "application/pdf")),
        ("files", ("gamma.pdf", io.BytesIO(_make_pdf_bytes("Gamma document content")), "application/pdf")),
    ]
    resp = client.post("/api/convert", files=files, data={"output": "json"})
    assert resp.status_code == 200
    body = resp.json()
    assert len(body["results"]) == 3
    ids = [r["file_id"] for r in body["results"]]
    assert len(set(ids)) == 3
    hashes = set()
    for r in body["results"]:
        assert r["status"] == "done"
        dl = client.get(r["download_url"])
        assert dl.status_code == 200
        hashes.add(hashlib.sha256(dl.content).hexdigest())
    assert len(hashes) == 3

    zip_dl = client.get(f"/api/batch/{body['batch_id']}/download")
    assert zip_dl.status_code == 200


def test_multifile_duplicate_filenames_and_partial_failure():
    client = TestClient(app)
    files = [
        ("files", ("dup.pdf", io.BytesIO(_make_pdf_bytes("First duplicate document with enough text")), "application/pdf")),
        ("files", ("dup.pdf", io.BytesIO(_make_pdf_bytes("Second duplicate document with enough text")), "application/pdf")),
        ("files", ("bad.pdf", io.BytesIO(b"not a pdf"), "application/pdf")),
    ]
    resp = client.post("/api/convert", files=files, data={"output": "json"})
    assert resp.status_code == 200
    res = resp.json()["results"]
    assert [r["status"] for r in res] == ["done", "done", "failed"]
    cd1 = client.get(res[0]["download_url"]).headers.get("content-disposition", "")
    cd2 = client.get(res[1]["download_url"]).headers.get("content-disposition", "")
    assert "dup.docx" in cd1
    assert "dup (2).docx" in cd2


def test_legacy_single_file_key_still_works():
    client = TestClient(app)
    resp = client.post(
        "/api/convert",
        files={"file": ("legacy.pdf", io.BytesIO(_make_pdf_bytes("Legacy single file upload test content")), "application/pdf")},
    )
    assert resp.status_code == 200
    body = resp.json()
    assert body["status"] == "success"
    assert body["file_id"]
    dl = client.get(body["download_url"])
    assert dl.status_code == 200

