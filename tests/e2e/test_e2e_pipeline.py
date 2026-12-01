import io
import subprocess
import tempfile
from pathlib import Path
import pymupdf
from fastapi.testclient import TestClient
from app.main import app


def test_e2e_gate_a_authoritative_pipeline_on_sample1():
    pdf_path = Path(r"c:\Users\S HARI SHANKAR\Downloads\original_sample1.pdf")
    client = TestClient(app)
    resp = client.post(
        "/api/convert",
        files={"file": ("original_sample1.pdf", io.BytesIO(pdf_path.read_bytes()), "application/pdf")},
    )
    assert resp.status_code == 200
    assert resp.headers.get("X-Conversion-Engine") != "pdf2docx_enhanced"
    body = resp.json()
    dl = client.get(body["download_url"])
    assert dl.status_code == 200

    with tempfile.TemporaryDirectory() as d:
        tmp = Path(d)
        out_docx = tmp / "e2e_out.docx"
        out_docx.write_bytes(dl.content)
        subprocess.run(
            [r"C:\Program Files\LibreOffice\program\soffice.exe", "--headless", "--convert-to", "pdf", "--outdir", str(tmp), str(out_docx)],
            check=True, capture_output=True, timeout=60,
        )
        rpdf = pymupdf.open(str(tmp / "e2e_out.pdf"))
        pages_out = len(rpdf)
        rpdf.close()
    assert pages_out == 1, f"Expected 1 page, got {pages_out}"

    rep = client.get(f"/api/report/{body['file_id']}")
    assert rep.status_code == 200
    rjson = rep.json()
    for k in ("engine_version", "pipeline_used", "fallback_used", "page_modes", "pages_in", "pages_out", "verify_method", "fit_status"):
        assert k in rjson


def test_engine_version_change_causes_cache_miss(monkeypatch):
    from app import config
    client = TestClient(app)
    doc = pymupdf.open()
    p = doc.new_page(width=594, height=792)
    p.insert_text((72, 100), "Cache version test document content.", fontsize=12)
    pdf_bytes = doc.tobytes()
    doc.close()

    monkeypatch.setattr(config, "ENGINE_VERSION", "2.8.0-testA")
    r1 = client.post("/api/convert", files={"file": ("cv.pdf", io.BytesIO(pdf_bytes), "application/pdf")})
    assert r1.status_code == 200
    id1 = r1.json()["file_id"]

    monkeypatch.setattr(config, "ENGINE_VERSION", "2.8.0-testB")
    r2 = client.post("/api/convert", files={"file": ("cv.pdf", io.BytesIO(pdf_bytes), "application/pdf")})
    assert r2.status_code == 200
    id2 = r2.json()["file_id"]
    assert id1 != id2


def test_layout_mode_exact_and_editable():
    client = TestClient(app)
    pdf_path = Path("tests/samples/sample_a_headings_paragraphs.pdf")
    for mode in ("exact", "editable"):
        resp = client.post(
            "/api/convert",
            data={"layout_mode": mode},
            files={"file": ("sample_a.pdf", io.BytesIO(pdf_path.read_bytes()), "application/pdf")},
        )
        assert resp.status_code == 200
        rep = client.get(f"/api/report/{resp.json()['file_id']}")
        assert rep.status_code == 200
        assert "layout_mode" in rep.json()


