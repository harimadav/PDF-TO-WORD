import io
import json
import statistics
import subprocess
import sys
import tempfile
import time
import uuid
from datetime import datetime, timezone
from pathlib import Path
import pymupdf
from fastapi.testclient import TestClient

sys.path.insert(0, ".")
from app import config
from app.main import app
from app.quality.metrics import compute_g4_displacement, evaluate_quality

SOFFICE = r"C:\Program Files\LibreOffice\program\soffice.exe"
SAMPLE_DIR = Path("tests/samples")
HCA_PDF = Path("tests/fixtures/HCA_UNIT_2.pdf")
SPLIT = json.loads(Path("reports/corpus_split.json").read_text(encoding="utf-8"))

client = TestClient(app)
rows = []
for name in SPLIT["diagnose"]:
    pdf_path = HCA_PDF if name == "HCA UNIT 2.pdf" else (SAMPLE_DIR / name)
    t0 = time.perf_counter()
    resp = client.post(
        "/api/convert",
        data={"layout_mode": "exact"},
        files={"file": (name, io.BytesIO(pdf_path.read_bytes()), "application/pdf")},
    )
    elapsed = round(time.perf_counter() - t0, 2)
    assert resp.status_code == 200, f"{name} failed: {resp.text}"
    dl = client.get(resp.json()["download_url"])
    assert dl.status_code == 200

    with tempfile.TemporaryDirectory(ignore_cleanup_errors=True) as d:
        tmp = Path(d)
        out_docx = tmp / f"{pdf_path.stem}.docx"
        out_docx.write_bytes(dl.content)
        subprocess.run(
            [SOFFICE, f"-env:UserInstallation={(tmp / 'prof').as_uri()}", "--headless", "--convert-to", "pdf", "--outdir", str(tmp), str(out_docx)],
            check=True, capture_output=True, timeout=180,
        )
        ren_pdf = tmp / f"{pdf_path.stem}.pdf"
        g4_res = compute_g4_displacement(pdf_path, ren_pdf)
        q = evaluate_quality(pdf_path, out_docx, g4_result=g4_res)

    g1 = g4_res["pages_in"] == g4_res["pages_out"]
    g2 = q.docx_images >= q.pdf_images
    g3 = q.text_similarity >= 0.95
    g4 = g4_res["g4_pass"]
    rows.append({
        "name": name, "pages_in": g4_res["pages_in"], "pages_out": g4_res["pages_out"],
        "G1": g1, "G2": g2, "G3": g3, "G4": g4,
        "med_disp": g4_res["med_disp_pt"], "max_disp": g4_res["max_disp_pt"],
        "score": q.quality_score, "time_s": elapsed,
    })
    print(f"{name}: {g4_res['pages_in']}/{g4_res['pages_out']} G1={g1} G2={g2} G3={g3} G4={g4} score={q.quality_score} time={elapsed}s", flush=True)

payload = {
    "run_id": uuid.uuid4().hex[:8],
    "engine_version": getattr(config, "ENGINE_VERSION", "2.8.1"),
    "layout_mode": "exact",
    "timestamp": datetime.now(timezone.utc).isoformat(),
    "rows": rows,
}
Path("reports/round1_diagnose.json").write_text(json.dumps(payload, indent=2), encoding="utf-8")

n = len(rows)
print(
    f"DIAGNOSE SUMMARY: docs={n} | G1={100*sum(r['G1'] for r in rows)/n:.1f}% "
    f"| G2={100*sum(r['G2'] for r in rows)/n:.1f}% | G3={100*sum(r['G3'] for r in rows)/n:.1f}% "
    f"| G4={100*sum(r['G4'] for r in rows)/n:.1f}% "
    f"| ALL={100*sum(r['G1'] and r['G2'] and r['G3'] and r['G4'] for r in rows)/n:.1f}% "
    f"| med_score={statistics.median(r['score'] for r in rows):.1f} "
    f"| med_time={statistics.median(r['time_s'] for r in rows):.2f}s"
)
