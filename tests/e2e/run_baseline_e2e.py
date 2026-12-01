import io
import json
import statistics
import subprocess
import sys
import tempfile
import time
from pathlib import Path
import pymupdf
from fastapi.testclient import TestClient

sys.path.insert(0, ".")
from app.main import app
from app.quality.metrics import evaluate_quality

SOFFICE = r"C:\Program Files\LibreOffice\program\soffice.exe"
SAMPLE_DIR = Path("tests/samples")
HCA_PDF = Path("tests/fixtures/HCA_UNIT_2.pdf")
SPLIT = json.loads(Path("reports/corpus_split.json").read_text(encoding="utf-8"))

client = TestClient(app)
all_rows = []

for split_name in ("diagnose", "hold_out"):
    for name in SPLIT[split_name]:
        pdf_path = HCA_PDF if name == "HCA UNIT 2.pdf" else (SAMPLE_DIR / name)
        t0 = time.perf_counter()
        resp = client.post(
            "/api/convert",
            files={"file": (name, io.BytesIO(pdf_path.read_bytes()), "application/pdf")},
        )
        elapsed = round(time.perf_counter() - t0, 2)
        assert resp.status_code == 200, f"{name} failed: {resp.text}"
        body = resp.json()
        dl = client.get(body["download_url"])
        assert dl.status_code == 200

        with tempfile.TemporaryDirectory(ignore_cleanup_errors=True) as d:
            tmp = Path(d)
            out_docx = tmp / f"{pdf_path.stem}.docx"
            out_docx.write_bytes(dl.content)
            q = evaluate_quality(pdf_path, out_docx)
            d_src = pymupdf.open(str(pdf_path))
            pages_in = len(d_src)

            subprocess.run(
                [SOFFICE, f"-env:UserInstallation={(tmp / 'prof').as_uri()}", "--headless", "--convert-to", "pdf", "--outdir", str(tmp), str(out_docx)],
                check=True, capture_output=True, timeout=180,
            )
            d_ren = pymupdf.open(str(tmp / f"{pdf_path.stem}.pdf"))
            pages_out = len(d_ren)

            # G4: same-page word displacement
            disps = []
            for p_i in range(min(pages_in, pages_out)):
                sw = d_src[p_i].get_text("words")
                rw = d_ren[p_i].get_text("words")
                rmap = {}
                for x0, y0, x1, y1, w, *_ in rw:
                    rmap.setdefault(w.lower(), []).append((x0, y0))
                for x0, y0, x1, y1, w, *_ in sw:
                    cands = rmap.get(w.lower())
                    if cands:
                        disps.append(min(abs(x0 - rx) + abs(y0 - ry) for rx, ry in cands))
            d_src.close()
            d_ren.close()
            disps.sort()
            med_disp = round(disps[len(disps) // 2], 2) if disps else 999.0
            max_disp = round(disps[-1], 2) if disps else 999.0

        g1 = pages_in == pages_out
        g2 = q.docx_images >= q.pdf_images
        g3 = q.text_similarity >= 0.95
        g4 = g1 and (med_disp <= 4.0) and (max_disp <= 12.0)
        all_rows.append({
            "set": split_name, "name": name, "pages_in": pages_in, "pages_out": pages_out,
            "G1": g1, "G2": g2, "G3": g3, "G4": g4, "med_disp": med_disp, "max_disp": max_disp,
            "score": q.quality_score, "time_s": elapsed,
        })
        print(f"[{split_name}] {name}: {pages_in}/{pages_out} G1={g1} G2={g2} G3={g3} G4={g4} (med={med_disp}) score={q.quality_score} time={elapsed}s", flush=True)

Path("reports/f1_e2e.json").write_text(json.dumps(all_rows, indent=2), encoding="utf-8")

for split_name in ("diagnose", "hold_out"):
    sub = [r for r in all_rows if r["set"] == split_name]
    n = len(sub)
    g1_pct = round(100.0 * sum(1 for r in sub if r["G1"]) / n, 1)
    g2_pct = round(100.0 * sum(1 for r in sub if r["G2"]) / n, 1)
    g3_pct = round(100.0 * sum(1 for r in sub if r["G3"]) / n, 1)
    g4_pct = round(100.0 * sum(1 for r in sub if r["G4"]) / n, 1)
    all_pct = round(100.0 * sum(1 for r in sub if (r["G1"] and r["G2"] and r["G3"] and r["G4"])) / n, 1)
    med_s = round(statistics.median(r["score"] for r in sub), 1)
    med_t = round(statistics.median(r["time_s"] for r in sub), 2)
    label = "hold_out (contaminated: resume)" if split_name == "hold_out" else split_name
    print(f"SUMMARY {label}: docs={n} | G1={g1_pct}% | G2={g2_pct}% | G3={g3_pct}% | G4={g4_pct}% | ALL={all_pct}% | med_score={med_s} | med_time={med_t}s")
