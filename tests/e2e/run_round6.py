import io
import json
import statistics
import subprocess
import sys
import tempfile
import time
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path
import docx
from fastapi.testclient import TestClient

sys.path.insert(0, ".")
from app.main import app
from app.quality.metrics import compute_g4_displacement, evaluate_quality
from app.services.engine.document_model import DocumentModel

SOFFICE = r"C:\Program Files\LibreOffice\program\soffice.exe"
SAMPLE_DIR = Path("tests/samples")
HCA_PDF = Path("tests/fixtures/HCA_UNIT_2.pdf")
SPLIT = json.loads(Path("reports/corpus_split.json").read_text(encoding="utf-8"))


def _process_one(name: str):
    pdf_path = HCA_PDF if name == "HCA UNIT 2.pdf" else (SAMPLE_DIR / name)
    client = TestClient(app)
    t0 = time.perf_counter()
    try:
        resp = client.post(
            "/api/convert",
            data={"layout_mode": "exact"},
            files={"file": (name, io.BytesIO(pdf_path.read_bytes()), "application/pdf")},
        )
        elapsed = round(time.perf_counter() - t0, 2)
        if resp.status_code != 200:
            return {"name": name, "error": f"HTTP {resp.status_code}", "time_s": elapsed}
        body = resp.json()
        dl = client.get(body["download_url"])
        rep = client.get(f"/api/report/{body['file_id']}").json()
        with tempfile.TemporaryDirectory(ignore_cleanup_errors=True) as d:
            tmp = Path(d)
            out_docx = tmp / f"{pdf_path.stem}.docx"
            out_docx.write_bytes(dl.content)
            subprocess.run(
                [SOFFICE, f"-env:UserInstallation={(tmp / 'prof').as_uri()}", "--headless", "--convert-to", "pdf", "--outdir", str(tmp), str(out_docx)],
                check=True, capture_output=True, timeout=180,
            )
            ren_pdf = tmp / f"{pdf_path.stem}.pdf"
            g4 = compute_g4_displacement(pdf_path, ren_pdf)
            wdoc = docx.Document(str(out_docx))
            has_frames = len(wdoc.element.xpath(".//w:framePr")) > 0
            dm = DocumentModel(source_path=str(pdf_path), total_pages=g4["pages_in"])
            q = evaluate_quality(pdf_path, out_docx, document_model=dm, g4_result=g4)

        mode_str = "F" if has_frames else "L"
        g1 = g4["pages_in"] == g4["pages_out"]
        g2 = q.docx_images >= q.pdf_images
        g3 = q.text_similarity >= 0.95
        g4_ok = g4["g4_pass"]
        return {
            "name": name, "pages_in": g4["pages_in"], "pages_out": g4["pages_out"],
            "mode_str": mode_str, "has_frames": has_frames,
            "med_disp": g4["med_disp_pt"], "max_disp": g4["max_disp_pt"],
            "words_aligned": g4["words_matched"], "fallback_attempted": has_frames,
            "G1": g1, "G2": g2, "G3": g3, "G4": g4_ok,
            "score": q.quality_score, "time_s": elapsed,
        }
    except Exception as exc:
        return {"name": name, "error": str(exc)[:120], "time_s": round(time.perf_counter() - t0, 2)}


if __name__ == "__main__":
    with ThreadPoolExecutor(max_workers=2) as pool:
        rows = list(pool.map(_process_one, SPLIT["diagnose"]))

    ok_rows = [r for r in rows if "error" not in r]
    n = len(rows)
    g1_pct = round(100.0 * sum(1 for r in ok_rows if r["G1"]) / n, 1)
    g2_pct = round(100.0 * sum(1 for r in ok_rows if r["G2"]) / n, 1)
    g3_pct = round(100.0 * sum(1 for r in ok_rows if r["G3"]) / n, 1)
    g4_pct = round(100.0 * sum(1 for r in ok_rows if r["G4"]) / n, 1)
    all_pct = round(100.0 * sum(1 for r in ok_rows if r["G1"] and r["G2"] and r["G3"] and r["G4"]) / n, 1)
    frame_pct = round(100.0 * sum(r["pages_in"] for r in ok_rows if r["has_frames"]) / max(1, sum(r["pages_in"] for r in ok_rows)), 1)
    med_s = round(statistics.median(r["score"] for r in ok_rows), 1) if ok_rows else 0.0
    med_t = round(statistics.median(r["time_s"] for r in ok_rows), 2) if ok_rows else 0.0

    lines = [
        "# Round 6 DIAGNOSE Tables",
        "",
        "## TABLE 1 (Set Summary)",
        "| Set | Docs | G1 % | G2 % | G3 % | G4 % | ALL-GATES-PASS % | % Frame Pages | Median Score | Median Seconds |",
        "| :--- | :---: | :---: | :---: | :---: | :---: | :---: | :---: | :---: | :---: |",
        f"| DIAGNOSE | {n} | {g1_pct}% | {g2_pct}% | {g3_pct}% | {g4_pct}% | {all_pct}% | {frame_pct}% | {med_s} | {med_t}s |",
        "",
        "## TABLE 2 (Per Document)",
        "| Name | Pages In/Out | Mode | G4 Med/Max (pt) | Words Aligned | Fallback | G1 | G2 | G3 | G4 | Score | Sec |",
        "| :--- | :---: | :---: | :---: | :---: | :---: | :---: | :---: | :---: | :---: | :---: | :---: |",
    ]
    for r in rows:
        if "error" in r:
            lines.append(f"| {r['name']} | ERR | — | — | — | — | False | False | False | False | 0.0 | {r['time_s']}s |")
        else:
            lines.append(
                f"| {r['name']} | {r['pages_in']}/{r['pages_out']} | {r['mode_str']} | {r['med_disp']}/{r['max_disp']} | "
                f"{r['words_aligned']} | {'y' if r['fallback_attempted'] else 'n'} | {r['G1']} | {r['G2']} | {r['G3']} | {r['G4']} | {r['score']} | {r['time_s']}s |"
            )

    lines.extend([
        "",
        "## TABLE 3 (G4 Failure Causes)",
        "| Document | Cause | Evidence (med/max pt) |",
        "| :--- | :--- | :--- |",
    ])
    for r in ok_rows:
        if not r["G4"]:
            cause = "(2) frame mode drifts on that page" if r["has_frames"] else "(1) fallback never triggered (flow mode)"
            lines.append(f"| {r['name']} | {cause} | {r['med_disp']} / {r['max_disp']} pt |")

    md = "\n".join(lines)
    Path("reports/round6_tables.md").write_text(md, encoding="utf-8")
    print(md)
