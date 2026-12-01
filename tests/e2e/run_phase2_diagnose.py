"""Run Phase 2 DIAGNOSE corpus through POST /api/convert (layout_mode=exact)."""
import json
import os
import sys
from collections import Counter
from pathlib import Path

os.environ["DISABLE_CACHE"] = "1"
ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT))

from fastapi.testclient import TestClient
from app.main import app


def _resolve_pdf(name: str) -> Path:
    for base in [
        ROOT / "tests" / "samples",
        ROOT / "tests" / "corpus",
        ROOT / "samples",
        ROOT,
        Path(r"C:\Users\S HARI SHANKAR\Downloads"),
    ]:
        cand = base / name
        if cand.exists():
            return cand
    return Path(name)


def main() -> None:
    split_path = ROOT / "reports" / "corpus_split.json"
    split = json.loads(split_path.read_text(encoding="utf-8"))
    diagnose_pdfs = [_resolve_pdf(p) for p in split["diagnose"]]
    out_dir = ROOT / "reports" / "phase2_out"
    out_dir.mkdir(parents=True, exist_ok=True)

    client = TestClient(app)
    rows = []
    reasons_hist: Counter[str] = Counter()

    for pdf_path in diagnose_pdfs:
        with pdf_path.open("rb") as fh:
            resp = client.post(
                "/api/convert",
                files={"file": (pdf_path.name, fh, "application/pdf")},
                data={"layout_mode": "exact"},
            )
        if resp.status_code != 200:
            rows.append(f"| {pdf_path.name} | ERR {resp.status_code} | - | - | - | - | - |")
            continue

        data = resp.json()
        file_id = data["file_id"]
        rep = client.get(f"/api/report/{file_id}").json()

        dl = client.get(data["download_url"])
        if dl.status_code == 200:
            (out_dir / f"{pdf_path.stem}.docx").write_bytes(dl.content)

        p_modes = rep.get("page_modes") or {}
        f_cnt = sum(1 for v in p_modes.values() if v == "F")
        v_cnt = sum(1 for v in p_modes.values() if v == "V")
        p_reasons = rep.get("page_reasons") or {}
        doc_reasons: Counter[str] = Counter()
        for rlist in p_reasons.values():
            for r in (rlist or []):
                doc_reasons[r] += 1
                reasons_hist[r] += 1

        acc = rep.get("accuracy")
        ed = rep.get("editable_share")
        sec = rep.get("doc_seconds") or rep.get("duration_seconds")
        p_in = rep.get("pages_in", "-")
        p_out = rep.get("pages_out", "-")
        r_str = ", ".join(f"{k}:{v}" for k, v in sorted(doc_reasons.items())) or "-"
        rows.append(
            f"| {pdf_path.name} | {p_in}/{p_out} | F:{f_cnt} V:{v_cnt} | {r_str} | {acc} | {ed} | {sec} |"
        )

    header = "| Document | Pages (in/out) | Modes | Reasons | Accuracy | Editable Share | Seconds |\n|---|---|---|---|---|---|---|"
    table = "\n".join([header] + rows)
    hist_str = ", ".join(f"{k}:{v}" for k, v in sorted(reasons_hist.items())) or "none"
    out_md = f"# Phase 2 DIAGNOSE Results\n\n{table}\n\n**Reasons Histogram:** {hist_str}\n"
    (ROOT / "reports" / "phase2_diagnose.md").write_text(out_md, encoding="utf-8")
    print(out_md)


if __name__ == "__main__":
    main()
