"""Bake-off experiment: pdf2docx vs exact-mode on the 10 DIAGNOSE documents."""
import json
import os
import statistics
import sys
import tempfile
import time
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

os.environ["DISABLE_CACHE"] = "1"
ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

import cv2
import numpy as np
import pymupdf
from fastapi.testclient import TestClient
from pdf2docx import Converter

from app.main import app
from app.quality.page_metrics import evaluate_pages
from app.services.engine.exact_router import render_docx_with_soffice


def _resolve_pdf(name: str) -> Path:
    for base in [
        ROOT / "tests" / "samples",
        ROOT / "tests" / "fixtures",
        ROOT,
        Path(r"C:\Users\S HARI SHANKAR\Downloads"),
    ]:
        cand = base / name
        if cand.exists():
            return cand
    return Path(name)


def _xml_counts(docx_path: Path) -> dict:
    with zipfile.ZipFile(docx_path) as zf:
        root = ET.fromstring(zf.read("word/document.xml"))
    w_ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    wp_ns = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
    return {
        "tbl": len(root.findall(f".//{{{w_ns}}}tbl")),
        "framePr": len(root.findall(f".//{{{w_ns}}}framePr")),
        "p": len(root.findall(f".//{{{w_ns}}}p")),
        "imgs": len(root.findall(f".//{{{wp_ns}}}anchor")) + len(root.findall(f".//{{{wp_ns}}}inline")),
    }


def _score_docx(src_pdf: Path, docx_path: Path) -> dict:
    with tempfile.TemporaryDirectory() as td:
        rpdf = render_docx_with_soffice(docx_path, Path(td), timeout_s=180.0)
        d_src = pymupdf.open(str(src_pdf))
        pages_in = len(d_src)
        d_src.close()
        if rpdf is None:
            return {
                "pages_in": pages_in, "pages_out": 0, "recall": 0.0, "dup": 0.0,
                "disp_med": 999.0, "disp_max": 999.0, "gfx_miss": 1.0, "gfx_ext": 0.0,
            }
        d_out = pymupdf.open(str(rpdf))
        pages_out = len(d_out)
        d_out.close()
        res = evaluate_pages(src_pdf, rpdf)
        return {
            "pages_in": pages_in,
            "pages_out": pages_out,
            "recall": round(statistics.mean(r.recall for r in res), 4),
            "dup": round(statistics.mean(r.dup_rate for r in res), 4),
            "disp_med": round(statistics.median(r.disp_median_pt for r in res), 2),
            "disp_max": round(max(r.disp_max_pt for r in res), 2),
            "gfx_miss": round(statistics.mean(r.gfx_missing for r in res), 4),
            "gfx_ext": round(statistics.mean(r.gfx_extra for r in res), 4),
        }


def _make_3way_sbs(src_pdf: Path, p2d_docx: Path, ex_docx: Path, out_png: Path) -> None:
    with tempfile.TemporaryDirectory() as td:
        r_p2d = render_docx_with_soffice(p2d_docx, Path(td) / "p2d", timeout_s=120.0)
        r_ex = render_docx_with_soffice(ex_docx, Path(td) / "ex", timeout_s=120.0)
        mat = pymupdf.Matrix(100 / 72.0, 100 / 72.0)

        def _img(pdf_p: Path | None, h: int, w: int) -> np.ndarray:
            if pdf_p is None or not pdf_p.exists():
                return np.full((h, w, 3), 240, dtype=np.uint8)
            d = pymupdf.open(str(pdf_p))
            pix = d[0].get_pixmap(matrix=mat, alpha=False)
            arr = np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.height, pix.width, 3)
            d.close()
            return cv2.resize(arr, (w, h))

        ds = pymupdf.open(str(src_pdf))
        spix = ds[0].get_pixmap(matrix=mat, alpha=False)
        s_arr = np.frombuffer(spix.samples, dtype=np.uint8).reshape(spix.height, spix.width, 3)
        ds.close()
        h, w = s_arr.shape[:2]
        p_arr = _img(r_p2d, h, w)
        e_arr = _img(r_ex, h, w)
        combined = np.hstack([s_arr, p_arr, e_arr])
        cv2.imwrite(str(out_png), cv2.cvtColor(combined, cv2.COLOR_RGB2BGR))


def main() -> None:
    split = json.loads((ROOT / "reports" / "corpus_split.json").read_text(encoding="utf-8"))
    pdfs = [_resolve_pdf(p) for p in split["diagnose"]]
    p2d_dir = ROOT / "reports" / "bakeoff" / "pdf2docx"
    ex_dir = ROOT / "reports" / "bakeoff" / "exact"
    p2d_dir.mkdir(parents=True, exist_ok=True)
    ex_dir.mkdir(parents=True, exist_ok=True)

    client = TestClient(app)
    rows = []
    p2d_metrics, ex_metrics = [], []

    for pdf in pdfs:
        out_p2d = p2d_dir / f"{pdf.stem}.docx"
        t0 = time.monotonic()
        if not out_p2d.exists():
            cv = Converter(str(pdf))
            cv.convert(str(out_p2d))
            cv.close()
        t_p2d = round(time.monotonic() - t0, 2)

        out_ex = ex_dir / f"{pdf.stem}.docx"
        t1 = time.monotonic()
        if not out_ex.exists():
            with pdf.open("rb") as fh:
                resp = client.post("/api/convert", files={"file": (pdf.name, fh, "application/pdf")}, data={"layout_mode": "exact"})
            if resp.status_code == 200:
                dl = client.get(resp.json()["download_url"])
                out_ex.write_bytes(dl.content)
        t_ex = round(time.monotonic() - t1, 2)

        sc_p2d = _score_docx(pdf, out_p2d)
        sc_ex = _score_docx(pdf, out_ex)
        xc_p2d = _xml_counts(out_p2d)
        xc_ex = _xml_counts(out_ex)
        sz_p2d = round(out_p2d.stat().st_size / 1024, 1)
        sz_ex = round(out_ex.stat().st_size / 1024, 1)

        p2d_metrics.append({**sc_p2d, **xc_p2d, "sec": t_p2d, "kb": sz_p2d})
        ex_metrics.append({**sc_ex, **xc_ex, "sec": t_ex, "kb": sz_ex})

        rows.append(
            f"| {pdf.name} | pdf2docx | {sc_p2d['pages_in']}/{sc_p2d['pages_out']} | {sc_p2d['recall']} | {sc_p2d['dup']} | {sc_p2d['disp_med']}/{sc_p2d['disp_max']} | {sc_p2d['gfx_miss']}/{sc_p2d['gfx_ext']} | {xc_p2d['imgs']} | {xc_p2d['tbl']} | {xc_p2d['framePr']}/{xc_p2d['p']} | {t_p2d} | {sz_p2d} |\n"
            f"| {pdf.name} | exact | {sc_ex['pages_in']}/{sc_ex['pages_out']} | {sc_ex['recall']} | {sc_ex['dup']} | {sc_ex['disp_med']}/{sc_ex['disp_max']} | {sc_ex['gfx_miss']}/{sc_ex['gfx_ext']} | {xc_ex['imgs']} | {xc_ex['tbl']} | {xc_ex['framePr']}/{xc_ex['p']} | {t_ex} | {sz_ex} |"
        )

    for stem in ("sample_a_headings_paragraphs", "sample_b_tables", "sample_real_notes_p4"):
        sp = _resolve_pdf(f"{stem}.pdf")
        _make_3way_sbs(sp, p2d_dir / f"{stem}.docx", ex_dir / f"{stem}.docx", ROOT / "reports" / "bakeoff" / f"sbs_{stem}.png")

    def _avg(lst: list[dict], key: str) -> float:
        return round(statistics.mean(x[key] for x in lst), 3)

    summary = (
        "| Converter | Avg Recall | Avg Dup | Avg Disp Med/Max | Avg Gfx Miss/Ext | Avg Imgs | Avg Tbl | Avg framePr/p | Avg Sec | Avg KB |\n"
        "|---|---|---|---|---|---|---|---|---|---|\n"
        f"| pdf2docx | {_avg(p2d_metrics,'recall')} | {_avg(p2d_metrics,'dup')} | {_avg(p2d_metrics,'disp_med')}/{_avg(p2d_metrics,'disp_max')} | {_avg(p2d_metrics,'gfx_miss')}/{_avg(p2d_metrics,'gfx_ext')} | {_avg(p2d_metrics,'imgs')} | {_avg(p2d_metrics,'tbl')} | {_avg(p2d_metrics,'framePr')}/{_avg(p2d_metrics,'p')} | {_avg(p2d_metrics,'sec')} | {_avg(p2d_metrics,'kb')} |\n"
        f"| exact | {_avg(ex_metrics,'recall')} | {_avg(ex_metrics,'dup')} | {_avg(ex_metrics,'disp_med')}/{_avg(ex_metrics,'disp_max')} | {_avg(ex_metrics,'gfx_miss')}/{_avg(ex_metrics,'gfx_ext')} | {_avg(ex_metrics,'imgs')} | {_avg(ex_metrics,'tbl')} | {_avg(ex_metrics,'framePr')}/{_avg(ex_metrics,'p')} | {_avg(ex_metrics,'sec')} | {_avg(ex_metrics,'kb')} |"
    )

    header = "| Document | Converter | Pages (in/out) | Recall | Dup | Disp (med/max) | Gfx (miss/ext) | Imgs | Tbl | framePr/p | Sec | KB |\n|---|---|---|---|---|---|---|---|---|---|---|---|"
    md = f"# Bake-off Experiment: pdf2docx vs exact\n\n## Per-Document Comparison\n{header}\n" + "\n".join(rows) + f"\n\n## Summary Averages\n{summary}\n"
    (ROOT / "reports" / "bakeoff" / "bakeoff_report.md").write_text(md, encoding="utf-8")
    print(summary)


if __name__ == "__main__":
    main()
