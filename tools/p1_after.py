"""Phase 1.4 verification: POST ref_page.pdf to /api/convert (DISABLE_CACHE=1) and check left strip."""
import os
import sys
import tempfile
from pathlib import Path

os.environ["DISABLE_CACHE"] = "1"
ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

import numpy as np
import pymupdf
from fastapi.testclient import TestClient

from app.main import app
from app.quality.page_metrics import evaluate_pages
from app.services.engine.exact_router import render_docx_with_soffice


def main() -> None:
    pdf = ROOT / "tests" / "fixtures" / "ref_page.pdf"
    client = TestClient(app)
    with pdf.open("rb") as fh:
        resp = client.post(
            "/api/convert",
            files={"file": ("ref_page.pdf", fh, "application/pdf")},
            data={"layout_mode": "exact"},
        )
    assert resp.status_code == 200, resp.text
    data = resp.json()
    rep = client.get(f"/api/report/{data['file_id']}").json()
    print(
        "REPORT:",
        "page_modes=", rep.get("page_modes"),
        "page_reasons=", rep.get("page_reasons"),
        "accuracy=", rep.get("accuracy"),
        "editable_share=", rep.get("editable_share"),
    )

    out_docx = ROOT / "reports" / "p1_after.docx"
    dl = client.get(data["download_url"])
    assert dl.status_code == 200
    out_docx.write_bytes(dl.content)

    with tempfile.TemporaryDirectory() as td:
        rpdf = render_docx_with_soffice(out_docx, Path(td))
        assert rpdf is not None
        pr = evaluate_pages(pdf, rpdf, page_modes={1: "F"})
        print("PAGE_RESULT:", pr)
        rdoc = pymupdf.open(str(rpdf))
        pix = rdoc[0].get_pixmap(matrix=pymupdf.Matrix(100 / 72.0, 100 / 72.0), alpha=False)
        arr = np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.height, pix.width, 3).mean(axis=2)
        rdoc.close()
        # Left strip x in 0..86 pt (~0..119 px at 100 dpi)
        left_mean = float(arr[:, :110].mean())
        print("LEFT_STRIP_MEAN_GRAY:", round(left_mean, 2))


if __name__ == "__main__":
    main()
