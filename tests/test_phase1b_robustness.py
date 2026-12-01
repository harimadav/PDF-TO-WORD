"""Phase 1B robustness tests: unverified_frame default and localized COUNT escalation."""
from pathlib import Path
from unittest.mock import patch

import pymupdf

from app.quality.page_metrics import PageResult
from app.services.engine.exact_router import convert_exact


def _make_pdf(path: Path, pages: int = 1) -> None:
    doc = pymupdf.open()
    for i in range(pages):
        p = doc.new_page(width=595, height=842)
        p.insert_text((72, 100), f"Page {i + 1} content", fontsize=12)
    doc.save(str(path))
    doc.close()


def test_missing_soffice_returns_unverified_frame(tmp_path: Path) -> None:
    pdf = tmp_path / "missing.pdf"
    out = tmp_path / "missing.docx"
    _make_pdf(pdf, pages=1)

    with patch("app.services.engine.exact_router._find_soffice", return_value=None):
        res = convert_exact(pdf, out)

    assert out.exists()
    assert res["page_modes"] == {1: "F"}
    assert res["verify_method"] == "unverified"
    assert res["fit_status"] == "unverified_frame"
    assert res["render_error"]["returncode"] == -1


def test_count_mismatch_escalates_only_offending_page(tmp_path: Path) -> None:
    pdf = tmp_path / "src2.pdf"
    out = tmp_path / "out2.docx"
    _make_pdf(pdf, pages=2)

    # Create a 3-page rendered PDF where page 1 matches src page 1, page 2 diverges
    rpdf = tmp_path / "ren3.pdf"
    rdoc = pymupdf.open()
    p1 = rdoc.new_page(width=595, height=842)
    p1.insert_text((72, 100), "Page 1 content", fontsize=12)
    p2 = rdoc.new_page(width=595, height=842)
    p2.insert_text((72, 100), "Different text on page 2", fontsize=12)
    rdoc.new_page(width=595, height=842)
    rdoc.save(str(rpdf))
    rdoc.close()

    rpdf2 = tmp_path / "ren2.pdf"
    _make_pdf(rpdf2, pages=2)

    calls = {"n": 0}

    def fake_render(docx_p, out_d, timeout_s=120.0):
        calls["n"] += 1
        return rpdf if calls["n"] == 1 else rpdf2

    with patch("app.services.engine.exact_router.render_docx_with_soffice", side_effect=fake_render), \
         patch("app.services.engine.exact_router.evaluate_pages", return_value=[
             PageResult(1, "F", 3, 3, 1.0, 0.0, 0.0, 0.0, 0.0, 0.0, 0.0, 0.0, 1.0, [], True, True),
             PageResult(2, "V", 3, 3, 1.0, 0.0, 0.0, 0.0, 0.0, 0.0, 0.0, 0.0, 1.0, [], True, True),
         ]):
        res = convert_exact(pdf, out)

    assert res["page_modes"] == {1: "F", 2: "V"}
    assert res["page_reasons"] == {2: ["COUNT"]}
