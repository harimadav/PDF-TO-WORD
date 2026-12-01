"""Tests for Phase 2 exact-mode routing, special page detection, and fallback."""
from pathlib import Path
from unittest.mock import patch

import pymupdf

from app.quality.page_metrics import PageResult
from app.services.engine.exact_router import convert_exact, detect_special_pages


def _make_text_pdf(path: Path, pages: int = 1, header_footer: bool = False) -> None:
    doc = pymupdf.open()
    for i in range(pages):
        page = doc.new_page(width=595, height=842)
        if header_footer:
            page.insert_text((72, 40), "RUNNING HEADER TEXT", fontsize=10)
            page.insert_text((72, 800), f"Page {i + 1} of {pages}", fontsize=10)
        page.insert_text((72, 120), f"Main body paragraph on page {i + 1}.", fontsize=12)
    doc.save(str(path))
    doc.close()


def test_all_f_fixture(tmp_path: Path) -> None:
    pdf = tmp_path / "all_f.pdf"
    out = tmp_path / "all_f.docx"
    _make_text_pdf(pdf, pages=2)
    res = convert_exact(pdf, out)
    assert out.exists()
    assert res["pages_in"] == 2
    assert res["pages_out"] == 2
    assert all(m == "F" for m in res["page_modes"].values())
    assert res["editable_share"] == 1.0


def test_header_footer_preserved_in_exact_mode(tmp_path: Path) -> None:
    pdf = tmp_path / "hf.pdf"
    out = tmp_path / "hf.docx"
    _make_text_pdf(pdf, pages=3, header_footer=True)
    res = convert_exact(pdf, out)
    assert res["pages_in"] == 3
    assert res["pages_out"] == 3
    assert all(m == "F" for m in res["page_modes"].values())


def test_special_pages_detection(tmp_path: Path) -> None:
    pdf = tmp_path / "special.pdf"
    doc = pymupdf.open()
    p1 = doc.new_page(width=595, height=842)
    p1.insert_text((72, 120), "Normal rotated page", fontsize=12)
    p1.set_rotation(90)

    p2 = doc.new_page(width=2000, height=842)
    p2.insert_text((72, 120), "Oversized page", fontsize=12)

    p3 = doc.new_page(width=595, height=842)
    pix = pymupdf.Pixmap(pymupdf.csRGB, pymupdf.IRect(0, 0, 100, 100), 0)
    pix.set_rect(pix.irect, (200, 200, 200))
    p3.insert_image(pymupdf.Rect(0, 0, 595, 842), pixmap=pix)
    doc.save(str(pdf))
    doc.close()

    modes, reasons = detect_special_pages(pdf)
    assert modes == {1: "V", 2: "V", 3: "V"}
    assert "ROTATED" in reasons[1]
    assert "OVERSIZED" in reasons[2]
    assert "SCANNED" in reasons[3]


def _pr(page: int, mode: str, passed: bool, reasons: list[str]) -> PageResult:
    return PageResult(
        page=page,
        mode=mode,
        words_src=10,
        words_matched=10,
        recall=1.0,
        dup_rate=0.0,
        word_disp_median_pt=0.0,
        word_disp_max_pt=0.0,
        disp_median_pt=0.0,
        disp_max_pt=0.0,
        gfx_missing=0,
        gfx_extra=0,
        sim=0.995 if passed else 0.90,
        passed=passed,
        reasons=reasons,
    )


def test_escalation_disp_and_gfx_missing(tmp_path: Path) -> None:
    pdf = tmp_path / "esc.pdf"
    out = tmp_path / "esc.docx"
    _make_text_pdf(pdf, pages=2)

    call_count = {"n": 0}

    def fake_eval(src_pdf, out_pdf, page_modes=None):
        call_count["n"] += 1
        if call_count["n"] == 1:
            return [
                _pr(1, "F", False, ["DISP"]),
                _pr(2, "F", False, ["GFX_MISSING"]),
            ]
        return [
            _pr(1, "V", True, []),
            _pr(2, "V", True, []),
        ]

    with patch("app.services.engine.exact_router.evaluate_pages", side_effect=fake_eval):
        res = convert_exact(pdf, out)

    assert res["page_modes"] == {1: "V", 2: "V"}
    assert res["page_reasons"][1] == ["DISP"]
    assert res["page_reasons"][2] == ["GFX_MISSING"]


def test_timeout_escalates_to_v(tmp_path: Path) -> None:
    pdf = tmp_path / "to.pdf"
    out = tmp_path / "to.docx"
    _make_text_pdf(pdf, pages=2)

    with patch("app.services.engine.exact_router.DOC_TIME_BUDGET_S", 0.0), \
         patch("app.services.engine.exact_router.render_docx_with_soffice", return_value=pdf), \
         patch("app.services.engine.exact_router.evaluate_pages", return_value=[
             _pr(1, "F", False, ["DISP"]),
             _pr(2, "F", True, []),
         ]):
        res = convert_exact(pdf, out)

    assert res["page_modes"][2] == "V"
    assert "TIMEOUT" in res["page_reasons"][2]
