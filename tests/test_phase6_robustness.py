"""Phase 6 robustness tests: missing LibreOffice and LibreOffice timeout."""
import subprocess
from pathlib import Path
from unittest.mock import patch

import pymupdf

from app.services.engine.exact_router import convert_exact


def _make_pdf(path: Path) -> None:
    doc = pymupdf.open()
    p = doc.new_page(width=595, height=842)
    p.insert_text((72, 100), "Robustness test page", fontsize=12)
    doc.save(str(path))
    doc.close()


def test_libreoffice_missing_returns_visual_unverified(tmp_path: Path) -> None:
    pdf = tmp_path / "missing_lo.pdf"
    out = tmp_path / "missing_lo.docx"
    _make_pdf(pdf)

    with patch("app.services.engine.exact_router._find_soffice", return_value=r"C:\nonexistent\soffice.exe"):
        res = convert_exact(pdf, out)

    assert out.exists()
    assert res["page_modes"] == {1: "V"}
    assert res["verify_method"] == "unverified"
    assert "unverified" in res["fit_status"]
    assert "RENDER_FAILED" in res["page_reasons"][1]


def test_libreoffice_timeout_returns_visual_unverified(tmp_path: Path) -> None:
    pdf = tmp_path / "hang_lo.pdf"
    out = tmp_path / "hang_lo.docx"
    _make_pdf(pdf)

    with patch("app.services.engine.exact_router.subprocess.run", side_effect=subprocess.TimeoutExpired("soffice", 0.01)):
        res = convert_exact(pdf, out)

    assert out.exists()
    assert res["page_modes"] == {1: "V"}
    assert res["verify_method"] == "unverified"
    assert "unverified" in res["fit_status"]
    assert "RENDER_FAILED" in res["page_reasons"][1]
