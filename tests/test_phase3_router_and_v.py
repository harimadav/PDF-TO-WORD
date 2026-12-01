"""Phase 3 tests: V-page blurred check, text-bleed detection, no w:vanish, final-verify accuracy."""
import io
import tempfile
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path
from unittest.mock import patch

import docx
import pymupdf
from PIL import Image

from app.quality.page_metrics import PageResult, evaluate_pages
from app.services.engine.docx_writer import write_pdf_to_docx
from app.services.engine.exact_router import convert_exact, render_docx_with_soffice
from app.services.engine.images import insert_floating_image_to_docx


def _make_pdf(path: Path, text: str = "Searchable V-mode text") -> None:
    d = pymupdf.open()
    p = d.new_page(width=595, height=842)
    p.insert_text((72, 120), text, fontsize=14)
    d.save(str(path))
    d.close()


def test_v_page_has_no_vanish_and_passes_blurred_check(tmp_path: Path) -> None:
    pdf = tmp_path / "v_ok.pdf"
    out = tmp_path / "v_ok.docx"
    _make_pdf(pdf, "Searchable V-mode text")

    write_pdf_to_docx(pdf, out, auto_frame_fallback=False, page_modes={1: "V"})
    with zipfile.ZipFile(out) as zf:
        xml_bytes = zf.read("word/document.xml")
    assert b"w:vanish" not in xml_bytes
    assert b"Searchable V-mode text" in xml_bytes

    with tempfile.TemporaryDirectory() as td:
        rpdf = render_docx_with_soffice(out, Path(td))
        assert rpdf is not None
        res = evaluate_pages(pdf, rpdf, page_modes={1: "V"})
        assert res[0].passed is True
        assert res[0].sim >= 0.985


def test_v_page_text_bleed_is_detected(tmp_path: Path) -> None:
    src = tmp_path / "src.pdf"
    bleed = tmp_path / "bleed.pdf"
    _make_pdf(src, "Clean background")
    d = pymupdf.open()
    p = d.new_page(width=595, height=842)
    p.insert_text((72, 120), "Clean background", fontsize=14)
    for y in range(200, 600, 40):
        p.insert_text((72, y), "BLEEDING TEXT OVERLAY BLOCK " * 2, fontsize=22, color=(0, 0, 0))
    d.save(str(bleed))
    d.close()

    res = evaluate_pages(src, bleed, page_modes={1: "V"})
    assert res[0].passed is False
    assert "V_FAILED_SANITY" in res[0].reasons


def test_final_verify_drives_accuracy(tmp_path: Path) -> None:
    pdf = tmp_path / "fin.pdf"
    out = tmp_path / "fin.docx"
    _make_pdf(pdf, "Final verify test")

    calls = {"n": 0}

    def fake_eval(src_p, out_p, page_modes=None):
        calls["n"] += 1
        if calls["n"] <= 3:
            return [PageResult(1, "F", 3, 3, 1.0, 0.0, 20.0, 25.0, 20.0, 25.0, 0.0, 0.0, 0.9, ["DISP"], False, True)]
        return [PageResult(1, "V", 3, 3, 1.0, 0.0, 0.0, 0.0, 0.0, 0.0, 0.0, 0.0, 1.0, [], True, True)]

    with patch("app.services.engine.exact_router.render_docx_with_soffice", return_value=pdf), \
         patch("app.services.engine.exact_router.evaluate_pages", side_effect=fake_eval):
        res = convert_exact(pdf, out)

    assert res["page_modes"] == {1: "V"}
    assert res["accuracy"] == 1.0
