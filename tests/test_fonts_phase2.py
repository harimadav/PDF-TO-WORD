"""Phase 2 font parsing, fontTable.xml fallback, and serif/sans class agreement tests."""
import os
import tempfile
from pathlib import Path

import docx
import pymupdf
from fastapi.testclient import TestClient

from app.main import app
from app.services.engine.docx_writer import write_pdf_to_docx
from app.services.engine.exact_router import render_docx_with_soffice
from app.services.engine.fonts import parse_pdf_font, write_font_table_fallbacks


def test_parse_pdf_font_expected_tuples() -> None:
    cases = [
        ("Myriad-Roman", 0, ("Myriad", False, False, "sans")),
        ("ABCDEF+Myriad-Bold", 0, ("Myriad", True, False, "sans")),
        ("Minion-Black", 0, ("Minion", True, False, "serif")),
        ("TimesNewRomanPSMT", 0, ("Times New Roman", False, False, "serif")),
        ("Arial-BoldMT", 0, ("Arial", True, False, "sans")),
        ("Calibri-Italic", 0, ("Calibri", False, True, "sans")),
        ("CourierNewPSMT", 0, ("Courier New", False, False, "mono")),
        ("SourceSerif4-Regular", 0, ("Source Serif 4", False, False, "serif")),
    ]
    for raw, flags, expected in cases:
        assert parse_pdf_font(raw, flags) == expected


def test_style_tokens_never_select_family() -> None:
    fam, bold, italic, cls = parse_pdf_font("Myriad-Roman", 0)
    assert fam == "Myriad"
    assert cls == "sans"
    fam2, bold2, _, cls2 = parse_pdf_font("Minion-Black", 0)
    assert fam2 == "Minion"
    assert bold2 is True
    assert cls2 == "serif"


def test_font_table_fallbacks_reopens(tmp_path: Path) -> None:
    d = docx.Document()
    d.add_paragraph("Hello")
    write_font_table_fallbacks(d, {"Myriad": "sans", "Minion": "serif", "Courier New": "mono"})
    out = tmp_path / "ft.docx"
    d.save(str(out))
    reopened = docx.Document(str(out))
    assert len(reopened.paragraphs) == 1


def test_ref_page_class_agreement_and_report_fonts() -> None:
    os.environ["DISABLE_CACHE"] = "1"
    pdf = Path("tests/fixtures/ref_page.pdf")
    client = TestClient(app)
    with pdf.open("rb") as fh:
        resp = client.post(
            "/api/convert",
            files={"file": ("ref_page.pdf", fh, "application/pdf")},
            data={"layout_mode": "exact"},
        )
    assert resp.status_code == 200
    data = resp.json()
    rep = client.get(f"/api/report/{data['file_id']}").json()
    assert "fonts_not_installed" in rep
    assert isinstance(rep["fonts_not_installed"], list)

    out_docx = Path("reports/p2_ref_f.docx")
    out_docx.write_bytes(client.get(data["download_url"]).content)

    with tempfile.TemporaryDirectory() as td:
        rpdf = render_docx_with_soffice(out_docx, Path(td))
        assert rpdf is not None
        d_src = pymupdf.open(str(pdf))
        d_out = pymupdf.open(str(rpdf))
        src_lines = []
        for b in d_src[0].get_text("dict").get("blocks", []):
            for l in b.get("lines", []):
                spans = l.get("spans", [])
                if spans and "".join(s["text"] for s in spans).strip():
                    src_lines.append("serif" if (spans[0]["flags"] & 4) else "sans")
        out_lines = []
        for b in d_out[0].get_text("dict").get("blocks", []):
            for l in b.get("lines", []):
                spans = l.get("spans", [])
                if spans and "".join(s["text"] for s in spans).strip():
                    out_lines.append("serif" if (spans[0]["flags"] & 4) else "sans")
        d_src.close()
        d_out.close()

        n = min(len(src_lines), len(out_lines))
        agree = sum(1 for i in range(n) if src_lines[i] == out_lines[i]) / max(1, n)
        print(f"CLASS_AGREEMENT: {agree:.4f} ({n} lines)")
        assert agree >= 0.95
