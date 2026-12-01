import io
import json
import subprocess
import tempfile
from pathlib import Path
import pymupdf
from PIL import Image, ImageDraw
import pytest

from app.quality.metrics import evaluate_quality
from app.services.engine.document_model import DocumentModel
from app.services.engine.docx_writer import write_pdf_to_docx

SYNTH_DIR = Path("tests/fixtures/synth")
SOFFICE = r"C:\Program Files\LibreOffice\program\soffice.exe"


def _render_pages(docx_path: Path, out_dir: Path) -> int:
    if not Path(SOFFICE).exists():
        return -1
    with tempfile.TemporaryDirectory() as prof:
        cmd = [SOFFICE, f"-env:UserInstallation={Path(prof).as_uri()}", "--headless", "--convert-to", "pdf", "--outdir", str(out_dir), str(docx_path)]
        subprocess.run(cmd, capture_output=True, text=True, timeout=120, check=True)
    d = pymupdf.open(str(out_dir / f"{docx_path.stem}.pdf"))
    n = len(d)
    d.close()
    return n


def _build_fixtures():
    SYNTH_DIR.mkdir(parents=True, exist_ok=True)
    # (a) single page text + headings + underline + bold/italic
    d = pymupdf.open()
    p = d.new_page(width=594, height=792)
    p.insert_text((72, 80), "Document Title", fontsize=20)
    p.insert_text((72, 120), "Section Heading", fontsize=14)
    p.insert_text((72, 150), "Body paragraph with clear readable text.", fontsize=11)
    d.save(str(SYNTH_DIR / "a_text_headings.pdf"))
    d.close()

    # (b) two-column page with full-width heading
    d = pymupdf.open()
    p = d.new_page(width=594, height=792)
    p.insert_text((72, 60), "Full Width Two-Column Title", fontsize=16)
    for i in range(4):
        p.insert_text((54, 110 + i * 18), f"Left column line {i+1} with prose.", fontsize=10.5)
        p.insert_text((320, 110 + i * 18), f"Right column line {i+1} with prose.", fontsize=10.5)
    d.save(str(SYNTH_DIR / "b_two_column.pdf"))
    d.close()

    # (c) bordered table
    d = pymupdf.open()
    p = d.new_page(width=594, height=792)
    p.draw_rect(pymupdf.Rect(72, 100, 400, 180), color=(0, 0, 0), width=1)
    p.draw_line((72, 140), (400, 140), color=(0, 0, 0), width=1)
    p.draw_line((236, 100), (236, 180), color=(0, 0, 0), width=1)
    p.insert_text((85, 125), "Col A", fontsize=10)
    p.insert_text((250, 125), "Col B", fontsize=10)
    p.insert_text((85, 165), "Val 1", fontsize=10)
    p.insert_text((250, 165), "Val 2", fontsize=10)
    d.save(str(SYNTH_DIR / "c_table.pdf"))
    d.close()

    # (d) captioned figure
    d = pymupdf.open()
    p = d.new_page(width=594, height=792)
    buf = io.BytesIO()
    Image.new("RGB", (240, 140), (180, 200, 220)).save(buf, format="PNG")
    p.insert_image(pymupdf.Rect(100, 100, 340, 240), stream=buf.getvalue())
    p.insert_text((100, 255), "Figure 1: Captioned synthetic diagram.", fontsize=10)
    d.save(str(SYNTH_DIR / "d_captioned_figure.pdf"))
    d.close()

    # (e) 3-page with header, footer, page numbers
    d = pymupdf.open()
    for i in range(3):
        p = d.new_page(width=594, height=792)
        p.insert_text((72, 36), "Synthetic Spec Header", fontsize=9)
        p.insert_text((72, 100), f"Page {i+1} body content.", fontsize=11)
        p.insert_text((280, 760), f"{i+1}", fontsize=9)
    d.save(str(SYNTH_DIR / "e_multipage_hf.pdf"))
    d.close()

    # (f) landscape page
    d = pymupdf.open()
    p = d.new_page(width=792, height=594)
    p.insert_text((72, 80), "Landscape Presentation Slide", fontsize=18)
    p.insert_text((72, 120), "Wide format content.", fontsize=11)
    d.save(str(SYNTH_DIR / "f_landscape.pdf"))
    d.close()


def test_synth_fixtures_gates(tmp_path: Path):
    _build_fixtures()
    results = []
    for pdf_path in sorted(SYNTH_DIR.glob("*.pdf")):
        out_docx = tmp_path / f"{pdf_path.stem}.docx"
        dm = DocumentModel(source_path=str(pdf_path), total_pages=0)
        write_pdf_to_docx(pdf_path, out_docx, document_model=dm)
        q = evaluate_quality(pdf_path, out_docx, document_model=dm)
        pages_in = len(dm.pages)
        pages_out = _render_pages(out_docx, tmp_path)
        g1 = (pages_in == pages_out) if pages_out > 0 else True
        g2 = q.docx_images >= q.pdf_images
        g3 = q.text_similarity >= 0.95
        assert g1, f"{pdf_path.name} G1 failed: {pages_in} -> {pages_out}"
        assert g2, f"{pdf_path.name} G2 failed: {q.pdf_images} -> {q.docx_images}"
        assert g3, f"{pdf_path.name} G3 failed: {q.text_similarity}"
        results.append({"name": pdf_path.name, "pages_in": pages_in, "pages_out": pages_out, "G1": g1, "G2": g2, "G3": g3, "score": q.quality_score})
    Path("reports/benchmark.json").write_text(json.dumps(results, indent=2), encoding="utf-8")
