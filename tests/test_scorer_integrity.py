import io
from pathlib import Path
import docx
import pymupdf
from PIL import Image

from app.quality.metrics import evaluate_quality
from app.services.engine.document_model import DocumentModel
from app.services.engine.docx_writer import write_pdf_to_docx


def test_scorer_self_test_good_vs_broken(tmp_path: Path):
    # 1. Known-good fixture
    doc = pymupdf.open()
    p = doc.new_page(width=594, height=792)
    p.insert_text((72, 80), "Scorer Integrity Title", fontsize=18)
    p.insert_text((72, 120), "Paragraph one with clear text for recall.", fontsize=11)
    buf = io.BytesIO()
    Image.new("RGB", (120, 80), (100, 150, 200)).save(buf, format="PNG")
    p.insert_image(pymupdf.Rect(72, 160, 192, 240), stream=buf.getvalue())
    pdf_path = tmp_path / "good.pdf"
    doc.save(str(pdf_path))
    doc.close()

    good_docx = tmp_path / "good.docx"
    dm = DocumentModel(source_path=str(pdf_path), total_pages=1)
    write_pdf_to_docx(pdf_path, good_docx, document_model=dm, auto_frame_fallback=False)
    q_good = evaluate_quality(pdf_path, good_docx, document_model=dm)
    assert q_good.quality_score >= 90.0

    # 2. Broken: missing image
    no_img_docx = tmp_path / "no_img.docx"
    w = docx.Document()
    w.add_paragraph("Scorer Integrity Title")
    w.add_paragraph("Paragraph one with clear text for recall.")
    w.save(str(no_img_docx))
    q_no_img = evaluate_quality(pdf_path, no_img_docx, document_model=dm)
    assert q_no_img.verdict == "FAIL"
    assert q_no_img.quality_score <= 60.0

    # 3. Broken: G4 position shift (40 pt)
    q_shifted = evaluate_quality(
        pdf_path, good_docx, document_model=dm,
        g4_result={"g4_pass": False, "med_disp_pt": 40.0, "max_disp_pt": 40.0},
    )
    assert q_shifted.quality_score <= 85.0
    assert q_shifted.verdict == "WARN"

    # 4. Broken: shuffled paragraphs / duplicated text
    dup_docx = tmp_path / "dup.docx"
    w2 = docx.Document()
    w2.add_paragraph("Paragraph one with clear text for recall.")
    w2.add_paragraph("Paragraph one with clear text for recall.")
    w2.add_paragraph("Scorer Integrity Title")
    w2.save(str(dup_docx))
    q_dup = evaluate_quality(pdf_path, dup_docx, document_model=dm)
    assert q_dup.quality_score < q_good.quality_score

