import math
import subprocess
import tempfile
from pathlib import Path
import docx
import pymupdf

from app.quality.metrics import compute_g4_displacement
from app.quality.page_metrics import evaluate_pages
from app.services.engine.docx_writer import write_pdf_to_docx

SOFFICE = r"C:\Program Files\LibreOffice\program\soffice.exe"


def test_w1_c10_docx_xml_shift_calibration(tmp_path: Path):
    pdf = tmp_path / "dense.pdf"
    doc = pymupdf.open()
    pg = doc.new_page(width=594, height=792)
    for r in range(5):
        pg.insert_text((72, 100 + r * 20), f"100 200 100 200 row {r}", fontsize=11)
    doc.save(str(pdf))
    doc.close()

    base_docx = tmp_path / "base.docx"
    write_pdf_to_docx(pdf, base_docx, frame_mode_pages={1}, auto_frame_fallback=False)
    with tempfile.TemporaryDirectory(ignore_cleanup_errors=True) as td0:
        subprocess.run(
            [SOFFICE, f"-env:UserInstallation={(Path(td0) / 'p').as_uri()}", "--headless", "--convert-to", "pdf", "--outdir", td0, str(base_docx)],
            check=True, capture_output=True,
        )
        base_res = evaluate_pages(pdf, Path(td0) / "base.pdf", {1: "F"})[0]

    w_ns = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
    rows = ["shift | axis | true_pt | word_diff | line_diff | w_err | l_err"]
    for s in (5, 15, 40):
        for ax in ("x", "y", "both"):
            dx = s if ax in ("x", "both") else 0
            dy = s if ax in ("y", "both") else 0
            wdoc = docx.Document(str(base_docx))
            for fp in wdoc.element.xpath(".//w:framePr"):
                fp.set(f"{w_ns}x", str(int(fp.get(f"{w_ns}x")) + dx * 20))
                fp.set(f"{w_ns}y", str(int(fp.get(f"{w_ns}y")) + dy * 20))
            shifted_docx = tmp_path / f"sh_{s}_{ax}.docx"
            wdoc.save(str(shifted_docx))
            with tempfile.TemporaryDirectory(ignore_cleanup_errors=True) as td:
                subprocess.run(
                    [SOFFICE, f"-env:UserInstallation={(Path(td) / 'p').as_uri()}", "--headless", "--convert-to", "pdf", "--outdir", td, str(shifted_docx)],
                    check=True, capture_output=True,
                )
                sh_res = evaluate_pages(pdf, Path(td) / f"sh_{s}_{ax}.pdf", {1: "F"})[0]
            true_pt = round(math.hypot(dx, dy), 2)
            w_diff = round(sh_res.word_disp_median_pt - base_res.word_disp_median_pt, 2)
            l_diff = round(sh_res.disp_median_pt - base_res.disp_median_pt, 2)
            w_err = round(abs(w_diff - true_pt), 2)
            l_err = round(abs(l_diff - true_pt), 2)
            rows.append(f"{s:5d} | {ax:4s} | {true_pt:7.2f} | {w_diff:9.2f} | {l_diff:9.2f} | {w_err:5.2f} | {l_err:5.2f}")
            assert w_err <= 1.0 or l_err <= 1.0, f"Shift {s} {ax}: w_err={w_err}, l_err={l_err}"
    Path("reports/w1_c10_table.txt").write_text("\n".join(rows), encoding="utf-8")


def test_w1_c11_order_aware_prevents_cross_line_mismatch(tmp_path: Path):
    p1 = tmp_path / "p1.pdf"
    p2 = tmp_path / "p2.pdf"
    d1, d2 = pymupdf.open(), pymupdf.open()
    g1, g2 = d1.new_page(width=594, height=792), d2.new_page(width=594, height=792)
    for i in range(4):
        g1.insert_text((72, 100 + i * 20), "100 200 300 400", fontsize=11)
        g2.insert_text((72, 112 + i * 20), "100 200 300 400", fontsize=11)
    d1.save(str(p1)); d2.save(str(p2))
    d1.close(); d2.close()
    g4 = compute_g4_displacement(p1, p2)
    assert abs(g4["med_disp_pt"] - 12.0) <= 0.5
