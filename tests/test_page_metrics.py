import io
from pathlib import Path
import pymupdf
from PIL import Image
from app.quality.page_metrics import evaluate_pages


def test_page_metrics_all_gates(tmp_path: Path):
    src = tmp_path / "src.pdf"
    doc = pymupdf.open()
    p = doc.new_page(width=594, height=792)
    for i in range(4):
        p.insert_text((72, 100 + i * 24), f"Line {i} with several distinct words for testing metrics.", fontsize=11)
    buf = io.BytesIO()
    Image.new("RGB", (120, 80), (40, 80, 160)).save(buf, format="PNG")
    p.insert_image(pymupdf.Rect(72, 240, 192, 320), stream=buf.getvalue())
    doc.save(str(src))
    doc.close()

    # (a) identical -> passed
    res_ok = evaluate_pages(src, src, {1: "F"})
    assert res_ok[0].passed is True

    # (b) shifted 15 pt -> DISP
    sh = tmp_path / "sh.pdf"
    d = pymupdf.open()
    p2 = d.new_page(width=594, height=792)
    for i in range(4):
        p2.insert_text((87, 100 + i * 24), f"Line {i} with several distinct words for testing metrics.", fontsize=11)
    p2.insert_image(pymupdf.Rect(72, 240, 192, 320), stream=buf.getvalue())
    d.save(str(sh)); d.close()
    res_sh = evaluate_pages(src, sh, {1: "F"})
    assert "DISP" in res_sh[0].reasons
    assert abs(res_sh[0].disp_median_pt - 15.0) <= 1.0

    # (c) image removed -> GFX_MISSING
    noimg = tmp_path / "noimg.pdf"
    d = pymupdf.open()
    p3 = d.new_page(width=594, height=792)
    for i in range(4):
        p3.insert_text((72, 100 + i * 24), f"Line {i} with several distinct words for testing metrics.", fontsize=11)
    d.save(str(noimg)); d.close()
    res_noimg = evaluate_pages(src, noimg, {1: "F"})
    assert "GFX_MISSING" in res_noimg[0].reasons

    # (d) 5% words deleted -> RECALL
    delw = tmp_path / "delw.pdf"
    d = pymupdf.open()
    p4 = d.new_page(width=594, height=792)
    for i in range(3):
        p4.insert_text((72, 100 + i * 24), f"Line {i} with several distinct words for testing metrics.", fontsize=11)
    p4.insert_text((72, 172), "Line 3 with several distinct words.", fontsize=11)
    p4.insert_image(pymupdf.Rect(72, 240, 192, 320), stream=buf.getvalue())
    d.save(str(delw)); d.close()
    res_del = evaluate_pages(src, delw, {1: "F"})
    assert "RECALL" in res_del[0].reasons

    # (e) line duplicated -> DUP
    dup = tmp_path / "dup.pdf"
    d = pymupdf.open()
    p5 = d.new_page(width=594, height=792)
    for i in range(4):
        p5.insert_text((72, 100 + i * 24), f"Line {i} with several distinct words for testing metrics.", fontsize=11)
    p5.insert_text((72, 200), "Line 0 with several distinct words for testing metrics.", fontsize=11)
    p5.insert_image(pymupdf.Rect(72, 240, 192, 320), stream=buf.getvalue())
    d.save(str(dup)); d.close()
    res_dup = evaluate_pages(src, dup, {1: "F"})
    assert "DUP" in res_dup[0].reasons

    # (f) extra page -> COUNT
    ext = tmp_path / "ext.pdf"
    d = pymupdf.open()
    d.insert_pdf(pymupdf.open(str(src)))
    d.new_page(width=594, height=792)
    d.save(str(ext)); d.close()
    res_ext = evaluate_pages(src, ext, {1: "F"})
    assert "COUNT" in res_ext[0].reasons
