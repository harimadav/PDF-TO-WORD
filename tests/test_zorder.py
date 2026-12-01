"""Phase 1 Z-order tests: unique strictly increasing relativeHeight per document."""
import io
import tempfile
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

import docx
import numpy as np
import pymupdf
from PIL import Image

from app.services.engine.exact_router import render_docx_with_soffice
from app.services.engine.images import insert_floating_image_to_docx


def _solid_png(rgb: tuple[int, int, int], w: int = 100, h: int = 100) -> bytes:
    buf = io.BytesIO()
    Image.new("RGB", (w, h), rgb).save(buf, format="PNG")
    return buf.getvalue()


def _extract_anchors(docx_path: Path) -> list[tuple[int, int]]:
    with zipfile.ZipFile(docx_path) as zf:
        root = ET.fromstring(zf.read("word/document.xml"))
    ns = {"wp": "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"}
    return [
        (int(a.attrib["relativeHeight"]), int(a.attrib["behindDoc"]))
        for a in root.findall(".//wp:anchor", ns)
    ]


def test_two_behind_images_overlapping_in_z(tmp_path: Path) -> None:
    d = docx.Document()
    sec = d.sections[0]
    sec.page_width = docx.shared.Pt(594)
    sec.page_height = docx.shared.Pt(792)
    sec.left_margin = sec.right_margin = sec.top_margin = sec.bottom_margin = docx.shared.Pt(0)

    # Larger light background + smaller dark strip overlapping at left
    insert_floating_image_to_docx(d, _solid_png((200, 200, 200)), 0.0, 0.0, 400.0, 400.0, behind_doc=True)
    insert_floating_image_to_docx(d, _solid_png((60, 60, 60)), 0.0, 0.0, 100.0, 400.0, behind_doc=True)
    out = tmp_path / "two_bg.docx"
    d.save(str(out))

    anchors = _extract_anchors(out)
    assert len(anchors) == 2
    rels = [r for r, _ in anchors]
    assert len(set(rels)) == 2
    assert rels[1] > rels[0]
    assert all(b == 1 for _, b in anchors)

    with tempfile.TemporaryDirectory() as td:
        rpdf = render_docx_with_soffice(out, Path(td))
        assert rpdf is not None
        rdoc = pymupdf.open(str(rpdf))
        pix = rdoc[0].get_pixmap(matrix=pymupdf.Matrix(100 / 72.0, 100 / 72.0), alpha=False)
        arr = np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.height, pix.width, 3).mean(axis=2)
        rdoc.close()
        # Left strip (x in 10..80 pt -> ~14..111 px) must be dark (< 120)
        # Right region (x in 150..350 pt -> ~208..486 px) must be light gray (< 230)
        left_mean = float(arr[50:300, 15:100].mean())
        right_mean = float(arr[50:300, 210:400].mean())
        assert left_mean < 230.0
        assert right_mean < 230.0


def test_background_strip_and_foreground_image(tmp_path: Path) -> None:
    d = docx.Document()
    insert_floating_image_to_docx(d, _solid_png((80, 80, 80)), 0.0, 0.0, 86.0, 792.0, behind_doc=True)
    insert_floating_image_to_docx(d, _solid_png((40, 100, 200)), 100.0, 200.0, 200.0, 150.0, behind_doc=False)
    out = tmp_path / "bg_fg.docx"
    d.save(str(out))

    anchors = _extract_anchors(out)
    assert len(anchors) == 2
    bg_rel, bg_b = anchors[0]
    fg_rel, fg_b = anchors[1]
    assert bg_b == 1 and fg_b == 0
    assert fg_rel > bg_rel


def test_no_duplicate_relative_heights(tmp_path: Path) -> None:
    d = docx.Document()
    for i in range(4):
        insert_floating_image_to_docx(d, _solid_png((100, 100, 100)), 10.0 * i, 10.0 * i, 50.0, 50.0, behind_doc=True)
    for i in range(3):
        insert_floating_image_to_docx(d, _solid_png((50, 150, 200)), 20.0 * i, 20.0 * i, 50.0, 50.0, behind_doc=False)
    out = tmp_path / "no_dup.docx"
    d.save(str(out))

    rels = [r for r, _ in _extract_anchors(out)]
    assert len(rels) == 7
    assert len(set(rels)) == 7
