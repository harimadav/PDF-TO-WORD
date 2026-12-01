"""Phase 1.1 reproduction helper."""
import sys
import tempfile
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from app.quality.page_metrics import evaluate_pages
from app.services.engine.docx_writer import write_pdf_to_docx
from app.services.engine.exact_router import render_docx_with_soffice


def main() -> None:
    pdf = ROOT / "tests" / "fixtures" / "ref_page.pdf"
    out = ROOT / "reports" / "p1_repro_f.docx"
    write_pdf_to_docx(pdf, out, auto_frame_fallback=False, page_modes={1: "F"})
    with tempfile.TemporaryDirectory() as d:
        rpdf = render_docx_with_soffice(out, Path(d))
        print("REPRO_EVAL:", evaluate_pages(pdf, rpdf, {1: "F"}))

    with zipfile.ZipFile(out) as zf:
        root = ET.fromstring(zf.read("word/document.xml"))
    ns = {
        "wp": "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
        "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    }
    r_ns = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed"
    for idx, anc in enumerate(root.findall(".//wp:anchor", ns)):
        ext = anc.find("wp:extent", ns)
        posH = anc.find("wp:positionH/wp:posOffset", ns)
        posV = anc.find("wp:positionV/wp:posOffset", ns)
        blip = anc.find(".//a:blip", ns)
        rid = blip.attrib.get(r_ns) if blip is not None else None
        cx = round(int(ext.attrib["cx"]) / 12700, 1) if ext is not None else None
        cy = round(int(ext.attrib["cy"]) / 12700, 1) if ext is not None else None
        px = round(int(posH.text) / 12700, 1) if posH is not None else None
        py = round(int(posV.text) / 12700, 1) if posV is not None else None
        print(
            f"ANCHOR {idx}: relH={anc.attrib.get('relativeHeight')} "
            f"behind={anc.attrib.get('behindDoc')} size=({cx},{cy}) pos=({px},{py}) rId={rid}"
        )


if __name__ == "__main__":
    main()
