"""Targeted unit tests for Phase 5 — Image, Diagram and Visual Content Preservation."""

import io
from pathlib import Path
import docx
from PIL import Image
import pymupdf
import pytest

from app.services.engine.docx_writer import write_pdf_to_docx
from app.services.engine.extractor import extract_page_images, extract_page_text_lines
from app.services.engine.images import (
    extract_vector_diagrams,
    insert_image_to_docx,
    render_vector_graphic_region,
)


@pytest.fixture
def sample_f_pdf() -> Path:
    p = Path("tests/samples/sample_f_images.pdf")
    assert p.exists(), f"Sample PDF not found: {p}"
    return p


@pytest.fixture
def synthetic_flowchart_pdf(tmp_path: Path) -> Path:
    pdf_path = tmp_path / "flowchart_test.pdf"
    doc = pymupdf.open()
    page = doc.new_page(width=612, height=792)

    # Title
    page.insert_text(pymupdf.Point(54, 50), "Architecture Pipeline", fontsize=16)

    # Box 1
    shape = page.new_shape()
    shape.draw_rect(pymupdf.Rect(100, 140, 240, 200))
    shape.finish(color=(0, 0, 1), fill=(0.9, 0.95, 1.0), width=1.5)

    # Box 2
    shape.draw_rect(pymupdf.Rect(340, 140, 480, 200))
    shape.finish(color=(0, 0, 1), fill=(0.9, 0.95, 1.0), width=1.5)

    # Arrow connecting Box 1 and Box 2
    shape.draw_line(pymupdf.Point(240, 170), pymupdf.Point(340, 170))
    shape.finish(color=(0, 0, 0), width=2.0)
    shape.commit()

    # Labels inside boxes
    page.insert_text(pymupdf.Point(120, 175), "Ingest Node", fontsize=11)
    page.insert_text(pymupdf.Point(360, 175), "Compute Node", fontsize=11)

    # Caption and body text
    page.insert_text(pymupdf.Point(54, 250), "Figure 1: High-level architectural pipeline.", fontsize=10)
    page.insert_text(
        pymupdf.Point(54, 280),
        "This pipeline ingests documents and distributes work to compute nodes.",
        fontsize=11,
    )

    doc.save(str(pdf_path))
    doc.close()
    return pdf_path


def test_raster_image_extraction(sample_f_pdf: Path):
    """Verify embedded raster images are accurately extracted from sample_f_images.pdf."""
    doc = pymupdf.open(sample_f_pdf)
    page = doc[0]
    extracted = extract_page_images(doc, page)
    doc.close()

    assert len(extracted) == 2, f"Expected exactly 2 images, found {len(extracted)}"

    img1, img2 = extracted[0], extracted[1]
    # Check bounding box dimensions
    assert round(img1.width_pt) == 300
    assert round(img1.height_pt) == 140
    assert not img1.is_background
    assert len(img1.image_bytes) > 500

    assert round(img2.width_pt) == 180
    assert round(img2.height_pt) == 150
    assert not img2.is_background
    assert len(img2.image_bytes) > 500


def test_image_aspect_ratio_scaling():
    """Verify insert_image_to_docx preserves proportional aspect ratio under width/height constraints."""
    doc = docx.Document()

    # Create dummy 100x50 PNG (2:1 aspect ratio)
    buf = io.BytesIO()
    img = Image.new("RGB", (100, 50), color="blue")
    img.save(buf, format="PNG")
    raw_bytes = buf.getvalue()

    # Insert with oversize width: 800 pt (max 468 pt)
    p = insert_image_to_docx(
        doc,
        image_bytes=raw_bytes,
        width_pt=800.0,
        height_pt=400.0,
        max_width_pt=468.0,
        max_height_pt=620.0,
    )
    assert p is not None
    # Verify picture XML element exists
    blips = p._element.xpath(".//a:blip")
    assert len(blips) == 1

    # Verify scaled dimensions in drawing extent
    extents = p._element.xpath(".//wp:extent")
    assert len(extents) == 1
    cx = int(extents[0].get("cx"))  # in EMUs (1 pt = 12700 EMUs)
    cy = int(extents[0].get("cy"))
    scaled_w_pt = cx / 12700.0
    scaled_h_pt = cy / 12700.0

    assert abs(scaled_w_pt - 468.0) < 0.5
    assert abs(scaled_h_pt - 234.0) < 0.5
    # Strict 2:1 ratio preserved
    assert abs((scaled_w_pt / scaled_h_pt) - 2.0) < 0.01


def test_tall_image_aspect_ratio_scaling():
    """Verify insert_image_to_docx scales down tall images to prevent page overflow."""
    doc = docx.Document()
    buf = io.BytesIO()
    img = Image.new("RGB", (50, 100), color="red")
    img.save(buf, format="PNG")
    raw_bytes = buf.getvalue()

    # Insert with oversize height: 300x1200 pt (max_h 600 pt)
    p = insert_image_to_docx(
        doc,
        image_bytes=raw_bytes,
        width_pt=300.0,
        height_pt=1200.0,
        max_width_pt=468.0,
        max_height_pt=600.0,
    )
    assert p is not None
    extents = p._element.xpath(".//wp:extent")
    scaled_w_pt = int(extents[0].get("cx")) / 12700.0
    scaled_h_pt = int(extents[0].get("cy")) / 12700.0

    assert abs(scaled_h_pt - 600.0) < 0.5
    assert abs(scaled_w_pt - 150.0) < 0.5
    # Strict 1:4 ratio preserved
    assert abs((scaled_h_pt / scaled_w_pt) - 4.0) < 0.01


def test_vector_diagram_clustering(synthetic_flowchart_pdf: Path):
    """Verify vector drawings forming a flowchart are clustered into a single diagram."""
    doc = pymupdf.open(synthetic_flowchart_pdf)
    page = doc[0]

    diagrams = extract_vector_diagrams(page)
    doc.close()

    assert len(diagrams) == 1, f"Expected 1 merged flowchart diagram, got {len(diagrams)}"
    diag = diagrams[0]

    assert not diag.is_background
    assert diag.xref == -1
    # Check that diagram bounding box encloses both boxes and connector (from ~96 to ~484)
    assert diag.bbox[0] <= 100.0
    assert diag.bbox[2] >= 480.0
    assert len(diag.image_bytes) > 500


def test_diagram_text_exclusion_no_duplicate_labels(synthetic_flowchart_pdf: Path):
    """Verify text inside vector diagram bounding box is excluded from body text lines."""
    doc = pymupdf.open(synthetic_flowchart_pdf)
    page = doc[0]

    diagrams = extract_vector_diagrams(page)
    assert len(diagrams) == 1
    diag_bbox = diagrams[0].bbox

    # Extract text lines excluding the diagram
    text_lines = extract_page_text_lines(page, excluded_regions=[diag_bbox], doc=doc)
    doc.close()

    all_text = " ".join(l.text for l in text_lines)
    # Diagram internal labels must NOT be present as loose body text
    assert "Ingest Node" not in all_text
    assert "Compute Node" not in all_text
    # Surrounding body text and captions MUST be present
    assert "Architecture Pipeline" in all_text
    assert "Figure 1: High-level architectural pipeline." in all_text


def test_full_page_background_classification(tmp_path: Path):
    """Verify full-page scanned raster image is tagged as is_background=True."""
    pdf_path = tmp_path / "scanned_bg.pdf"
    doc = pymupdf.open()
    page = doc.new_page(width=600, height=800)

    # Insert full page image (600x800)
    buf = io.BytesIO()
    img = Image.new("RGB", (600, 800), color="lightgray")
    img.save(buf, format="PNG")
    page.insert_image(pymupdf.Rect(0, 0, 600, 800), stream=buf.getvalue())
    doc.save(str(pdf_path))
    doc.close()

    doc2 = pymupdf.open(pdf_path)
    extracted = extract_page_images(doc2, doc2[0])
    doc2.close()

    assert len(extracted) == 1
    assert extracted[0].is_background is True


def test_sample_f_images_end_to_end(sample_f_pdf: Path, tmp_path: Path):
    """Verify full DOCX conversion of sample_f_images.pdf preserves exactly 2 images and structure."""
    out_docx = tmp_path / "sample_f_output.docx"
    doc_res = write_pdf_to_docx(sample_f_pdf, out_docx)

    d = docx.Document(str(out_docx))
    blip_count = sum(len(p._element.xpath(".//a:blip")) for p in d.paragraphs)
    assert blip_count == 2, f"Expected exactly 2 inline images in DOCX, found {blip_count}"

    # Verify heading and captions
    headings = [p.text.strip() for p in d.paragraphs if p.style.name.startswith("Heading") or p.style.name == "Title"]
    assert any("Embedded Graphical Content Showcase" in h for h in headings)
    assert any("Figure 1" in h for h in headings)

    # Verify caption keep_with_next
    for p in d.paragraphs:
        if "Figure 1" in p.text:
            assert p.paragraph_format.keep_with_next is True


def test_flowchart_end_to_end(synthetic_flowchart_pdf: Path, tmp_path: Path):
    """Verify synthetic vector flowchart converts to DOCX with 1 inline image and centered alignment."""
    out_docx = tmp_path / "flowchart_output.docx"
    doc_res = write_pdf_to_docx(synthetic_flowchart_pdf, out_docx)

    d = docx.Document(str(out_docx))
    blip_count = sum(len(p._element.xpath(".//a:blip")) for p in d.paragraphs)
    assert blip_count == 1, f"Expected exactly 1 flowchart image in DOCX, found {blip_count}"

    # Verify image paragraph is centered
    img_para = next(p for p in d.paragraphs if len(p._element.xpath(".//a:blip")) > 0)
    assert img_para.alignment == docx.enum.text.WD_PARAGRAPH_ALIGNMENT.CENTER

    # Verify labels inside the diagram are not duplicated in paragraph text
    para_texts = [p.text.strip() for p in d.paragraphs if p.text.strip()]
    full_text = " ".join(para_texts)
    assert "Ingest Node" not in full_text
    assert "Compute Node" not in full_text
    assert "Architecture Pipeline" in full_text
