"""Universal multi-document test suite for the adaptive PDF-to-Word reconstruction engine (Modules A-L).

Tests diverse, document-agnostic PDF archetypes without hardcoded filenames, coordinates, or labels:
- Academic text + headers/footers
- Multi-column research paper
- Bordered and whitespace-delimited borderless tables (plus prose anti-false-positive check)
- Native OMML mathematical equations + rasterized stacked/corrupted math expressions
- Vector and raster arrow-connected flowcharts
- Shaded callout cards and monospace code blocks
- Image-only scanned vs reliable searchable scanned vs corrupted OCR-layer PDFs
- Landscape presentation slides
- Unified DocumentModel overlap ownership and multi-dimensional quality metrics
"""

import io
from pathlib import Path
import shutil
import docx
from docx.enum.section import WD_ORIENT
from PIL import Image, ImageDraw
import pymupdf
import pytest

from app.quality.metrics import evaluate_quality
from app.services.engine.analyzer import analyze_page
from app.services.engine.classifier import PageType, classify_page, evaluate_text_layer_quality
from app.services.engine.document_model import (
    DocumentModel,
    PreservationStrategy,
    Region,
    RegionType,
    resolve_region_ownership,
)
from app.services.engine.docx_writer import write_pdf_to_docx


def test_document_model_region_ownership_priority():
    """Verify Module A resolves overlapping regions by priority without duplicating content."""
    regions = [
        Region("r_txt", RegionType.TEXT, (50, 100, 300, 200), 0.9, "pymupdf_native"),
        Region("r_tbl", RegionType.TABLE, (45, 95, 310, 210), 0.95, "pymupdf_table"),
        Region("r_dia", RegionType.DIAGRAM, (50, 300, 300, 450), 0.9, "opencv_raster"),
        Region("r_frm_dup", RegionType.FORMULA, (60, 320, 200, 360), 0.85, "math_detector"),
    ]
    resolved = resolve_region_ownership(regions)
    ids = {r.region_id for r in resolved}
    assert "r_tbl" in ids
    assert "r_dia" in ids
    assert "r_txt" not in ids  # owned by overlapping table
    assert "r_frm_dup" not in ids  # owned by overlapping diagram


def test_borderless_table_and_multicol_prose_distinction(tmp_path: Path):
    """Verify Module C detects whitespace-delimited borderless tables while rejecting 2-col prose."""
    doc = pymupdf.open()
    page = doc.new_page(width=612, height=792)

    # 1. Borderless comparison table (short aligned columns separated by whitespace)
    rows = [
        ("Protocol", "Latency", "Throughput"),
        ("HTTP/2", "12 ms", "4500 req/s"),
        ("gRPC", "4 ms", "12000 req/s"),
        ("QUIC", "7 ms", "8900 req/s"),
    ]
    y = 80
    for r in rows:
        page.insert_text((72, y), r[0], fontsize=10.5)
        page.insert_text((220, y), r[1], fontsize=10.5)
        page.insert_text((360, y), r[2], fontsize=10.5)
        y += 22

    # 2. Genuine two-column prose below (long wrapping sentences; must NOT become a table)
    y_prose = 240
    left_lines = [
        "Distributed consensus algorithms provide fault tolerance",
        "across replicated state machines even when network",
        "partitions isolate subsets of worker nodes from quorum.",
        "Careful timeout tuning prevents unnecessary leader flips.",
    ]
    right_lines = [
        "Storage engines balance write amplification against read",
        "latency by compacting immutable log-structured merge",
        "trees asynchronously during low-traffic service windows.",
        "Checksums verify page integrity across disk sectors.",
    ]
    for ll, rl in zip(left_lines, right_lines):
        page.insert_text((60, y_prose), ll, fontsize=10.0)
        page.insert_text((320, y_prose), rl, fontsize=10.0)
        y_prose += 16

    pdf_path = tmp_path / "borderless_and_prose.pdf"
    doc.save(str(pdf_path))
    doc.close()

    out_docx = tmp_path / "borderless_and_prose.docx"
    doc_model = DocumentModel(source_path=str(pdf_path), total_pages=1)
    write_pdf_to_docx(pdf_path, out_docx, document_model=doc_model)

    assert len(doc_model.pages[0].table_regions) == 1
    tbl_region = doc_model.pages[0].table_regions[0]
    assert tbl_region.preservation_strategy == PreservationStrategy.BORDERLESS_TABLE

    wd = docx.Document(str(out_docx))
    assert len(wd.tables) == 1
    assert len(wd.tables[0].rows) == 4
    assert len(wd.tables[0].columns) == 3
    # Verify borderless OOXML borders ('none')
    tbl_xml = wd.tables[0]._element.xml
    assert 'w:val="none"' in tbl_xml
    # Prose paragraphs must be emitted as paragraphs, not trapped inside a false table
    all_para_txt = " ".join(p.text for p in wd.paragraphs)
    assert "Distributed consensus algorithms" in all_para_txt
    assert "Storage engines balance" in all_para_txt


def test_native_omml_and_raster_formula_reconstruction(tmp_path: Path):
    """Verify Module E reconstructs clean algebraic math as OMML and complex/corrupted raster math as crops."""
    doc = pymupdf.open()

    # Page 1: Clean native algebraic equation (OMML candidate)
    p1 = doc.new_page(width=612, height=792)
    p1.insert_text((72, 72), "Energy Conservation Equation", fontsize=14)
    p1.insert_text((150, 120), "E = m * c^2 + p_0", fontsize=12)

    # Page 2: Scanned/raster stacked equation with corrupted OCR text overlay
    p2 = doc.new_page(width=612, height=792)
    img = Image.new("RGB", (612, 792), color=(255, 255, 255))
    draw = ImageDraw.Draw(img)
    # Draw crisp fraction line + radical symbol in raster pixels
    draw.text((140, 180), "Alpha = sqrt( Sum(x_i^2) / N )", fill=(0, 0, 0))
    draw.line([(180, 200), (260, 200)], fill=(0, 0, 0), width=2)
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    p2.insert_image(p2.rect, stream=buf.getvalue())
    # Inject surrounding clean prose + corrupted OCR math text
    p2.insert_text((72, 90), "Statistical Variance Analysis over sample observations.", fontsize=11)
    p2.insert_text((140, 185), "1 = ;Z (xi - )2", fontsize=11, render_mode=3)

    pdf_path = tmp_path / "math_doc.pdf"
    doc.save(str(pdf_path))
    doc.close()

    out_docx = tmp_path / "math_doc.docx"
    doc_model = DocumentModel(source_path=str(pdf_path), total_pages=2)
    write_pdf_to_docx(pdf_path, out_docx, document_model=doc_model)

    wd = docx.Document(str(out_docx))
    omath_nodes = wd._element.xpath(".//*[local-name()='oMath']")
    drawings = wd._element.xpath(".//w:drawing")
    assert len(omath_nodes) >= 1, "Expected native equation to convert to editable Word OMML"
    assert len(drawings) >= 1, "Expected corrupted raster math region to preserve as cropped figure"
    # Corrupted OCR token must be suppressed from paragraph text
    para_text = " ".join(p.text for p in wd.paragraphs)
    assert ";Z (xi" not in para_text


def test_callouts_and_code_blocks_preservation(tmp_path: Path):
    """Verify Module F reconstructs shaded vector cards and monospace code blocks as editable containers."""
    doc = pymupdf.open()
    page = doc.new_page(width=612, height=792)

    # 1. Vector shaded callout card
    card_rect = pymupdf.Rect(72, 80, 500, 160)
    page.draw_rect(card_rect, color=(0.2, 0.4, 0.8), fill=(0.92, 0.95, 0.99), width=1.5)
    page.insert_text((88, 105), "Important Note: Always validate inputs before serialization.", fontsize=11)
    page.insert_text((88, 125), "Never trust unvalidated client paths on server endpoints.", fontsize=11)

    # 2. Monospace code snippet block
    code_lines = [
        "def compute_checksum(payload: bytes) -> str:",
        "    import hashlib",
        "    return hashlib.sha256(payload).hexdigest()",
    ]
    y = 220
    for cl in code_lines:
        page.insert_text((72, y), cl, fontname="cour", fontsize=10)
        y += 15

    pdf_path = tmp_path / "callouts_code.pdf"
    doc.save(str(pdf_path))
    doc.close()

    out_docx = tmp_path / "callouts_code.docx"
    doc_model = DocumentModel(source_path=str(pdf_path), total_pages=1)
    write_pdf_to_docx(pdf_path, out_docx, document_model=doc_model)

    assert len(doc_model.pages[0].callout_regions) == 2
    wd = docx.Document(str(out_docx))
    # Both reconstructed as editable 1x1 shaded Word tables
    one_by_one_tables = [t for t in wd.tables if len(t.rows) == 1 and len(t.columns) == 1]
    assert len(one_by_one_tables) == 2
    combined_cell_text = " ".join(t.cell(0, 0).text for t in one_by_one_tables)
    assert "Important Note:" in combined_cell_text
    assert "def compute_checksum" in combined_cell_text
    # Ensure text inside callouts is not duplicated outside as ordinary body paragraphs
    body_para_text = " ".join(p.text for p in wd.paragraphs)
    assert "Important Note:" not in body_para_text
    assert "def compute_checksum" not in body_para_text


def test_raster_arrow_connected_flow_and_ocr_routing(tmp_path: Path):
    """Verify Module D captures raster arrow-connected flows and Module B avoids redundant OCR."""
    doc = pymupdf.open()

    # Page 1: Reliable searchable scan (must NOT trigger full-page OCR) with vertical arrow flow
    p1 = doc.new_page(width=612, height=792)
    bg = Image.new("RGB", (612, 792), color=(255, 255, 255))
    draw = ImageDraw.Draw(bg)
    draw.rectangle([100, 190, 260, 215], outline=(0, 0, 0), width=2)
    draw.line([(180, 215), (180, 240)], fill=(0, 0, 0), width=2)
    draw.rectangle([100, 240, 260, 265], outline=(0, 0, 0), width=2)
    draw.line([(180, 265), (180, 290)], fill=(0, 0, 0), width=2)
    draw.rectangle([100, 290, 260, 315], outline=(0, 0, 0), width=2)
    buf = io.BytesIO()
    bg.save(buf, format="PNG")
    p1.insert_image(p1.rect, stream=buf.getvalue())

    p1.insert_text((72, 80), "System Workflow Architecture Overview for Data Processing.", fontsize=11, render_mode=3)
    p1.insert_text((72, 105), "Each processing stage validates schema contracts before handoff.", fontsize=11, render_mode=3)
    p1.insert_text((120, 205), "Ingest Data", fontsize=10, render_mode=3)
    p1.insert_text((178, 228), "4", fontsize=10, render_mode=3)
    p1.insert_text((120, 255), "Transform Schema", fontsize=10, render_mode=3)
    p1.insert_text((178, 278), "4", fontsize=10, render_mode=3)
    p1.insert_text((120, 305), "Publish Events", fontsize=10, render_mode=3)

    # Page 2: Corrupted PUA text layer over raster image (must trigger OCR!)
    p2 = doc.new_page(width=612, height=792)
    bg2 = Image.new("RGB", (612, 792), color=(255, 255, 255))
    draw2 = ImageDraw.Draw(bg2)
    draw2.text((72, 100), "CORRUPTED CMAP FALLBACK CHECK", fill=(0, 0, 0))
    buf2 = io.BytesIO()
    bg2.save(buf2, format="PNG")
    p2.insert_image(p2.rect, stream=buf2.getvalue())
    p2.insert_text((72, 100), "\ue001\ue002\ue003\ue004\ue005 \ue006\ue007\ue008\ue009\ue010 \ue011\ue012\ue013\ue014\ue015 \ue016\ue017\ue018\ue019\ue020 \ue021\ue022\ue023\ue024\ue025", fontsize=11)

    pdf_path = tmp_path / "flow_and_routing.pdf"
    doc.save(str(pdf_path))
    doc.close()

    check_doc = pymupdf.open(str(pdf_path))
    p1_qual = evaluate_text_layer_quality(check_doc[0])
    assert p1_qual.is_valid is True
    p1_cls = classify_page(check_doc[0])
    assert p1_cls.ocr_required is False
    assert p1_cls.ocr_scope == "none"

    p2_qual = evaluate_text_layer_quality(check_doc[1])
    assert p2_qual.is_valid is False
    p2_cls = classify_page(check_doc[1])
    assert p2_cls.page_type == PageType.CORRUPTED_TEXT
    assert p2_cls.ocr_required is True
    assert p2_cls.ocr_scope == "full_page"
    check_doc.close()

    out_docx = tmp_path / "flow_and_routing.docx"
    stats = []
    write_pdf_to_docx(pdf_path, out_docx, page_stats=stats)

    # Page 1 skipped full-page OCR and extracted the vertical flow diagram!
    assert stats[0]["ocr_executed"] is False
    assert stats[0]["diagrams_detected"] >= 1
    # Page 2 ran OCR due to corrupted PUA text layer!
    assert stats[1]["ocr_executed"] is True


def test_landscape_presentation_orientation(tmp_path: Path):
    """Verify Module G/H preserves landscape slide orientation and margins."""
    doc = pymupdf.open()
    page = doc.new_page(width=792, height=612)
    page.insert_text((72, 80), "Quarterly Engineering Review", fontsize=20)
    page.insert_text((72, 130), "Key scalability milestones delivered across core microservices.", fontsize=12)

    pdf_path = tmp_path / "landscape_slide.pdf"
    doc.save(str(pdf_path))
    doc.close()

    out_docx = tmp_path / "landscape_slide.docx"
    write_pdf_to_docx(pdf_path, out_docx)

    wd = docx.Document(str(out_docx))
    assert wd.sections[0].orientation == WD_ORIENT.LANDSCAPE
    assert wd.sections[0].page_width.pt > wd.sections[0].page_height.pt


def test_quality_metrics_rejects_visual_loss(tmp_path: Path):
    """Verify Module I rejects conversions that drop meaningful visual regions despite high text similarity."""
    # Source PDF has native text + 2 non-background diagrams
    doc = pymupdf.open()
    page = doc.new_page(width=612, height=792)
    page.insert_text((72, 72), "System architecture report with multiple visual diagrams embedded.", fontsize=11)
    for y in (120, 340):
        img = Image.new("RGB", (200, 120), color=(40, 100, 180))
        buf = io.BytesIO()
        img.save(buf, format="PNG")
        page.insert_image(pymupdf.Rect(72, y, 272, y + 120), stream=buf.getvalue())
    pdf_path = tmp_path / "src_visual.pdf"
    doc.save(str(pdf_path))
    doc.close()

    # Deliberately create a text-only DOCX omitting both images
    bad_docx = tmp_path / "bad_no_images.docx"
    wd = docx.Document()
    wd.add_paragraph("System architecture report with multiple visual diagrams embedded.")
    wd.save(str(bad_docx))

    q = evaluate_quality(pdf_path, bad_docx)
    assert q.text_similarity >= 0.95
    assert q.verdict == "FAIL"
    assert q.quality_score <= 60.0
    assert q.details is not None and "fails" in q.details


def test_three_column_prose_not_borderless_table(tmp_path: Path):
    """Verify ordinary 3-column newsletter/paper prose is NOT misclassified as a borderless table."""
    doc = pymupdf.open()
    page = doc.new_page(width=792, height=612)
    col_xs = [54, 290, 530]
    col_lines = [
        [
            "Modern document pipelines",
            "evaluate layout structures",
            "across multiple columns",
            "before emitting paragraphs.",
        ],
        [
            "Spatial clustering groups",
            "related spans when white",
            "gutters separate distinct",
            "reading regions cleanly.",
        ],
        [
            "Careful prose detection",
            "prevents flowing text",
            "from being trapped inside",
            "false tabular cell grids.",
        ],
    ]
    for cx, lines in zip(col_xs, col_lines):
        y = 90
        for ln in lines:
            page.insert_text((cx, y), ln, fontsize=10.5)
            y += 16

    pdf_path = tmp_path / "three_col_prose.pdf"
    doc.save(str(pdf_path))
    doc.close()

    check_doc = pymupdf.open(str(pdf_path))
    st = analyze_page(check_doc[0])
    check_doc.close()
    assert len(st.tables) == 0


def test_nested_region_ownership_preserves_callout_children():
    """Verify resolve_region_ownership preserves valid nested TABLE or FORMULA inside a CALLOUT."""
    regions = [
        Region("r_cal", RegionType.CALLOUT, (50, 80, 500, 300), 0.90, "callout_detector"),
        Region("r_frm", RegionType.FORMULA, (80, 120, 300, 160), 0.88, "math_detector"),
        Region("r_tbl", RegionType.TABLE, (80, 180, 450, 280), 0.95, "pymupdf_table"),
    ]
    resolved = resolve_region_ownership(regions)
    ids = {r.region_id for r in resolved}
    assert ids == {"r_cal", "r_frm", "r_tbl"}
    by_id = {r.region_id: r for r in resolved}
    assert by_id["r_frm"].parent_id == "r_cal"
    assert by_id["r_tbl"].parent_id == "r_cal"
    assert set(by_id["r_cal"].children_ids) == {"r_frm", "r_tbl"}


def test_formula_grouping_and_code_not_stolen(tmp_path: Path):
    """Verify code assignments are captured as code callouts rather than stolen by formula detection."""
    doc = pymupdf.open()
    page = doc.new_page(width=612, height=792)

    # Stacked algebraic equations in a math block
    page.insert_text((72, 90), "Optimization Objective", fontsize=13)
    page.insert_text((100, 130), "J(w) = (1 / N) * sum((y_i - f(x_i))^2)", fontsize=11)

    # Python code block (must be captured as code callout, NOT formula!)
    page.insert_text((72, 220), "clf_model = RandomForestClassifier(n_estimators=100)", fontsize=10)
    page.insert_text((72, 236), "fast_weights = model.update(support_set)", fontsize=10)

    pdf_path = tmp_path / "formulas_vs_code.pdf"
    doc.save(str(pdf_path))
    doc.close()

    out_docx = tmp_path / "formulas_vs_code.docx"
    dm = DocumentModel(source_path=str(pdf_path), total_pages=1)
    write_pdf_to_docx(pdf_path, out_docx, document_model=dm)

    assert len(dm.pages[0].callout_regions) >= 1
    assert any(c.payload.callout_type == "code" for c in dm.pages[0].callout_regions)
    # Code lines must NOT appear in formula_regions
    for f in dm.pages[0].formula_regions:
        assert "RandomForestClassifier" not in f.payload.raw_text
        assert "fast_weights" not in f.payload.raw_text


def test_multipage_headers_footers_text_similarity(tmp_path: Path):
    """Verify multi-page reports with repeated headers/footers achieve high body similarity."""
    doc = pymupdf.open()
    for p_idx in range(6):
        p = doc.new_page(width=612, height=792)
        p.insert_text((72, 40), "Annual Engineering Architecture Specification", fontsize=9)
        p.insert_text((72, 100), f"Section {p_idx + 1}: Distributed Storage Design", fontsize=14)
        p.insert_text(
            (72, 130),
            f"Page {p_idx + 1} describes replication protocols, consistency guarantees, and checkpoint recovery.",
            fontsize=11,
        )
        p.insert_text((280, 760), f"Page {p_idx + 1}", fontsize=9)

    pdf_path = tmp_path / "multipage_hdr.pdf"
    doc.save(str(pdf_path))
    doc.close()

    out_docx = tmp_path / "multipage_hdr.docx"
    dm = DocumentModel(source_path=str(pdf_path), total_pages=6)
    write_pdf_to_docx(pdf_path, out_docx, document_model=dm)
    q = evaluate_quality(pdf_path, out_docx, document_model=dm)

    assert q.text_similarity >= 0.90
    assert q.details["header_similarity"] >= 0.85
    assert q.details["page_level_text_coverage"] >= 0.95


def test_omml_formula_and_unified_preservation_accounting(tmp_path: Path):
    """Verify OMML equations and unified accounting avoid false visual-loss failures."""
    from docx import Document as DocxDocument
    from lxml import etree
    from app.quality.metrics import extract_docx_data
    from app.services.engine.document_model import (
        PageMetadata,
        PageModel,
        PreservationStrategy,
        Region,
        RegionType,
    )

    doc = pymupdf.open()
    page = doc.new_page(width=612, height=792)
    page.insert_text((72, 80), "Mathematical Model Overview", fontsize=14)
    page.insert_text((72, 120), "The energy relation is:", fontsize=11)
    page.insert_text((120, 150), "E = mc^2", fontsize=12)
    pdf_path = tmp_path / "omml_test.pdf"
    doc.save(str(pdf_path))
    doc.close()

    docx_path = tmp_path / "omml_test.docx"
    wdoc = DocxDocument()
    wdoc.add_paragraph("Mathematical Model Overview")
    wdoc.add_paragraph("The energy relation is:")
    p = wdoc.add_paragraph()
    omath = etree.fromstring(
        '<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">'
        '<m:r><m:t>E=mc^2</m:t></m:r></m:oMath>'
    )
    p._element.append(omath)
    wdoc.save(str(docx_path))

    dm = DocumentModel(source_path=str(pdf_path), total_pages=1)
    pm = PageModel(metadata=PageMetadata(page_number=1, width=612.0, height=792.0))
    pm.formula_regions.append(
        Region(
            region_id="p1_formula_1",
            element_type=RegionType.FORMULA,
            bbox=(115.0, 138.0, 200.0, 160.0),
            confidence=0.92,
            source_method="test_formula",
            preservation_strategy=PreservationStrategy.OMML_MATH,
        )
    )
    dm.pages.append(pm)

    docx_data = extract_docx_data(docx_path)
    assert docx_data["omml_equations"] == 1

    q = evaluate_quality(pdf_path, docx_path, document_model=dm)
    acct = q.details["preservation_accounting"]
    assert acct["enabled"] is True
    assert acct["visual_total"] == 1
    assert acct["visual_preserved"] == 1
    assert acct["by_representation"].get("m:oMath", 0) == 1
    assert not any("Visual content loss" in f for f in q.details.get("fails", []))


def test_column_aware_two_column_similarity(tmp_path: Path):
    """Verify two-column prose with full-width heading preserves high text similarity."""
    doc = pymupdf.open()
    page = doc.new_page(width=612, height=792)
    page.insert_text((72, 60), "Distributed Consensus Protocols in Practice", fontsize=15)

    left_lines = [
        "Left column paragraph one explains leader election",
        "mechanisms across asynchronous network partitions",
        "and quorum intersection invariants for safety.",
        "Left column paragraph two covers log replication",
        "and deterministic state machine execution order.",
    ]
    right_lines = [
        "Right column paragraph one analyzes snapshot",
        "compaction overhead and incremental checkpoint",
        "streaming between primary and follower nodes.",
        "Right column paragraph two discusses read leases",
        "and bounded clock skew assumptions in clusters.",
    ]
    for idx, line in enumerate(left_lines):
        page.insert_text((54, 110 + idx * 18), line, fontsize=10.5)
    for idx, line in enumerate(right_lines):
        page.insert_text((324, 110 + idx * 18), line, fontsize=10.5)

    pdf_path = tmp_path / "two_col_prose.pdf"
    doc.save(str(pdf_path))
    doc.close()

    out_docx = tmp_path / "two_col_prose.docx"
    dm = DocumentModel(source_path=str(pdf_path), total_pages=1)
    write_pdf_to_docx(pdf_path, out_docx, document_model=dm)

    q = evaluate_quality(pdf_path, out_docx, document_model=dm)
    assert q.text_similarity >= 0.90
    assert q.details["page_level_text_coverage"] >= 0.95
    assert q.docx_tables == 0


def test_pua_bullet_list_not_misclassified_as_borderless_table(tmp_path: Path):
    """Verify Wingdings/PUA bullet lists are never misclassified as 2-column borderless tables."""
    doc = pymupdf.open()
    page = doc.new_page(width=612, height=792)
    page.insert_text((72, 70), "System Requirements", fontsize=14)
    bullets = [
        "Verify deterministic checkpoint recovery under node failure.",
        "Ensure bounded memory consumption for streaming pipelines.",
        "Maintain strict backward compatibility for persisted schemas.",
        "Validate cross-platform path normalization on Windows hosts.",
        "Report structural metrics without hardcoded thresholds.",
    ]
    for i, text in enumerate(bullets):
        y = 110 + i * 24
        page.insert_text((72, y), "\uf0b7", fontsize=11)
        page.insert_text((92, y), text, fontsize=11)

    pdf_path = tmp_path / "pua_bullets.pdf"
    doc.save(str(pdf_path))
    doc.close()

    out_docx = tmp_path / "pua_bullets.docx"
    dm = DocumentModel(source_path=str(pdf_path), total_pages=1)
    write_pdf_to_docx(pdf_path, out_docx, document_model=dm)

    assert len(dm.pages[0].table_regions) == 0
    q = evaluate_quality(pdf_path, out_docx, document_model=dm)
    assert q.docx_tables == 0


def test_missing_visual_region_still_fails_accounting(tmp_path: Path):
    """Verify genuine missing visual regions still fail quality evaluation."""
    from docx import Document as DocxDocument
    from app.services.engine.document_model import (
        PageMetadata,
        PageModel,
        PreservationStrategy,
        Region,
        RegionType,
    )

    doc = pymupdf.open()
    page = doc.new_page(width=612, height=792)
    page.insert_text((72, 70), "Architecture Diagram", fontsize=14)
    page.draw_rect(pymupdf.Rect(72, 100, 320, 260), color=(0, 0, 1), width=1.5)
    pdf_path = tmp_path / "missing_visual.pdf"
    doc.save(str(pdf_path))
    doc.close()

    docx_path = tmp_path / "missing_visual.docx"
    wdoc = DocxDocument()
    wdoc.add_paragraph("Architecture Diagram")
    wdoc.save(str(docx_path))

    dm = DocumentModel(source_path=str(pdf_path), total_pages=1)
    pm = PageModel(metadata=PageMetadata(page_number=1, width=612.0, height=792.0))
    pm.diagram_regions.append(
        Region(
            region_id="p1_diag_1",
            element_type=RegionType.DIAGRAM,
            bbox=(72.0, 100.0, 320.0, 260.0),
            confidence=0.95,
            source_method="test_diagram",
            preservation_strategy=PreservationStrategy.IMAGE_CROP,
        )
    )
    dm.pages.append(pm)

    q = evaluate_quality(pdf_path, docx_path, document_model=dm)
    acct = q.details["preservation_accounting"]
    assert acct["enabled"] is True
    assert acct["missing_count"] >= 1
    assert q.verdict == "FAIL"
    assert q.quality_score <= 60.0
    assert any("Visual content loss" in f for f in q.details.get("fails", []))


def test_heading_above_bordered_table_with_underline_not_dropped(tmp_path: Path):
    """Verify headings with underlines above bordered tables are not swallowed by vector_cluster."""
    doc = pymupdf.open()
    page = doc.new_page(width=612, height=792)
    page.insert_text((64, 120), "Model Comparison", fontsize=13)
    # Underline beneath heading + a small decorative stroke below table
    page.draw_line((64, 124), (200, 124), color=(0, 0, 0), width=1.0)
    # Bordered 2x2 table 10pt below heading
    tx0, ty0, tx1, ty1 = 120, 134, 460, 210
    page.draw_rect(pymupdf.Rect(tx0, ty0, tx1, ty1), color=(0, 0, 0), width=1.0)
    page.draw_line((tx0, 172), (tx1, 172), color=(0, 0, 0), width=1.0)
    page.draw_line((290, ty0), (290, ty1), color=(0, 0, 0), width=1.0)
    page.insert_text((135, 158), "Metric", fontsize=10)
    page.insert_text((305, 158), "Value", fontsize=10)
    page.insert_text((135, 195), "Accuracy", fontsize=10)
    page.insert_text((305, 195), "0.98", fontsize=10)
    page.draw_line((64, 222), (200, 222), color=(0, 0, 0), width=1.0)

    pdf_path = tmp_path / "heading_above_table.pdf"
    doc.save(str(pdf_path))
    doc.close()

    out_docx = tmp_path / "heading_above_table.docx"
    dm = DocumentModel(source_path=str(pdf_path), total_pages=1)
    write_pdf_to_docx(pdf_path, out_docx, document_model=dm)

    assert len(dm.pages[0].table_regions) == 1
    assert len(dm.pages[0].diagram_regions) == 0

    q = evaluate_quality(pdf_path, out_docx, document_model=dm)
    assert q.text_similarity >= 0.98
    assert q.docx_tables == 1


def test_floating_sidebar_and_caption_preservation(tmp_path: Path):
    """Verify full-height decorative sidebars anchor behind text and captions below images are preserved."""
    from docx import Document as DocxDocument
    from PIL import Image
    import io

    doc = pymupdf.open()
    page = doc.new_page(width=594, height=792)

    # Full-height decorative left sidebar (86 x 792)
    sb_buf = io.BytesIO()
    Image.new("RGB", (86, 792), (30, 80, 140)).save(sb_buf, format="PNG")
    page.insert_image(pymupdf.Rect(0, 0, 86, 792), stream=sb_buf.getvalue())

    # Body title + main illustration + caption 3.5pt below illustration
    page.insert_text((104, 120), "Main Document Title", fontsize=22)
    fig_buf = io.BytesIO()
    Image.new("RGB", (360, 220), (210, 220, 235)).save(fig_buf, format="PNG")
    page.insert_image(pymupdf.Rect(105, 220, 465, 440), stream=fig_buf.getvalue())
    page.insert_text((105, 452), "Figure 1: Sample caption directly below the illustration.", fontsize=10)

    pdf_path = tmp_path / "sidebar_and_caption.pdf"
    doc.save(str(pdf_path))
    doc.close()

    out_docx = tmp_path / "sidebar_and_caption.docx"
    dm = DocumentModel(source_path=str(pdf_path), total_pages=1)
    write_pdf_to_docx(pdf_path, out_docx, document_model=dm)

    wdoc = DocxDocument(str(out_docx))
    anchors = wdoc.element.xpath(".//wp:anchor")
    inlines = wdoc.element.xpath(".//wp:inline")
    assert len(anchors) >= 1
    assert len(inlines) >= 1
    assert wdoc.sections[0].left_margin.inches >= 0.9
    assert any("Figure 1: Sample caption" in p.text for p in wdoc.paragraphs)


def test_single_page_header_footer_detection(tmp_path: Path):
    """Verify 1-page PDFs classify symmetric/nav/page-num headers & footers without eating titles."""
    from docx import Document as DocxDocument

    doc = pymupdf.open()
    page = doc.new_page(width=594, height=792)
    page.insert_text((72, 32), "Guide | Contents | Index", fontsize=10)
    page.insert_text((72, 110), "User Manual Overview", fontsize=22)
    page.insert_text((72, 160), "This section introduces the core workflow.", fontsize=11)
    page.insert_text((72, 748), "Guide | Contents | Index", fontsize=10)
    page.insert_text((500, 748), "1", fontsize=10)

    pdf_path = tmp_path / "single_page_hf.pdf"
    doc.save(str(pdf_path))
    doc.close()

    out_docx = tmp_path / "single_page_hf.docx"
    dm = DocumentModel(source_path=str(pdf_path), total_pages=1)
    write_pdf_to_docx(pdf_path, out_docx, document_model=dm)

    wdoc = DocxDocument(str(out_docx))
    body_text = " ".join(p.text for p in wdoc.paragraphs)
    assert "User Manual Overview" in body_text
    assert "Guide | Contents | Index" not in body_text
    hdr_text = " ".join(p.text for p in wdoc.sections[0].header.paragraphs)
    ftr_text = " ".join(p.text for p in wdoc.sections[0].footer.paragraphs)
    assert "Guide | Contents | Index" in hdr_text
    assert "Guide | Contents | Index" in ftr_text


def test_decorative_edge_strip_vs_vertical_chart_classification():
    """Verify full-height edge sidebars are detected while inset vertical charts stay inline."""
    from app.services.engine.images import is_decorative_edge_strip

    # Full-height left sidebar flush at x=0
    assert is_decorative_edge_strip((0.0, 0.0, 86.0, 792.0), 594.0, 792.0) is True
    # Full-width top banner flush at y=0
    assert is_decorative_edge_strip((0.0, 0.0, 594.0, 54.0), 594.0, 792.0) is True
    # Inset vertical chart (must NOT be classified as decorative background strip)
    assert is_decorative_edge_strip((36.0, 100.0, 180.0, 735.0), 594.0, 792.0) is False





