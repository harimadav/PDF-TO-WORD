"""OpenXML document writer combining layout, typography, tables, and images."""

import logging
from pathlib import Path
import re
from typing import Any, Dict, List, Optional, Tuple
import docx
from docx.enum.section import WD_ORIENT, WD_SECTION_START
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt
import pymupdf

from app.services.engine.analyzer import analyze_page
from app.services.engine.extractor import (
    extract_page_images,
    extract_page_text_lines,
)
from app.services.engine.fonts import apply_run_formatting, int_to_rgb, validate_docx_fonts
from app.services.engine.headers_footers import (
    apply_document_headers_footers,
    detect_document_headers_footers,
    is_header_footer_line,
)
from app.services.engine.images import insert_image_to_docx
from app.services.engine.layout import ElementType, assemble_page_flow
from app.services.engine.lists import apply_native_numbering
from app.services.engine.tables import build_docx_table

logger = logging.getLogger(__name__)


def set_section_columns(section: docx.section.Section, num_columns: int = 1, gutter_space_pt: float = 36.0) -> None:
    """Configure column count and gutter spacing on a Word section."""
    sectPr = section._sectPr
    cols = sectPr.find(qn("w:cols"))
    if cols is None:
        cols = OxmlElement("w:cols")
        sectPr.append(cols)
    cols.set(qn("w:num"), str(num_columns))
    space_dxa = int(gutter_space_pt * 20.0)
    cols.set(qn("w:space"), str(space_dxa))


def insert_column_break_run(p: docx.text.paragraph.Paragraph) -> None:
    """Insert an OpenXML column break at the start of a paragraph."""
    run = p.add_run()
    br = OxmlElement("w:br")
    br.set(qn("w:type"), "column")
    run._r.append(br)


def merge_and_deduplicate_lines(
    native_lines: List[Any],
    ocr_lines: List[Any],
) -> Tuple[List[Any], int]:
    """Merge native text lines and OCR text lines, filtering out duplicate text.

    Returns (merged_lines, duplicates_count).
    """
    import difflib

    merged = list(native_lines)
    duplicates_detected = 0

    for o_line in ocr_lines:
        o_bbox = o_line.bbox
        o_txt = o_line.text.strip().lower()
        if not o_txt:
            continue

        is_dup = False
        for n_line in native_lines:
            n_bbox = n_line.bbox
            n_txt = n_line.text.strip().lower()

            # Check vertical overlap
            y_top = max(o_bbox[1], n_bbox[1])
            y_bot = min(o_bbox[3], n_bbox[3])
            y_overlap = max(0.0, y_bot - y_top)
            min_h = min(max(1.0, o_bbox[3] - o_bbox[1]), max(1.0, n_bbox[3] - n_bbox[1]))

            if (y_overlap / min_h) >= 0.40:
                # Vertical proximity matches: check string similarity or containment
                if o_txt == n_txt or o_txt in n_txt or n_txt in o_txt:
                    is_dup = True
                    break
                ratio = difflib.SequenceMatcher(None, o_txt, n_txt).ratio()
                if ratio >= 0.55:
                    is_dup = True
                    break

        if is_dup:
            duplicates_detected += 1
        else:
            merged.append(o_line)

    merged.sort(key=lambda l: (round(l.bbox[1] / 6.0) * 6.0, l.bbox[0]))
    return merged, duplicates_detected


def get_document_body_font_size(doc: pymupdf.Document) -> float:
    """Compute the dominant body font size across the entire PDF document."""
    font_sizes: Dict[float, int] = {}
    for page in doc:
        text_dict = page.get_text("dict")
        for block in text_dict.get("blocks", []):
            if block.get("type") == 0:
                for line in block.get("lines", []):
                    for span in line.get("spans", []):
                        sz = round(span.get("size", 11.0), 1)
                        txt = span.get("text", "").strip()
                        if len(txt) > 2:
                            font_sizes[sz] = font_sizes.get(sz, 0) + len(txt)
    if font_sizes:
        return max(font_sizes.items(), key=lambda item: item[1])[0]
    return 11.0


def _render_vector_background_png(
    page: pymupdf.Page, width_pt: float, height_pt: float, dpi: int = 150
) -> Optional[bytes]:
    """Render non-text vector drawings (fills/boxes/rules) on a PDF page to a transparent PNG."""
    drawings = page.get_drawings()
    if not drawings:
        return None
    valid_drawings = []
    has_fill = False
    for d in drawings:
        rect = d.get("rect")
        fill = d.get("fill")
        if rect and (rect.width >= 0.95 * width_pt and rect.height >= 0.95 * height_pt) and fill == (1.0, 1.0, 1.0):
            continue
        if not d.get("items"):
            continue
        valid_drawings.append(d)
        if fill is not None:
            has_fill = True
    if not valid_drawings or (not has_fill and len(valid_drawings) < 3):
        return None

    scratch = pymupdf.open()
    try:
        sp = scratch.new_page(width=width_pt, height=height_pt)
        shape = sp.new_shape()
        drew_any = False
        for d in valid_drawings:
            item_drew = False
            for item in d.get("items", []):
                op = item[0]
                if op == "l":
                    shape.draw_line(item[1], item[2])
                    item_drew = True
                elif op == "re":
                    shape.draw_rect(item[1])
                    item_drew = True
                elif op == "c":
                    shape.draw_bezier(item[1], item[2], item[3], item[4])
                    item_drew = True
                elif op == "qu":
                    shape.draw_quad(item[1])
                    item_drew = True
            if item_drew:
                drew_any = True
                shape.finish(
                    color=d.get("color"),
                    fill=d.get("fill"),
                    width=d.get("width") if d.get("width") is not None else 1.0,
                    closePath=bool(d.get("closePath", False)),
                    even_odd=bool(d.get("even_odd", True)),
                    fill_opacity=d.get("fill_opacity", 1.0) if d.get("fill_opacity") is not None else 1.0,
                    stroke_opacity=d.get("stroke_opacity", 1.0) if d.get("stroke_opacity") is not None else 1.0,
                )
        if not drew_any:
            return None
        shape.commit()
        pix = sp.get_pixmap(matrix=pymupdf.Matrix(dpi / 72.0, dpi / 72.0), alpha=True)
        return pix.tobytes("png")
    finally:
        scratch.close()


def _add_positioned_frame_paragraph(
    docx_doc: docx.Document,
    x_pt: float,
    y_pt: float,
    w_pt: float,
    h_pt: float,
    spans: List[Any],
    substitutions_log: Optional[List[str]] = None,
    vanish: bool = False,
) -> None:
    """Emit an editable paragraph anchored at exact page coordinates via w:framePr."""
    from lxml import etree
    from docx.enum.text import WD_LINE_SPACING

    p = docx_doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    p.paragraph_format.line_spacing = Pt(max(8.0, h_pt))
    pPr = p._p.get_or_add_pPr()
    w_ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    etree.SubElement(pPr, f"{{{w_ns}}}framePr", {
        f"{{{w_ns}}}w": str(max(200, int(round(w_pt * 20)))),
        f"{{{w_ns}}}h": str(max(120, int(round(h_pt * 20)))),
        f"{{{w_ns}}}hAnchor": "page",
        f"{{{w_ns}}}vAnchor": "page",
        f"{{{w_ns}}}x": str(int(round(x_pt * 20))),
        f"{{{w_ns}}}y": str(int(round(y_pt * 20))),
        f"{{{w_ns}}}wrap": "around",
    })
    for s in spans:
        run = p.add_run(s.text)
        if vanish:
            run.font.hidden = True
        apply_run_formatting(
            run,
            font_name=s.font,
            font_size_pt=s.size,
            is_bold=s.is_bold,
            is_italic=s.is_italic,
            color_rgb=int_to_rgb(s.color) if s.color else None,
            substitutions_log=substitutions_log,
        )


def write_pdf_to_docx(
    pdf_path: Path,
    dest_docx_path: Path,
    substitutions_log: Optional[List[str]] = None,
    page_stats: Optional[List[Dict[str, Any]]] = None,
    max_pages: Optional[int] = None,
    document_model: Optional[Any] = None,
    frame_mode_pages: Optional[set] = None,
    auto_frame_fallback: bool = True,
    page_modes: Optional[Dict[int, str]] = None,
) -> docx.Document:
    """Convert a PDF document into an editable DOCX with faithful layout and styling."""
    if substitutions_log is None:
        substitutions_log = []

    doc = pymupdf.open(str(pdf_path))
    docx_doc = docx.Document()
    doc_body_size = get_document_body_font_size(doc)

    # Detect document-level running headers, footers, and page numbers
    hf_info = detect_document_headers_footers(doc)
    if not page_modes or any(m == "L" for m in page_modes.values()):
        apply_document_headers_footers(docx_doc, hf_info)
    prev_is_landscape: Optional[bool] = None
    prev_page_width: Optional[float] = None
    prev_page_height: Optional[float] = None
    current_col_mode: int = 1
    font_classes: Dict[str, str] = {}

    try:
        total_pages = len(doc)
        if max_pages is not None and max_pages > 0:
            total_pages = min(total_pages, max_pages)
        for page_idx in range(total_pages):
            page = doc[page_idx]
            print(f"  [Processing Page {page_idx + 1}/{total_pages}] ...", flush=True)

            from app.services.engine.document_model import (
                PageMetadata,
                PageModel,
                PageRenderContext,
                PreservationStrategy,
                Region,
                RegionType,
                resolve_region_ownership,
            )
            from app.services.engine.classifier import PageType, classify_page
            from app.services.engine.images import (
                extract_raster_diagram_regions,
                extract_vector_diagrams,
                insert_floating_image_to_docx,
                is_decorative_edge_strip,
            )
            from app.services.engine.formulas import detect_formula_regions, insert_formula_to_docx
            from app.services.engine.callouts import build_docx_callout, detect_callout_regions

            ctx = PageRenderContext(page, dpi=150)
            try:
                # 1. Structural analysis & Page classification using shared text_dict
                p_class = classify_page(page, text_dict=ctx.text_dict)
                structure = analyze_page(page, text_dict=ctx.text_dict)
                effective_body_size = doc_body_size or structure.body_font_size

                # 2. Extract embedded images (filtering tiny decorative bullets & duplicates)
                extracted_images = extract_page_images(doc, page)
                non_bg_images = [img for img in extracted_images if not img.is_background]
                existing_image_bboxes = [img.bbox for img in non_bg_images]
                has_raster = len(ctx.images) > 0

                # Cache 150 DPI raster buffers only once if raster images exist on page
                gray_150 = ctx.get_gray() if has_raster else None
                thresh_150 = ctx.get_thresh_inv() if has_raster else None
                bgr_150 = ctx.get_bgr() if has_raster else None

                # 2b. Extract vector diagrams AND raster diagrams (flowcharts, architectures, plots, arrows)
                table_bboxes = [t.bbox for t in structure.tables]
                vector_diagrams = extract_vector_diagrams(page, table_bboxes=table_bboxes)
                raster_diagrams = extract_raster_diagram_regions(
                    page,
                    table_bboxes=table_bboxes,
                    existing_image_bboxes=existing_image_bboxes,
                    text_dict=ctx.text_dict,
                    gray_150=gray_150,
                    thresh_150=thresh_150,
                )
                all_diagrams = vector_diagrams + raster_diagrams

                # Separate content images from full-page background / scanned canvas images
                content_images = non_bg_images + all_diagrams
                content_image_bboxes = [img.bbox for img in content_images]

                # 2c. Extract text lines outside tables and visual diagrams first so callouts/code blocks
                # can claim programming snippets BEFORE formula detection!
                pre_excluded = table_bboxes + content_image_bboxes
                pre_text_lines = extract_page_text_lines(page, pre_excluded, doc=doc)
                cur_p_mode_pre = page_modes.get(page_idx + 1, "F") if page_modes else ("F" if (frame_mode_pages and (page_idx + 1) in frame_mode_pages) else "L")
                if cur_p_mode_pre == "L" and (hf_info.has_headers or hf_info.has_footers):
                    pre_text_lines = [
                        l for l in pre_text_lines
                        if not is_header_footer_line(l.text, l.bbox, structure.height, hf_info)
                    ]

                # 2d. Detect callout cards, bordered boxes, and code blocks
                callout_regions = detect_callout_regions(
                    page,
                    text_lines=pre_text_lines,
                    excluded_bboxes=pre_excluded,
                    drawings=ctx.drawings,
                    bgr_150=bgr_150,
                )
                callout_bboxes = [c.bbox for c in callout_regions]
                code_callout_bboxes = [c.bbox for c in callout_regions if c.callout_type == "code"]

                # 2e. Detect mathematical expression regions (excluding tables, diagrams, and code callouts)
                formula_stats: Dict[str, int] = {}
                formula_regions = detect_formula_regions(
                    page,
                    excluded_bboxes=pre_excluded + code_callout_bboxes,
                    text_dict=ctx.text_dict,
                    gray_150=gray_150,
                    has_raster_canvas=has_raster,
                    stats_out=formula_stats,
                )
                formula_bboxes = [f.bbox for f in formula_regions]

                # 3. Final excluded regions & remaining body text lines
                excluded_regions = pre_excluded + formula_bboxes + callout_bboxes
                callout_line_ids = {id(ln) for co in callout_regions for ln in co.lines}
                text_lines = [
                    l for l in pre_text_lines
                    if id(l) not in callout_line_ids
                    and not any(
                        not (l.bbox[2] < fb[0] - 2.0 or l.bbox[0] > fb[2] + 2.0 or l.bbox[3] < fb[1] - 2.0 or l.bbox[1] > fb[3] + 2.0)
                        for fb in formula_bboxes
                    )
                ]

                native_lines_count = len(text_lines)

                # 4. Intelligent OCR Routing
                ocr_applied = False
                ocr_boxes_count = 0
                duplicates_found = 0

                # Full-page OCR ONLY for truly scanned or corrupted text pages
                needs_full_ocr = (
                    p_class.ocr_scope == "full_page"
                    or p_class.page_type in (PageType.SCANNED, PageType.CORRUPTED_TEXT)
                    or (p_class.ocr_required and native_lines_count == 0 and len(structure.tables) == 0 and len(callout_regions) == 0 and len(formula_regions) == 0)
                )

                if needs_full_ocr:
                    try:
                        from app.services.engine.ocr import OCRTextBox, run_ocr_on_page
                        from app.services.engine.ocr_layout import convert_ocr_boxes_to_lines

                        ocr_cache_dir = Path("scratch/.ocr_cache")
                        cache_file = ocr_cache_dir / f"{pdf_path.stem}_p{page_idx + 1}.json"
                        ocr_boxes = None

                        if cache_file.exists():
                            try:
                                import json
                                raw_items = json.loads(cache_file.read_text(encoding="utf-8"))
                                ocr_boxes = [
                                    OCRTextBox(
                                        text=item["text"],
                                        bbox=tuple(item["bbox"]),
                                        confidence=float(item["confidence"]),
                                        reading_order=int(item.get("reading_order", 0)),
                                        page_number=int(item.get("page_number", page_idx + 1)),
                                    )
                                    for item in raw_items
                                ]
                            except Exception:
                                ocr_boxes = None

                        if ocr_boxes is None:
                            ocr_boxes = run_ocr_on_page(page, dpi=120)
                            if ocr_boxes:
                                try:
                                    ocr_cache_dir.mkdir(parents=True, exist_ok=True)
                                    import json
                                    cache_file.write_text(
                                        json.dumps(
                                            [
                                                {
                                                    "text": b.text,
                                                    "bbox": list(b.bbox),
                                                    "confidence": b.confidence,
                                                    "reading_order": b.reading_order,
                                                    "page_number": b.page_number,
                                                }
                                                for b in ocr_boxes
                                            ],
                                            indent=2,
                                        ),
                                        encoding="utf-8",
                                    )
                                except Exception:
                                    pass
                        if ocr_boxes:
                            if excluded_regions:
                                filtered_ocr_boxes = []
                                for b in ocr_boxes:
                                    bcx = (b.bbox[0] + b.bbox[2]) / 2.0
                                    bcy = (b.bbox[1] + b.bbox[3]) / 2.0
                                    in_ex = False
                                    for ex0, ey0, ex1, ey1 in excluded_regions:
                                        if (ex0 - 2.0) <= bcx <= (ex1 + 2.0) and (ey0 - 2.0) <= bcy <= (ey1 + 2.0):
                                            in_ex = True
                                            break
                                    if not in_ex:
                                        filtered_ocr_boxes.append(b)
                                ocr_boxes = filtered_ocr_boxes

                            ocr_boxes_count = len(ocr_boxes)
                            ocr_lines, _ = convert_ocr_boxes_to_lines(
                                ocr_boxes, body_font_size=effective_body_size
                            )
                            if ocr_lines:
                                if (
                                    p_class.page_type in (PageType.SCANNED, PageType.CORRUPTED_TEXT)
                                    or native_lines_count == 0
                                ):
                                    text_lines = ocr_lines
                                    ocr_applied = True
                                elif p_class.page_type == PageType.MIXED:
                                    text_lines, duplicates_found = merge_and_deduplicate_lines(
                                        text_lines, ocr_lines
                                    )
                                    ocr_applied = True
                    except Exception as exc:
                        logger.warning("OCR processing failed on page %d: %s", page_idx + 1, exc)

                if page_stats is not None:
                    page_stats.append({
                        "page_number": page_idx + 1,
                        "classification": p_class.page_type.value,
                        "ocr_scope": p_class.ocr_scope,
                        "native_text_status": "EXTRACTED" if native_lines_count > 0 else "NONE",
                        "ocr_executed": ocr_applied,
                        "ocr_text_regions": ocr_boxes_count,
                        "native_text_blocks": native_lines_count,
                        "duplicate_content_detected": duplicates_found > 0,
                        "duplicates_count": duplicates_found,
                        "final_text_blocks": len(text_lines),
                        "tables_detected": len(structure.tables),
                        "diagrams_detected": len(all_diagrams),
                        "formulas_detected": len(formula_regions),
                        "callouts_detected": len(callout_regions),
                    })

                # If the page has text, tables, formulas, or callouts, keep content_images;
                # only retain full-page scan image if the page is an un-OCRed pure photo page.
                has_any_structured = (
                    len(text_lines) > 0
                    or len(structure.tables) > 0
                    or len(formula_regions) > 0
                    or len(callout_regions) > 0
                )
                active_images = content_images if has_any_structured else extracted_images
                active_image_bboxes = [img.bbox for img in active_images]

                # Populate unified DocumentModel if supplied
                if document_model is not None and hasattr(document_model, "pages"):
                    p_meta = PageMetadata(
                        page_number=page_idx + 1,
                        width=structure.width,
                        height=structure.height,
                        rotation=p_class.rotation,
                        is_landscape=(structure.width > structure.height),
                        has_raster_canvas=p_class.has_background_image,
                        body_font_size=effective_body_size,
                        num_columns=structure.column_layout.num_columns,
                        ocr_mode=p_class.ocr_scope,
                        text_quality_score=p_class.confidence,
                    )
                    raw_regions: List[Region] = []
                    for ti, tb in enumerate(structure.tables):
                        raw_regions.append(Region(
                            region_id=f"p{page_idx+1}_tbl_{ti}",
                            element_type=RegionType.TABLE,
                            bbox=tb.bbox,
                            confidence=getattr(tb, "confidence", 1.0),
                            source_method="pymupdf_table" if getattr(tb, "visible_borders", True) else "whitespace_table",
                            preservation_strategy=PreservationStrategy.EDITABLE_TABLE if getattr(tb, "visible_borders", True) else PreservationStrategy.BORDERLESS_TABLE,
                            payload=tb,
                        ))
                    for ii, im in enumerate(active_images):
                        r_type = RegionType.DIAGRAM if im.xref < 0 else RegionType.IMAGE
                        raw_regions.append(Region(
                            region_id=f"p{page_idx+1}_img_{ii}",
                            element_type=r_type,
                            bbox=im.bbox,
                            confidence=0.9,
                            source_method="opencv_raster" if im.xref == -2 else ("vector_cluster" if im.xref == -1 else "pymupdf_image"),
                            preservation_strategy=PreservationStrategy.IMAGE_CROP,
                            payload=im,
                        ))
                    for fi, fm in enumerate(formula_regions):
                        raw_regions.append(Region(
                            region_id=f"p{page_idx+1}_frm_{fi}",
                            element_type=RegionType.FORMULA,
                            bbox=fm.bbox,
                            confidence=fm.confidence,
                            source_method="math_detector",
                            preservation_strategy=PreservationStrategy.OMML_MATH if fm.strategy == "omml_math" else PreservationStrategy.IMAGE_CROP,
                            payload=fm,
                        ))
                    for ci, co in enumerate(callout_regions):
                        raw_regions.append(Region(
                            region_id=f"p{page_idx+1}_cal_{ci}",
                            element_type=RegionType.CALLOUT,
                            bbox=co.bbox,
                            confidence=co.confidence,
                            source_method="callout_detector",
                            preservation_strategy=PreservationStrategy.STYLED_CONTAINER,
                            payload=co,
                        ))
                    resolved = resolve_region_ownership(raw_regions)
                    survived_img_ids = {
                        r.region_id for r in resolved
                        if r.element_type in (RegionType.DIAGRAM, RegionType.IMAGE)
                    }
                    active_images = [
                        im for ii, im in enumerate(active_images)
                        if f"p{page_idx+1}_img_{ii}" in survived_img_ids
                    ]
                    active_image_bboxes = [img.bbox for img in active_images]
                    pm = PageModel(
                        metadata=p_meta,
                        table_regions=[r for r in resolved if r.element_type == RegionType.TABLE],
                        diagram_regions=[r for r in resolved if r.element_type == RegionType.DIAGRAM],
                        image_regions=[r for r in resolved if r.element_type == RegionType.IMAGE],
                        formula_regions=[r for r in resolved if r.element_type == RegionType.FORMULA],
                        callout_regions=[r for r in resolved if r.element_type == RegionType.CALLOUT],
                    )
                    document_model.pages.append(pm)

                floating_edge_images = [
                    im for im in active_images
                    if is_decorative_edge_strip(im.bbox, structure.width, structure.height)
                ]
                non_edge_images = [
                    im for im in active_images
                    if not is_decorative_edge_strip(im.bbox, structure.width, structure.height)
                ]

                # D1: Attach small inline icons (<=36x24 pt) to their host text line
                inline_icons_by_line: Dict[int, List[Any]] = {}
                flow_images = []
                for im in non_edge_images:
                    im_w = im.bbox[2] - im.bbox[0]
                    im_h = im.bbox[3] - im.bbox[1]
                    im_ymid = (im.bbox[1] + im.bbox[3]) / 2.0
                    host_line = None
                    if im_w <= 36.0 and im_h <= 24.0:
                        for ln in text_lines:
                            if (ln.bbox[1] - 4.0) <= im_ymid <= (ln.bbox[3] + 4.0):
                                host_line = ln
                                break
                    if host_line is not None:
                        inline_icons_by_line.setdefault(id(host_line), []).append(im)
                    else:
                        flow_images.append(im)
                flow_image_bboxes = [img.bbox for img in flow_images]

                # 5. Assemble page flow in natural reading order
                flow_elements = assemble_page_flow(
                    lines=text_lines,
                    columns=structure.column_layout,
                    tables_count=len(structure.tables),
                    images_count=len(flow_images),
                    table_bboxes=table_bboxes,
                    image_bboxes=flow_image_bboxes,
                    body_font_size=effective_body_size,
                    page_width=structure.width,
                    page_height=structure.height,
                    formula_bboxes=formula_bboxes,
                    callout_bboxes=callout_bboxes,
                )

                # Calculate content bounding box to determine page margins (exclude floating edge strips)
                content_x0: List[float] = [l.bbox[0] for l in text_lines]
                content_x1: List[float] = [l.bbox[2] for l in text_lines]
                content_y0: List[float] = [l.bbox[1] for l in text_lines]
                content_y1: List[float] = [l.bbox[3] for l in text_lines]

                for bb in table_bboxes + flow_image_bboxes + formula_bboxes + callout_bboxes:
                    content_x0.append(bb[0])
                    content_x1.append(bb[2])
                    content_y0.append(bb[1])
                    content_y1.append(bb[3])
            finally:
                ctx.release()

            if content_x0:
                min_x0 = min(content_x0)
                max_x1 = max(content_x1)
                min_y0 = min(content_y0)
                max_y1 = max(content_y1)

                # Dynamic margins clamped between 28.8 pt (0.4 in) and 72.0 pt (1.0 in)
                left_m = max(28.8, min(72.0, min_x0))
                right_m = max(28.8, min(72.0, structure.width - max_x1))
                top_m = max(28.8, min(72.0, min_y0))
                bottom_m = max(28.8, min(72.0, structure.height - max_y1))
            else:
                left_m = right_m = top_m = bottom_m = 43.2

            is_landscape = structure.width > structure.height

            # Page break or section break for orientation / dimension changes
            if page_idx == 0:
                curr_sec = docx_doc.sections[0]
                curr_sec.page_width = Pt(structure.width)
                curr_sec.page_height = Pt(structure.height)
                curr_sec.orientation = WD_ORIENT.LANDSCAPE if is_landscape else WD_ORIENT.PORTRAIT
                curr_sec.left_margin = Pt(left_m)
                curr_sec.right_margin = Pt(right_m)
                curr_sec.top_margin = Pt(top_m)
                curr_sec.bottom_margin = Pt(bottom_m)
            else:
                orientation_changed = (prev_is_landscape is not None and is_landscape != prev_is_landscape)
                size_changed = (
                    prev_page_width is not None
                    and (abs(structure.width - prev_page_width) > 5.0 or abs(structure.height - prev_page_height) > 5.0)
                )
                if orientation_changed or size_changed:
                    # Section break starts a new page naturally; do not add redundant add_page_break()
                    curr_sec = docx_doc.add_section(WD_SECTION_START.NEW_PAGE)
                    curr_sec.page_width = Pt(structure.width)
                    curr_sec.page_height = Pt(structure.height)
                    curr_sec.orientation = WD_ORIENT.LANDSCAPE if is_landscape else WD_ORIENT.PORTRAIT
                    curr_sec.left_margin = Pt(left_m)
                    curr_sec.right_margin = Pt(right_m)
                    curr_sec.top_margin = Pt(top_m)
                    curr_sec.bottom_margin = Pt(bottom_m)
                else:
                    docx_doc.add_page_break()
                    curr_sec = docx_doc.sections[-1]

            prev_is_landscape = is_landscape
            prev_page_width = structure.width
            prev_page_height = structure.height

            # Multi-column setup for the page
            has_multi_cols = structure.column_layout.num_columns >= 2
            first_col_elem = None
            for el in flow_elements:
                if el.element_type in (ElementType.PARAGRAPH, ElementType.HEADING, ElementType.LIST_ITEM):
                    first_col_elem = el
                    break

            if has_multi_cols and first_col_elem and first_col_elem.column_index is not None:
                # Starts directly in multi-column mode
                if current_col_mode != structure.column_layout.num_columns:
                    set_section_columns(curr_sec, num_columns=structure.column_layout.num_columns, gutter_space_pt=36.0)
                    current_col_mode = structure.column_layout.num_columns
            else:
                # Starts full-width
                if current_col_mode != 1:
                    span_sec = docx_doc.add_section(WD_SECTION_START.CONTINUOUS)
                    curr_sec = span_sec
                    set_section_columns(curr_sec, num_columns=1)
                    curr_sec.page_width = Pt(structure.width)
                    curr_sec.page_height = Pt(structure.height)
                    curr_sec.left_margin = Pt(left_m)
                    curr_sec.right_margin = Pt(right_m)
                    curr_sec.top_margin = Pt(top_m)
                    curr_sec.bottom_margin = Pt(bottom_m)
                    current_col_mode = 1
                else:
                    set_section_columns(curr_sec, num_columns=1)

            # 5b. Frame-mode ('F') or Visual-mode ('V') emission
            cur_p_mode = (page_modes or {}).get(page_idx + 1)
            if cur_p_mode is None and frame_mode_pages and (page_idx + 1) in frame_mode_pages:
                cur_p_mode = "F"

            if cur_p_mode in ("F", "V"):
                curr_sec.left_margin = Pt(0)
                curr_sec.right_margin = Pt(0)
                curr_sec.top_margin = Pt(0)
                curr_sec.bottom_margin = Pt(0)
                if cur_p_mode == "V":
                    from app import config as _cfg
                    from PIL import Image as _PILImage
                    import io as _io
                    dpi = max(200, getattr(_cfg, "VISUAL_DPI", 150))
                    pix = page.get_pixmap(matrix=pymupdf.Matrix(dpi / 72.0, dpi / 72.0), alpha=False)
                    pil_im = _PILImage.frombytes("RGB", (pix.width, pix.height), pix.samples)
                    pb = _io.BytesIO()
                    pil_im.save(pb, format="PNG")
                    v_bytes = pb.getvalue()
                    insert_floating_image_to_docx(
                        docx_doc, v_bytes, 0.0, 0.0, structure.width, structure.height, behind_doc=False
                    )
                else:
                    for f_img in floating_edge_images:
                        insert_floating_image_to_docx(
                            docx_doc, f_img.image_bytes, f_img.bbox[0], f_img.bbox[1], f_img.width_pt, f_img.height_pt, behind_doc=True
                        )
                    vec_bg = _render_vector_background_png(page, structure.width, structure.height, dpi=150)
                    if vec_bg:
                        insert_floating_image_to_docx(
                            docx_doc, vec_bg, 0.0, 0.0, structure.width, structure.height, behind_doc=True
                        )
                    for im in flow_images:
                        if getattr(im, "is_vector", False):
                            continue
                        insert_floating_image_to_docx(
                            docx_doc, im.image_bytes, im.bbox[0], im.bbox[1], im.width_pt, im.height_pt, behind_doc=False
                        )
                    for icons in inline_icons_by_line.values():
                        for ic in icons:
                            insert_floating_image_to_docx(
                                docx_doc, ic.image_bytes, ic.bbox[0], ic.bbox[1], ic.width_pt, ic.height_pt, behind_doc=False
                            )
                raster_only_bboxes = [im.bbox for im in flow_images if not getattr(im, "is_vector", False)]
                exact_text_lines = extract_page_text_lines(page, raster_only_bboxes, doc=doc)
                from app.services.engine.fonts import parse_pdf_font as _parse_pdf_font
                for ln in exact_text_lines:
                    for _s in getattr(ln, "spans", []):
                        _fam, _, _, _fcls = _parse_pdf_font(getattr(_s, "font", ""), getattr(_s, "flags", 0))
                        font_classes.setdefault(_fam, _fcls)
                    _add_positioned_frame_paragraph(
                        docx_doc,
                        x_pt=ln.bbox[0],
                        y_pt=ln.bbox[1],
                        w_pt=max(40.0, ln.bbox[2] - ln.bbox[0] + 18.0),
                        h_pt=max(12.0, ln.bbox[3] - ln.bbox[1] + 2.0),
                        spans=ln.spans,
                        substitutions_log=substitutions_log,
                        vanish=False,
                    )
                continue

            # 5b. Insert page-anchored floating decorative edge strips (behind text, 0pt flow height)
            for f_img in floating_edge_images:
                insert_floating_image_to_docx(
                    docx_doc,
                    image_bytes=f_img.image_bytes,
                    x_pt=f_img.bbox[0],
                    y_pt=f_img.bbox[1],
                    width_pt=f_img.width_pt,
                    height_pt=f_img.height_pt,
                    behind_doc=True,
                )

            # 6. Render flow elements into Word document
            skip_next_image = False
            for elem_idx, elem in enumerate(flow_elements):
                if skip_next_image:
                    skip_next_image = False
                    continue
                # Handle multi-column continuous section transitions
                if has_multi_cols:
                    if elem.element_type in (ElementType.PARAGRAPH, ElementType.HEADING, ElementType.LIST_ITEM):
                        if elem.column_index is not None and current_col_mode == 1:
                            col_sec = docx_doc.add_section(WD_SECTION_START.CONTINUOUS)
                            curr_sec = col_sec
                            set_section_columns(curr_sec, num_columns=structure.column_layout.num_columns, gutter_space_pt=36.0)
                            curr_sec.page_width = Pt(structure.width)
                            curr_sec.page_height = Pt(structure.height)
                            curr_sec.left_margin = Pt(left_m)
                            curr_sec.right_margin = Pt(right_m)
                            curr_sec.top_margin = Pt(top_m)
                            curr_sec.bottom_margin = Pt(bottom_m)
                            current_col_mode = structure.column_layout.num_columns
                        elif elem.column_index is None and current_col_mode > 1:
                            span_sec = docx_doc.add_section(WD_SECTION_START.CONTINUOUS)
                            curr_sec = span_sec
                            set_section_columns(curr_sec, num_columns=1)
                            span_sec.page_width = Pt(structure.width)
                            span_sec.page_height = Pt(structure.height)
                            span_sec.left_margin = Pt(left_m)
                            span_sec.right_margin = Pt(right_m)
                            span_sec.top_margin = Pt(top_m)
                            span_sec.bottom_margin = Pt(bottom_m)
                            current_col_mode = 1
                    elif elem.element_type == ElementType.TABLE and current_col_mode > 1:
                        span_sec = docx_doc.add_section(WD_SECTION_START.CONTINUOUS)
                        curr_sec = span_sec
                        set_section_columns(curr_sec, num_columns=1)
                        span_sec.page_width = Pt(structure.width)
                        span_sec.page_height = Pt(structure.height)
                        span_sec.left_margin = Pt(left_m)
                        span_sec.right_margin = Pt(right_m)
                        span_sec.top_margin = Pt(top_m)
                        span_sec.bottom_margin = Pt(bottom_m)
                        current_col_mode = 1
                if elem.element_type == ElementType.TABLE:
                    if elem.table_index is not None and elem.table_index < len(structure.tables):
                        tab_data = structure.tables[elem.table_index]
                        build_docx_table(
                            docx_doc,
                            cells_data=tab_data.cells,
                            col_widths_pt=tab_data.col_widths,
                            font_size_pt=min(10.0, effective_body_size),
                            has_header=getattr(tab_data, "has_header", True),
                            cell_grid=getattr(tab_data, "cell_grid", None),
                            visible_borders=getattr(tab_data, "visible_borders", True),
                        )

                elif elem.element_type == ElementType.FORMULA:
                    if elem.formula_index is not None and elem.formula_index < len(formula_regions):
                        insert_formula_to_docx(docx_doc, formula_regions[elem.formula_index])

                elif elem.element_type == ElementType.CALLOUT:
                    if elem.callout_index is not None and elem.callout_index < len(callout_regions):
                        build_docx_callout(
                            docx_doc,
                            callout_regions[elem.callout_index],
                            max_width_pt=max(200.0, structure.width - left_m - right_m),
                            substitutions_log=substitutions_log,
                        )

                elif elem.element_type == ElementType.IMAGE:
                    if elem.image_index is not None and elem.image_index < len(flow_images):
                        img_data = flow_images[elem.image_index]
                        # Check if followed by a caption to prevent orphaned image across page break
                        has_following_caption = False
                        if elem_idx + 1 < len(flow_elements):
                            next_el = flow_elements[elem_idx + 1]
                            if next_el.element_type in (ElementType.PARAGRAPH, ElementType.HEADING) and next_el.paragraph:
                                next_txt = " ".join(l.text for l in next_el.paragraph.lines).strip()
                                if re.match(r"^(figure|fig|diagram|chart|illustration|source|image)\b", next_txt, re.IGNORECASE) or len(next_txt) <= 80:
                                    has_following_caption = True

                        insert_image_to_docx(
                            docx_doc,
                            image_bytes=img_data.image_bytes,
                            width_pt=img_data.width_pt,
                            height_pt=img_data.height_pt,
                            keep_with_next=has_following_caption,
                        )

                elif elem.element_type == ElementType.HEADING:
                    if elem.paragraph and elem.paragraph.lines:
                        level = elem.paragraph.heading_level
                        # Assign built-in Heading styles so Word Navigation pane works
                        style_name = f"Heading {min(3, max(1, level))}"
                        if level == 1 and page_idx == 0 and "Title" in docx_doc.styles:
                            p = docx_doc.add_paragraph(style="Title")
                        elif style_name in docx_doc.styles:
                            p = docx_doc.add_paragraph(style=style_name)
                        else:
                            p = docx_doc.add_paragraph()

                        if getattr(elem, "is_column_break", False):
                            insert_column_break_run(p)

                        p.alignment = elem.paragraph.alignment
                        p.paragraph_format.keep_with_next = True
                        if level == 1:
                            p.paragraph_format.space_before = Pt(6)
                            p.paragraph_format.space_after = Pt(2)
                        elif level == 2:
                            p.paragraph_format.space_before = Pt(4)
                            p.paragraph_format.space_after = Pt(1)
                        else:
                            p.paragraph_format.space_before = Pt(2)
                            p.paragraph_format.space_after = Pt(1)
                        p.paragraph_format.line_spacing = 1.05

                        for l_i, line in enumerate(elem.paragraph.lines):
                            if l_i > 0 and p.runs and not p.runs[-1].text.endswith(" "):
                                p.add_run(" ")
                            for ic in inline_icons_by_line.get(id(line), []):
                                import io as _io
                                p.add_run().add_picture(_io.BytesIO(ic.image_bytes), width=Pt(ic.width_pt), height=Pt(ic.height_pt))
                            for s in line.spans:
                                run = p.add_run(s.text)
                                apply_run_formatting(
                                    run,
                                    font_name=s.font,
                                    font_size_pt=s.size,
                                    is_bold=True if (level <= 2 or s.is_bold) else False,
                                    is_italic=s.is_italic,
                                    color_rgb=int_to_rgb(s.color) if s.color else None,
                                    substitutions_log=substitutions_log,
                                )

                elif elem.element_type == ElementType.LIST_ITEM:
                    if elem.paragraph and elem.paragraph.lines:
                        p = docx_doc.add_paragraph()
                        if getattr(elem, "is_column_break", False):
                            insert_column_break_run(p)

                        p.alignment = elem.paragraph.alignment
                        # Apply native Word OpenXML numbering (w:numPr)
                        apply_native_numbering(
                            p,
                            list_type=elem.paragraph.list_type or "bullet",
                            hanging_indent_pt=14.0,
                        )

                        for l_i, line in enumerate(elem.paragraph.lines):
                            if l_i > 0 and p.runs and not p.runs[-1].text.endswith(" "):
                                p.add_run(" ")
                            for ic in inline_icons_by_line.get(id(line), []):
                                import io as _io
                                p.add_run().add_picture(_io.BytesIO(ic.image_bytes), width=Pt(ic.width_pt), height=Pt(ic.height_pt))
                            for s in line.spans:
                                # Strip any leading bullet glyph, dash, 'o' or tab from the text run
                                run_txt = s.text
                                if l_i == 0 and s == line.spans[0]:
                                    run_txt = run_txt.lstrip("•\uf0b7-* \to-\t")
                                run = p.add_run(run_txt)
                                apply_run_formatting(
                                    run,
                                    font_name=s.font,
                                    font_size_pt=s.size,
                                    is_bold=s.is_bold,
                                    is_italic=s.is_italic,
                                    color_rgb=int_to_rgb(s.color) if s.color else None,
                                    substitutions_log=substitutions_log,
                                )

                elif elem.element_type == ElementType.PARAGRAPH:
                    if elem.paragraph and elem.paragraph.lines:
                        p = docx_doc.add_paragraph()
                        if getattr(elem, "is_column_break", False):
                            insert_column_break_run(p)

                        p.alignment = elem.paragraph.alignment
                        p.paragraph_format.space_before = Pt(0)
                        p.paragraph_format.space_after = Pt(3.5)
                        p.paragraph_format.line_spacing = 1.15

                        # Block quote indentation if present
                        if elem.paragraph.left_indent_pt > 0:
                            p.paragraph_format.left_indent = Pt(elem.paragraph.left_indent_pt)
                        if elem.paragraph.right_indent_pt > 0:
                            p.paragraph_format.right_indent = Pt(elem.paragraph.right_indent_pt)

                        p_full_text = " ".join(l.text for l in elem.paragraph.lines).strip()
                        is_caption = bool(
                            re.match(r"^(figure|fig\.|fig|diagram|chart|illustration|source:?|image)\b", p_full_text, re.IGNORECASE)
                            and len(p_full_text) <= 180
                        )
                        if is_caption:
                            p.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
                            p.paragraph_format.space_before = Pt(2)
                            p.paragraph_format.space_after = Pt(6)

                        # If this caption precedes an image, keep with next so caption and image stay on the same page
                        if elem_idx + 1 < len(flow_elements):
                            if flow_elements[elem_idx + 1].element_type == ElementType.IMAGE:
                                p.paragraph_format.keep_with_next = True

                        for l_i, line in enumerate(elem.paragraph.lines):
                            if l_i > 0 and p.runs and not p.runs[-1].text.endswith(" "):
                                p.add_run(" ")
                            for ic in inline_icons_by_line.get(id(line), []):
                                import io as _io
                                p.add_run().add_picture(_io.BytesIO(ic.image_bytes), width=Pt(ic.width_pt), height=Pt(ic.height_pt))
                            for s in line.spans:
                                run = p.add_run(s.text)
                                apply_run_formatting(
                                    run,
                                    font_name=s.font,
                                    font_size_pt=s.size,
                                    is_bold=s.is_bold,
                                    is_italic=s.is_italic,
                                    color_rgb=int_to_rgb(s.color) if s.color else None,
                                    substitutions_log=substitutions_log,
                                )

        # Validate that no raw internal font names remain
        invalid_fonts = validate_docx_fonts(docx_doc)
        if invalid_fonts:
            logger.warning("Invalid font names detected in output DOCX: %s", invalid_fonts[:5])

        # Save generated document
        dest_path = Path(dest_docx_path)
        dest_path.parent.mkdir(parents=True, exist_ok=True)
        from app.services.engine.fonts import write_font_table_fallbacks as _write_ft_fb
        _write_ft_fb(docx_doc, font_classes)
        docx_doc.save(str(dest_path))

        # E1/A8/G3: Cheap geometry pre-check; invoke LibreOffice on any page count when suspect
        soffice_exe = Path(r"C:\Program Files\LibreOffice\program\soffice.exe")
        if auto_frame_fallback and frame_mode_pages is None and soffice_exe.exists():
            suspect_render = False
            try:
                for p_i in range(len(doc)):
                    pg = doc[p_i]
                    blocks = [b for b in pg.get_text("dict").get("blocks", []) if b.get("type") == 0]
                    max_y = max((b["bbox"][3] for b in blocks), default=0.0)
                    if max_y > 0.85 * pg.rect.height or len(pg.get_images()) > 2:
                        suspect_render = True
                        break
            except Exception:
                suspect_render = True
            if suspect_render:
                try:
                    import subprocess
                    import tempfile
                    with tempfile.TemporaryDirectory() as tmp_d:
                        tmp_p = Path(tmp_d)
                        prof_uri = (tmp_p / "prof").as_uri()
                        subprocess.run(
                            [str(soffice_exe), f"-env:UserInstallation={prof_uri}", "--headless", "--convert-to", "pdf", "--outdir", str(tmp_p), str(dest_path)],
                            capture_output=True, text=True, timeout=60, check=True,
                        )
                        ren_pdf = tmp_p / f"{dest_path.stem}.pdf"
                        if ren_pdf.exists():
                            rdoc = pymupdf.open(str(ren_pdf))
                            ren_pages = len(rdoc)
                            rdoc.close()
                            if ren_pages != len(doc):
                                fallback_pages = set(range(1, len(doc) + 1))
                                logger.info("Flow mode page count mismatch (%d -> %d); re-emitting pages %s in frame mode.", len(doc), ren_pages, sorted(fallback_pages))
                                return write_pdf_to_docx(
                                    pdf_path=pdf_path,
                                    dest_docx_path=dest_docx_path,
                                    substitutions_log=substitutions_log,
                                    page_stats=page_stats,
                                    max_pages=max_pages,
                                    document_model=document_model,
                                    frame_mode_pages=fallback_pages,
                                    auto_frame_fallback=False,
                                )
                except Exception as exc:
                    logger.debug("Auto frame-mode verification skipped: %s", exc)
        return docx_doc

    finally:
        doc.close()
