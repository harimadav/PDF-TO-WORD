"""Image insertion, scaling, vector graphic clustering, and diagram preservation for Word documents."""

import io
import logging
from typing import Any, List, Optional, Tuple
import cv2
import docx
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT
from docx.shared import Inches, Pt
import numpy as np
import pymupdf

logger = logging.getLogger(__name__)


def insert_image_to_docx(
    doc: docx.Document,
    image_bytes: bytes,
    width_pt: float,
    height_pt: float,
    max_width_pt: float = 468.0,  # 6.5 inches default usable width
    max_height_pt: float = 620.0,  # Usable page height constraint
    align_center: bool = True,
    keep_with_next: bool = False,
) -> Optional[docx.text.paragraph.Paragraph]:
    """Insert an image into the Word document with strict aspect ratio preservation and size constraints."""
    if not image_bytes or width_pt <= 0 or height_pt <= 0:
        return None

    # Preserve exact proportional aspect ratio
    aspect_ratio = height_pt / width_pt
    final_w_pt = width_pt
    final_h_pt = height_pt

    if final_w_pt > max_width_pt:
        final_w_pt = max_width_pt
        final_h_pt = final_w_pt * aspect_ratio

    if final_h_pt > max_height_pt:
        final_h_pt = max_height_pt
        final_w_pt = final_h_pt / aspect_ratio

    width_in = final_w_pt / 72.0
    height_in = final_h_pt / 72.0

    try:
        p = doc.add_paragraph()
        if align_center:
            p.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER

        p.paragraph_format.space_before = Pt(4)
        p.paragraph_format.space_after = Pt(4)

        if keep_with_next:
            p.paragraph_format.keep_with_next = True

        img_stream = io.BytesIO(image_bytes)
        run = p.add_run()
        run.add_picture(img_stream, width=Inches(width_in), height=Inches(height_in))
        return p
    except Exception as exc:
        logger.warning("Failed to insert image into Word document: %s", exc)
        return None


def is_decorative_edge_strip(
    bbox: Tuple[float, float, float, float],
    page_w: float,
    page_h: float,
) -> bool:
    """Detect full-height vertical sidebars or full-width horizontal edge banners.

    Requires both edge proximity and either page-bleed span (>= 92%) or extreme
    strip aspect ratio (>= 5:1) so genuine vertical charts/photos are never moved
    behind text.
    """
    w = max(0.0, bbox[2] - bbox[0])
    h = max(0.0, bbox[3] - bbox[1])
    if w <= 0.0 or h <= 0.0:
        return False

    near_lr_edge = bbox[0] <= 6.0 or bbox[2] >= page_w - 6.0
    near_tb_edge = bbox[1] <= 6.0 or bbox[3] >= page_h - 6.0

    is_vert_strip = (
        (w <= 0.25 * page_w)
        and (h >= 0.80 * page_h)
        and near_lr_edge
        and (h >= 0.92 * page_h or (h / w) >= 5.0)
    )
    is_horiz_strip = (
        (h <= 0.20 * page_h)
        and (w >= 0.80 * page_w)
        and near_tb_edge
        and (w >= 0.92 * page_w or (w / h) >= 5.0)
    )
    return is_vert_strip or is_horiz_strip


def insert_floating_image_to_docx(
    doc: docx.Document,
    image_bytes: bytes,
    x_pt: float,
    y_pt: float,
    width_pt: float,
    height_pt: float,
    behind_doc: bool = True,
) -> Optional[docx.text.paragraph.Paragraph]:
    """Insert a page-anchored floating image (behind text, wrapNone) that consumes 0pt of flow space."""
    if not image_bytes or width_pt <= 0 or height_pt <= 0:
        return None
    try:
        from lxml import etree
        from docx.oxml.ns import qn

        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing = 1.0
        run = p.add_run()
        run.add_picture(io.BytesIO(image_bytes), width=Pt(width_pt), height=Pt(height_pt))

        inline = run._r.find(qn("w:drawing") + "/" + qn("wp:inline"))
        if inline is not None:
            if behind_doc:
                rel_h = getattr(doc, "_z_bg_next", 1)
                doc._z_bg_next = rel_h + 1
            else:
                rel_h = getattr(doc, "_z_fg_next", 251659264)
                doc._z_fg_next = rel_h + 1
            wp_ns = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
            anchor = etree.Element(f"{{{wp_ns}}}anchor", {
                "distT": "0",
                "distB": "0",
                "distL": "0",
                "distR": "0",
                "simplePos": "0",
                "relativeHeight": str(rel_h),
                "behindDoc": "1" if behind_doc else "0",
                "locked": "0",
                "layoutInCell": "1",
                "allowOverlap": "1",
            })
            etree.SubElement(anchor, f"{{{wp_ns}}}simplePos", {"x": "0", "y": "0"})
            pos_h = etree.SubElement(anchor, f"{{{wp_ns}}}positionH", {"relativeFrom": "page"})
            etree.SubElement(pos_h, f"{{{wp_ns}}}posOffset").text = str(int(round(x_pt * 12700)))
            pos_v = etree.SubElement(anchor, f"{{{wp_ns}}}positionV", {"relativeFrom": "page"})
            etree.SubElement(pos_v, f"{{{wp_ns}}}posOffset").text = str(int(round(y_pt * 12700)))

            for tag in ("extent", "effectExtent"):
                el = inline.find(f"{{{wp_ns}}}{tag}")
                if el is not None:
                    anchor.append(el)
            etree.SubElement(anchor, f"{{{wp_ns}}}wrapNone")
            for tag in ("docPr", "cNvGraphicFramePr"):
                el = inline.find(f"{{{wp_ns}}}{tag}")
                if el is not None:
                    anchor.append(el)
            a_ns = "http://schemas.openxmlformats.org/drawingml/2006/main"
            graphic = inline.find(f"{{{a_ns}}}graphic")
            if graphic is not None:
                anchor.append(graphic)

            drawing = inline.getparent()
            drawing.remove(inline)
            drawing.append(anchor)
        return p
    except Exception as exc:
        logger.warning("Failed to insert floating image into Word document: %s", exc)
        return None


def render_vector_graphic_region(
    page: pymupdf.Page,
    bbox: Tuple[float, float, float, float],
    dpi: int = 200,
) -> Optional[bytes]:
    """Render a region containing vector graphics to high-resolution PNG bytes."""
    try:
        rect = pymupdf.Rect(*bbox)
        # Ensure within page rect
        rect &= page.rect
        if rect.is_empty or rect.width <= 0 or rect.height <= 0:
            return None
        pix = page.get_pixmap(clip=rect, dpi=dpi)
        return pix.tobytes("png")
    except Exception as exc:
        logger.debug("Failed to render vector region %s: %s", bbox, exc)
        return None


def extract_vector_diagrams(
    page: pymupdf.Page,
    table_bboxes: Optional[List[Tuple[float, float, float, float]]] = None,
    min_w: float = 45.0,
    min_h: float = 30.0,
    dpi: int = 200,
) -> List[Any]:
    """Detect and cluster vector graphics (flowcharts, decision trees, diagrams, schemas)

    into unified visual regions, rendering them as high-resolution figures.
    Filters out table gridlines, tiny bullet dots, full-page backgrounds,
    and page header/footer rules.
    """
    from app.services.engine.extractor import ExtractedImage

    drawings = page.get_drawings()
    if not drawings:
        return []

    page_w = page.rect.width
    page_h = page.rect.height
    tab_rects = [pymupdf.Rect(*tb) for tb in (table_bboxes or [])]

    candidate_rects: List[pymupdf.Rect] = []
    for d in drawings:
        r = pymupdf.Rect(d["rect"])
        # Check validity (allow 1D lines where width or height is 0 but length > 0)
        if (r.width <= 0 and r.height <= 0) or r.is_infinite:
            continue

        # Ensure at least 1.0 pt thickness so PyMuPDF union '|' operators don't drop 1D line segments
        if r.width <= 0:
            r.x1 = r.x0 + 1.0
        if r.height <= 0:
            r.y1 = r.y0 + 1.0

        # 1. Skip drawings that are part of detected tables
        if any(r in tb or tb.intersects(r) for tb in tab_rects):
            continue

        # 2. Skip tiny decorative bullets
        if r.width <= 12.0 and r.height <= 12.0:
            continue

        # 3. Skip full-page background rectangles / slide canvases
        if r.width >= 0.75 * page_w and r.height >= 0.75 * page_h:
            continue

        # 4. Skip top/bottom header/footer divider rules
        if r.height <= 2.5 and (r.y1 <= 60.0 or r.y0 >= page_h - 60.0):
            continue

        # 5. Skip single page-spanning border lines
        if (r.width <= 1.5 and r.height >= 0.7 * page_h) or (r.height <= 1.5 and r.width >= 0.85 * page_w):
            continue

        candidate_rects.append(r)

    if not candidate_rects:
        return []

    # Cluster overlapping or spatially contiguous vector elements (within 15 pt distance)
    clusters: List[dict] = []
    for r in candidate_rects:
        expanded = pymupdf.Rect(r.x0 - 15.0, r.y0 - 15.0, r.x1 + 15.0, r.y1 + 15.0)
        merged = False
        for c in clusters:
            if c["bbox"].intersects(expanded):
                c["bbox"] |= r
                c["count"] += 1
                merged = True
                break
        if not merged:
            clusters.append({"bbox": pymupdf.Rect(r), "count": 1})

    # Merge overlapping clusters iteratively until fixed point
    changed = True
    while changed:
        changed = False
        new_clusters = []
        skip = set()
        for i in range(len(clusters)):
            if i in skip:
                continue
            cur = clusters[i]
            cur_exp = pymupdf.Rect(
                cur["bbox"].x0 - 15.0,
                cur["bbox"].y0 - 15.0,
                cur["bbox"].x1 + 15.0,
                cur["bbox"].y1 + 15.0,
            )
            for j in range(i + 1, len(clusters)):
                if j in skip:
                    continue
                if cur_exp.intersects(clusters[j]["bbox"]):
                    cur["bbox"] |= clusters[j]["bbox"]
                    cur["count"] += clusters[j]["count"]
                    skip.add(j)
                    changed = True
            new_clusters.append(cur)
        clusters = new_clusters

    diagrams_out: List[ExtractedImage] = []
    for c in clusters:
        bbox = c["bbox"]
        # Reject vector clusters that wrap or overlap a detected table
        overlaps_table = False
        c_area = max(1.0, bbox.get_area())
        for tb in tab_rects:
            inter = bbox & tb
            if not inter.is_empty:
                inter_area = inter.get_area()
                if (inter_area / max(1.0, tb.get_area())) >= 0.50 or (inter_area / c_area) >= 0.50:
                    overlaps_table = True
                    break
        if overlaps_table:
            continue

        # Validation gate for genuine diagram/flowchart:
        # a) Must have meaningful width and height
        # b) Must contain at least 2 drawing elements, OR be a substantial visual shape (>90x50)
        # c) Must not cover more than 80% of page area (avoids slide frames)
        area_ratio = (bbox.width * bbox.height) / max(1.0, page_w * page_h)
        if area_ratio >= 0.80:
            continue

        is_valid_diagram = (
            (bbox.width >= min_w and bbox.height >= min_h and c["count"] >= 2)
            or (bbox.width >= 90.0 and bbox.height >= 50.0 and c["count"] >= 2)
        )
        if not is_valid_diagram:
            # Single isolated rectangle enclosing text is a callout container, not a diagram;
            # only keep single-shape vector graphics if there is NO text inside them.
            if c["count"] == 1 and bbox.width >= 90.0 and bbox.height >= 50.0:
                inner_txt = (page.get_text("text", clip=bbox) or "").strip()
                if not inner_txt:
                    is_valid_diagram = True
            if not is_valid_diagram:
                continue

        # Add 4 pt padding around diagram boundaries so edges and arrows are never clipped
        padded_bbox = pymupdf.Rect(
            max(0.0, bbox.x0 - 4.0),
            max(0.0, bbox.y0 - 4.0),
            min(page_w, bbox.x1 + 4.0),
            min(page_h, bbox.y1 + 4.0),
        )

        png_bytes = render_vector_graphic_region(
            page,
            (padded_bbox.x0, padded_bbox.y0, padded_bbox.x1, padded_bbox.y1),
            dpi=dpi,
        )
        if png_bytes and len(png_bytes) > 100:
            diagrams_out.append(
                ExtractedImage(
                    xref=-1,  # synthetic vector diagram
                    image_bytes=png_bytes,
                    bbox=(padded_bbox.x0, padded_bbox.y0, padded_bbox.x1, padded_bbox.y1),
                    width_pt=padded_bbox.width,
                    height_pt=padded_bbox.height,
                    image_format="png",
                    is_background=False,
                )
            )

    return diagrams_out


def extract_raster_diagram_regions(
    page: pymupdf.Page,
    table_bboxes: Optional[List[Tuple[float, float, float, float]]] = None,
    text_bboxes: Optional[List[Tuple[float, float, float, float]]] = None,
    existing_image_bboxes: Optional[List[Tuple[float, float, float, float]]] = None,
    callout_bboxes: Optional[List[Tuple[float, float, float, float]]] = None,
    text_dict: Optional[dict] = None,
    gray_150: Optional[np.ndarray] = None,
    thresh_150: Optional[np.ndarray] = None,
    dpi: int = 200,
    min_w: float = 55.0,
    min_h: float = 35.0,
) -> List[Any]:
    """Detect, segment, and extract meaningful raster visual regions (flowcharts,
    architecture diagrams, charts, graphs, schemas) from scanned pages or raster slide canvases.

    Masks out table regions, callout containers, already-extracted standalone images, and regular
    paragraph text blocks (while keeping short arrow/connector glyphs unmasked), detects geometric
    structures via OpenCV morphological kernels, edge detection, and connector-chain clustering,
    and crops validated diagrams at high resolution (dpi=200).
    """
    from app.services.engine.extractor import ExtractedImage

    # Check if page has any raster images
    images = page.get_images()
    if not images:
        return []

    rect = page.rect
    page_w, page_h = rect.width, rect.height
    if page_w <= 0 or page_h <= 0:
        return []

    try:
        # Reuse cached 150 DPI buffers when provided by PageRenderContext
        if thresh_150 is not None:
            thresh = thresh_150.copy()
            img_h, img_w = thresh.shape[:2]
        elif gray_150 is not None:
            _, thresh = cv2.threshold(gray_150, 230, 255, cv2.THRESH_BINARY_INV)
            img_h, img_w = thresh.shape[:2]
        else:
            pix = page.get_pixmap(dpi=150)
            img = np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.height, pix.width, pix.n)
            if pix.n == 4:
                img = cv2.cvtColor(img, cv2.COLOR_BGRA2BGR)
            elif pix.n == 1:
                img = cv2.cvtColor(img, cv2.COLOR_GRAY2BGR)
            gray = cv2.cvtColor(img, cv2.COLOR_RGB2GRAY)
            _, thresh = cv2.threshold(gray, 230, 255, cv2.THRESH_BINARY_INV)
            img_h, img_w = thresh.shape[:2]
            pix = None

        sx = img_w / page_w
        sy = img_h / page_h

        # 1. Mask out table regions, callout containers, and already-extracted standalone images
        mask_boxes = list(table_bboxes or []) + list(existing_image_bboxes or []) + list(callout_bboxes or [])
        for mb in mask_boxes:
            x0 = max(0, int((mb[0] - 4.0) * sx))
            y0 = max(0, int((mb[1] - 4.0) * sy))
            x1 = min(img_w, int((mb[2] + 4.0) * sx))
            y1 = min(img_h, int((mb[3] + 4.0) * sy))
            cv2.rectangle(thresh, (x0, y0), (x1, y1), 0, -1)

        # 2. Mask out regular paragraph text lines while preserving tiny arrow/connector glyphs
        thresh_no_text = thresh.copy()
        td = text_dict if text_dict is not None else page.get_text("dict")
        blocks = td.get("blocks", [])
        all_text_lines = []
        for b in blocks:
            if b.get("type") == 0:  # Text block
                for l in b.get("lines", []):
                    l_txt = "".join(s.get("text", "") for s in l.get("spans", [])).strip()
                    bx0, by0, bx1, by1 = l["bbox"]
                    all_text_lines.append((l_txt, (bx0, by0, bx1, by1)))
                    # Do NOT mask tiny 1-2 char connector glyphs (arrows OCRed as '4', 'v', '>', etc.)
                    if len(l_txt) <= 2 and (bx1 - bx0) <= 18.0:
                        continue
                    lx0 = max(0, int((bx0 - 2.0) * sx))
                    ly0 = max(0, int((by0 - 2.0) * sy))
                    lx1 = min(img_w, int((bx1 + 2.0) * sx))
                    ly1 = min(img_h, int((by1 + 2.0) * sy))
                    cv2.rectangle(thresh_no_text, (lx0, ly0), (lx1, ly1), 0, -1)

        # 3. Detect geometric structures: horizontal & vertical diagram lines / flowchart connectors
        kernel_h = cv2.getStructuringElement(cv2.MORPH_RECT, (20, 1))
        kernel_v = cv2.getStructuringElement(cv2.MORPH_RECT, (1, 20))
        lines_h = cv2.morphologyEx(thresh_no_text, cv2.MORPH_OPEN, kernel_h)
        lines_v = cv2.morphologyEx(thresh_no_text, cv2.MORPH_OPEN, kernel_v)
        graphic_structure = cv2.bitwise_or(lines_h, lines_v)

        # Also incorporate edge detection for non-rectilinear visual shapes (circles, curves, plots, arrows)
        edges = cv2.Canny(thresh_no_text, 50, 150)
        graphic_structure = cv2.bitwise_or(graphic_structure, edges)

        # 4. Dilate to connect diagram boxes, arrows, labels, and plot markers
        kernel_connect = cv2.getStructuringElement(cv2.MORPH_RECT, (35, 35))
        dilated = cv2.dilate(graphic_structure, kernel_connect)

        contours, _ = cv2.findContours(dilated, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)

        inv_sx = page_w / img_w
        inv_sy = page_h / img_h

        candidate_bboxes: List[pymupdf.Rect] = []
        for c in contours:
            x, y, w, h = cv2.boundingRect(c)
            pt_w = w * inv_sx
            pt_h = h * inv_sy
            pt_x = x * inv_sx
            pt_y = y * inv_sy

            # Filter out tiny artifacts, full-page frames, and slide background borders
            if pt_w < min_w or pt_h < min_h:
                continue
            if (pt_w * pt_h) >= (page_w * page_h * 0.70):
                continue
            if pt_w >= 0.95 * page_w or pt_h >= 0.90 * page_h:
                continue

            candidate_bboxes.append(pymupdf.Rect(pt_x, pt_y, pt_x + pt_w, pt_y + pt_h))

        # 4b. Detect vertical step-connector arrow sequences (e.g., short step labels connected by >=2
        # vertical arrow glyphs/connectors along a common X alignment, regardless of border lines)
        all_text_lines.sort(key=lambda it: it[1][1])
        connector_indices = [
            idx for idx, (txt, bb) in enumerate(all_text_lines)
            if len(txt) <= 2 and (bb[2] - bb[0]) <= 16.0 and txt in ("4", "v", "V", "↓", "→", "▼", "|", "+")
        ]
        if len(connector_indices) >= 2:
            # Group vertically aligned connectors within 70 pt vertical distance
            used_conn = set()
            for ci in connector_indices:
                if ci in used_conn:
                    continue
                chain_idxs = [ci]
                used_conn.add(ci)
                cx_ref = all_text_lines[ci][1][0]
                last_y = all_text_lines[ci][1][3]
                for cj in connector_indices:
                    if cj in used_conn:
                        continue
                    cb = all_text_lines[cj][1]
                    if abs(cb[0] - cx_ref) <= 20.0 and 0 < (cb[1] - last_y) <= 65.0:
                        chain_idxs.append(cj)
                        used_conn.add(cj)
                        last_y = cb[3]
                if len(chain_idxs) >= 2:
                    # Include the step label immediately above first connector and immediately below last connector
                    first_i = max(0, chain_idxs[0] - 1)
                    last_i = min(len(all_text_lines) - 1, chain_idxs[-1] + 1)
                    flow_lines = [
                        all_text_lines[k]
                        for k in range(first_i, last_i + 1)
                        if abs(all_text_lines[k][1][0] - cx_ref) <= 40.0 and len(all_text_lines[k][0]) <= 45
                    ]
                    if len(flow_lines) >= 4:
                        fx0 = min(fl[1][0] for fl in flow_lines) - 6.0
                        fy0 = min(fl[1][1] for fl in flow_lines) - 4.0
                        fx1 = max(fl[1][2] for fl in flow_lines) + 8.0
                        fy1 = max(fl[1][3] for fl in flow_lines) + 4.0
                        flow_rect = pymupdf.Rect(fx0, fy0, fx1, fy1)
                        if not any(flow_rect.intersects(pymupdf.Rect(*mb)) for mb in mask_boxes):
                            candidate_bboxes.append(flow_rect)

        if not candidate_bboxes:
            return []

        # 5. Iteratively merge overlapping or nearby candidates (within 20 pt)
        clusters: List[pymupdf.Rect] = []
        for r in candidate_bboxes:
            expanded = pymupdf.Rect(r.x0 - 20.0, r.y0 - 20.0, r.x1 + 20.0, r.y1 + 20.0)
            merged = False
            for idx, c in enumerate(clusters):
                if c.intersects(expanded):
                    clusters[idx] = c | r
                    merged = True
                    break
            if not merged:
                clusters.append(pymupdf.Rect(r))

        changed = True
        while changed:
            changed = False
            new_clusters = []
            skip = set()
            for i in range(len(clusters)):
                if i in skip:
                    continue
                cur = clusters[i]
                cur_exp = pymupdf.Rect(cur.x0 - 20.0, cur.y0 - 20.0, cur.x1 + 20.0, cur.y1 + 20.0)
                for j in range(i + 1, len(clusters)):
                    if j in skip:
                        continue
                    if cur_exp.intersects(clusters[j]):
                        cur = cur | clusters[j]
                        skip.add(j)
                        changed = True
                new_clusters.append(cur)
            clusters = new_clusters

        # 6. Render high-resolution crops for validated diagram regions
        diagrams_out: List[ExtractedImage] = []
        for bbox in clusters:
            # Re-verify boundaries after merging
            if bbox.width >= 0.95 * page_w or bbox.height >= 0.90 * page_h:
                continue
            if (bbox.width * bbox.height) >= (page_w * page_h * 0.75):
                continue

            padded_bbox = pymupdf.Rect(
                max(0.0, bbox.x0 - 4.0),
                max(0.0, bbox.y0 - 4.0),
                min(page_w, bbox.x1 + 4.0),
                min(page_h, bbox.y1 + 4.0),
            )

            crop_pix = page.get_pixmap(clip=padded_bbox, dpi=dpi)
            png_bytes = crop_pix.tobytes("png")
            if png_bytes and len(png_bytes) > 200:
                diagrams_out.append(
                    ExtractedImage(
                        xref=-2,  # synthetic raster diagram
                        image_bytes=png_bytes,
                        bbox=(padded_bbox.x0, padded_bbox.y0, padded_bbox.x1, padded_bbox.y1),
                        width_pt=padded_bbox.width,
                        height_pt=padded_bbox.height,
                        image_format="png",
                        is_background=False,
                    )
                )

        return diagrams_out
    except Exception as exc:
        logger.debug("Raster diagram extraction on page %d failed: %s", page.number + 1, exc)
        return []
