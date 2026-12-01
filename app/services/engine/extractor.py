"""Page element extraction: text spans, images, tables, and vector graphic regions."""

import logging
from dataclasses import dataclass, field
from typing import Any, Dict, List, Optional, Tuple
import pymupdf

from app.services.engine.fonts import resolve_pdf_font
from app.services.engine.normalizer import normalize_text

logger = logging.getLogger(__name__)


@dataclass
class TextSpanData:
    """Detailed attributes of a single text span."""
    text: str
    font: str
    size: float
    flags: int
    is_bold: bool
    is_italic: bool
    color: int
    bbox: Tuple[float, float, float, float]
    origin: Tuple[float, float]


@dataclass
class TextLineData:
    """Grouped line of text spans."""
    spans: List[TextSpanData]
    bbox: Tuple[float, float, float, float]
    text: str
    is_bullet: bool = False
    bullet_marker: Optional[str] = None
    block_idx: int = 0


@dataclass
class ExtractedImage:
    """Extracted raster or vector graphic image."""
    xref: int
    image_bytes: bytes
    bbox: Tuple[float, float, float, float]
    width_pt: float
    height_pt: float
    image_format: str = "png"
    is_background: bool = False


def rects_overlap(
    r1: Tuple[float, float, float, float],
    r2: Tuple[float, float, float, float],
    tolerance: float = 2.0,
) -> bool:
    """Check if two bounding boxes overlap within tolerance."""
    return not (
        r1[2] < r2[0] - tolerance
        or r1[0] > r2[2] + tolerance
        or r1[3] < r2[1] - tolerance
        or r1[1] > r2[3] + tolerance
    )


def extract_page_text_lines(
    page: pymupdf.Page,
    excluded_regions: Optional[List[Tuple[float, float, float, float]]] = None,
    doc: Optional[pymupdf.Document] = None,
) -> List[TextLineData]:
    """Extract text lines and spans from page, filtering out spans within excluded regions.

    Resolves PDF-internal fonts (Type 3) and detects vector bullet shapes.
    """
    if excluded_regions is None:
        excluded_regions = []

    # 1. Detect small vector shapes that represent list bullets
    small_drawings = []
    try:
        for d in page.get_drawings():
            r = d["rect"]
            if r.width <= 10.0 and r.height <= 10.0:
                small_drawings.append(r)
    except Exception:
        pass

    lines_out: List[TextLineData] = []
    text_dict = page.get_text("dict")

    for block_idx, block in enumerate(text_dict.get("blocks", [])):
        if block.get("type") != 0:
            continue

        for line in block.get("lines", []):
            line_bbox = tuple(line.get("bbox", (0, 0, 0, 0)))

            # If line's vertical/spatial center or >=35% of its height is inside an excluded region, skip
            def _line_in_excluded(lb: Tuple[float, float, float, float], ex: Tuple[float, float, float, float]) -> bool:
                ix0 = max(lb[0], ex[0])
                iy0 = max(lb[1], ex[1])
                ix1 = min(lb[2], ex[2])
                iy1 = min(lb[3], ex[3])
                if ix1 <= ix0 or iy1 <= iy0:
                    return False
                lh = max(1.0, lb[3] - lb[1])
                lw = max(1.0, lb[2] - lb[0])
                return ((iy1 - iy0) / lh >= 0.35 and (ix1 - ix0) / lw >= 0.20) or (
                    ex[0] <= (lb[0] + lb[2]) / 2.0 <= ex[2] and ex[1] <= (lb[1] + lb[3]) / 2.0 <= ex[3]
                )

            if any(_line_in_excluded(line_bbox, ex) for ex in excluded_regions):
                continue

            span_objs: List[TextSpanData] = []
            for span in line.get("spans", []):
                raw_text = span.get("text", "")
                norm_text = normalize_text(raw_text)
                if not norm_text:
                    continue

                span_bbox = tuple(span.get("bbox", (0, 0, 0, 0)))
                # Check individual span overlap
                if any(_line_in_excluded(span_bbox, ex) for ex in excluded_regions):
                    continue

                flags = span.get("flags", 0)
                font_name = span.get("font", "")

                # Resolve font descriptor & style tokens (handles Type 3 and variable fonts)
                clean_font, is_bold, is_italic = resolve_pdf_font(doc, font_name, flags)

                span_objs.append(
                    TextSpanData(
                        text=norm_text,
                        font=clean_font,
                        size=span.get("size", 11.0),
                        flags=flags,
                        is_bold=is_bold,
                        is_italic=is_italic,
                        color=span.get("color", 0),
                        bbox=span_bbox,
                        origin=tuple(span.get("origin", (0, 0))),
                    )
                )

            if span_objs:
                # Inter-span spacing: insert space when physical horizontal gap indicates word separation
                for s_i in range(len(span_objs) - 1):
                    s_curr = span_objs[s_i]
                    s_next = span_objs[s_i + 1]
                    gap = s_next.bbox[0] - s_curr.bbox[2]
                    # If gap exceeds threshold (1.5pt or 0.25 * font_size) and neither span has space
                    if gap >= 1.5 or gap >= (0.25 * s_curr.size):
                        if not s_curr.text.endswith(" ") and not s_next.text.startswith(" "):
                            s_curr.text += " "

                # Check if this line is preceded by a vector bullet drawing
                lx0, ly0, lx1, ly1 = line_bbox
                l_ymid = (ly0 + ly1) / 2.0
                has_vector_bullet = False
                for dr in small_drawings:
                    d_ymid = (dr.y0 + dr.y1) / 2.0
                    if dr.x1 <= lx0 + 5.0 and (lx0 - dr.x0) <= 25.0 and abs(d_ymid - l_ymid) <= 6.0:
                        has_vector_bullet = True
                        break

                full_line_text = "".join(s.text for s in span_objs).lstrip("\t")
                clean_line_txt = full_line_text.strip()
                if not clean_line_txt:
                    continue

                # Filter vertical sliver artifacts from OCR (narrow width < 18pt but height > 30pt with few chars)
                line_w = line_bbox[2] - line_bbox[0]
                line_h = line_bbox[3] - line_bbox[1]
                if line_w < 18.0 and line_h > 30.0 and len(clean_line_txt) <= 6:
                    continue

                lines_out.append(
                    TextLineData(
                        spans=span_objs,
                        bbox=line_bbox,
                        text=full_line_text,
                        is_bullet=has_vector_bullet,
                        bullet_marker="•" if has_vector_bullet else None,
                        block_idx=block_idx,
                    )
                )

    return lines_out


def extract_page_images(doc: pymupdf.Document, page: pymupdf.Page) -> List[ExtractedImage]:
    """Extract all embedded raster images from a page, excluding tiny decorative bullets

    and hairline artifacts, while properly handling rotated, cropped, or CMYK images.
    """
    images_out: List[ExtractedImage] = []
    seen_xrefs = set()
    seen_bboxes = set()

    try:
        page_area = max(1.0, page.rect.width * page.rect.height)
        for img_info in page.get_images():
            xref = img_info[0]
            if xref in seen_xrefs:
                continue
            seen_xrefs.add(xref)

            rects = page.get_image_rects(xref)
            if not rects:
                continue

            for r in rects:
                # 1. Filter out hairline lines or tiny decorative bullets (< 12 pt in both or < 3 pt in either)
                if min(r.width, r.height) < 3.0 or max(r.width, r.height) < 12.0:
                    continue

                # 2. Spatial deduplication: avoid adding overlapping duplicate image instances
                bbox_key = (round(r.x0, 0), round(r.y0, 0), round(r.x1, 0), round(r.y1, 0))
                if bbox_key in seen_bboxes:
                    continue
                seen_bboxes.add(bbox_key)

                w_ratio = r.width / max(1.0, page.rect.width)
                h_ratio = r.height / max(1.0, page.rect.height)
                area_ratio = (r.width * r.height) / page_area
                is_bg = (w_ratio >= 0.70 and h_ratio >= 0.70) or (area_ratio >= 0.65)

                img_bytes = b""
                try:
                    pix = pymupdf.Pixmap(doc, xref)
                    # Check if the placed image on page is transformed, cropped, or rotated
                    raw_aspect = pix.width / max(1.0, float(pix.height))
                    rect_aspect = r.width / max(1.0, float(r.height))
                    is_transformed = abs(raw_aspect - rect_aspect) > 0.15

                    if is_transformed:
                        # Render placed region directly to guarantee rotation/clipping fidelity
                        clip_pix = page.get_pixmap(clip=r, dpi=200)
                        img_bytes = clip_pix.tobytes("png")
                    else:
                        # If CMYK or non-RGB, convert cleanly to RGB
                        if pix.n >= 5 or pix.colorspace != pymupdf.csRGB:
                            pix_rgb = pymupdf.Pixmap(pymupdf.csRGB, pix)
                            img_bytes = pix_rgb.tobytes("png")
                            pix_rgb = None
                        else:
                            img_bytes = pix.tobytes("png")
                    pix = None
                except Exception as exc:
                    logger.debug("Failed raw pixmap for xref %d, attempting direct region render: %s", xref, exc)
                    try:
                        clip_pix = page.get_pixmap(clip=r, dpi=200)
                        img_bytes = clip_pix.tobytes("png")
                    except Exception as exc2:
                        logger.debug("Direct region render also failed: %s", exc2)
                        continue

                if img_bytes:
                    images_out.append(
                        ExtractedImage(
                            xref=xref,
                            image_bytes=img_bytes,
                            bbox=(r.x0, r.y0, r.x1, r.y1),
                            width_pt=r.width,
                            height_pt=r.height,
                            image_format="png",
                            is_background=is_bg,
                        )
                    )
    except Exception as exc:
        logger.debug("Image extraction error on page %d: %s", page.number, exc)

    return images_out
