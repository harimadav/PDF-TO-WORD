"""PDF page-level and document-level classification engine.

Classifies pages into:
- Category A: NATIVE_TEXT (reliable selectable native text)
- Category B: SCANNED (raster image without native text, requiring full OCR)
- Category C: MIXED (native text + graphical regions requiring targeted OCR)
- Category D: CORRUPTED_TEXT (text layer with garbled characters / corrupted CMap)
"""

import enum
import logging
from dataclasses import dataclass, field
from pathlib import Path
from typing import List, Optional, Tuple
import pymupdf

logger = logging.getLogger(__name__)

MIN_NATIVE_CHARS = 25
MIN_NATIVE_WORDS = 4
GARBLED_THRESHOLD = 0.20


class PageType(enum.Enum):
    """Classification of a PDF page."""
    NATIVE_TEXT = "native_text"
    SCANNED = "scanned"
    MIXED = "mixed"
    CORRUPTED_TEXT = "corrupted_text"


class DocumentType(enum.Enum):
    """Classification of the entire PDF document."""
    NATIVE_TEXT = "native_text"
    SCANNED = "scanned"
    MIXED = "mixed"


@dataclass
class TextLayerQuality:
    """Quality and fidelity assessment of a PDF page's existing selectable text layer."""
    is_valid: bool
    quality_score: float
    char_count: int
    word_count: int
    printable_ratio: float
    alphanumeric_ratio: float
    replacement_char_ratio: float
    avg_word_length: float
    is_glyphless_ocr: bool
    reason: str
    text_coverage: float = 0.0
    out_of_bounds_ratio: float = 0.0
    duplicate_line_ratio: float = 0.0


@dataclass
class PageClassification:
    """Classification metadata for a single PDF page."""
    page_number: int
    page_type: PageType
    width: float
    height: float
    rotation: int
    char_count: int
    word_count: int
    image_count: int
    has_background_image: bool
    ocr_required: bool
    reason: str
    confidence: float = 1.0
    ocr_scope: str = "none"  # "none", "selective_region", "full_page"


@dataclass
class DocumentClassification:
    """Document-wide classification summary."""
    document_type: DocumentType
    total_pages: int
    native_text_pages: int
    scanned_pages: int
    mixed_pages: int
    ocr_pages_count: int
    page_details: List[PageClassification]


def is_background_image(
    rect: pymupdf.Rect,
    page_rect: pymupdf.Rect,
    area_ratio_threshold: float = 0.65,
) -> bool:
    """Determine whether an image spans the majority of the page canvas (background/scanned sheet)."""
    img_area = rect.width * rect.height
    page_area = max(1.0, page_rect.width * page_rect.height)
    ratio = img_area / page_area
    w_ratio = rect.width / max(1.0, page_rect.width)
    h_ratio = rect.height / max(1.0, page_rect.height)

    # An image spanning >= 70% width and >= 70% height or >= 65% area is a canvas/background
    return (w_ratio >= 0.70 and h_ratio >= 0.70) or (ratio >= area_ratio_threshold)


def detect_corrupted_text(text: str) -> bool:
    """Detect if extracted native text consists mostly of garbled / unprintable characters."""
    if not text or len(text.strip()) < 15:
        return False

    chars = [c for c in text if not c.isspace()]
    if not chars:
        return False

    # Check for PUA characters, replacement characters, or high non-printable ratio
    weird_count = sum(
        1 for c in chars
        if (0xE000 <= ord(c) <= 0xF8FF)  # Private Use Area
        or c == "\ufffd"                  # Replacement char
        or (ord(c) < 32 and c not in "\n\r\t")
    )

    ratio = weird_count / len(chars)
    return ratio >= GARBLED_THRESHOLD


def evaluate_text_layer_quality(
    page: pymupdf.Page,
    text_dict: Optional[dict] = None,
) -> TextLayerQuality:
    """Evaluate whether the PDF page already contains a sufficiently reliable, legible text layer.

    Evaluates printable ratios, alphanumeric density, PUA/replacement characters,
    word length distribution, block geometry, coverage, and repetition anomalies.
    Never treats GlyphLessFont alone as proof of reliability or unreliability.
    """
    clean_text = (page.get_text() or "").strip()
    words = clean_text.split()
    char_count = len(clean_text)
    word_count = len(words)

    page_fonts = page.get_fonts()
    is_glyphless = any(
        "glyphless" in str(f[3]).lower() or "glyphless" in str(f[4]).lower()
        for f in page_fonts
    )

    if char_count < MIN_NATIVE_CHARS or word_count < MIN_NATIVE_WORDS:
        return TextLayerQuality(
            is_valid=False,
            quality_score=round(min(0.4, (char_count / max(1, MIN_NATIVE_CHARS)) * 0.4), 3),
            char_count=char_count,
            word_count=word_count,
            printable_ratio=0.0,
            alphanumeric_ratio=0.0,
            replacement_char_ratio=0.0,
            avg_word_length=0.0,
            is_glyphless_ocr=is_glyphless,
            reason="Insufficient character count for native text layer",
        )

    printable_count = sum(1 for c in clean_text if c.isprintable() or c in "\n\r\t")
    printable_ratio = printable_count / max(1, char_count)

    alnum_count = sum(1 for c in clean_text if c.isalnum())
    alphanumeric_ratio = alnum_count / max(1, char_count)

    replacement_count = sum(
        1 for c in clean_text
        if c == "\ufffd" or (0xE000 <= ord(c) <= 0xF8FF) or (ord(c) < 32 and c not in "\n\r\t")
    )
    replacement_ratio = replacement_count / max(1, char_count)

    avg_word_len = sum(len(w) for w in words) / max(1, word_count)

    # Geometry & duplication checks via text_dict
    td = text_dict if text_dict is not None else page.get_text("dict")
    page_rect = page.rect
    page_area = max(1.0, page_rect.width * page_rect.height)
    blocks = [b for b in td.get("blocks", []) if b.get("type") == 0]
    total_block_area = 0.0
    oob_blocks = 0
    seen_lines: List[str] = []

    for b in blocks:
        bx0, by0, bx1, by1 = b.get("bbox", (0, 0, 0, 0))
        bw = max(0.0, bx1 - bx0)
        bh = max(0.0, by1 - by0)
        total_block_area += bw * bh
        # Check if block sits substantially outside page bounds
        if bx1 < -5.0 or by1 < -5.0 or bx0 > page_rect.width + 5.0 or by0 > page_rect.height + 5.0:
            oob_blocks += 1
        for l in b.get("lines", []):
            lt = "".join(s.get("text", "") for s in l.get("spans", [])).strip()
            if len(lt) >= 4:
                seen_lines.append(lt)

    text_coverage = min(1.0, total_block_area / page_area)
    out_of_bounds_ratio = oob_blocks / max(1, len(blocks))
    duplicate_line_ratio = 0.0
    if len(seen_lines) >= 6:
        unique_lines = len(set(seen_lines))
        duplicate_line_ratio = 1.0 - (unique_lines / len(seen_lines))

    # Base score on readability of characters and geometry
    score = (printable_ratio * 0.45) + (alphanumeric_ratio * 0.45)
    if avg_word_len < 1.8 or avg_word_len > 22.0:
        score -= 0.25
    if out_of_bounds_ratio > 0.30:
        score -= 0.25
    if duplicate_line_ratio > 0.75 and len(seen_lines) >= 8:
        score -= 0.20
    score -= (replacement_ratio * 2.0)
    final_score = max(0.0, min(1.0, score))

    if replacement_ratio >= GARBLED_THRESHOLD:
        return TextLayerQuality(
            is_valid=False,
            quality_score=round(final_score, 3),
            char_count=char_count,
            word_count=word_count,
            printable_ratio=round(printable_ratio, 3),
            alphanumeric_ratio=round(alphanumeric_ratio, 3),
            replacement_char_ratio=round(replacement_ratio, 3),
            avg_word_length=round(avg_word_len, 2),
            is_glyphless_ocr=is_glyphless,
            reason="Corrupted CMap or high unprintable/PUA character ratio detected",
            text_coverage=round(text_coverage, 3),
            out_of_bounds_ratio=round(out_of_bounds_ratio, 3),
            duplicate_line_ratio=round(duplicate_line_ratio, 3),
        )

    is_valid = (final_score >= 0.60)
    reason = "Reliable, high-fidelity text layer" if is_valid else "Low text quality or corrupted text layer"

    return TextLayerQuality(
        is_valid=is_valid,
        quality_score=round(final_score, 3),
        char_count=char_count,
        word_count=word_count,
        printable_ratio=round(printable_ratio, 3),
        alphanumeric_ratio=round(alphanumeric_ratio, 3),
        replacement_char_ratio=round(replacement_ratio, 3),
        avg_word_length=round(avg_word_len, 2),
        is_glyphless_ocr=is_glyphless,
        reason=reason,
        text_coverage=round(text_coverage, 3),
        out_of_bounds_ratio=round(out_of_bounds_ratio, 3),
        duplicate_line_ratio=round(duplicate_line_ratio, 3),
    )


def classify_page(
    page: pymupdf.Page,
    text_dict: Optional[dict] = None,
) -> PageClassification:
    """Classify a single PDF page into Native, Scanned, Mixed, or Corrupted with intelligent OCR routing."""
    page_rect = page.rect
    text_qual = evaluate_text_layer_quality(page, text_dict=text_dict)
    char_count = text_qual.char_count
    word_count = text_qual.word_count

    images = page.get_images()
    image_count = len(images)

    has_bg_image = False
    for img in images:
        xref = img[0]
        rects = page.get_image_rects(xref)
        for r in rects:
            if is_background_image(r, page_rect):
                has_bg_image = True
                break
        if has_bg_image:
            break

    # 1. Check for corrupted / unprintable / low-alphanumeric garbled text
    if char_count >= MIN_NATIVE_CHARS and (
        detect_corrupted_text((page.get_text() or "").strip())
        or (word_count >= MIN_NATIVE_WORDS and not text_qual.is_valid)
    ):
        return PageClassification(
            page_number=page.number + 1,
            page_type=PageType.CORRUPTED_TEXT,
            width=page_rect.width,
            height=page_rect.height,
            rotation=page.rotation,
            char_count=char_count,
            word_count=word_count,
            image_count=image_count,
            has_background_image=has_bg_image,
            ocr_required=True,
            reason=text_qual.reason,
            confidence=0.9,
            ocr_scope="full_page",
        )

    # 2. Check for scanned page or unreliable text layer
    if not text_qual.is_valid:
        if image_count > 0 or has_bg_image:
            return PageClassification(
                page_number=page.number + 1,
                page_type=PageType.SCANNED,
                width=page_rect.width,
                height=page_rect.height,
                rotation=page.rotation,
                char_count=char_count,
                word_count=word_count,
                image_count=image_count,
                has_background_image=has_bg_image,
                ocr_required=True,
                reason="Page lacks reliable selectable text and contains raster scan image (full-page OCR required)",
                confidence=0.95,
                ocr_scope="full_page",
            )
        else:
            # Blank or drawing-only
            return PageClassification(
                page_number=page.number + 1,
                page_type=PageType.NATIVE_TEXT,
                width=page_rect.width,
                height=page_rect.height,
                rotation=page.rotation,
                char_count=char_count,
                word_count=word_count,
                image_count=image_count,
                has_background_image=has_bg_image,
                ocr_required=False,
                reason="Page contains minimal or no text without raster scan images",
                confidence=0.9,
                ocr_scope="none",
            )

    # 3. Native or invisible OCR text exists and passed quality validation (text_qual.is_valid == True)
    sub_image_rects = [
        r
        for img in images
        for r in page.get_image_rects(img[0])
        if not is_background_image(r, page_rect) and (r.width >= 40.0 and r.height >= 40.0)
    ]
    has_significant_sub_images = len(sub_image_rects) > 0

    # Any searchable scanned page (background image + reliable text layer, whether GlyphLessFont or not)
    if has_bg_image:
        return PageClassification(
            page_number=page.number + 1,
            page_type=PageType.MIXED if has_significant_sub_images else PageType.NATIVE_TEXT,
            width=page_rect.width,
            height=page_rect.height,
            rotation=page.rotation,
            char_count=char_count,
            word_count=word_count,
            image_count=image_count,
            has_background_image=True,
            ocr_required=False,
            reason=f"Searchable scanned page with reliable text layer (score {text_qual.quality_score:.2f}); reusing text layer without full-page OCR",
            confidence=text_qual.quality_score,
            ocr_scope="selective_region" if has_significant_sub_images else "none",
        )

    if has_significant_sub_images:
        return PageClassification(
            page_number=page.number + 1,
            page_type=PageType.MIXED,
            width=page_rect.width,
            height=page_rect.height,
            rotation=page.rotation,
            char_count=char_count,
            word_count=word_count,
            image_count=image_count,
            has_background_image=has_bg_image,
            ocr_required=True,
            reason="Page contains reliable native text alongside image/diagram regions (selective region OCR scope)",
            confidence=0.9,
            ocr_scope="selective_region",
        )

    return PageClassification(
        page_number=page.number + 1,
        page_type=PageType.NATIVE_TEXT,
        width=page_rect.width,
        height=page_rect.height,
        rotation=page.rotation,
        char_count=char_count,
        word_count=word_count,
        image_count=image_count,
        has_background_image=has_bg_image,
        ocr_required=False,
        reason="Page contains reliable selectable native text",
        confidence=text_qual.quality_score,
        ocr_scope="none",
    )


def classify_document(pdf_path: Path) -> DocumentClassification:
    """Classify the entire PDF and each of its constituent pages."""
    doc = pymupdf.open(str(pdf_path))
    try:
        page_details: List[PageClassification] = []
        native_count = 0
        scanned_count = 0
        mixed_count = 0
        ocr_needed_count = 0

        for page in doc:
            p_class = classify_page(page)
            page_details.append(p_class)
            if p_class.ocr_required:
                ocr_needed_count += 1

            if p_class.page_type == PageType.SCANNED:
                scanned_count += 1
            elif p_class.page_type == PageType.MIXED:
                mixed_count += 1
            else:
                native_count += 1

        total = len(page_details)
        if scanned_count == total and total > 0:
            doc_type = DocumentType.SCANNED
        elif scanned_count > 0 or mixed_count > 0:
            doc_type = DocumentType.MIXED
        else:
            doc_type = DocumentType.NATIVE_TEXT

        return DocumentClassification(
            document_type=doc_type,
            total_pages=total,
            native_text_pages=native_count,
            scanned_pages=scanned_count,
            mixed_pages=mixed_count,
            ocr_pages_count=ocr_needed_count,
            page_details=page_details,
        )
    finally:
        doc.close()
