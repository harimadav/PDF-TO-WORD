"""OCR service powered by RapidOCR and ONNXRuntime.

Provides text detection, recognition, confidence scoring, bounding-box extraction,
and pre-processing (contrast normalization, deskewing) for scanned pages and image regions.
"""

import io
import logging
from dataclasses import dataclass
from typing import Any, List, Optional, Tuple
import cv2
import numpy as np
from PIL import Image
import pymupdf

logger = logging.getLogger(__name__)

# Lazy singleton OCR instance
_RAPID_OCR_INSTANCE = None


@dataclass
class OCRTextBox:
    """A detected text region from OCR with bounding box and confidence."""
    text: str
    bbox: Tuple[float, float, float, float]  # (x0, y0, x1, y1) in PDF points
    confidence: float
    reading_order: int = 0
    page_number: int = 1


def get_ocr_engine():
    """Retrieve or initialize the singleton RapidOCR engine."""
    global _RAPID_OCR_INSTANCE
    if _RAPID_OCR_INSTANCE is None:
        try:
            from rapidocr_onnxruntime import RapidOCR
            # Initialize with default bundled ONNX models
            _RAPID_OCR_INSTANCE = RapidOCR()
            logger.info("RapidOCR engine initialized successfully.")
        except Exception as exc:
            logger.error("Failed to initialize RapidOCR engine: %s", exc)
            raise RuntimeError(f"OCR engine initialization failed: {exc}") from exc
    return _RAPID_OCR_INSTANCE


def preprocess_image_for_ocr(img_arr: np.ndarray) -> np.ndarray:
    """Apply safe, non-destructive image preprocessing for OCR: contrast normalization only when needed."""
    if img_arr is None or img_arr.size == 0:
        return img_arr

    # Ensure 3-channel BGR for OpenCV
    if len(img_arr.shape) == 2:
        gray = img_arr
        bgr = cv2.cvtColor(gray, cv2.COLOR_GRAY2BGR)
    elif img_arr.shape[2] == 4:
        # RGBA -> BGR
        bgr = cv2.cvtColor(img_arr, cv2.COLOR_RGBA2BGR)
        gray = cv2.cvtColor(bgr, cv2.COLOR_BGR2GRAY)
    else:
        # RGB -> BGR
        bgr = cv2.cvtColor(img_arr, cv2.COLOR_RGB2BGR)
        gray = cv2.cvtColor(bgr, cv2.COLOR_BGR2GRAY)

    # Check contrast: only apply CLAHE if dynamic range is genuinely low (faded scan)
    min_val, max_val, _, _ = cv2.minMaxLoc(gray)
    if (max_val - min_val) < 70:  # Genuinely low contrast document
        clahe = cv2.createCLAHE(clipLimit=2.0, tileGridSize=(8, 8))
        gray = clahe.apply(gray)
        bgr = cv2.cvtColor(gray, cv2.COLOR_GRAY2BGR)

    return bgr


def run_ocr_on_page(
    page: pymupdf.Page,
    dpi: int = 150,
    preprocess: bool = False,
) -> List[OCRTextBox]:
    """Render a scanned PDF page, run OCR (PaddleOCR if enabled with RapidOCR fallback), and return text boxes in PDF points."""
    from app.config import PADDLE_OCR_ENABLED
    pix = page.get_pixmap(dpi=dpi)
    img_bytes = pix.tobytes("png")

    nparr = np.frombuffer(img_bytes, np.uint8)
    img_np = cv2.imdecode(nparr, cv2.IMREAD_COLOR)

    if preprocess and img_np is not None:
        img_np = preprocess_image_for_ocr(img_np)

    # 1. Try PaddleOCR if enabled
    if PADDLE_OCR_ENABLED and img_np is not None:
        try:
            from app.services.engine.paddle_engine import is_paddle_available, run_paddle_ocr_direct
            from app.services.engine.paddle_adapter import parse_paddle_ocr_boxes
            if is_paddle_available():
                pred = run_paddle_ocr_direct(img_np)
                if pred:
                    boxes = parse_paddle_ocr_boxes(pred, dpi=dpi, page_number=page.number + 1)
                    if boxes:
                        return boxes
        except Exception as exc:
            logger.warning("PaddleOCR on page %d failed, falling back to RapidOCR: %s", page.number + 1, exc)

    # 2. Fallback to RapidOCR engine
    engine = get_ocr_engine()
    if img_np is not None:
        success, encoded_img = cv2.imencode(".png", img_np)
        if success:
            img_bytes = encoded_img.tobytes()

    results, _ = engine(img_bytes)
    if not results:
        return []

    # Scale factor from pixel coordinates back to PDF points
    # DPI 72 is 1 point per pixel. At DPI d: 1 pixel = 72.0 / d points.
    scale = 72.0 / float(dpi)
    text_boxes: List[OCRTextBox] = []

    for item in results:
        # RapidOCR returns [box, text, score]
        # box is 4 points: [[x0, y0], [x1, y0], [x1, y1], [x0, y1]]
        box = item[0]
        text = str(item[1]).strip()
        score = float(item[2])

        if not text:
            continue

        xs = [pt[0] for pt in box]
        ys = [pt[1] for pt in box]
        x0_pt = min(xs) * scale
        x1_pt = max(xs) * scale
        y0_pt = min(ys) * scale
        y1_pt = max(ys) * scale

        text_boxes.append(
            OCRTextBox(
                text=text,
                bbox=(x0_pt, y0_pt, x1_pt, y1_pt),
                confidence=score,
                page_number=page.number + 1,
            )
        )

    # Sort into reading order: by column or y0, then x0
    text_boxes.sort(key=lambda b: (round(b.bbox[1] / 15.0) * 15.0, b.bbox[0]))
    for idx, box in enumerate(text_boxes):
        box.reading_order = idx

    return text_boxes


def run_ocr_on_region(
    page: pymupdf.Page,
    bbox: Tuple[float, float, float, float],
    dpi: int = 150,
) -> List[OCRTextBox]:
    """Run selective targeted OCR only on a cropped sub-region / image bounding box.

    Maps recognized text boxes back to page-absolute coordinates.
    """
    clip_rect = pymupdf.Rect(*bbox) & page.rect
    if clip_rect.is_empty or clip_rect.width <= 0 or clip_rect.height <= 0:
        return []

    try:
        pix = page.get_pixmap(clip=clip_rect, dpi=dpi)
        img_bytes = pix.tobytes("png")
        engine = get_ocr_engine()
        results, _ = engine(img_bytes)
        if not results:
            return []

        scale = 72.0 / float(dpi)
        text_boxes: List[OCRTextBox] = []
        for item in results:
            box = item[0]
            text = str(item[1]).strip()
            score = float(item[2])
            if not text:
                continue

            xs = [pt[0] for pt in box]
            ys = [pt[1] for pt in box]
            x0_pt = clip_rect.x0 + (min(xs) * scale)
            x1_pt = clip_rect.x0 + (max(xs) * scale)
            y0_pt = clip_rect.y0 + (min(ys) * scale)
            y1_pt = clip_rect.y0 + (max(ys) * scale)

            text_boxes.append(
                OCRTextBox(
                    text=text,
                    bbox=(x0_pt, y0_pt, x1_pt, y1_pt),
                    confidence=score,
                    page_number=page.number + 1,
                )
            )

        text_boxes.sort(key=lambda b: (round(b.bbox[1] / 15.0) * 15.0, b.bbox[0]))
        for idx, box in enumerate(text_boxes):
            box.reading_order = idx

        return text_boxes
    except Exception as exc:
        logger.debug("Selective region OCR failed on page %d region %s: %s", page.number + 1, bbox, exc)
        return []


def run_structure_on_page(
    page: pymupdf.Page,
    dpi: int = 150,
) -> Tuple[List[OCRTextBox], List[Any]]:
    """Run PP-StructureV3 on a page to extract both text boxes and detected tables."""
    from app.config import PADDLE_STRUCTURE_ENABLED
    if not PADDLE_STRUCTURE_ENABLED:
        return run_ocr_on_page(page, dpi=dpi), []

    try:
        from app.services.engine.paddle_engine import is_paddle_available, run_pp_structure_direct
        from app.services.engine.paddle_adapter import parse_paddle_ocr_boxes, parse_pp_structure_tables
        if is_paddle_available():
            pix = page.get_pixmap(dpi=dpi)
            img_bytes = pix.tobytes("png")
            nparr = np.frombuffer(img_bytes, np.uint8)
            img_np = cv2.imdecode(nparr, cv2.IMREAD_COLOR)
            if img_np is not None:
                pred = run_pp_structure_direct(img_np)
                if pred:
                    ocr_res = pred.get("overall_ocr_res", {})
                    boxes = parse_paddle_ocr_boxes(ocr_res, dpi=dpi, page_number=page.number + 1)
                    tables = parse_pp_structure_tables(pred, dpi=dpi)
                    return boxes, tables
    except Exception as exc:
        logger.warning("PP-Structure on page %d failed: %s", page.number + 1, exc)

    return run_ocr_on_page(page, dpi=dpi), []


def run_ocr_on_region(
    page: pymupdf.Page,
    bbox: Tuple[float, float, float, float],
    dpi: int = 200,
) -> List[OCRTextBox]:
    """Run OCR on a cropped sub-region of a page (e.g. diagram text)."""
    engine = get_ocr_engine()
    rect = pymupdf.Rect(*bbox)
    pix = page.get_pixmap(clip=rect, dpi=dpi)
    img_bytes = pix.tobytes("png")

    results, _ = engine(img_bytes)
    if not results:
        return []

    scale = 72.0 / float(dpi)
    text_boxes: List[OCRTextBox] = []
    base_x0, base_y0 = bbox[0], bbox[1]

    for item in results:
        box = item[0]
        text = str(item[1]).strip()
        score = float(item[2])
        if not text:
            continue

        xs = [pt[0] for pt in box]
        ys = [pt[1] for pt in box]
        x0_pt = base_x0 + (min(xs) * scale)
        x1_pt = base_x0 + (max(xs) * scale)
        y0_pt = base_y0 + (min(ys) * scale)
        y1_pt = base_y0 + (max(ys) * scale)

        text_boxes.append(
            OCRTextBox(
                text=text,
                bbox=(x0_pt, y0_pt, x1_pt, y1_pt),
                confidence=score,
                page_number=page.number + 1,
            )
        )

    return text_boxes
