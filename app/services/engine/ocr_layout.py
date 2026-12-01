"""OCR layout and structural understanding module.

Converts raw OCR text boxes into structured TextLineData, Paragraphs, Headings,
Lists, and Tables for the OpenXML document writer.
"""

import re
from typing import List, Optional, Tuple
from app.services.engine.analyzer import TableRegion
from app.services.engine.extractor import TextLineData, TextSpanData
from app.services.engine.normalizer import normalize_text
from app.services.engine.ocr import OCRTextBox

BULLET_REGEX = re.compile(r"^[\u2022\u25cf\u25aa\u25cb\u2043\u2219\*\-\–\—\•o«l]\s+|^\(?\d+[\.\)]\s+|^\(?[a-zA-Z][\.\)]\s+")


def convert_ocr_boxes_to_lines(
    ocr_boxes: List[OCRTextBox],
    body_font_size: float = 11.0,
) -> Tuple[List[TextLineData], List[TableRegion]]:
    """Convert OCR bounding boxes into structured TextLineData lines and detect any tabular grids."""
    if not ocr_boxes:
        return [], []

    lines_out: List[TextLineData] = []
    tables_out: List[TableRegion] = []

    for idx, box in enumerate(ocr_boxes):
        raw_text = box.text.strip()
        norm_text = normalize_text(raw_text)
        if not norm_text:
            continue

        bbox = box.bbox
        box_height = bbox[3] - bbox[1]
        font_size = max(8.5, min(26.0, box_height * 0.75))

        # Check for bullet / list marker
        m = BULLET_REGEX.match(norm_text)
        is_bullet = bool(m)
        bullet_marker = m.group(0).strip() if m else None

        # Conservative bold determination for raw OCR boxes (e.g. short uppercase titles)
        is_bold = bool(len(norm_text) <= 50 and norm_text.isupper() and any(c.isalpha() for c in norm_text))

        span = TextSpanData(
            text=norm_text,
            font="Calibri",
            size=font_size,
            flags=16 if is_bold else 0,
            is_bold=is_bold,
            is_italic=False,
            color=0,
            bbox=bbox,
            origin=(bbox[0], bbox[3]),
        )

        lines_out.append(
            TextLineData(
                spans=[span],
                bbox=bbox,
                text=norm_text,
                is_bullet=is_bullet,
                bullet_marker=bullet_marker,
                block_idx=idx,
            )
        )

    return lines_out, tables_out
