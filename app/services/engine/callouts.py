"""Universal Callout, Container Card, and Code Block Detection & Reconstruction (Module F).

Detects shaded cards, bordered information boxes, comparison panels, and code snippets
using vector drawing fills, raster background segmentation, and monospace font analysis.
Reconstructs detected containers as native editable Word shaded tables/blocks.
"""

from dataclasses import dataclass, field
import logging
import re
from typing import Any, Dict, List, Optional, Tuple
import cv2
import docx
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import parse_xml
from docx.shared import Inches, Pt
import numpy as np
import pymupdf

from app.services.engine.extractor import TextLineData
from app.services.engine.fonts import apply_run_formatting, int_to_rgb
from app.services.engine.tables import set_cell_margins

logger = logging.getLogger(__name__)

MONOSPACE_FONTS = (
    "courier", "consolas", "monaco", "menlo", "dejavu sans mono",
    "fira code", "source code", "inconsolata", "lucida console", "mono",
)
CODE_SYNTAX_RE = re.compile(
    r"^\s*(?:from\s+\w+(?:\.\w+)*\s+import\s+|import\s+\w+|def\s+\w+\s*\(|class\s+\w+|return\s+|if\s+.+:\s*$|for\s+.+:\s*$|[a-zA-Z_]\w*\s*=\s*(?:[A-Za-z_]\w*(?:\.\w+)*\s*\(|weights\[))"
)


@dataclass
class CalloutRegion:
    """Detected callout box, shaded card, or code container."""
    bbox: Tuple[float, float, float, float]
    callout_type: str  # "code", "shaded_card", "bordered_box"
    fill_hex: str = "F4F6F9"
    border_hex: str = "CBD5E1"
    accent_left_hex: Optional[str] = "3B82F6"
    lines: List[TextLineData] = field(default_factory=list)
    confidence: float = 0.85


def _rects_overlap(b1: Tuple[float, float, float, float], b2: Tuple[float, float, float, float], tol: float = 2.0) -> bool:
    return not (
        b1[2] < b2[0] - tol
        or b1[0] > b2[2] + tol
        or b1[3] < b2[1] - tol
        or b1[1] > b2[3] + tol
    )


def _rgb_float_to_hex(rgb: Any, default: str = "F4F6F9") -> str:
    """Convert a PyMuPDF 0..1 RGB tuple to 6-char hex string."""
    if not rgb or not isinstance(rgb, (list, tuple)) or len(rgb) < 3:
        return default
    r = max(0, min(255, int(round(rgb[0] * 255))))
    g = max(0, min(255, int(round(rgb[1] * 255))))
    b = max(0, min(255, int(round(rgb[2] * 255))))
    return f"{r:02X}{g:02X}{b:02X}"


def _is_light_shaded(rgb: Any) -> bool:
    """Return True if color is distinct from pure white (< 0.985) and light enough for readable dark text."""
    if not rgb or not isinstance(rgb, (list, tuple)) or len(rgb) < 3:
        return False
    lum = 0.299 * rgb[0] + 0.587 * rgb[1] + 0.114 * rgb[2]
    return 0.45 <= lum <= 0.975


def detect_callout_regions(
    page: pymupdf.Page,
    text_lines: List[TextLineData],
    excluded_bboxes: Optional[List[Tuple[float, float, float, float]]] = None,
    drawings: Optional[List[Dict[str, Any]]] = None,
    bgr_150: Optional[np.ndarray] = None,
) -> List[CalloutRegion]:
    """Detect code blocks, vector shaded cards, and raster container boxes on a page."""
    ex_boxes = excluded_bboxes or []
    page_rect = page.rect
    page_area = max(1.0, page_rect.width * page_rect.height)
    callouts: List[CalloutRegion] = []
    claimed_line_indices = set()

    # 1. Detect Code Blocks from monospace font spans or programming syntax clusters
    code_run: List[Tuple[int, TextLineData]] = []

    def flush_code_run():
        if len(code_run) >= 2:
            cbbox = (
                min(it[1].bbox[0] for it in code_run) - 4.0,
                min(it[1].bbox[1] for it in code_run) - 3.0,
                max(it[1].bbox[2] for it in code_run) + 4.0,
                max(it[1].bbox[3] for it in code_run) + 3.0,
            )
            if not any(_rects_overlap(cbbox, ex) for ex in ex_boxes):
                for idx, _ in code_run:
                    claimed_line_indices.add(idx)
                callouts.append(
                    CalloutRegion(
                        bbox=cbbox,
                        callout_type="code",
                        fill_hex="F1F5F9",
                        border_hex="CBD5E1",
                        accent_left_hex="475569",
                        lines=[it[1] for it in code_run],
                        confidence=0.92,
                    )
                )
        code_run.clear()

    for idx, line in enumerate(text_lines):
        if any(_rects_overlap(line.bbox, ex) for ex in ex_boxes):
            flush_code_run()
            continue
        is_mono = any(
            any(mf in s.font.lower() for mf in MONOSPACE_FONTS)
            for s in line.spans
        )
        is_syntax = bool(CODE_SYNTAX_RE.match(line.text))
        if is_mono or is_syntax:
            if code_run:
                v_gap = line.bbox[1] - code_run[-1][1].bbox[3]
                if v_gap <= 14.0:
                    code_run.append((idx, line))
                else:
                    flush_code_run()
                    code_run.append((idx, line))
            else:
                code_run.append((idx, line))
        else:
            flush_code_run()
    flush_code_run()

    # 2. Detect Vector Shaded Cards / Bordered Containers
    raw_drawings = drawings if drawings is not None else page.get_drawings()
    for d in raw_drawings:
        r = pymupdf.Rect(d["rect"])
        r_area = r.width * r.height
        if r.width < 90.0 or r.height < 28.0:
            continue
        if r_area >= page_area * 0.58:
            continue
        r_tup = (r.x0, r.y0, r.x1, r.y1)
        if any(_rects_overlap(r_tup, ex, tol=-4.0) for ex in ex_boxes):
            continue

        fill_col = d.get("fill")
        stroke_col = d.get("color")
        has_valid_fill = _is_light_shaded(fill_col)
        has_border = stroke_col is not None and d.get("width", 0) > 0
        if not (has_valid_fill or has_border):
            continue

        # Collect unclaimed text lines enclosed inside this rectangle
        inside_indices = []
        inside_lines = []
        for idx, line in enumerate(text_lines):
            if idx in claimed_line_indices:
                continue
            lb = line.bbox
            cx = (lb[0] + lb[2]) / 2.0
            cy = (lb[1] + lb[3]) / 2.0
            if (r.x0 - 4.0) <= cx <= (r.x1 + 4.0) and (r.y0 - 4.0) <= cy <= (r.y1 + 4.0):
                inside_indices.append(idx)
                inside_lines.append(line)

        if len(inside_lines) >= 1:
            for idx in inside_indices:
                claimed_line_indices.add(idx)
            fill_hex = _rgb_float_to_hex(fill_col, "F8FAFC") if has_valid_fill else "FFFFFF"
            border_hex = _rgb_float_to_hex(stroke_col, "CBD5E1") if has_border else "E2E8F0"
            callouts.append(
                CalloutRegion(
                    bbox=r_tup,
                    callout_type="shaded_card" if has_valid_fill else "bordered_box",
                    fill_hex=fill_hex,
                    border_hex=border_hex,
                    accent_left_hex=border_hex if has_border else "3B82F6",
                    lines=inside_lines,
                    confidence=0.88,
                )
            )

    # 3. Detect Raster Shaded Card Containers (if no vector drawings matched)
    if bgr_150 is not None and len(text_lines) > 0:
        ih, iw = bgr_150.shape[:2]
        sx = page_rect.width / max(1, iw)
        sy = page_rect.height / max(1, ih)
        # Find regions with uniform light tinted background distinct from white (255,255,255)
        hsv = cv2.cvtColor(bgr_150, cv2.COLOR_BGR2HSV)
        gray = cv2.cvtColor(bgr_150, cv2.COLOR_BGR2GRAY)
        # Light shaded card mask: light saturation (> 14) with high brightness (val > 175)
        # OR light gray shading (gray between 205 and 245)
        tinted = ((hsv[:, :, 1] > 14) & (hsv[:, :, 2] > 175)) | ((gray >= 205) & (gray <= 244))
        mask = (tinted.astype(np.uint8)) * 255
        kernel = cv2.getStructuringElement(cv2.MORPH_RECT, (11, 11))
        closed = cv2.morphologyEx(mask, cv2.MORPH_CLOSE, kernel)
        contours, _ = cv2.findContours(closed, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)

        for c in contours:
            x, y, w, h = cv2.boundingRect(c)
            pt_w, pt_h = w * sx, h * sy
            pt_x, pt_y = x * sx, y * sy
            if pt_w < 100.0 or pt_h < 32.0 or (pt_w * pt_h) >= page_area * 0.55:
                continue
            # Ensure rectangularity (fill area >= 65% of bounding box)
            if cv2.contourArea(c) / max(1.0, float(w * h)) < 0.65:
                continue
            r_tup = (pt_x, pt_y, pt_x + pt_w, pt_y + pt_h)
            if any(_rects_overlap(r_tup, ex, tol=-4.0) for ex in ex_boxes):
                continue
            if any(_rects_overlap(r_tup, co.bbox, tol=-2.0) for co in callouts):
                continue

            inside_indices = []
            inside_lines = []
            for idx, line in enumerate(text_lines):
                if idx in claimed_line_indices:
                    continue
                lb = line.bbox
                cx = (lb[0] + lb[2]) / 2.0
                cy = (lb[1] + lb[3]) / 2.0
                if (pt_x - 3.0) <= cx <= (pt_x + pt_w + 3.0) and (pt_y - 3.0) <= cy <= (pt_y + pt_h + 3.0):
                    inside_indices.append(idx)
                    inside_lines.append(line)

            if len(inside_lines) >= 2:
                # Sample median background color inside the card
                roi = bgr_150[y + 3 : max(y + 4, y + h - 3), x + 3 : max(x + 4, x + w - 3)]
                med_bgr = np.median(roi.reshape(-1, 3), axis=0) if roi.size > 0 else np.array([249, 246, 244])
                fill_hex = f"{int(med_bgr[2]):02X}{int(med_bgr[1]):02X}{int(med_bgr[0]):02X}"
                for idx in inside_indices:
                    claimed_line_indices.add(idx)
                callouts.append(
                    CalloutRegion(
                        bbox=r_tup,
                        callout_type="shaded_card",
                        fill_hex=fill_hex,
                        border_hex="CBD5E1",
                        accent_left_hex="64748B",
                        lines=inside_lines,
                        confidence=0.80,
                    )
                )

        # 3b. Detect Raster Bordered Rectangle Cards on white/light backgrounds (outline boxes enclosing >=2 lines)
        _, border_bin = cv2.threshold(gray, 210, 255, cv2.THRESH_BINARY_INV)
        # Mask out text line regions so characters don't break/fake box borders
        for ln in text_lines:
            lx0, ly0, lx1, ly1 = ln.bbox
            cv2.rectangle(
                border_bin,
                (max(0, int(lx0 / sx) - 1), max(0, int(ly0 / sy) - 1)),
                (min(iw, int(lx1 / sx) + 1), min(ih, int(ly1 / sy) + 1)),
                0,
                -1,
            )
        kh = cv2.getStructuringElement(cv2.MORPH_RECT, (25, 1))
        kv = cv2.getStructuringElement(cv2.MORPH_RECT, (1, 20))
        border_lines = cv2.bitwise_or(
            cv2.morphologyEx(border_bin, cv2.MORPH_OPEN, kh),
            cv2.morphologyEx(border_bin, cv2.MORPH_OPEN, kv),
        )
        border_closed = cv2.dilate(border_lines, cv2.getStructuringElement(cv2.MORPH_RECT, (5, 5)))
        b_contours, _ = cv2.findContours(border_closed, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)
        for c in b_contours:
            x, y, w, h = cv2.boundingRect(c)
            pt_w, pt_h = w * sx, h * sy
            pt_x, pt_y = x * sx, y * sy
            if pt_w < 90.0 or pt_h < 32.0 or (pt_w * pt_h) >= page_area * 0.55:
                continue
            if pt_w >= 0.90 * page_rect.width and pt_h >= 0.80 * page_rect.height:
                continue
            peri = cv2.arcLength(c, True)
            approx = cv2.approxPolyDP(c, 0.03 * peri, True)
            if len(approx) < 4 or len(approx) > 8:
                continue
            r_tup = (pt_x, pt_y, pt_x + pt_w, pt_y + pt_h)
            if any(_rects_overlap(r_tup, ex, tol=-4.0) for ex in ex_boxes):
                continue
            if any(_rects_overlap(r_tup, co.bbox, tol=-2.0) for co in callouts):
                continue

            inside_indices = []
            inside_lines = []
            for idx, line in enumerate(text_lines):
                if idx in claimed_line_indices:
                    continue
                lb = line.bbox
                cx = (lb[0] + lb[2]) / 2.0
                cy = (lb[1] + lb[3]) / 2.0
                if (pt_x - 3.0) <= cx <= (pt_x + pt_w + 3.0) and (pt_y - 3.0) <= cy <= (pt_y + pt_h + 3.0):
                    inside_indices.append(idx)
                    inside_lines.append(line)

            if len(inside_lines) >= 2:
                for idx in inside_indices:
                    claimed_line_indices.add(idx)
                callouts.append(
                    CalloutRegion(
                        bbox=r_tup,
                        callout_type="bordered_box",
                        fill_hex="F8FAFC",
                        border_hex="94A3B8",
                        accent_left_hex="3B82F6",
                        lines=inside_lines,
                        confidence=0.82,
                    )
                )

    callouts.sort(key=lambda c: c.bbox[1])
    return callouts


def build_docx_callout(
    doc: docx.Document,
    callout: CalloutRegion,
    max_width_pt: float = 468.0,
    substitutions_log: Optional[List[str]] = None,
) -> docx.table.Table:
    """Reconstruct a callout container or code block as a native editable shaded 1x1 Word table."""
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False

    box_w = min(max_width_pt, max(160.0, callout.bbox[2] - callout.bbox[0]))
    tbl.columns[0].width = Inches(box_w / 72.0)

    left_border_color = callout.accent_left_hex or callout.border_hex
    left_sz = "18" if callout.accent_left_hex else "6"
    tblPr = tbl._element.xpath("w:tblPr")
    if tblPr:
        tblBorders = parse_xml(
            f'<w:tblBorders xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            f'<w:top w:val="single" w:sz="4" w:space="0" w:color="{callout.border_hex}"/>'
            f'<w:left w:val="single" w:sz="{left_sz}" w:space="0" w:color="{left_border_color}"/>'
            f'<w:bottom w:val="single" w:sz="4" w:space="0" w:color="{callout.border_hex}"/>'
            f'<w:right w:val="single" w:sz="4" w:space="0" w:color="{callout.border_hex}"/>'
            f'</w:tblBorders>'
        )
        tblPr[0].append(tblBorders)

    cell = tbl.cell(0, 0)
    cell.width = Inches(box_w / 72.0)
    set_cell_margins(cell, top=100, bottom=100, left=160, right=160)

    shd = parse_xml(
        f'<w:shd xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
        f'w:fill="{callout.fill_hex}"/>'
    )
    cell._tc.get_or_add_tcPr().append(shd)

    for l_idx, line in enumerate(callout.lines):
        p = cell.paragraphs[0] if l_idx == 0 else cell.add_paragraph()
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(2)
        p.paragraph_format.line_spacing = 1.1
        for sp in line.spans:
            run = p.add_run(sp.text)
            font_name = "Consolas" if callout.callout_type == "code" else sp.font
            font_size = min(9.5, sp.size) if callout.callout_type == "code" else sp.size
            apply_run_formatting(
                run,
                font_name=font_name,
                font_size_pt=font_size,
                is_bold=sp.is_bold,
                is_italic=sp.is_italic,
                color_rgb=int_to_rgb(sp.color) if sp.color else None,
                substitutions_log=substitutions_log,
            )

    p_spacer = doc.add_paragraph()
    p_spacer.paragraph_format.space_before = Pt(0)
    p_spacer.paragraph_format.space_after = Pt(4)
    return tbl
