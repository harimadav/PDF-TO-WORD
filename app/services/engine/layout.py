"""Document reading order assembly, column ordering, paragraph grouping, and alignment detection."""

import logging
import re
from dataclasses import dataclass, field
from enum import Enum
from typing import Any, List, Optional, Tuple
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT

from app.services.engine.analyzer import ColumnLayout
from app.services.engine.extractor import ExtractedImage, TextLineData, TextSpanData
from app.services.engine.lists import detect_list_item

logger = logging.getLogger(__name__)


class ElementType(Enum):
    PARAGRAPH = "paragraph"
    HEADING = "heading"
    LIST_ITEM = "list_item"
    TABLE = "table"
    IMAGE = "image"
    FORMULA = "formula"
    CALLOUT = "callout"


@dataclass
class FlowParagraph:
    """Grouped paragraph containing formatted text runs."""
    element_type: ElementType
    lines: List[TextLineData]
    alignment: WD_PARAGRAPH_ALIGNMENT = WD_PARAGRAPH_ALIGNMENT.LEFT
    is_list: bool = False
    list_type: Optional[str] = None
    list_marker: Optional[str] = None
    heading_level: int = 0
    y_pos: float = 0.0
    indent_pt: float = 0.0
    left_indent_pt: float = 0.0
    right_indent_pt: float = 0.0


@dataclass
class PageFlowElement:
    """A flowable element in correct page reading order."""
    element_type: ElementType
    y_pos: float
    paragraph: Optional[FlowParagraph] = None
    table_index: Optional[int] = None
    image_index: Optional[int] = None
    formula_index: Optional[int] = None
    callout_index: Optional[int] = None
    column_index: Optional[int] = None  # None for full-width, 0 for left, 1 for right
    is_column_break: bool = False       # True if transitioning from Col 0 to Col 1 in Word


def detect_alignment(
    line: TextLineData,
    page_width: float,
    margin_left: float = 54.0,
    margin_right: float = 54.0,
) -> WD_PARAGRAPH_ALIGNMENT:
    """Detect if a line is centered, right-aligned, or left-aligned."""
    x0, _, x1, _ = line.bbox
    usable_width = page_width - margin_left - margin_right
    center_page = margin_left + (usable_width / 2.0)
    center_line = (x0 + x1) / 2.0

    line_w = x1 - x0
    if line_w < usable_width * 0.75:
        if abs(center_line - center_page) < 15.0:
            return WD_PARAGRAPH_ALIGNMENT.CENTER
        if abs(x1 - (page_width - margin_right)) < 15.0 and (x0 - margin_left) > 40.0:
            return WD_PARAGRAPH_ALIGNMENT.RIGHT

    return WD_PARAGRAPH_ALIGNMENT.LEFT


def classify_line_heading(
    line: TextLineData,
    body_font_size: float = 11.0,
    is_list: bool = False,
    is_first_line_on_page: bool = False,
    page_height: float = 792.0,
) -> Tuple[bool, int]:
    """Classify if a text line is a genuine heading and determine its hierarchy level (1, 2, 3).

    Eliminates false positives from single-span OCR font-size jitter by using
    character-weighted font sizes and structural constraints (length, punctuation, syntax).
    Returns (is_heading, heading_level).
    """
    if is_list or not line.spans:
        return False, 0

    full_text = line.text.strip().lstrip("\t")
    if not full_text:
        return False, 0

    # 1. Alphanumeric gate: At least 3 alphanumeric characters to filter out stray math symbols,
    # equation variables, single numbers, or noise (e.g. '=', 'e', '4', '<20', 'iy')
    alnum_count = sum(1 for c in full_text if c.isalnum())
    if alnum_count < 3:
        return False, 0

    # 2. Length gate: Headings are concise titles/headers, never long continuous text blocks
    if len(full_text) > 130:
        return False, 0

    # 3. Numbered section prefix detection (e.g. "1.1 Introduction", "Unit 1 Overview", "Chapter 2")
    has_numbered_prefix = bool(
        re.match(r"^(\d+(\.\d+)*|[A-Z]\.|\(?\d+\))\s+[A-Za-z]", full_text)
        or re.match(r"^(Chapter|Unit|Section|Part|Module)\s+([IVXLCDM]+|\d+)\b", full_text, re.IGNORECASE)
    )

    # 4. Punctuation gate: Standalone headings do not end with periods, commas, or semicolons
    # (unless it's an explicit numbered prefix or unit title)
    if full_text.endswith((",", ";")):
        return False, 0
    if full_text.endswith(".") and not has_numbered_prefix:
        return False, 0

    # 5. Formula / mathematical expression filtering
    if ("=" in full_text or "—" in full_text) and any(op in full_text for op in ["/", "+", "*", "Pr("]):
        if not has_numbered_prefix and not any(kw in full_text.lower() for kw in ["unit", "chapter", "section"]):
            return False, 0

    # 5b. Geometry gate: Headings must be horizontally oriented, not narrow vertical slivers
    line_w = line.bbox[2] - line.bbox[0]
    line_h = line.bbox[3] - line.bbox[1]
    if line_w < 20.0 or (line_h > line_w * 1.5 and len(full_text) <= 10):
        return False, 0

    # 6. Character-weighted font size and bold ratio calculations
    total_chars = sum(len(s.text) for s in line.spans)
    if total_chars == 0:
        return False, 0

    weighted_size = sum(len(s.text) * s.size for s in line.spans) / float(total_chars)
    bold_chars = sum(len(s.text) for s in line.spans if s.is_bold)
    bold_ratio = bold_chars / float(total_chars)
    is_all_caps = full_text.isupper() and any(c.isalpha() for c in full_text)
    y0 = line.bbox[1]

    # Rule A: Explicit Chapter/Unit/Module heading
    if re.match(r"^(Chapter|Unit|Section|Part|Module)\s+([IVXLCDM]+|\d+)\b", full_text, re.IGNORECASE):
        return True, 1

    # Rule B: Heading 1 (Document Title / Major Chapter Header)
    # Substantially larger font size
    if weighted_size >= body_font_size * 1.30 or weighted_size >= body_font_size + 3.8:
        return True, 1
    if is_all_caps and (weighted_size >= body_font_size * 1.15 or (is_first_line_on_page and y0 < 150.0)):
        return True, 1

    # Rule D: Heading 3 (Multi-level subsection e.g. "1.2.1 Parameter Tuning")
    if re.match(r"^\d+\.\d+\.\d+\s+[A-Za-z]", full_text):
        return True, 3

    # Rule C: Heading 2 (Major Section / Slide Title)
    # Noticeably larger font size
    if weighted_size >= body_font_size * 1.18 or weighted_size >= body_font_size + 2.2:
        return True, 2
    # Predominantly bold standalone title
    if bold_ratio >= 0.70 and (weighted_size >= body_font_size * 1.05 or len(full_text) <= 70):
        # If it has a 2-level number prefix (e.g. "1.2 Tuning") with near-body font size, classify as H3
        if re.match(r"^\d+\.\d+\s+[A-Za-z]", full_text) and weighted_size < body_font_size * 1.15:
            return True, 3
        return True, 2
    # Standalone top-of-slide title (first non-bullet line near top of page)
    if is_first_line_on_page and y0 <= 115.0 and len(full_text) <= 85 and not full_text.endswith("."):
        return True, 2

    # Rule D2: Heading 3 (Other subsections)
    if has_numbered_prefix and (bold_ratio >= 0.50 or weighted_size >= body_font_size * 1.05):
        return True, 3
    if bold_ratio >= 0.80 and len(full_text) <= 60:
        return True, 3

    return False, 0


def group_lines_into_paragraphs(
    lines: List[TextLineData],
    body_font_size: float = 11.0,
    page_width: float = 612.0,
    page_height: float = 792.0,
) -> List[FlowParagraph]:
    """Group sequential text lines into paragraphs, detecting headings, lists, and line wrapping."""
    paragraphs: List[FlowParagraph] = []
    if not lines:
        return paragraphs

    curr_lines: List[TextLineData] = []
    curr_alignment = WD_PARAGRAPH_ALIGNMENT.LEFT
    curr_is_list = False
    curr_ltype: Optional[str] = None
    curr_lmarker: Optional[str] = None

    def flush_curr():
        nonlocal curr_lines, curr_is_list, curr_ltype, curr_lmarker
        if not curr_lines:
            return
        elem_type = ElementType.LIST_ITEM if curr_is_list else ElementType.PARAGRAPH

        align = curr_alignment
        l_indent = 0.0
        r_indent = 0.0

        if not curr_is_list and elem_type == ElementType.PARAGRAPH:
            # Check justified: 2+ lines flush on both left and right edges (within 4.5 pt)
            if len(curr_lines) >= 2:
                l0 = curr_lines[0]
                l1 = curr_lines[1]
                if abs(l0.bbox[0] - l1.bbox[0]) <= 4.0 and abs(l0.bbox[2] - l1.bbox[2]) <= 4.5:
                    align = WD_PARAGRAPH_ALIGNMENT.JUSTIFY

            # Check block quote: only for left-aligned/justified text indented from margins by >= 15 pt
            if align in (WD_PARAGRAPH_ALIGNMENT.LEFT, WD_PARAGRAPH_ALIGNMENT.JUSTIFY):
                first_x0 = curr_lines[0].bbox[0]
                max_x1 = max(l.bbox[2] for l in curr_lines)
                p_txt = curr_lines[0].text.strip()
                if (first_x0 >= 54.0 + 15.0 and max_x1 <= page_width - 54.0 - 15.0) or (first_x0 >= 54.0 + 15.0 and p_txt.startswith(('"', "“"))):
                    l_indent = max(0.0, first_x0 - 54.0)
                    r_indent = max(0.0, (page_width - 54.0) - max_x1)

        paragraphs.append(
            FlowParagraph(
                element_type=elem_type,
                lines=list(curr_lines),
                alignment=align,
                is_list=curr_is_list,
                list_type=curr_ltype,
                list_marker=curr_lmarker,
                y_pos=curr_lines[0].bbox[1],
                left_indent_pt=l_indent,
                right_indent_pt=r_indent,
            )
        )
        curr_lines = []
        curr_is_list = False
        curr_ltype = None
        curr_lmarker = None

    first_text_processed = False

    for idx, line in enumerate(lines):
        full_text = line.text.strip().lstrip("\t")
        if not full_text:
            continue

        # Check for list items (vector bullet or textual glyphs)
        is_list, l_type, l_marker, stripped_text = detect_list_item(
            full_text,
            is_vector_bullet=line.is_bullet,
        )

        is_first_line_on_page = not first_text_processed
        is_heading, h_level = classify_line_heading(
            line,
            body_font_size=body_font_size,
            is_list=is_list,
            is_first_line_on_page=is_first_line_on_page,
            page_height=page_height,
        )
        first_text_processed = True

        line_alignment = detect_alignment(line, page_width)

        if is_heading:
            flush_curr()
            paragraphs.append(
                FlowParagraph(
                    element_type=ElementType.HEADING,
                    lines=[line],
                    alignment=line_alignment,
                    heading_level=h_level,
                    y_pos=line.bbox[1],
                )
            )
            continue

        if is_list:
            flush_curr()
            curr_lines = [line]
            curr_alignment = line_alignment
            curr_is_list = True
            curr_ltype = l_type
            curr_lmarker = l_marker
            continue

        # Normal text line: check if it wraps from the previous line
        if curr_lines:
            prev_line = curr_lines[-1]
            y_gap = line.bbox[1] - prev_line.bbox[3]
            line_height = max(8.0, prev_line.bbox[3] - prev_line.bbox[1])
            is_same_block = (line.block_idx == prev_line.block_idx)

            can_merge = False
            if is_same_block and y_gap <= line_height * 1.8:
                can_merge = True
            elif y_gap <= line_height * 1.55 and (line_alignment == curr_alignment):
                x_diff = abs(line.bbox[0] - prev_line.bbox[0])
                if curr_is_list:
                    # Wrapped line of a list item
                    can_merge = (x_diff <= 25.0 or line.bbox[0] >= curr_lines[0].bbox[0] - 5.0)
                else:
                    # Wrapped line of body paragraph
                    prev_txt = prev_line.text.strip()
                    if prev_txt.endswith(":"):
                        can_merge = False
                    elif not prev_txt.endswith((".", "!", "?")) and x_diff <= 25.0:
                        # Mid-sentence line wrap: definitely continuous paragraph
                        can_merge = True
                    elif x_diff <= 20.0 and y_gap <= line_height * 1.3:
                        # Consecutive sentences within the same paragraph block
                        can_merge = True

            if can_merge:
                curr_lines.append(line)
            else:
                flush_curr()
                curr_lines = [line]
                curr_alignment = line_alignment
        else:
            curr_lines = [line]
            curr_alignment = line_alignment

    flush_curr()
    return paragraphs


def assemble_page_flow(
    lines: List[TextLineData],
    columns: ColumnLayout,
    tables_count: int,
    images_count: int,
    table_bboxes: List[Tuple[float, float, float, float]],
    image_bboxes: List[Tuple[float, float, float, float]],
    body_font_size: float = 11.0,
    page_width: float = 612.0,
    page_height: float = 792.0,
    formula_bboxes: Optional[List[Tuple[float, float, float, float]]] = None,
    callout_bboxes: Optional[List[Tuple[float, float, float, float]]] = None,
) -> List[PageFlowElement]:
    """Assemble all page elements (paragraphs, tables, images) in natural reading order."""
    flow_elements: List[PageFlowElement] = []

    # If single-column: simple top-to-bottom assembly
    if columns.num_columns <= 1:
        paragraphs = group_lines_into_paragraphs(lines, body_font_size, page_width, page_height)
        for p in paragraphs:
            flow_elements.append(
                PageFlowElement(
                    element_type=p.element_type,
                    y_pos=p.y_pos,
                    paragraph=p,
                )
            )
    else:
        # Multi-column assembly
        gutters = columns.gutter_bounds

        def crosses_gutter(b):
            return any(b[0] < gx1 and b[2] > gx0 for gx0, gx1 in gutters)

        spanning_lines: List[TextLineData] = []
        col_lines: List[List[TextLineData]] = [[] for _ in range(columns.num_columns)]

        for line in lines:
            x0, y0, x1, y1 = line.bbox
            w = x1 - x0
            if crosses_gutter(line.bbox) or w > page_width * 0.60:
                spanning_lines.append(line)
            else:
                assigned_col = 0
                min_dist = float("inf")
                center_x = (x0 + x1) / 2.0
                for c_idx, (cx0, cx1) in enumerate(columns.column_bounds):
                    if x0 >= cx0 - 10 and x1 <= cx1 + 10:
                        assigned_col = c_idx
                        break
                    col_center = (cx0 + cx1) / 2.0
                    dist = abs(center_x - col_center)
                    if dist < min_dist:
                        min_dist = dist
                        assigned_col = c_idx
                col_lines[assigned_col].append(line)

        # Determine vertical extent of column content
        all_col_lines = [l for c in col_lines for l in c]
        if all_col_lines:
            col_min_y = min(l.bbox[1] for l in all_col_lines)
            col_max_y = max(l.bbox[3] for l in all_col_lines)
        else:
            col_min_y = 0.0
            col_max_y = page_height

        top_spanning = [l for l in spanning_lines if l.bbox[1] < col_min_y]
        bot_spanning = [l for l in spanning_lines if l.bbox[1] > col_max_y]
        mid_spanning = [l for l in spanning_lines if l not in top_spanning and l not in bot_spanning]

        # Top full-width spanning headers (Title, abstract)
        if top_spanning:
            top_paras = group_lines_into_paragraphs(top_spanning, body_font_size, page_width, page_height)
            for p in top_paras:
                flow_elements.append(
                    PageFlowElement(
                        element_type=p.element_type,
                        y_pos=p.y_pos,
                        paragraph=p,
                        column_index=None,
                    )
                )

        # Columns
        for c in range(columns.num_columns):
            col_lines[c].sort(key=lambda l: l.bbox[1])
            c_paras = group_lines_into_paragraphs(col_lines[c], body_font_size, page_width, page_height)
            for p_idx, p in enumerate(c_paras):
                flow_elements.append(
                    PageFlowElement(
                        element_type=p.element_type,
                        y_pos=p.y_pos + ((c + 1) * 1000.0),
                        paragraph=p,
                        column_index=c,
                        is_column_break=(c > 0 and p_idx == 0),
                    )
                )

        # Mid spanning lines (if any)
        if mid_spanning:
            mid_paras = group_lines_into_paragraphs(mid_spanning, body_font_size, page_width, page_height)
            for p in mid_paras:
                flow_elements.append(
                    PageFlowElement(
                        element_type=p.element_type,
                        y_pos=p.y_pos + 5000.0,
                        paragraph=p,
                        column_index=None,
                    )
                )

        # Bottom full-width spanning footers (Notes, acknowledgments)
        if bot_spanning:
            bot_paras = group_lines_into_paragraphs(bot_spanning, body_font_size, page_width, page_height)
            for p in bot_paras:
                flow_elements.append(
                    PageFlowElement(
                        element_type=p.element_type,
                        y_pos=p.y_pos + 10000.0,
                        paragraph=p,
                        column_index=None,
                    )
                )

    # Add tables at their vertical positions
    for t_idx, t_bbox in enumerate(table_bboxes):
        flow_elements.append(
            PageFlowElement(
                element_type=ElementType.TABLE,
                y_pos=t_bbox[1],
                table_index=t_idx,
            )
        )

    # Add images at their vertical positions
    for i_idx, i_bbox in enumerate(image_bboxes):
        flow_elements.append(
            PageFlowElement(
                element_type=ElementType.IMAGE,
                y_pos=i_bbox[1],
                image_index=i_idx,
            )
        )

    # Add mathematical formulas at their vertical positions
    for f_idx, f_bbox in enumerate(formula_bboxes or []):
        flow_elements.append(
            PageFlowElement(
                element_type=ElementType.FORMULA,
                y_pos=f_bbox[1],
                formula_index=f_idx,
            )
        )

    # Add callouts / shaded containers / code blocks at their vertical positions
    for c_idx, c_bbox in enumerate(callout_bboxes or []):
        flow_elements.append(
            PageFlowElement(
                element_type=ElementType.CALLOUT,
                y_pos=c_bbox[1],
                callout_index=c_idx,
            )
        )

    # Sort all elements by reading order y_pos
    flow_elements.sort(key=lambda e: e.y_pos)
    return flow_elements
