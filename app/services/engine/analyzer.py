"""PDF page layout, structure, and geometric analysis module.

Analyzes text distribution, column layout, gutters, tables, images, and font hierarchy.
"""

import logging
import re
from dataclasses import dataclass, field
from typing import Dict, List, Optional, Tuple
from bs4 import BeautifulSoup
import pymupdf

logger = logging.getLogger(__name__)


@dataclass
class ColumnLayout:
    """Detected column boundaries on a page."""
    num_columns: int
    column_bounds: List[Tuple[float, float]]  # [(x_min, x_max), ...]
    gutter_bounds: List[Tuple[float, float]]  # [(x_min, x_max), ...]


@dataclass
class TableCellData:
    """Cell-level metadata for high-fidelity Word reconstruction."""
    text: str
    row: int
    col: int
    rowspan: int = 1
    colspan: int = 1
    is_header: bool = False
    alignment: Optional[str] = None
    bbox: Optional[Tuple[float, float, float, float]] = None


@dataclass
class TableRegion:
    """Detected table coordinates and cell structure."""
    bbox: Tuple[float, float, float, float]
    row_count: int
    col_count: int
    cells: List[List[str]]
    col_widths: List[float]
    cell_grid: Optional[List[List[TableCellData]]] = None
    has_header: bool = True
    visible_borders: bool = True
    confidence: float = 1.0


@dataclass
class ImageRegion:
    """Detected image coordinates."""
    xref: int
    bbox: Tuple[float, float, float, float]
    width: float
    height: float


@dataclass
class PageStructure:
    """Complete structural analysis of a single PDF page."""
    page_number: int
    width: float
    height: float
    margin_left: float
    margin_right: float
    margin_top: float
    margin_bottom: float
    column_layout: ColumnLayout
    tables: List[TableRegion] = field(default_factory=list)
    images: List[ImageRegion] = field(default_factory=list)
    body_font_size: float = 11.0


def analyze_page_columns(
    page: pymupdf.Page,
    min_gutter_pt: float = 15.0,
    text_dict: Optional[Dict] = None,
) -> ColumnLayout:
    """Detect multi-column layout by analyzing horizontal text distribution and gutters.
    
    Identifies if content is split into 2 or more vertical columns by finding
    vertical gutters (white-space channels) where no text spans exist.
    """
    page_width = page.rect.width
    text_page = text_dict if text_dict is not None else page.get_text("dict")
    
    # Collect horizontal spans [x0, x1] of body lines (excluding full-page titles/headers)
    line_spans = []
    for block in text_page.get("blocks", []):
        if block.get("type") == 0:  # text block
            for line in block.get("lines", []):
                bbox = line.get("bbox")
                if bbox:
                    w = bbox[2] - bbox[0]
                    # Exclude lines spanning more than 75% of page width (titles, headers)
                    if w < page_width * 0.70:
                        line_spans.append((bbox[0], bbox[2]))

    if len(line_spans) < 6:
        # Not enough lines to reliably establish multiple columns
        return ColumnLayout(num_columns=1, column_bounds=[(0, page_width)], gutter_bounds=[])

    # Sample horizontal positions along page width
    bin_size = 5.0
    num_bins = int(page_width / bin_size) + 1
    density = [0] * num_bins

    for x0, x1 in line_spans:
        start_bin = max(0, int(x0 / bin_size))
        end_bin = min(num_bins - 1, int(x1 / bin_size))
        for b in range(start_bin, end_bin + 1):
            density[b] += 1

    # Find regions with zero or very low density between margins (gutters)
    # Typically gutters occur between 25% and 75% of page width
    margin_start_bin = int(num_bins * 0.15)
    margin_end_bin = int(num_bins * 0.85)

    potential_gutters = []
    in_gutter = False
    g_start = 0

    threshold = max(2, int(max(density) * 0.05)) if density else 1
    for b in range(margin_start_bin, margin_end_bin):
        if density[b] <= threshold:
            if not in_gutter:
                in_gutter = True
                g_start = b
        else:
            if in_gutter:
                in_gutter = False
                g_width = (b - g_start) * bin_size
                if g_width >= min_gutter_pt:
                    potential_gutters.append((g_start * bin_size, b * bin_size))

    if in_gutter:
        g_width = (margin_end_bin - g_start) * bin_size
        if g_width >= min_gutter_pt:
            potential_gutters.append((g_start * bin_size, margin_end_bin * bin_size))

    if not potential_gutters:
        return ColumnLayout(num_columns=1, column_bounds=[(0, page_width)], gutter_bounds=[])

    # Build column bounds separated by gutters
    col_bounds = []
    prev_x = 0.0
    for gx0, gx1 in potential_gutters:
        col_bounds.append((prev_x, gx0))
        prev_x = gx1
    col_bounds.append((prev_x, page_width))

    # Verify each column has reasonable width
    valid_cols = [c for c in col_bounds if (c[1] - c[0]) > 80.0]
    if len(valid_cols) < 2:
        return ColumnLayout(num_columns=1, column_bounds=[(0, page_width)], gutter_bounds=[])

    # Count how many lines actually fall into each candidate column
    # In a real multi-column document, EVERY valid column must contain a meaningful portion of lines
    # (e.g. at least 3 lines AND at least 15% of all lines).
    # Single-column slides with blank right sides have 0 lines on the right and must NOT be split!
    total_lines = len(line_spans)
    min_required_lines = max(3, int(total_lines * 0.15))
    active_columns = []
    for cx0, cx1 in valid_cols:
        count = sum(1 for lx0, lx1 in line_spans if (cx0 - 15.0) <= ((lx0 + lx1) / 2.0) <= (cx1 + 15.0))
        if count >= min_required_lines:
            active_columns.append((cx0, cx1))

    if len(active_columns) >= 2:
        return ColumnLayout(
            num_columns=len(active_columns),
            column_bounds=active_columns,
            gutter_bounds=potential_gutters,
        )

    return ColumnLayout(num_columns=1, column_bounds=[(0, page_width)], gutter_bounds=[])


def _table_has_visible_borders(
    drawings: List[Dict],
    bbox: Tuple[float, float, float, float],
) -> bool:
    """Return True if at least 2 vector border/gridline segments intersect the table bbox."""
    tx0, ty0, tx1, ty1 = bbox
    hits = 0
    for d in drawings:
        r = d.get("rect")
        if not r:
            continue
        if not (r.x1 < tx0 - 4.0 or r.x0 > tx1 + 4.0 or r.y1 < ty0 - 4.0 or r.y0 > ty1 + 4.0):
            if d.get("color") is not None or d.get("fill") is not None:
                hits += 1
                if hits >= 2:
                    return True
    return False


def analyze_page_tables(page: pymupdf.Page) -> List[TableRegion]:
    """Find and analyze all tables on a page with PyMuPDF find_tables and refine mode."""
    table_regions = []
    try:
        try:
            drawings = page.get_drawings() or []
        except Exception:
            drawings = []
        try:
            tabs = page.find_tables(refine=True)
        except Exception:
            tabs = page.find_tables()

        for tab in tabs:
            bbox = tab.bbox
            has_vis_borders = _table_has_visible_borders(drawings, bbox)
            total_w = max(10.0, bbox[2] - bbox[0])
            html_str = tab.to_html() if hasattr(tab, "to_html") else None

            parsed_successfully = False
            if html_str:
                try:
                    soup = BeautifulSoup(html_str, "html.parser")
                    table_el = soup.find("table")
                    if table_el:
                        tr_elements = table_el.find_all("tr")
                        if tr_elements:
                            grid: Dict[Tuple[int, int], TableCellData] = {}
                            has_header = False

                            for r_idx, tr in enumerate(tr_elements):
                                c_idx = 0
                                for cell in tr.find_all(["td", "th"]):
                                    while (r_idx, c_idx) in grid:
                                        c_idx += 1

                                    colspan = int(cell.get("colspan", 1))
                                    rowspan = int(cell.get("rowspan", 1))
                                    is_th = (cell.name == "th")
                                    if is_th:
                                        has_header = True

                                    for br in cell.find_all("br"):
                                        br.replace_with("\n")

                                    raw_text = cell.get_text().strip()

                                    cell_data = TableCellData(
                                        text=raw_text,
                                        row=r_idx,
                                        col=c_idx,
                                        rowspan=rowspan,
                                        colspan=colspan,
                                        is_header=is_th,
                                    )

                                    for dr in range(rowspan):
                                        for dc in range(colspan):
                                            grid[(r_idx + dr, c_idx + dc)] = cell_data

                                    c_idx += colspan

                            num_rows = len(tr_elements)
                            num_cols = max((c + 1 for (r, c) in grid.keys()), default=0)

                            # Eliminate phantom empty columns (width 0 or purely whitespace with no spans)
                            empty_cols = []
                            for c in range(num_cols):
                                col_has_content = False
                                for r in range(num_rows):
                                    cd = grid.get((r, c))
                                    if cd:
                                        if cd.text.strip():
                                            col_has_content = True
                                            break
                                        if cd.colspan > 1 or cd.rowspan > 1:
                                            col_has_content = True
                                            break
                                if not col_has_content:
                                    empty_cols.append(c)

                            if empty_cols and len(empty_cols) < num_cols:
                                col_map = {}
                                new_c = 0
                                for c in range(num_cols):
                                    if c in empty_cols:
                                        continue
                                    col_map[c] = new_c
                                    new_c += 1

                                new_grid = {}
                                seen_cells = set()
                                for (r, c), cd in list(grid.items()):
                                    if id(cd) in seen_cells:
                                        continue
                                    seen_cells.add(id(cd))
                                    if cd.col in col_map:
                                        new_start = col_map[cd.col]
                                        spanned_rem = sum(
                                            1 for sc in range(cd.col, cd.col + cd.colspan) if sc in col_map
                                        )
                                        cd.col = new_start
                                        cd.colspan = max(1, spanned_rem)
                                        for dr in range(cd.rowspan):
                                            for dc in range(cd.colspan):
                                                new_grid[(cd.row + dr, cd.col + dc)] = cd

                                grid = new_grid
                                num_cols = new_c

                            cells_2d = []
                            cell_grid_2d = []
                            for r in range(num_rows):
                                row_str = []
                                row_cells = []
                                for c in range(num_cols):
                                    cd = grid.get((r, c))
                                    if cd:
                                        if cd.row == r and cd.col == c:
                                            row_str.append(cd.text)
                                        else:
                                            row_str.append("")
                                        row_cells.append(cd)
                                    else:
                                        dummy = TableCellData(text="", row=r, col=c)
                                        row_str.append("")
                                        row_cells.append(dummy)
                                cells_2d.append(row_str)
                                cell_grid_2d.append(row_cells)

                            # Calculate column widths from cell boxes if available
                            raw_col_widths = []
                            if hasattr(tab, "rows") and tab.rows:
                                col_max_w = [0.0] * tab.col_count
                                for row_obj in tab.rows:
                                    for c_idx, c_box in enumerate(row_obj.cells):
                                        if c_box and len(c_box) == 4 and c_idx < tab.col_count:
                                            cw = max(0.0, float(c_box[2]) - float(c_box[0]))
                                            if cw > col_max_w[c_idx]:
                                                col_max_w[c_idx] = cw
                                if empty_cols and len(empty_cols) < tab.col_count:
                                    raw_col_widths = [col_max_w[i] for i in range(tab.col_count) if i not in empty_cols]
                                else:
                                    raw_col_widths = col_max_w

                            sum_w = sum(raw_col_widths)
                            if sum_w > 0 and len(raw_col_widths) == num_cols:
                                col_widths = [round((w / sum_w) * total_w, 2) for w in raw_col_widths]
                            else:
                                col_w = total_w / max(1, num_cols)
                                col_widths = [round(col_w, 2)] * num_cols

                            table_regions.append(
                                TableRegion(
                                    bbox=bbox,
                                    row_count=num_rows,
                                    col_count=num_cols,
                                    cells=cells_2d,
                                    col_widths=col_widths,
                                    cell_grid=cell_grid_2d,
                                    has_header=has_header or (num_rows > 1),
                                    visible_borders=has_vis_borders,
                                )
                            )
                            parsed_successfully = True
                except Exception as parse_exc:
                    logger.debug("HTML table parsing fallback on page %d: %s", page.number, parse_exc)

            if not parsed_successfully:
                raw_cells = tab.extract()
                if not raw_cells or tab.row_count == 0 or tab.col_count == 0:
                    continue

                cleaned_cells = []
                col_has_content = [False] * tab.col_count
                for row in raw_cells:
                    for c_idx, cell_str in enumerate(row):
                        if cell_str and cell_str.strip():
                            col_has_content[c_idx] = True

                keep_cols = [idx for idx, has in enumerate(col_has_content) if has]
                if len(keep_cols) > 0 and len(keep_cols) < tab.col_count:
                    for row in raw_cells:
                        cleaned_cells.append([row[i] if row[i] is not None else "" for i in keep_cols])
                    num_cols = len(keep_cols)
                else:
                    for row in raw_cells:
                        cleaned_cells.append([c if c is not None else "" for c in row])
                    num_cols = tab.col_count

                raw_col_widths = []
                if hasattr(tab, "cells") and tab.cells and tab.col_count > 0:
                    col_max_w = [0.0] * tab.col_count
                    for cell_idx, c_box in enumerate(tab.cells):
                        if c_box and len(c_box) == 4:
                            c_col = cell_idx % tab.col_count
                            cw = max(0.0, float(c_box[2]) - float(c_box[0]))
                            if cw > col_max_w[c_col]:
                                col_max_w[c_col] = cw
                    raw_col_widths = [col_max_w[i] for i in keep_cols] if (len(keep_cols) > 0 and len(keep_cols) < tab.col_count) else col_max_w

                sum_w = sum(raw_col_widths)
                if sum_w > 0 and len(raw_col_widths) == num_cols:
                    col_widths = [round((w / sum_w) * total_w, 2) for w in raw_col_widths]
                else:
                    col_w = total_w / max(1, num_cols)
                    col_widths = [round(col_w, 2)] * num_cols

                fallback_grid = []
                for r_idx, r_cells in enumerate(cleaned_cells):
                    row_cells = []
                    for c_idx, c_text in enumerate(r_cells):
                        row_cells.append(
                            TableCellData(
                                text=c_text,
                                row=r_idx,
                                col=c_idx,
                                rowspan=1,
                                colspan=1,
                                is_header=(r_idx == 0),
                            )
                        )
                    fallback_grid.append(row_cells)

                table_regions.append(
                    TableRegion(
                        bbox=bbox,
                        row_count=len(cleaned_cells),
                        col_count=num_cols,
                        cells=cleaned_cells,
                        col_widths=col_widths,
                        cell_grid=fallback_grid,
                        has_header=True,
                        visible_borders=has_vis_borders,
                    )
                )
    except Exception as exc:
        logger.debug("Table detection error on page %d: %s", page.number, exc)

    return table_regions


def _spans_overlap_boxes(bbox: Tuple[float, float, float, float], boxes: List[Tuple[float, float, float, float]], tol: float = 2.0) -> bool:
    for b in boxes:
        if not (bbox[2] < b[0] - tol or bbox[0] > b[2] + tol or bbox[3] < b[1] - tol or bbox[1] > b[3] + tol):
            return True
    return False


def detect_borderless_tables(
    page: pymupdf.Page,
    existing_table_bboxes: List[Tuple[float, float, float, float]],
    column_layout: ColumnLayout,
    text_dict: Optional[Dict] = None,
    min_gap_pt: float = 12.0,
    min_rows: int = 3,
) -> List[TableRegion]:
    """Detect genuine borderless (whitespace-delimited) tables via spatial X/Y span clustering.

    Uses strict anti-false-positive guards so multi-column prose paragraphs and bullet lists
    are never mistakenly converted into tables.
    """
    td = text_dict if text_dict is not None else page.get_text("dict")
    raw_spans: List[Tuple[Tuple[float, float, float, float], str]] = []

    for b in td.get("blocks", []):
        if b.get("type") != 0:
            continue
        for l in b.get("lines", []):
            lbbox = tuple(l.get("bbox", (0, 0, 0, 0)))
            if _spans_overlap_boxes(lbbox, existing_table_bboxes):
                continue
            for s in l.get("spans", []):
                txt = s.get("text", "").strip()
                if not txt:
                    continue
                sbbox = tuple(s.get("bbox", (0, 0, 0, 0)))
                if (sbbox[2] - sbbox[0]) <= 0 or (sbbox[3] - sbbox[1]) <= 0:
                    continue
                raw_spans.append((sbbox, txt))

    if len(raw_spans) < min_rows * 2:
        return []

    # 1. Group spans into visual rows by vertical midpoint proximity (<= 5.0 pt)
    raw_spans.sort(key=lambda item: ((item[0][1] + item[0][3]) / 2.0, item[0][0]))
    visual_rows: List[List[Tuple[Tuple[float, float, float, float], str]]] = []
    for sp in raw_spans:
        yc = (sp[0][1] + sp[0][3]) / 2.0
        if visual_rows:
            prev_yc = sum((p[0][1] + p[0][3]) / 2.0 for p in visual_rows[-1]) / len(visual_rows[-1])
            if abs(yc - prev_yc) <= 5.0:
                visual_rows[-1].append(sp)
                continue
        visual_rows.append([sp])

    # 2. Split each visual row into horizontal cell segments separated by >= min_gap_pt
    row_segments: List[Dict] = []
    for r_spans in visual_rows:
        r_spans.sort(key=lambda item: item[0][0])
        cells: List[Tuple[Tuple[float, float, float, float], str]] = []
        cur_box = list(r_spans[0][0])
        cur_txt = [r_spans[0][1]]
        for s_box, s_txt in r_spans[1:]:
            gap = s_box[0] - cur_box[2]
            if gap >= min_gap_pt:
                cells.append(((cur_box[0], cur_box[1], cur_box[2], cur_box[3]), " ".join(cur_txt)))
                cur_box = list(s_box)
                cur_txt = [s_txt]
            else:
                cur_box[0] = min(cur_box[0], s_box[0])
                cur_box[1] = min(cur_box[1], s_box[1])
                cur_box[2] = max(cur_box[2], s_box[2])
                cur_box[3] = max(cur_box[3], s_box[3])
                cur_txt.append(s_txt)
        cells.append(((cur_box[0], cur_box[1], cur_box[2], cur_box[3]), " ".join(cur_txt)))

        ry0 = min(c[0][1] for c in cells)
        ry1 = max(c[0][3] for c in cells)
        row_segments.append({"y0": ry0, "y1": ry1, "cells": cells})

    # 3. Cluster contiguous multi-cell rows into candidate borderless table blocks
    candidates: List[List[Dict]] = []
    cur_group: List[Dict] = []

    for rseg in row_segments:
        if len(rseg["cells"]) >= 2:
            if cur_group:
                y_gap = rseg["y0"] - cur_group[-1]["y1"]
                if y_gap <= 32.0:
                    cur_group.append(rseg)
                else:
                    if len(cur_group) >= min_rows:
                        candidates.append(cur_group)
                    cur_group = [rseg]
            else:
                cur_group = [rseg]
        else:
            # Allow a single wrapped continuation row if closely attached (< 6pt) to a column
            if cur_group and len(rseg["cells"]) == 1:
                y_gap = rseg["y0"] - cur_group[-1]["y1"]
                cell_txt = rseg["cells"][0][1]
                if 0 <= y_gap <= 6.0 and len(cell_txt) <= 45:
                    # Attach continuation text to the closest horizontal cell of the last row
                    cx0 = rseg["cells"][0][0][0]
                    best_idx = min(
                        range(len(cur_group[-1]["cells"])),
                        key=lambda idx: abs(cur_group[-1]["cells"][idx][0][0] - cx0),
                    )
                    if abs(cur_group[-1]["cells"][best_idx][0][0] - cx0) <= 18.0:
                        old_box, old_txt = cur_group[-1]["cells"][best_idx]
                        new_box = (
                            min(old_box[0], rseg["cells"][0][0][0]),
                            min(old_box[1], rseg["cells"][0][0][1]),
                            max(old_box[2], rseg["cells"][0][0][2]),
                            max(old_box[3], rseg["cells"][0][0][3]),
                        )
                        cur_group[-1]["cells"][best_idx] = (new_box, old_txt + " " + cell_txt)
                        cur_group[-1]["y1"] = max(cur_group[-1]["y1"], rseg["y1"])
                        continue
            if len(cur_group) >= min_rows:
                candidates.append(cur_group)
            cur_group = []

    if len(cur_group) >= min_rows:
        candidates.append(cur_group)

    borderless_tables: List[TableRegion] = []
    for grp in candidates:
        # 4. Infer horizontal column bands from all cell intervals
        all_intervals = sorted((c[0][0], c[0][2]) for row in grp for c in row["cells"])
        col_bands: List[Tuple[float, float]] = []
        for x0, x1 in all_intervals:
            placed = False
            for idx, (bx0, bx1) in enumerate(col_bands):
                # Merge if intervals overlap or start positions are closely aligned
                if not (x1 < bx0 - 4.0 or x0 > bx1 + 4.0) or abs(x0 - bx0) <= 10.0:
                    col_bands[idx] = (min(bx0, x0), max(bx1, x1))
                    placed = True
                    break
            if not placed:
                col_bands.append((x0, x1))

        # Merge any overlapping bands iteratively
        col_bands.sort(key=lambda b: b[0])
        merged_bands: List[Tuple[float, float]] = []
        for bx0, bx1 in col_bands:
            if merged_bands and bx0 <= merged_bands[-1][1] + 4.0:
                merged_bands[-1] = (merged_bands[-1][0], max(merged_bands[-1][1], bx1))
            else:
                merged_bands.append((bx0, bx1))

        num_cols = len(merged_bands)
        if num_cols < 2 or num_cols > 10:
            continue

        # Anti-false-positive check 1: Multi-signal prose & multi-column list rejection
        all_cell_texts = [c[1] for row in grp for c in row["cells"]]
        avg_words = sum(len(t.split()) for t in all_cell_texts) / max(1, len(all_cell_texts))
        if avg_words > 10.0:
            continue

        # Check numeric/unit cell presence (genuine tables often have numeric, unit, or short code values)
        numeric_cells = sum(
            1 for t in all_cell_texts
            if any(ch.isdigit() for ch in t) and len(t.split()) <= 4
        )
        numeric_ratio = numeric_cells / max(1, len(all_cell_texts))

        # Check prose stopword density
        _PROSE_STOPWORDS = {
            "the", "and", "that", "with", "from", "into", "which", "across",
            "when", "while", "this", "these", "those", "are", "was", "were",
            "have", "has", "been", "being", "their", "they", "such", "also",
        }
        all_tokens = [w.lower().strip(".,;:()") for t in all_cell_texts for w in t.split()]
        stopword_ratio = sum(1 for w in all_tokens if w in _PROSE_STOPWORDS) / max(1, len(all_tokens))

        # Reject if multi-column page layout matches bands and text behaves like prose
        if column_layout.num_columns >= 2 and num_cols <= column_layout.num_columns:
            if avg_words > 4.0 and numeric_ratio < 0.15:
                continue
            if stopword_ratio >= 0.20 and avg_words > 3.5:
                continue

        if stopword_ratio >= 0.25 and avg_words > 4.5 and numeric_ratio == 0.0:
            continue

        # Anti-false-positive check 2: Verify cell alignment consistency & reject lists/headings
        # Ensure each column band receives at least 2 rows and most rows map into distinct columns
        col_hits = [0] * num_cols
        cells_2d: List[List[str]] = []
        cell_grid: List[List[TableCellData]] = []
        total_cells_placed = 0
        total_cells_seen = 0

        for r_idx, row in enumerate(grp):
            row_vals = [""] * num_cols
            for c_box, c_txt in row["cells"]:
                total_cells_seen += 1
                c_mid = (c_box[0] + c_box[2]) / 2.0
                best_c = None
                for b_idx, (bx0, bx1) in enumerate(merged_bands):
                    if (bx0 - 6.0) <= c_mid <= (bx1 + 6.0) or (bx0 - 6.0) <= c_box[0] <= (bx1 + 6.0):
                        best_c = b_idx
                        break
                if best_c is not None:
                    row_vals[best_c] = (row_vals[best_c] + " " + c_txt).strip()
                    col_hits[best_c] += 1
                    total_cells_placed += 1
            cells_2d.append(row_vals)
            cell_grid.append([
                TableCellData(
                    text=val,
                    row=r_idx,
                    col=c_idx,
                    is_header=(r_idx == 0),
                )
                for c_idx, val in enumerate(row_vals)
            ])

        active_cols = sum(1 for h in col_hits if h >= 2)
        if active_cols < 2:
            continue
        alignment_ratio = total_cells_placed / max(1, total_cells_seen)
        if alignment_ratio < 0.75:
            continue

        # Reject if the "table" is merely bullet/list markers in column 0 + prose in column 1,
        # OR a multi-column bullet list, OR mid-sentence wrapping prose across consecutive rows
        def _is_bullet_or_list_marker(val: str) -> bool:
            v = val.strip()
            if not v:
                return False
            if len(v) <= 2 and (
                v in (
                    "•", "-", "*", "o", "v", "«", "—", "·",
                    "\u00b7", "\u2022", "\u2023", "\u25cf", "\u25cb", "\u25a0",
                    "\u25aa", "\u25e6", "\u25b8", "\u2219", "\u2713", "\u2714",
                    "\uf0b7", "\uf0a7", "\uf0d8",
                )
                or (0xE000 <= ord(v[0]) <= 0xF8FF)
            ):
                return True
            if re.match(r"^(?:\d+|[a-zA-Z])[\.\)]$", v):
                return True
            return False

        col0_vals = [r[0].strip() for r in cells_2d if r[0].strip()]
        if col0_vals and sum(1 for v in col0_vals if _is_bullet_or_list_marker(v)) >= max(2, int(len(col0_vals) * 0.75)):
            continue

        list_like_cells = sum(
            1 for r in cells_2d for v in r
            if v.strip().startswith(("• ", "- ", "* ", "\uf0b7 ", "\u2022 "))
        )
        if list_like_cells >= len(cells_2d):
            continue

        wrap_transitions = 0
        possible_transitions = 0
        for c_i in range(num_cols):
            for r_i in range(len(cells_2d) - 1):
                cur_v = cells_2d[r_i][c_i].strip()
                nxt_v = cells_2d[r_i + 1][c_i].strip()
                if cur_v and nxt_v:
                    possible_transitions += 1
                    if (
                        not cur_v.endswith((".", "!", "?", ":", ";"))
                        and cur_v[-1].isalpha()
                        and nxt_v[0].islower()
                    ):
                        wrap_transitions += 1
        if possible_transitions >= 2 and (wrap_transitions / possible_transitions) >= 0.30 and numeric_ratio < 0.20:
            continue

        tx0 = min(b[0] for b in merged_bands)
        tx1 = max(b[1] for b in merged_bands)
        ty0 = grp[0]["y0"]
        ty1 = grp[-1]["y1"]
        total_w = max(20.0, tx1 - tx0)
        raw_widths = [max(20.0, b[1] - b[0]) for b in merged_bands]
        w_sum = sum(raw_widths)
        col_widths = [round((w / w_sum) * total_w, 2) for w in raw_widths]

        borderless_tables.append(
            TableRegion(
                bbox=(tx0, ty0, tx1, ty1),
                row_count=len(cells_2d),
                col_count=num_cols,
                cells=cells_2d,
                col_widths=col_widths,
                cell_grid=cell_grid,
                has_header=True,
                visible_borders=False,
                confidence=round(min(0.95, alignment_ratio), 3),
            )
        )

    return borderless_tables


def analyze_page_images(page: pymupdf.Page) -> List[ImageRegion]:
    """Find and measure all raster images on a page with their exact coordinates."""
    image_regions = []
    try:
        for img in page.get_images():
            xref = img[0]
            rects = page.get_image_rects(xref)
            for r in rects:
                if r.width >= 10 and r.height >= 10:
                    image_regions.append(
                        ImageRegion(
                            xref=xref,
                            bbox=(r.x0, r.y0, r.x1, r.y1),
                            width=r.width,
                            height=r.height,
                        )
                    )
    except Exception as exc:
        logger.debug("Image detection error on page %d: %s", page.number, exc)

    return image_regions


def analyze_page(
    page: pymupdf.Page,
    text_dict: Optional[Dict] = None,
) -> PageStructure:
    """Analyze page geometry, margins, columns, bordered/borderless tables, and images."""
    rect = page.rect
    width, height = rect.width, rect.height
    td = text_dict if text_dict is not None else page.get_text("dict")

    # Analyze columns
    columns = analyze_page_columns(page, text_dict=td)

    # Analyze bordered tables via PyMuPDF
    tables = analyze_page_tables(page)

    # Analyze borderless whitespace-delimited tables
    bordered_bboxes = [t.bbox for t in tables]
    borderless = detect_borderless_tables(page, bordered_bboxes, columns, text_dict=td)
    tables.extend(borderless)
    tables.sort(key=lambda t: t.bbox[1])

    # Analyze images
    images = analyze_page_images(page)

    # Calculate body font size mode
    font_sizes: Dict[float, int] = {}
    for block in td.get("blocks", []):
        if block.get("type") == 0:
            for line in block.get("lines", []):
                for span in line.get("spans", []):
                    sz = round(span.get("size", 11.0), 1)
                    txt = span.get("text", "").strip()
                    if len(txt) > 2:
                        font_sizes[sz] = font_sizes.get(sz, 0) + len(txt)

    body_size = 11.0
    if font_sizes:
        body_size = max(font_sizes.items(), key=lambda item: item[1])[0]

    return PageStructure(
        page_number=page.number + 1,
        width=width,
        height=height,
        margin_left=54.0,  # 0.75 in default
        margin_right=54.0,
        margin_top=54.0,
        margin_bottom=54.0,
        column_layout=columns,
        tables=tables,
        images=images,
        body_font_size=body_size,
    )
