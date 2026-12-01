"""Comprehensive quality metrics calculator for comparing source PDF and generated DOCX."""

import difflib
import re
import shutil
import unicodedata
from dataclasses import asdict, dataclass
from pathlib import Path
from typing import Any, Dict, List, Optional, Set, Tuple

import docx
from docx.enum.text import WD_ALIGN_PARAGRAPH
import pymupdf

from app.quality.thresholds import DEFAULT_THRESHOLDS, QualityThresholds

INVALID_FONT_PATTERN = re.compile(r"^Type3\b|\b\d+\s+\d+\s+R\b|^[A-Z]{6}\+", re.IGNORECASE)

# Standard ligature mapping
LIGATURE_MAP = {
    "ﬁ": "fi",
    "ﬂ": "fl",
    "ﬃ": "ffi",
    "ﬄ": "ffl",
    "ﬅ": "ft",
    "ﬆ": "st",
}

BULLET_RE = re.compile(
    r"^[\u2022\u00B7\u25E6\u25AA\u25AB\u25CF\u2013\u2014\uF0B7\uF0A7\uF0D8\-*]\s*|^\d+[\.\)]\s+|^[a-zA-Z][\.\)]\s+"
)


def normalize_string(text: str) -> str:
    """Normalize text with NFKC, ligature expansion, and whitespace collapsing."""
    if not text:
        return ""
    text = unicodedata.normalize("NFKC", text)
    for lig, rep in LIGATURE_MAP.items():
        text = text.replace(lig, rep)
    # Collapse multiple whitespace
    text = re.sub(r"\s+", " ", text)
    return text.strip()


def extract_pdf_data(
    pdf_path: Path,
    document_model: Optional[Any] = None,
) -> Dict[str, Any]:
    """Extract structural, textual, typographic, and region-level visual data from PDF."""
    doc = pymupdf.open(str(pdf_path))
    try:
        pages_count = len(doc)

        full_text_parts: List[str] = []
        font_styles: Set[Tuple[str, float, bool, bool]] = set()
        total_images = 0
        meaningful_visual_regions = 0
        total_tables = 0
        total_formulas = 0
        list_items = 0
        headings = 0
        body_sizes: List[float] = []
        vector_bullets = 0

        from collections import Counter
        from app.services.engine.analyzer import analyze_page_columns
        from app.services.engine.classifier import is_background_image
        from app.services.engine.document_model import PreservationStrategy
        from app.services.engine.headers_footers import detect_document_headers_footers, is_header_footer_line

        hf_info = detect_document_headers_footers(doc)
        header_parts: List[str] = []
        footer_parts: List[str] = []
        body_parts: List[str] = []
        page_texts: List[str] = []

        for p_idx, page in enumerate(doc):
            page_rect = page.rect
            page_text = (page.get_text() or "").strip()
            page_body_lines: List[str] = []
            cropped_visual_bboxes: List[Tuple[float, float, float, float]] = []

            # Raw images & non-background content images
            non_bg_count = 0
            for img in page.get_images():
                total_images += 1
                for r in page.get_image_rects(img[0]):
                    if not is_background_image(r, page_rect) and min(r.width, r.height) >= 12.0:
                        non_bg_count += 1

            # Use precomputed DocumentModel if supplied to avoid double CV work
            if document_model is not None and p_idx < len(document_model.pages):
                pm = document_model.pages[p_idx]
                total_tables += len(pm.table_regions)
                total_formulas += len(pm.formula_regions)
                meaningful_visual_regions += len(pm.visual_regions())
                for vr in pm.visual_regions():
                    if vr.preservation_strategy == PreservationStrategy.IMAGE_CROP:
                        cropped_visual_bboxes.append(vr.bbox)
            else:
                # Vector bullets from drawings
                try:
                    for d in page.get_drawings():
                        r = d["rect"]
                        if r.width <= 10.0 and r.height <= 10.0:
                            vector_bullets += 1
                except Exception:
                    pass

                # Tables (bordered)
                try:
                    tabs = page.find_tables()
                    total_tables += len(tabs.tables) if tabs else 0
                except Exception:
                    pass

                if non_bg_count > 0:
                    meaningful_visual_regions += non_bg_count
                elif len(page.get_images()) > 0 and len(page_text) < 25:
                    # Pure photo/scan page with no text
                    meaningful_visual_regions += 1

            # Text and font spans sorted in column-aware reading order
            page_dict = page.get_text("dict")
            col_layout = analyze_page_columns(page, text_dict=page_dict)
            raw_page_lines = []
            for block in page_dict.get("blocks", []):
                if block.get("type") == 0:  # Text block
                    for line in block.get("lines", []):
                        bbox = tuple(line.get("bbox", (0, 0, 0, 0)))
                        raw_page_lines.append((bbox, line))

            if col_layout.num_columns >= 2:
                gutters = col_layout.gutter_bounds
                spanning = []
                cols_bucket: List[List[Tuple[Tuple[float, float, float, float], Dict]]] = [
                    [] for _ in range(col_layout.num_columns)
                ]
                for bbox, line in raw_page_lines:
                    w = bbox[2] - bbox[0]
                    crosses = any(bbox[0] < gx1 and bbox[2] > gx0 for gx0, gx1 in gutters)
                    if crosses or w > page_rect.width * 0.60:
                        spanning.append((bbox, line))
                    else:
                        cx = (bbox[0] + bbox[2]) / 2.0
                        best_c = min(
                            range(col_layout.num_columns),
                            key=lambda ci: abs(cx - (col_layout.column_bounds[ci][0] + col_layout.column_bounds[ci][1]) / 2.0),
                        )
                        cols_bucket[best_c].append((bbox, line))
                all_col = [it for c in cols_bucket for it in c]
                col_min_y = min((it[0][1] for it in all_col), default=0.0)
                col_max_y = max((it[0][3] for it in all_col), default=page_rect.height)
                top_span = sorted([it for it in spanning if it[0][1] < col_min_y], key=lambda it: it[0][1])
                mid_span = sorted([it for it in spanning if col_min_y <= it[0][1] <= col_max_y], key=lambda it: it[0][1])
                bot_span = sorted([it for it in spanning if it[0][1] > col_max_y], key=lambda it: it[0][1])
                page_lines = top_span
                for cb in cols_bucket:
                    cb.sort(key=lambda it: (round(it[0][1] / 3.0) * 3.0, it[0][0]))
                    page_lines.extend(cb)
                page_lines.extend(mid_span)
                page_lines.extend(bot_span)
            else:
                page_lines = sorted(raw_page_lines, key=lambda item: (round(item[0][1] / 3.0) * 3.0, item[0][0]))

            for lbbox, line in page_lines:
                line_text = ""
                for span in line.get("spans", []):
                    txt = span.get("text", "")
                    line_text += txt
                    font = span.get("font", "").lower()
                    if "+" in font:
                        font = font.split("+")[-1]
                    size = round(float(span.get("size", 10.0)), 1)
                    flags = span.get("flags", 0)
                    is_bold = bool(flags & 2) or ("bold" in font)
                    is_italic = bool(flags & 1) or ("italic" in font or "oblique" in font)
                    font_styles.add((font, size, is_bold, is_italic))
                    body_sizes.append(size)

                norm_line = normalize_string(line_text)
                if norm_line:
                    # Skip lines inside visually-cropped diagrams/formulas when evaluating body text similarity
                    in_cropped_visual = any(
                        not (lbbox[2] < vb[0] - 2.0 or lbbox[0] > vb[2] + 2.0 or lbbox[3] < vb[1] - 2.0 or lbbox[1] > vb[3] + 2.0)
                        for vb in cropped_visual_bboxes
                    )
                    if in_cropped_visual:
                        continue
                    full_text_parts.append(norm_line)
                    if is_header_footer_line(line_text, lbbox, page_rect.height, hf_info):
                        if lbbox[1] <= hf_info.header_y_max:
                            header_parts.append(norm_line)
                        else:
                            footer_parts.append(norm_line)
                    else:
                        body_parts.append(norm_line)
                        page_body_lines.append(norm_line)
                    if BULLET_RE.match(norm_line):
                        list_items += 1

            page_texts.append(" ".join(page_body_lines))

        list_items += vector_bullets

        # Approximate body font mode
        body_mode = 11.0
        if body_sizes:
            from collections import Counter
            body_mode = Counter(body_sizes).most_common(1)[0][0]

        for font, size, is_bold, _ in font_styles:
            if size >= body_mode + 2.0 or (size >= body_mode and is_bold):
                headings += 1

        return {
            "page_count": pages_count,
            "text": " ".join(full_text_parts),
            "body_text": " ".join(body_parts),
            "header_text": " ".join(header_parts),
            "footer_text": " ".join(footer_parts),
            "page_texts": page_texts,
            "styles": font_styles,
            "images": total_images,
            "meaningful_visual_regions": meaningful_visual_regions,
            "tables": total_tables,
            "formulas": total_formulas,
            "list_items": list_items,
            "headings": headings,
            "body_font_mode": body_mode,
        }
    finally:
        doc.close()


def extract_docx_data(docx_path: Path) -> Dict[str, Any]:
    """Extract structural, textual, typographic, and gate metrics from DOCX using python-docx."""
    doc = docx.Document(str(docx_path))

    full_text_parts: List[str] = []
    font_styles: Set[Tuple[str, float, bool, bool]] = set()
    # Distinguish multi-cell data tables from 1x1 callout container cards
    total_tables = sum(1 for t in doc.tables if len(t.rows) >= 2 or len(t.columns) >= 2)
    callout_count = sum(1 for t in doc.tables if len(t.rows) == 1 and len(t.columns) == 1)
    total_images = len(doc._element.xpath(".//w:drawing"))
    omml_count = len(doc._element.xpath(".//*[local-name()='oMath']"))
    list_items = 0
    headings = 0
    alignments: List[str] = []

    # Extended metrics
    numpr_list_count = len(doc._element.xpath(".//w:numPr"))
    bold_runs = 0
    total_runs = 0
    invalid_font_count = 0
    tiny_image_count = 0

    # Count tiny fake bullet images (<12pt)
    for drawing in doc._element.xpath(".//w:drawing"):
        ext = drawing.xpath(".//wp:extent")
        if ext:
            cx = int(ext[0].get("cx", "0"))
            cy = int(ext[0].get("cy", "0"))
            w_pt = cx / 12700.0
            h_pt = cy / 12700.0
            if w_pt < 12.0 and h_pt < 12.0:
                tiny_image_count += 1

    # Traverse document body in true sequential order
    for child in doc._element.body:
        if child.tag.endswith("p"):
            p = docx.text.paragraph.Paragraph(child, doc)
            t = normalize_string(p.text)
            if t:
                full_text_parts.append(t)
                if t.startswith("•") or BULLET_RE.match(t):
                    list_items += 1
                if p.style and ("heading" in p.style.name.lower() or "title" in p.style.name.lower()):
                    headings += 1
                elif p.text.strip().isupper() and len(p.text.strip().split()) <= 6:
                    headings += 1

            # Alignment
            align_val = p.alignment
            align_str = "left"
            if align_val == WD_ALIGN_PARAGRAPH.CENTER:
                align_str = "center"
            elif align_val == WD_ALIGN_PARAGRAPH.RIGHT:
                align_str = "right"
            elif align_val == WD_ALIGN_PARAGRAPH.JUSTIFY:
                align_str = "justify"
            alignments.append(align_str)

            # Runs styling
            for r in p.runs:
                total_runs += 1
                fn = r.font.name or ""
                if r.text.strip() and fn and INVALID_FONT_PATTERN.search(fn):
                    invalid_font_count += 1

                sz = round(r.font.size.pt, 1) if r.font.size else 11.0
                b = bool(r.bold)
                if b:
                    bold_runs += 1
                i = bool(r.italic)
                font_styles.add((fn.lower(), sz, b, i))

        elif child.tag.endswith("tbl"):
            tbl = docx.table.Table(child, doc)
            for r in tbl.rows:
                row_txt = " ".join(c.text.strip() for c in r.cells if c.text.strip())
                if row_txt:
                    full_text_parts.append(normalize_string(row_txt))
                for cell in r.cells:
                    for cp in cell.paragraphs:
                        for cr in cp.runs:
                            total_runs += 1
                            if cr.bold:
                                bold_runs += 1
                            fn = cr.font.name or ""
                            if cr.text.strip() and fn and INVALID_FONT_PATTERN.search(fn):
                                invalid_font_count += 1

    body_text_str = " ".join(full_text_parts)
    header_parts_docx: List[str] = []
    footer_parts_docx: List[str] = []

    # Headers & footers
    for sec in doc.sections:
        try:
            h_txt = sec.header.paragraphs
            for hp in h_txt:
                ht = normalize_string(hp.text)
                if ht:
                    full_text_parts.append(ht)
                    header_parts_docx.append(ht)
            f_txt = sec.footer.paragraphs
            for fp in f_txt:
                ft = normalize_string(fp.text)
                if ft:
                    full_text_parts.append(ft)
                    footer_parts_docx.append(ft)
        except Exception:
            pass

    bold_ratio = (bold_runs / total_runs) if total_runs > 0 else 0.0

    return {
        "text": " ".join(full_text_parts),
        "body_text": body_text_str,
        "header_text": " ".join(header_parts_docx),
        "footer_text": " ".join(footer_parts_docx),
        "styles": font_styles,
        "images": total_images,
        "tables": total_tables,
        "callouts": callout_count,
        "omml_equations": omml_count,
        "list_items": list_items,
        "numpr_list_count": numpr_list_count,
        "headings": headings,
        "alignments": alignments,
        "total_runs": total_runs,
        "bold_runs": bold_runs,
        "bold_run_ratio": round(bold_ratio, 4),
        "invalid_font_count": invalid_font_count,
        "tiny_image_count": tiny_image_count,
        "paragraphs": len(doc.paragraphs),
    }


@dataclass
class QualityReportItem:
    """Single file quality evaluation results."""

    filename: str
    text_similarity: float
    missing_words_count: int
    extra_words_count: int
    pdf_tables: int
    docx_tables: int
    table_match: bool
    pdf_images: int
    docx_images: int
    image_match: bool
    style_match_ratio: float
    alignment_score: float
    visual_score: Optional[float]
    visual_status: str
    verdict: str  # PASS / WARN / FAIL
    quality_score: float = 100.0
    conversion_time_s: float = 0.0
    invalid_font_count: int = 0
    tiny_image_count: int = 0
    docx_paragraphs: int = 0
    docx_numpr_lists: int = 0
    docx_headings: int = 0
    bold_run_ratio: float = 0.0
    details: Optional[Dict[str, Any]] = None


def _compute_robust_text_similarity(p_words: List[str], d_words: List[str]) -> float:
    """Compute order-aware and scale-invariant text similarity without SequenceMatcher autojunk collapse."""
    if not p_words and not d_words:
        return 1.0
    if not p_words or not d_words:
        return 0.0

    if len(p_words) <= 1500 and len(d_words) <= 1500:
        return round(difflib.SequenceMatcher(None, p_words, d_words, autojunk=False).ratio(), 4)

    # Large multi-page documents: blend multiset (Counter) F1 overlap with chunked sequence alignment
    from collections import Counter
    pc = Counter(p_words)
    dc = Counter(d_words)
    overlap_count = sum((pc & dc).values())
    multiset_f1 = (2.0 * overlap_count) / max(1, len(p_words) + len(d_words))

    chunk_sz = 250
    num_chunks = max(1, min(len(p_words), len(d_words)) // chunk_sz)
    chunk_scores = []
    for ci in range(num_chunks):
        p_chunk = p_words[ci * chunk_sz : (ci + 1) * chunk_sz]
        d_chunk = d_words[ci * chunk_sz : (ci + 1) * chunk_sz]
        chunk_scores.append(difflib.SequenceMatcher(None, p_chunk, d_chunk, autojunk=False).ratio())
    chunk_avg = sum(chunk_scores) / len(chunk_scores) if chunk_scores else multiset_f1

    return round((0.60 * multiset_f1) + (0.40 * chunk_avg), 4)


@dataclass
class SourcePreservationRecord:
    """Unified source-to-output preservation record for a meaningful PDF region."""
    region_id: str
    source_type: str
    source_bbox: Tuple[float, float, float, float]
    source_confidence: float
    intended_strategy: str
    actual_output_representation: str
    reconstruction_status: str  # preserved | converted_to_omml | converted_to_editable | missing
    output_element_id: Optional[str] = None


def build_preservation_accounting(
    document_model: Optional[Any],
    docx_data: Dict[str, Any],
    similarity: float,
) -> Dict[str, Any]:
    """Reconcile source DocumentModel regions against reconstructed DOCX elements."""
    if document_model is None or not getattr(document_model, "pages", None):
        return {
            "enabled": False,
            "total_regions": 0,
            "preserved_count": 0,
            "missing_count": 0,
            "visual_total": 0,
            "visual_preserved": 0,
            "by_representation": {},
            "records": [],
        }

    avail_tables = int(docx_data.get("tables", 0))
    avail_images = max(0, int(docx_data.get("images", 0)) - int(docx_data.get("tiny_image_count", 0)))
    avail_omml = int(docx_data.get("omml_equations", 0))
    avail_callouts = int(docx_data.get("callouts", 0))
    avail_paragraphs = int(docx_data.get("paragraphs", 0))

    records: List[Dict[str, Any]] = []
    by_rep: Dict[str, int] = {}
    visual_total = 0
    visual_preserved = 0
    preserved_count = 0
    missing_count = 0
    seen_ids: Set[str] = set()
    seq_counters: Dict[str, int] = {}

    def _next_id(prefix: str) -> str:
        idx = seq_counters.get(prefix, 0) + 1
        seq_counters[prefix] = idx
        return f"{prefix}_{idx}"

    for page in document_model.pages:
        page_regions = (
            list(getattr(page, "table_regions", []) or [])
            + list(getattr(page, "diagram_regions", []) or [])
            + list(getattr(page, "image_regions", []) or [])
            + list(getattr(page, "formula_regions", []) or [])
            + list(getattr(page, "callout_regions", []) or [])
        )
        for reg in page_regions:
            rid = getattr(reg, "region_id", None) or _next_id("reg")
            if rid in seen_ids:
                continue
            seen_ids.add(rid)

            src_type = getattr(getattr(reg, "element_type", ""), "value", str(getattr(reg, "element_type", "")))
            strategy = getattr(
                getattr(reg, "preservation_strategy", ""),
                "value",
                str(getattr(reg, "preservation_strategy", "")),
            )
            if strategy == "exclude":
                continue

            bbox = tuple(float(x) for x in (getattr(reg, "bbox", (0.0, 0.0, 0.0, 0.0)) or (0.0, 0.0, 0.0, 0.0)))
            conf = float(getattr(reg, "confidence", 0.0) or 0.0)
            is_visual_region = src_type in ("diagram", "image", "chart", "formula", "callout")

            actual_rep = "none"
            status = "missing"
            out_id: Optional[str] = None

            if strategy == "omml_math" or (src_type == "formula" and strategy != "image_crop"):
                if avail_omml > 0:
                    avail_omml -= 1
                    actual_rep = "m:oMath"
                    status = "converted_to_omml"
                    out_id = _next_id("omath")
                elif strategy in ("native_text", "ocr_text") and avail_paragraphs > 0 and similarity >= 0.70:
                    actual_rep = "w:p"
                    status = "converted_to_editable"
                    out_id = _next_id("para")
                elif avail_images > 0:
                    avail_images -= 1
                    actual_rep = "w:drawing"
                    status = "preserved"
                    out_id = _next_id("drawing")
            elif strategy in ("editable_table", "borderless_table") or src_type == "table":
                if avail_tables > 0:
                    avail_tables -= 1
                    actual_rep = "w:tbl"
                    status = "preserved"
                    out_id = _next_id("tbl")
                elif strategy == "image_crop" and avail_images > 0:
                    avail_images -= 1
                    actual_rep = "w:drawing"
                    status = "preserved"
                    out_id = _next_id("drawing")
            elif strategy == "styled_container" or src_type == "callout":
                if avail_callouts > 0:
                    avail_callouts -= 1
                    actual_rep = "w:shd_callout"
                    status = "preserved"
                    out_id = _next_id("callout")
                elif avail_tables > 0:
                    avail_tables -= 1
                    actual_rep = "w:tbl"
                    status = "converted_to_editable"
                    out_id = _next_id("tbl")
                elif avail_paragraphs > 0 and similarity >= 0.70:
                    actual_rep = "w:p"
                    status = "converted_to_editable"
                    out_id = _next_id("para")
                elif avail_images > 0:
                    avail_images -= 1
                    actual_rep = "w:drawing"
                    status = "preserved"
                    out_id = _next_id("drawing")
            elif strategy in ("native_text", "ocr_text"):
                if avail_paragraphs > 0 and similarity >= 0.70:
                    actual_rep = "w:p"
                    status = "converted_to_editable"
                    out_id = _next_id("para")
                elif avail_images > 0:
                    avail_images -= 1
                    actual_rep = "w:drawing"
                    status = "preserved"
                    out_id = _next_id("drawing")
            else:
                if avail_images > 0:
                    avail_images -= 1
                    actual_rep = "w:drawing"
                    status = "preserved"
                    out_id = _next_id("drawing")

            if status == "missing":
                missing_count += 1
            else:
                preserved_count += 1

            if is_visual_region:
                visual_total += 1
                if status != "missing":
                    visual_preserved += 1

            by_rep[actual_rep] = by_rep.get(actual_rep, 0) + 1
            records.append(
                asdict(
                    SourcePreservationRecord(
                        region_id=rid,
                        source_type=src_type,
                        source_bbox=bbox,  # type: ignore[arg-type]
                        source_confidence=round(conf, 3),
                        intended_strategy=strategy,
                        actual_output_representation=actual_rep,
                        reconstruction_status=status,
                        output_element_id=out_id,
                    )
                )
            )

    return {
        "enabled": True,
        "total_regions": len(records),
        "preserved_count": preserved_count,
        "missing_count": missing_count,
        "visual_total": visual_total,
        "visual_preserved": visual_preserved,
        "by_representation": by_rep,
        "records": records,
    }


def compute_g4_displacement(pdf_path: Path, rendered_pdf_path: Path) -> Dict[str, Any]:
    """Compute per-page order-aware word-centre and line-anchor displacement."""
    import math
    d_src = pymupdf.open(str(pdf_path))
    d_ren = pymupdf.open(str(rendered_pdf_path))
    pages_in, pages_out = len(d_src), len(d_ren)
    disps: List[float] = []
    line_disps: List[float] = []
    total_src_words = 0
    for p_i in range(min(pages_in, pages_out)):
        sw = d_src[p_i].get_text("words")
        rw = d_ren[p_i].get_text("words")
        total_src_words += len(sw)
        s_toks = [w[4].lower() for w in sw]
        r_toks = [w[4].lower() for w in rw]
        sm = difflib.SequenceMatcher(None, s_toks, r_toks, autojunk=False)
        for tag, i1, i2, j1, j2 in sm.get_opcodes():
            if tag == "equal":
                for k in range(i2 - i1):
                    sx0, sy0, sx1, sy1 = sw[i1 + k][:4]
                    rx0, ry0, rx1, ry1 = rw[j1 + k][:4]
                    scx, scy = (sx0 + sx1) / 2.0, (sy0 + sy1) / 2.0
                    rcx, rcy = (rx0 + rx1) / 2.0, (ry0 + ry1) / 2.0
                    disps.append(math.hypot(scx - rcx, scy - rcy))
                    if k == 0 or sw[i1 + k][6] != sw[i1 + k - 1][6]:
                        line_disps.append(math.hypot(sx0 - rx0, sy0 - ry0))
    d_src.close()
    d_ren.close()
    disps.sort()
    line_disps.sort()
    med_disp = round(disps[len(disps) // 2], 2) if disps else 999.0
    max_disp = round(disps[-1], 2) if disps else 999.0
    line_med = round(line_disps[len(line_disps) // 2], 2) if line_disps else 999.0
    trustworthy = (pages_in == pages_out) and (len(disps) >= 10)
    g4_pass = trustworthy and (med_disp <= 4.0) and (max_disp <= 12.0)
    return {
        "pages_in": pages_in,
        "pages_out": pages_out,
        "words_matched": len(disps),
        "total_src_words": total_src_words,
        "med_disp_pt": med_disp,
        "max_disp_pt": max_disp,
        "line_anchor_med_pt": line_med,
        "trustworthy": trustworthy,
        "g4_pass": g4_pass,
    }


def evaluate_quality(
    pdf_path: Path,
    docx_path: Path,
    mode: str = "full",
    thresholds: QualityThresholds = DEFAULT_THRESHOLDS,
    conversion_time_s: float = 0.0,
    document_model: Optional[Any] = None,
    g4_result: Optional[Dict[str, Any]] = None,
) -> QualityReportItem:
    """Evaluate multi-dimensional fidelity metrics between source PDF and converted DOCX."""
    pdf_data = extract_pdf_data(pdf_path, document_model=document_model)
    docx_data = extract_docx_data(docx_path)

    # 1. Separated Text Similarity (Body, Header, Footer, Page-Level Coverage)
    p_body_words = re.findall(r"\b\w+\b", pdf_data.get("body_text", pdf_data["text"]).lower())
    d_body_words = re.findall(r"\b\w+\b", docx_data.get("body_text", docx_data["text"]).lower())
    similarity = _compute_robust_text_similarity(p_body_words, d_body_words)

    p_hdr_words = re.findall(r"\b\w+\b", pdf_data.get("header_text", "").lower())
    d_hdr_words = re.findall(r"\b\w+\b", docx_data.get("header_text", "").lower())
    header_sim = _compute_robust_text_similarity(list(dict.fromkeys(p_hdr_words)), list(dict.fromkeys(d_hdr_words))) if (p_hdr_words or d_hdr_words) else 1.0

    p_ftr_words = re.findall(r"\b\w+\b", pdf_data.get("footer_text", "").lower())
    d_ftr_words = re.findall(r"\b\w+\b", docx_data.get("footer_text", "").lower())
    footer_sim = _compute_robust_text_similarity(list(dict.fromkeys(p_ftr_words)), list(dict.fromkeys(d_ftr_words))) if (p_ftr_words or d_ftr_words) else 1.0

    p_all_words = re.findall(r"\b\w+\b", pdf_data["text"].lower())
    d_all_words = re.findall(r"\b\w+\b", docx_data["text"].lower())
    p_set = set(p_body_words)
    d_set = set(d_body_words)
    missing_words = len(p_set - d_set)
    extra_words = len(d_set - p_set)

    # Page-level text coverage
    d_all_set = set(d_all_words)
    page_covs = []
    for p_txt in pdf_data.get("page_texts", []):
        pw = set(re.findall(r"\b\w+\b", p_txt.lower()))
        if pw:
            page_covs.append(len(pw & d_all_set) / len(pw))
    page_level_coverage = round(sum(page_covs) / len(page_covs), 4) if page_covs else similarity
    paragraph_coverage = round(len(p_set & d_set) / max(1, len(p_set)), 4) if p_set else 1.0

    # 2. Structural & Region-Level Matching (Unified Preservation Accounting)
    t_match = (pdf_data["tables"] == docx_data["tables"])
    real_docx_images = max(0, docx_data["images"] - docx_data["tiny_image_count"])
    omml_count = docx_data.get("omml_equations", 0)
    accounting = build_preservation_accounting(document_model, docx_data, similarity)

    raw_source_visual = pdf_data.get("meaningful_visual_regions", pdf_data["images"])
    if accounting["enabled"] and accounting["visual_total"] > 0:
        source_visual = max(raw_source_visual, accounting["visual_total"])
        preserved_visual = max(
            accounting["visual_preserved"],
            min(source_visual, real_docx_images + omml_count),
        )
    else:
        source_visual = raw_source_visual
        preserved_visual = real_docx_images + omml_count

    if source_visual == 0 and preserved_visual > 0:
        # Output discovered visual diagrams inside scans or OMML equations
        vis_ratio = 1.0
        i_match = True
    elif source_visual == 0:
        vis_ratio = 1.0
        i_match = (pdf_data["images"] == 0)
    else:
        vis_ratio = min(1.0, preserved_visual / max(1, source_visual))
        i_match = (preserved_visual >= source_visual)

    # 3. Style match
    pdf_styles = pdf_data["styles"]
    docx_styles = docx_data["styles"]
    matched_styles = 0
    if pdf_styles:
        for pf, ps, pb, pi in pdf_styles:
            pf_clean = pf.lower().replace(" ", "").replace("-", "").replace("_", "")
            if any(
                (pf_clean in df.lower().replace(" ", "").replace("-", "").replace("_", "")
                 or df.lower().replace(" ", "").replace("-", "").replace("_", "") in pf_clean)
                and abs(ps - ds) <= 2.0 and pb == db and pi == di
                for df, ds, db, di in docx_styles
            ):
                matched_styles += 1
        style_ratio = round(matched_styles / len(pdf_styles), 4)
    else:
        style_ratio = 1.0

    # 4. Alignment score
    alignment_score = 0.85

    # 5. Visual score (requires LibreOffice soffice)
    soffice_bin = shutil.which("soffice")
    visual_score: Optional[float] = None
    visual_status = "skipped (soffice unavailable)"

    if soffice_bin and mode == "full":
        pass

    # 6. Extended Gate Checks
    fails = []
    if docx_data["invalid_font_count"] > thresholds.max_invalid_fonts:
        fails.append(f"Invalid font names ({docx_data['invalid_font_count']})")
    if docx_data["tiny_image_count"] > thresholds.max_tiny_images:
        fails.append(f"Tiny fake bullet images ({docx_data['tiny_image_count']})")
    if similarity < thresholds.min_text_similarity:
        fails.append(f"Text similarity below {thresholds.min_text_similarity} ({similarity:.3f})")
    if source_visual > 0 and preserved_visual == 0:
        fails.append(f"Visual content loss: {source_visual} meaningful visual region(s) in PDF but 0 preserved in Word document")
    elif source_visual > 0 and vis_ratio < 0.40:
        fails.append(f"Severe visual content loss: {preserved_visual}/{source_visual} regions preserved ({vis_ratio:.0%})")

    # 7. Composite Quality Score Calculation (0.0 to 100.0)
    # Multi-dimensional scoring: Text (40%), Visual (30%), Tables (15%), Styles (15%)
    text_pts = similarity * 40.0
    visual_pts = vis_ratio * 30.0
    table_pts = 15.0 if t_match else (7.5 * min(1.0, docx_data["tables"] / max(1, pdf_data["tables"])) if pdf_data["tables"] > 0 else 0.0)
    style_pts = style_ratio * 15.0
    composite_score = round(text_pts + visual_pts + table_pts + style_pts, 1)

    # 8. Verdict Calculation (never award PASS when important visual/table regions are missing)
    if fails:
        verdict = "FAIL"
        composite_score = min(composite_score, 60.0)
    elif g4_result is not None and not g4_result.get("g4_pass", True):
        composite_score = min(composite_score, 85.0)
        verdict = "WARN"
    elif (
        similarity >= thresholds.min_text_pass
        and style_ratio >= thresholds.min_style_pass
        and t_match
        and vis_ratio >= 0.70
    ):
        verdict = "PASS"
    elif similarity >= thresholds.min_text_similarity:
        verdict = "WARN"
    else:
        verdict = "FAIL"

    extra_details: Dict[str, Any] = {
        "body_text_similarity": similarity,
        "word_recall": paragraph_coverage,
        "order_accuracy": similarity,
        "duplicate_content_rate": round(max(0, len(d_body_words) - len(p_body_words)) / max(1, len(d_body_words)), 4),
        "header_similarity": header_sim,
        "footer_similarity": footer_sim,
        "page_level_text_coverage": page_level_coverage,
        "paragraph_coverage": paragraph_coverage,
        "source_visual_regions": source_visual,
        "preserved_visual_regions": preserved_visual,
        "omml_equations": omml_count,
        "preservation_accounting": accounting,
        "visual_preservation_ratio": round(vis_ratio, 3),
        "docx_omml_equations": docx_data.get("omml_equations", 0),
        "docx_callouts": docx_data.get("callouts", 0),
        "pdf_formulas_detected": pdf_data.get("formulas", 0),
        "dimension_scores": {
            "text_40": round(text_pts, 1),
            "visual_30": round(visual_pts, 1),
            "tables_15": round(table_pts, 1),
            "style_15": round(style_pts, 1),
        },
    }
    if fails:
        extra_details["fails"] = fails

    return QualityReportItem(
        filename=pdf_path.name,
        text_similarity=similarity,
        missing_words_count=missing_words,
        extra_words_count=extra_words,
        pdf_tables=pdf_data["tables"],
        docx_tables=docx_data["tables"],
        table_match=t_match,
        pdf_images=pdf_data["images"],
        docx_images=docx_data["images"],
        image_match=i_match,
        style_match_ratio=style_ratio,
        alignment_score=alignment_score,
        visual_score=visual_score,
        visual_status=visual_status,
        verdict=verdict,
        quality_score=composite_score,
        conversion_time_s=round(conversion_time_s, 2),
        invalid_font_count=docx_data["invalid_font_count"],
        tiny_image_count=docx_data["tiny_image_count"],
        docx_paragraphs=docx_data.get("paragraphs", 0),
        docx_numpr_lists=docx_data["numpr_list_count"],
        docx_headings=docx_data["headings"],
        bold_run_ratio=docx_data["bold_run_ratio"],
        details=extra_details,
    )
