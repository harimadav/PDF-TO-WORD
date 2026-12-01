"""Running header and footer detection, normalization, and native Word section integration."""

from collections import Counter
from dataclasses import dataclass, field
import logging
import re
from typing import List, Optional, Set, Tuple
import docx
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT
from docx.shared import Pt, RGBColor
import pymupdf

logger = logging.getLogger(__name__)

# Pattern for identifying page numbers in headers/footers
PAGE_NUM_REGEX = re.compile(
    r"^(page\s+\d+(\s+of\s+\d+)?|\d+\s*/\s*\d+|[-–—]\s*\d+\s*[-–—]|\(?\d+\)?)$",
    re.IGNORECASE,
)

# Suffix pattern to strip varying chapter/section numbers from recurring headers
CHAPTER_SUFFIX_REGEX = re.compile(
    r"\s*[-–—:]?\s*(Chapter|Section|Part|Module|Unit)?\s*[IVXLCDM\d]+\s*$",
    re.IGNORECASE,
)


@dataclass
class DocumentHeaderFooterInfo:
    """Document-wide running header and footer metadata."""
    header_text: Optional[str] = None
    footer_text: Optional[str] = None
    header_y_max: float = 65.0
    footer_y_min_offset: float = 65.0
    excluded_texts: Set[str] = field(default_factory=set)
    has_headers: bool = False
    has_footers: bool = False


def detect_document_headers_footers(
    doc: pymupdf.Document,
    max_sample_pages: int = 10,
) -> DocumentHeaderFooterInfo:
    """Detect repeating running headers, footers, and page numbers across document pages."""
    total_pages = len(doc)
    if total_pages < 1:
        return DocumentHeaderFooterInfo()

    if total_pages == 1:
        page = doc[0]
        page_h = page.rect.height
        text_dict = page.get_text("dict")
        top_lines: List[Tuple[str, Tuple[float, float, float, float], float]] = []
        bot_lines: List[Tuple[str, Tuple[float, float, float, float], float]] = []
        for b in text_dict.get("blocks", []):
            if b.get("type") == 0:
                for l in b.get("lines", []):
                    spans = l.get("spans", [])
                    txt = "".join(s.get("text", "") for s in spans).strip()
                    if not txt:
                        continue
                    max_sz = max((float(s.get("size", 11.0)) for s in spans), default=11.0)
                    y0, y1 = l["bbox"][1], l["bbox"][3]
                    if y0 <= 60.0:
                        top_lines.append((txt, tuple(l["bbox"]), max_sz))
                    elif y1 >= page_h - 60.0:
                        bot_lines.append((txt, tuple(l["bbox"]), max_sz))

        def _is_single_page_hf(txt: str, max_sz: float, is_repeated_on_page: bool) -> bool:
            if max_sz >= 14.0 and not is_repeated_on_page:
                return False
            if is_repeated_on_page:
                return True
            if PAGE_NUM_REGEX.match(txt):
                return True
            if "|" in txt and max_sz <= 11.5:
                return True
            return False

        top_set = {t for t, _, _ in top_lines}
        bot_set = {t for t, _, _ in bot_lines}
        both_set = top_set & bot_set

        sp_headers = [t for t, _, sz in top_lines if _is_single_page_hf(t, sz, t in both_set)]
        sp_footers = [t for t, _, sz in bot_lines if _is_single_page_hf(t, sz, t in both_set)]
        excluded_sp = {t.lower() for t in sp_headers + sp_footers}

        return DocumentHeaderFooterInfo(
            header_text=" | ".join(dict.fromkeys(sp_headers)) if sp_headers else None,
            footer_text=" | ".join(dict.fromkeys(sp_footers)) if sp_footers else None,
            header_y_max=60.0,
            footer_y_min_offset=60.0,
            excluded_texts=excluded_sp,
            has_headers=bool(sp_headers),
            has_footers=bool(sp_footers),
        )

    sample_count = min(max_sample_pages, total_pages)
    top_candidates: List[Tuple[int, str, Tuple[float, float, float, float]]] = []
    bot_candidates: List[Tuple[int, str, Tuple[float, float, float, float]]] = []

    for p_idx in range(sample_count):
        page = doc[p_idx]
        page_h = page.rect.height
        text_dict = page.get_text("dict")
        for b in text_dict.get("blocks", []):
            if b.get("type") == 0:
                for l in b.get("lines", []):
                    txt = "".join(s.get("text", "") for s in l.get("spans", [])).strip()
                    if not txt:
                        continue
                    y0, y1 = l["bbox"][1], l["bbox"][3]
                    if y0 <= 65.0:
                        top_candidates.append((p_idx, txt, tuple(l["bbox"])))
                    elif y1 >= page_h - 65.0:
                        bot_candidates.append((p_idx, txt, tuple(l["bbox"])))

    # 1. Analyze repeating top lines (Running Headers)
    top_counts = Counter(item[1] for item in top_candidates)
    top_normalized_counts = Counter(CHAPTER_SUFFIX_REGEX.sub("", item[1]).strip() for item in top_candidates)

    rep_headers = [txt for txt, count in top_counts.items() if count >= 2]
    header_title: Optional[str] = None

    if rep_headers:
        # Prefer the most frequent exact matching header
        header_title = max(rep_headers, key=lambda t: top_counts[t])
    else:
        # Check normalized recurring prefixes (e.g. "Volume Corpus - Chapter 1")
        for norm_t, count in top_normalized_counts.items():
            if count >= 2 and len(norm_t) >= 5:
                header_title = norm_t
                break

    # 2. Analyze repeating bottom lines (Running Footers & Page Numbers)
    bot_counts = Counter(item[1] for item in bot_candidates)
    rep_footers = [txt for txt, count in bot_counts.items() if count >= 2 and not PAGE_NUM_REGEX.match(txt)]
    footer_title: Optional[str] = max(rep_footers, key=lambda t: bot_counts[t]) if rep_footers else None

    # Collect page numbers to exclude from body text
    page_num_texts = [item[1] for item in bot_candidates if PAGE_NUM_REGEX.match(item[1])]
    top_page_nums = [item[1] for item in top_candidates if PAGE_NUM_REGEX.match(item[1])]

    # All header/footer strings that should not be emitted as loose body text lines
    excluded: Set[str] = set()
    if header_title:
        excluded.add(header_title.lower())
        for item in top_candidates:
            if item[1].lower().startswith(header_title.lower()) or CHAPTER_SUFFIX_REGEX.sub("", item[1]).strip().lower() == header_title.lower():
                excluded.add(item[1].lower())
    for txt in rep_headers:
        excluded.add(txt.lower())

    if footer_title:
        excluded.add(footer_title.lower())
    for txt in rep_footers:
        excluded.add(txt.lower())

    for pn in page_num_texts + top_page_nums:
        excluded.add(pn.lower())

    return DocumentHeaderFooterInfo(
        header_text=header_title,
        footer_text=footer_title,
        header_y_max=65.0,
        footer_y_min_offset=65.0,
        excluded_texts=excluded,
        has_headers=bool(header_title),
        has_footers=bool(footer_title or page_num_texts),
    )


def apply_document_headers_footers(
    docx_doc: docx.Document,
    hf_info: DocumentHeaderFooterInfo,
) -> None:
    """Apply detected running header and footer text to the initial Word document section."""
    if not docx_doc.sections:
        return

    sec = docx_doc.sections[0]

    if hf_info.header_text:
        try:
            hp = sec.header.paragraphs[0]
            hp.text = hf_info.header_text
            hp.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
            if hp.runs:
                hrun = hp.runs[0]
                hrun.font.name = "Calibri"
                hrun.font.size = Pt(8.5)
                hrun.font.color.rgb = RGBColor(128, 128, 128)
        except Exception as exc:
            logger.debug("Failed to set Word document header: %s", exc)

    if hf_info.footer_text:
        try:
            fp = sec.footer.paragraphs[0]
            fp.text = hf_info.footer_text
            fp.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
            if fp.runs:
                frun = fp.runs[0]
                frun.font.name = "Calibri"
                frun.font.size = Pt(8.5)
                frun.font.color.rgb = RGBColor(128, 128, 128)
        except Exception as exc:
            logger.debug("Failed to set Word document footer: %s", exc)


def is_header_footer_line(
    line_text: str,
    bbox: Tuple[float, float, float, float],
    page_height: float,
    hf_info: DocumentHeaderFooterInfo,
) -> bool:
    """Determine whether a given text line is a running header, footer, or page number."""
    if not hf_info.has_headers and not hf_info.has_footers:
        return False

    clean = line_text.strip()
    if not clean:
        return False

    clean_lower = clean.lower()
    y0, y1 = bbox[1], bbox[3]

    # 1. Matches confirmed excluded texts at top or bottom margin
    if clean_lower in hf_info.excluded_texts:
        if y0 <= hf_info.header_y_max or y1 >= page_height - hf_info.footer_y_min_offset:
            return True

    # 2. Check for standalone page number pattern near the top or bottom margin
    if (y0 <= 55.0 or y1 >= page_height - 55.0) and PAGE_NUM_REGEX.match(clean):
        return True

    # 3. Check for prefix match with recurring header
    if hf_info.header_text and y0 <= hf_info.header_y_max:
        if clean_lower.startswith(hf_info.header_text.lower()):
            return True
        if CHAPTER_SUFFIX_REGEX.sub("", clean).strip().lower() == hf_info.header_text.lower():
            return True

    return False
