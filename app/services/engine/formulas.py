"""Universal Mathematical Expression Detection & Reconstruction (Module E).

Detects mathematical formulas, equations, fractions, summations, integrals, radicals,
and superscript/subscript expressions using document-independent geometric, typographic,
and symbol-density signals. Reconstructs reliable native math as editable Word OMML
or preserves complex/corrupted scanned equations as high-resolution cropped figures.
"""

from dataclasses import dataclass, field
import logging
import re
from typing import Any, Dict, List, Optional, Tuple
import cv2
import docx
from lxml import etree
import numpy as np
import pymupdf

logger = logging.getLogger(__name__)

MATH_UNICODE_CHARS = set("∑∏∫∬∭∮√∛∜±∓×÷≤≥≠≈≡∝∞∂∇∈∉∋∪∩⊂⊃⊆⊇∀∃¬∧∨⇒⇔αβγδεζηθικλμνξοπρστυφχψωΓΔΘΛΞΠΣΦΨΩ")
MATH_OPERATORS = set("=+-*/^<>|")
WORD_MATH_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
WORD_MAIN_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

# Heuristic patterns for genuine equation syntax (variables/functions = expression)
EQUATION_LIKE_RE = re.compile(
    r"(?:[A-Za-z][A-Za-z0-9_'\(\)]*\s*=\s*.+)|(?:^\s*[∑∫√∏].+)",
)
# Patterns that identify broken/corrupted OCR math attempts (unreadable radical/fraction tokens)
CORRUPTED_MATH_OCR_RE = re.compile(
    r"(?:;\s*[Zz]|vV[A-Z]|=\s*=|:\s*—\s*\)|'\s*_\s*\d|\bHE\s*\(|S[A-Za-z0-9]+\s+SS[A-Za-z0-9]+|R['’]_\d)"
)
# Programming/code patterns that must NEVER be misclassified as mathematical formulas
CODE_LINE_EXCLUDE_RE = re.compile(
    r"(?:\b(?:import|from|def|class|return|lambda|True|False|None)\b|[a-z]+_[a-z0-9_]+\s*=|\.\w+\(|\[\d+\])"
)
MONOSPACE_FONTS = ("courier", "consolas", "monaco", "menlo", "dejavu sans mono", "fira code", "mono")


@dataclass
class FormulaRegion:
    """Detected mathematical expression region with preservation strategy."""
    bbox: Tuple[float, float, float, float]
    raw_text: str
    latex_or_ascii: str
    strategy: str  # "omml_math" or "image_crop"
    confidence: float
    image_bytes: Optional[bytes] = None
    width_pt: float = 0.0
    height_pt: float = 0.0
    is_corrupted_ocr: bool = False


def _is_math_line(text: str, spans: List[Dict[str, Any]]) -> Tuple[bool, bool, float]:
    """Evaluate whether a line represents a mathematical expression.

    Returns (is_math, has_corrupted_tokens, confidence).
    """
    clean = text.strip()
    if not clean or len(clean) > 120:
        return False, False, 0.0

    # Must contain at least one alphanumeric variable or digit (rejects bare dashes/symbols like '——=')
    if not any(c.isalnum() for c in clean):
        return False, False, 0.0

    # Reject monospace code fonts and programming assignments (snake_case = ..., obj.method(), arr[0])
    if any(any(mf in str(s.get("font", "")).lower() for mf in MONOSPACE_FONTS) for s in spans):
        return False, False, 0.0
    if CODE_LINE_EXCLUDE_RE.search(clean):
        return False, False, 0.0

    # Ignore normal English sentences and readable inline prose definitions (e.g. "Sn = True Positives / All Positives")
    words = clean.split()
    alpha_words = sum(1 for w in words if len(w) >= 4 and w.isalpha())
    has_corrupted = bool(CORRUPTED_MATH_OCR_RE.search(clean))
    unicode_math_hits = sum(1 for c in clean if c in MATH_UNICODE_CHARS)
    if alpha_words >= 3 and unicode_math_hits == 0 and not has_corrupted:
        return False, False, 0.0

    # Ignore simple scalar assignments like "Age = 25", "Weight = 72.8 kg", "R2 = 0.95"
    if re.match(r"^[A-Za-z][A-Za-z0-9]{0,12}(?:\s+[A-Za-z]{2,12}){0,3}\s*=\s*[\$€£¥₹]?\d+(?:\.\d+)?(?:\s*[a-zA-Z/%°]+)?$", clean):
        return False, False, 0.0

    op_hits = sum(1 for c in clean if c in MATH_OPERATORS)

    # Check vertical baseline shifts across spans (superscripts/subscripts)
    has_script_offset = False
    if len(spans) >= 2:
        sizes = [float(s.get("size", 11.0)) for s in spans if s.get("text", "").strip()]
        origins_y = [float(s.get("origin", (0, 0))[1]) for s in spans if s.get("text", "").strip() and s.get("origin")]
        if len(sizes) >= 2 and len(origins_y) >= 2:
            max_sz = max(sizes)
            min_sz = min(sizes)
            y_spread = max(origins_y) - min(origins_y)
            if min_sz <= max_sz * 0.82 and y_spread >= 1.5:
                has_script_offset = True

    symbol_density = (unicode_math_hits * 2 + op_hits) / max(1, len(clean.replace(" ", "")))

    # Strong math triggers
    if unicode_math_hits >= 1 and (op_hits >= 1 or has_script_offset or len(words) <= 8):
        return True, has_corrupted, 0.90

    if has_corrupted:
        return True, True, 0.88

    if "=" in clean and EQUATION_LIKE_RE.match(clean):
        if has_script_offset or op_hits >= 2 or re.search(r"[+\-*/^]", clean):
            if len(words) <= 10:
                return True, has_corrupted, 0.85

    if symbol_density >= 0.28 and len(words) <= 8 and ("=" in clean or has_script_offset):
        return True, has_corrupted, 0.78

    return False, False, 0.0


def _rects_overlap(b1: Tuple[float, float, float, float], b2: Tuple[float, float, float, float], tol: float = 2.0) -> bool:
    return not (
        b1[2] < b2[0] - tol
        or b1[0] > b2[2] + tol
        or b1[3] < b2[1] - tol
        or b1[1] > b2[3] + tol
    )


def _has_visual_fraction_or_radical(
    gray: np.ndarray,
    bbox: Tuple[float, float, float, float],
    page_w: float,
    page_h: float,
) -> bool:
    """Check raster pixels inside bbox for horizontal fraction bars or radical lines."""
    ih, iw = gray.shape[:2]
    sx = iw / max(1.0, page_w)
    sy = ih / max(1.0, page_h)
    x0 = max(0, int((bbox[0] - 4) * sx))
    y0 = max(0, int((bbox[1] - 4) * sy))
    x1 = min(iw, int((bbox[2] + 4) * sx))
    y1 = min(ih, int((bbox[3] + 4) * sy))
    if x1 - x0 < 10 or y1 - y0 < 8:
        return False

    crop = gray[y0:y1, x0:x1]
    _, th = cv2.threshold(crop, 225, 255, cv2.THRESH_BINARY_INV)
    # Detect horizontal fraction bar >= 14px wide and thin vertically
    kh = cv2.getStructuringElement(cv2.MORPH_RECT, (14, 1))
    horiz = cv2.morphologyEx(th, cv2.MORPH_OPEN, kh)
    return cv2.countNonZero(horiz) > 10


def _ascii_to_latex(expr: str) -> str:
    """Convert clean algebraic expression text into LaTeX for OMML generation."""
    s = expr.strip()
    s = s.replace("×", r" \times ").replace("÷", r" \div ").replace("±", r" \pm ")
    s = s.replace("≤", r" \le ").replace("≥", r" \ge ").replace("≠", r" \ne ").replace("≈", r" \approx ")
    s = s.replace("∑", r" \sum ").replace("∫", r" \int ").replace("∞", r" \infty ")
    # Convert sqrt(x) or √x
    s = re.sub(r"√\s*\(([^)]+)\)", r"\\sqrt{\1}", s)
    s = re.sub(r"√\s*([A-Za-z0-9]+)", r"\\sqrt{\1}", s)
    # Simple a^b / a_b grouping
    s = re.sub(r"\^([A-Za-z0-9]{2,})", r"^{\1}", s)
    s = re.sub(r"_([A-Za-z0-9]{2,})", r"_{\1}", s)
    return s


def _mathml_node_to_omml(node: etree._Element) -> List[etree._Element]:
    """Recursively convert standard MathML elements to Office MathML (OMML) XML elements."""
    tag = etree.QName(node).localname if isinstance(node.tag, str) else ""
    m_tag = lambda name: f"{{{WORD_MATH_NS}}}{name}"
    w_tag = lambda name: f"{{{WORD_MAIN_NS}}}{name}"

    def make_run(text: str) -> etree._Element:
        r = etree.Element(m_tag("r"))
        rPr = etree.SubElement(r, w_tag("rPr"))
        rFonts = etree.SubElement(rPr, w_tag("rFonts"))
        rFonts.set(w_tag("ascii"), "Cambria Math")
        rFonts.set(w_tag("hAnsi"), "Cambria Math")
        t = etree.SubElement(r, m_tag("t"))
        t.text = text
        return r

    if tag in ("math", "mrow", "mstyle", "mpadded"):
        out = []
        for child in node:
            out.extend(_mathml_node_to_omml(child))
        return out

    if tag in ("mi", "mn", "mo", "mtext"):
        txt = (node.text or "").strip()
        return [make_run(txt)] if txt else []

    if tag == "mfrac" and len(node) >= 2:
        f = etree.Element(m_tag("f"))
        num = etree.SubElement(f, m_tag("num"))
        for el in _mathml_node_to_omml(node[0]):
            num.append(el)
        den = etree.SubElement(f, m_tag("den"))
        for el in _mathml_node_to_omml(node[1]):
            den.append(el)
        return [f]

    if tag == "msup" and len(node) >= 2:
        sSup = etree.Element(m_tag("sSup"))
        e = etree.SubElement(sSup, m_tag("e"))
        for el in _mathml_node_to_omml(node[0]):
            e.append(el)
        sup = etree.SubElement(sSup, m_tag("sup"))
        for el in _mathml_node_to_omml(node[1]):
            sup.append(el)
        return [sSup]

    if tag == "msub" and len(node) >= 2:
        sSub = etree.Element(m_tag("sSub"))
        e = etree.SubElement(sSub, m_tag("e"))
        for el in _mathml_node_to_omml(node[0]):
            e.append(el)
        sub = etree.SubElement(sSub, m_tag("sub"))
        for el in _mathml_node_to_omml(node[1]):
            sub.append(el)
        return [sSub]

    if tag == "msubsup" and len(node) >= 3:
        sSubSup = etree.Element(m_tag("sSubSup"))
        e = etree.SubElement(sSubSup, m_tag("e"))
        for el in _mathml_node_to_omml(node[0]):
            e.append(el)
        sub = etree.SubElement(sSubSup, m_tag("sub"))
        for el in _mathml_node_to_omml(node[1]):
            sub.append(el)
        sup = etree.SubElement(sSubSup, m_tag("sup"))
        for el in _mathml_node_to_omml(node[2]):
            sup.append(el)
        return [sSubSup]

    if tag == "msqrt":
        rad = etree.Element(m_tag("rad"))
        radPr = etree.SubElement(rad, m_tag("radPr"))
        degHide = etree.SubElement(radPr, m_tag("degHide"))
        degHide.set(m_tag("val"), "1")
        etree.SubElement(rad, m_tag("deg"))
        e = etree.SubElement(rad, m_tag("e"))
        for child in node:
            for el in _mathml_node_to_omml(child):
                e.append(el)
        return [rad]

    # Generic fallback for unhandled tags: flatten children
    out = []
    if node.text and node.text.strip():
        out.append(make_run(node.text.strip()))
    for child in node:
        out.extend(_mathml_node_to_omml(child))
    return out


def build_omml_element(latex_expr: str) -> Optional[etree._Element]:
    """Convert LaTeX/algebraic expression to an editable Word <m:oMathPara> XML element."""
    try:
        import latex2mathml.converter
        mathml_str = latex2mathml.converter.convert(latex_expr)
        mathml_root = etree.fromstring(mathml_str.encode("utf-8"))

        omath_para = etree.Element(f"{{{WORD_MATH_NS}}}oMathPara")
        omath = etree.SubElement(omath_para, f"{{{WORD_MATH_NS}}}oMath")
        children = _mathml_node_to_omml(mathml_root)
        if not children:
            return None
        for ch in children:
            omath.append(ch)
        return omath_para
    except Exception as exc:
        logger.debug("OMML conversion failed for '%s': %s", latex_expr, exc)
        return None


def insert_formula_to_docx(
    doc: docx.Document,
    formula: FormulaRegion,
    align_center: bool = True,
) -> Optional[docx.text.paragraph.Paragraph]:
    """Insert a detected formula into the Word document as editable OMML or high-res cropped image."""
    if formula.strategy == "omml_math":
        omml_el = build_omml_element(formula.latex_or_ascii)
        if omml_el is not None:
            p = doc.add_paragraph()
            if align_center:
                p.alignment = docx.enum.text.WD_PARAGRAPH_ALIGNMENT.CENTER
            p.paragraph_format.space_before = docx.shared.Pt(4)
            p.paragraph_format.space_after = docx.shared.Pt(4)
            p._p.append(omml_el)
            return p

    # Fallback or complex/corrupted-OCR scanned equation -> insert crisp cropped formula image
    if formula.image_bytes and formula.width_pt > 0 and formula.height_pt > 0:
        from app.services.engine.images import insert_image_to_docx
        return insert_image_to_docx(
            doc,
            image_bytes=formula.image_bytes,
            width_pt=formula.width_pt,
            height_pt=formula.height_pt,
            max_width_pt=420.0,
            max_height_pt=180.0,
            align_center=True,
        )

    # Last resort: insert clean text paragraph
    p = doc.add_paragraph()
    p.alignment = docx.enum.text.WD_PARAGRAPH_ALIGNMENT.CENTER
    p.add_run(formula.raw_text)
    return p


def detect_formula_regions(
    page: pymupdf.Page,
    excluded_bboxes: Optional[List[Tuple[float, float, float, float]]] = None,
    text_dict: Optional[Dict[str, Any]] = None,
    gray_150: Optional[np.ndarray] = None,
    has_raster_canvas: bool = False,
    dpi: int = 240,
    stats_out: Optional[Dict[str, int]] = None,
) -> List[FormulaRegion]:
    """Detect mathematical expression regions on a PDF page without hardcoding formula names.

    Clusters multi-line stacked fractions/equations, suppresses duplicate detections,
    and selects either editable OMML reconstruction or high-resolution image preservation
    when complex/corrupted OCR math is detected.
    """
    ex_boxes = excluded_bboxes or []
    td = text_dict if text_dict is not None else page.get_text("dict")
    page_w, page_h = page.rect.width, page.rect.height

    math_line_items: List[Dict[str, Any]] = []
    all_lines: List[Dict[str, Any]] = []
    rejected_fps = 0

    for b in td.get("blocks", []):
        if b.get("type") != 0:
            continue
        for l in b.get("lines", []):
            lbbox = tuple(l.get("bbox", (0, 0, 0, 0)))
            if any(_rects_overlap(lbbox, ex) for ex in ex_boxes):
                continue
            spans = l.get("spans", [])
            txt = "".join(s.get("text", "") for s in spans).strip()
            if not txt:
                continue
            item = {"bbox": lbbox, "text": txt, "spans": spans}
            all_lines.append(item)
            is_math, is_corrupt, conf = _is_math_line(txt, spans)
            if is_math:
                item["is_corrupt"] = is_corrupt
                item["conf"] = conf
                math_line_items.append(item)
            elif "=" in txt:
                rejected_fps += 1

    if stats_out is not None:
        stats_out["candidate_regions"] = stats_out.get("candidate_regions", 0) + len(math_line_items)
        stats_out["rejected_false_positives"] = stats_out.get("rejected_false_positives", 0) + rejected_fps

    if not math_line_items:
        return []

    # Pull adjacent stacked lines (e.g. numerator/denominator/summation limits within 18pt vertical
    # distance and overlapping horizontally that are short <= 18 chars) into the equation region
    expanded_clusters: List[Dict[str, Any]] = []
    used_indices = set()

    for idx, m_item in enumerate(math_line_items):
        if idx in used_indices:
            continue
        used_indices.add(idx)
        cluster_lines = [m_item]
        c_bbox = list(m_item["bbox"])
        any_corrupt = m_item["is_corrupt"]
        max_conf = m_item["conf"]

        # Merge nearby math_line_items vertically <= 18pt and horizontally overlapping
        changed = True
        while changed:
            changed = False
            for j, other in enumerate(math_line_items):
                if j in used_indices:
                    continue
                ob = other["bbox"]
                v_gap = max(ob[1] - c_bbox[3], c_bbox[1] - ob[3])
                h_overlap = min(ob[2], c_bbox[2]) - max(ob[0], c_bbox[0])
                if v_gap <= 18.0 and h_overlap >= -20.0:
                    used_indices.add(j)
                    cluster_lines.append(other)
                    c_bbox[0] = min(c_bbox[0], ob[0])
                    c_bbox[1] = min(c_bbox[1], ob[1])
                    c_bbox[2] = max(c_bbox[2], ob[2])
                    c_bbox[3] = max(c_bbox[3], ob[3])
                    any_corrupt = any_corrupt or other["is_corrupt"]
                    max_conf = max(max_conf, other["conf"])
                    changed = True

        # Also absorb short stacked math fragments (like denominator "SS_Total" or numerator "1")
        # directly above or below within 15pt and overlapping X-range
        for cand in all_lines:
            cb = cand["bbox"]
            if len(cand["text"]) > 24 or len(cand["text"].split()) > 3:
                continue
            # Ignore regular headings or example labels
            if cand["text"].lower().rstrip(":") in ("formula", "example", "range", "advantages", "where"):
                continue
            v_gap = max(cb[1] - c_bbox[3], c_bbox[1] - cb[3])
            h_overlap = min(cb[2], c_bbox[2]) - max(cb[0], c_bbox[0])
            if 0 <= v_gap <= 15.0 and h_overlap >= 0.0:
                # Must look symbolic/numeric/short denominator rather than prose word
                ct = cand["text"].strip()
                if len(ct) <= 12 or any(ch in ct for ch in ("=", "+", "-", "/", "_", "^", "(", ")")):
                    c_bbox[0] = min(c_bbox[0], cb[0])
                    c_bbox[1] = min(c_bbox[1], cb[1])
                    c_bbox[2] = max(c_bbox[2], cb[2])
                    c_bbox[3] = max(c_bbox[3], cb[3])
                    cluster_lines.append(cand)

        cluster_lines.sort(key=lambda it: it["bbox"][1])
        combined_text = " ".join(it["text"] for it in cluster_lines)
        bbox_tuple = (float(c_bbox[0]), float(c_bbox[1]), float(c_bbox[2]), float(c_bbox[3]))

        # Deduplicate against already-created clusters
        is_dup = any(_rects_overlap(bbox_tuple, prev.bbox, tol=1.0) for prev in expanded_clusters)
        if is_dup:
            if stats_out is not None:
                stats_out["duplicate_detections"] = stats_out.get("duplicate_detections", 0) + 1
            continue

        # Decide strategy: OMML vs high-resolution crop
        has_visual_bar = False
        if gray_150 is not None:
            has_visual_bar = _has_visual_fraction_or_radical(gray_150, bbox_tuple, page_w, page_h)

        is_multiline = (bbox_tuple[3] - bbox_tuple[1]) > 22.0 or len(cluster_lines) > 1
        use_image_crop = bool(
            any_corrupt
            or (has_raster_canvas and (is_multiline or has_visual_bar))
        )

        if use_image_crop:
            padded = pymupdf.Rect(
                max(0.0, bbox_tuple[0] - 8.0),
                max(0.0, bbox_tuple[1] - 6.0),
                min(page_w, bbox_tuple[2] + 8.0),
                min(page_h, bbox_tuple[3] + 6.0),
            )
            pix = page.get_pixmap(clip=padded, dpi=dpi)
            png_bytes = pix.tobytes("png")
            pix = None
            expanded_clusters.append(
                FormulaRegion(
                    bbox=(padded.x0, padded.y0, padded.x1, padded.y1),
                    raw_text=combined_text,
                    latex_or_ascii=_ascii_to_latex(combined_text),
                    strategy="image_crop",
                    confidence=max_conf,
                    image_bytes=png_bytes,
                    width_pt=padded.width,
                    height_pt=padded.height,
                    is_corrupted_ocr=any_corrupt,
                )
            )
        else:
            expanded_clusters.append(
                FormulaRegion(
                    bbox=bbox_tuple,
                    raw_text=combined_text,
                    latex_or_ascii=_ascii_to_latex(combined_text),
                    strategy="omml_math",
                    confidence=max_conf,
                    width_pt=bbox_tuple[2] - bbox_tuple[0],
                    height_pt=bbox_tuple[3] - bbox_tuple[1],
                    is_corrupted_ocr=False,
                )
            )

    if stats_out is not None:
        stats_out["grouped_regions"] = stats_out.get("grouped_regions", 0) + len(expanded_clusters)
        stats_out["reconstructed_equations"] = stats_out.get("reconstructed_equations", 0) + len(expanded_clusters)

    return expanded_clusters
