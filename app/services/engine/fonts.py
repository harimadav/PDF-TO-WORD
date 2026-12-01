"""Font normalization, standard family mapping, Type3 resolution, and OOXML run styling."""

import logging
import re
from typing import Dict, List, Optional, Tuple
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor
import pymupdf

logger = logging.getLogger(__name__)

# Pattern detecting raw PDF-internal font names or unstripped subset prefixes
INVALID_FONT_PATTERN = re.compile(r"^Type3\b|\b\d+\s+\d+\s+R\b|^[A-Z]{6}\+", re.IGNORECASE)

# Patterns for Type3 xref extraction and weight tokens
TYPE3_XREF_RE = re.compile(r"Type3\s*\((\d+)\s+0\s+R\)", re.IGNORECASE)
WGHT_RE = re.compile(r"(\d+)wght", re.IGNORECASE)
SUBSET_PREFIX_RE = re.compile(r"^[A-Z]{6}\+")

# Standard font family mapping to universally supported Windows/Microsoft Word fonts
FONT_FAMILY_MAP: Dict[str, str] = {
    # Helvetica / Sans-serif
    "helv": "Arial",
    "helvetica": "Arial",
    "arial": "Arial",
    "arialmt": "Arial",
    "swiss": "Arial",
    "sans-serif": "Arial",
    "liberationsans": "Arial",
    "sourcesans": "Arial",
    "sourcesanspro": "Arial",
    "inter": "Arial",
    "roboto": "Arial",
    "opensans": "Arial",
    "lato": "Arial",
    "notosans": "Arial",
    "ptsans": "Arial",
    "dejavusans": "Arial",
    # Times / Serif
    "times": "Times New Roman",
    "times-roman": "Times New Roman",
    "timesnewroman": "Times New Roman",
    "timesnewromanpsmt": "Times New Roman",
    "roman": "Times New Roman",
    "tiro": "Times New Roman",
    "liberationserif": "Times New Roman",
    "serif": "Times New Roman",
    "sourceserif": "Times New Roman",
    "sourceserifpro": "Times New Roman",
    "notoserif": "Times New Roman",
    "ptserif": "Times New Roman",
    "dejavuserif": "Times New Roman",
    # Courier / Monospace
    "couri": "Courier New",
    "courier": "Courier New",
    "couriernew": "Courier New",
    "couriernewpsmt": "Courier New",
    "monospace": "Courier New",
    "liberationmono": "Courier New",
    # Modern Microsoft families
    "calibri": "Calibri",
    "calibribold": "Calibri",
    "cambria": "Cambria",
    "georgia": "Georgia",
    "tahoma": "Tahoma",
    "verdana": "Verdana",
    "segoe": "Segoe UI",
    "segoeui": "Segoe UI",
}

# Cache for resolved PDF font xrefs to avoid repeated xref queries
_FONT_XREF_CACHE: Dict[int, Tuple[str, bool, bool]] = {}


def clean_font_name(raw_name: str) -> str:
    """Strip subset prefix (e.g. 'BAAAAA+SourceSerif4' -> 'SourceSerif4') and object references."""
    if not raw_name:
        return "Calibri"
    clean = raw_name.strip()
    if "+" in clean:
        clean = clean.split("+")[-1]
    # Remove raw object references if lingering
    clean = re.sub(r"\(\d+\s+\d+\s+R\)", "", clean).strip()
    return clean or "Calibri"


def parse_font_weight_style(name_str: str, descriptor_str: str = "") -> Tuple[bool, bool]:
    """Parse weight and style tokens from font name and descriptor."""
    combined = f"{name_str} {descriptor_str}"
    is_bold = False
    is_italic = False

    # Check numeric weight tokens (e.g. 550wght, 600wght)
    m_wght = WGHT_RE.search(combined)
    if m_wght:
        w_val = int(m_wght.group(1))
        if w_val >= 500:
            is_bold = True

    # Check /FontWeight integer in descriptor
    m_fw = re.search(r"/FontWeight\s+(\d+)", descriptor_str)
    if m_fw:
        if int(m_fw.group(1)) >= 500:
            is_bold = True

    # Keyword check in font name (avoiding false positive on 'italicangle')
    name_lower = name_str.lower()
    if any(t in name_lower for t in ["bold", "semibold", "medium", "black", "heavy", "demi", "bolder"]):
        is_bold = True

    if "italic" in name_lower or "oblique" in name_lower:
        is_italic = True

    # Check non-zero ItalicAngle in descriptor
    m_ia = re.search(r"/ItalicAngle\s+(-?\d+(?:\.\d+)?)", descriptor_str)
    if m_ia and abs(float(m_ia.group(1))) > 0.1:
        is_italic = True

    return is_bold, is_italic


def resolve_pdf_font(
    doc: Optional[pymupdf.Document],
    raw_font_name: str,
    span_flags: int = 0,
) -> Tuple[str, bool, bool]:
    """Resolve raw font name, extracting real family and weight/italic properties.

    Handles Chromium/Skia Type 3 fonts by looking up the font descriptor in the PDF xrefs.
    """
    is_bold = bool(span_flags & 16)
    is_italic = bool(span_flags & 2)

    # 1. Check if font name is a Type 3 object reference (e.g. 'Type3 (4 0 R)')
    m_type3 = TYPE3_XREF_RE.search(raw_font_name)
    if m_type3 and doc is not None:
        xref = int(m_type3.group(1))
        if xref in _FONT_XREF_CACHE:
            cached_fam, c_bold, c_italic = _FONT_XREF_CACHE[xref]
            return cached_fam, is_bold or c_bold, is_italic or c_italic

        try:
            font_obj = doc.xref_object(xref)
            m_fd = re.search(r"/FontDescriptor\s+(\d+)\s+0\s+R", font_obj)
            if m_fd:
                fd_xref = int(m_fd.group(1))
                fd_obj = doc.xref_object(fd_xref)

                # Extract family name from descriptor
                resolved_family = ""
                m_fam = re.search(r"/FontFamily\s*\(([^)]+)\)", fd_obj)
                if m_fam:
                    resolved_family = m_fam.group(1).strip()
                else:
                    m_fn = re.search(r"/FontName\s*/([^\s/>]+)", fd_obj)
                    if m_fn:
                        resolved_family = SUBSET_PREFIX_RE.sub("", m_fn.group(1)).replace("_", " ")

                # Parse weight and italic tokens from descriptor
                fd_bold, fd_italic = parse_font_weight_style(raw_font_name, fd_obj)
                is_bold = is_bold or fd_bold
                is_italic = is_italic or fd_italic

                if resolved_family:
                    # Clean family name
                    clean_fam = SUBSET_PREFIX_RE.sub("", resolved_family).strip()
                    _FONT_XREF_CACHE[xref] = (clean_fam, is_bold, is_italic)
                    return clean_fam, is_bold, is_italic

        except Exception as exc:
            logger.debug("Failed to resolve Type3 font xref %d: %s", xref, exc)

        # Documented fallback when unresolvable
        _FONT_XREF_CACHE[xref] = ("Calibri", is_bold, is_italic)
        return "Calibri", is_bold, is_italic

    # 2. Regular font name
    clean_name = clean_font_name(raw_font_name)
    tok_bold, tok_italic = parse_font_weight_style(clean_name)
    is_bold = is_bold or tok_bold
    is_italic = is_italic or tok_italic

    return clean_name, is_bold, is_italic


_STYLE_TOKENS = {
    "bold", "black", "roman", "regular", "italic", "oblique", "light",
    "medium", "semibold", "condensed", "mt", "psmt", "std", "pro", "ps",
    "demi", "heavy", "thin", "book",
}
_BOLD_TOKENS = {"bold", "black", "semibold", "demi", "heavy"}
_ITALIC_TOKENS = {"italic", "oblique"}
_SERIF_FAMILIES = {
    "times", "times new roman", "minion", "georgia", "garamond", "palatino",
    "cambria", "source serif", "source serif 4", "noto serif", "dejavu serif",
    "liberation serif", "pt serif", "serif",
}
_MONO_FAMILIES = {
    "courier", "courier new", "consolas", "monaco", "menlo",
    "dejavu sans mono", "liberation mono", "lucida console",
}


def parse_pdf_font(raw_name: str, flags: int = 0) -> Tuple[str, bool, bool, str]:
    """Parse PDF font name into (family, is_bold, is_italic, font_class)."""
    clean = clean_font_name(raw_name)
    if INVALID_FONT_PATTERN.search(clean) or not clean:
        return "Calibri", bool(flags & 16), bool(flags & 2), "sans"

    # Split on '-', ',', '_' and camelCase / digit boundaries
    spaced = re.sub(r"[-,_]+", " ", clean)
    spaced = re.sub(r"(?<=[a-z])(?=[A-Z])", " ", spaced)
    spaced = re.sub(r"(?<=[A-Za-z])(?=[0-9])", " ", spaced)
    tokens = [t for t in spaced.split() if t]

    family_tokens: List[str] = []
    is_bold = bool(flags & 16)
    is_italic = bool(flags & 2)
    for tok in tokens:
        low = tok.lower()
        if low == "roman" and [t.lower() for t in family_tokens] == ["times", "new"]:
            family_tokens.append(tok)
        elif low in _STYLE_TOKENS:
            if low in _BOLD_TOKENS:
                is_bold = True
            if low in _ITALIC_TOKENS:
                is_italic = True
        else:
            family_tokens.append(tok)

    family = " ".join(family_tokens) if family_tokens else clean
    fam_low = family.lower()
    if flags & 8 or fam_low in _MONO_FAMILIES or fam_low.startswith("courier"):
        f_class = "mono"
    elif flags & 4 or fam_low in _SERIF_FAMILIES or any(fam_low.startswith(s) for s in ("times", "minion", "source serif", "noto serif")):
        f_class = "serif"
    else:
        f_class = "sans"
    return family, is_bold, is_italic, f_class


def write_font_table_fallbacks(docx_doc, font_classes: Dict[str, str]) -> None:
    """Write w:family and w:altName into word/fontTable.xml for each font."""
    if not font_classes:
        return
    from lxml import etree
    from docx.opc.constants import RELATIONSHIP_TYPE as RT

    w_ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    class_map = {
        "serif": ("roman", "Times New Roman"),
        "sans": ("swiss", "Arial"),
        "mono": ("modern", "Courier New"),
    }
    try:
        ft_part = docx_doc.part.part_related_by(RT.FONT_TABLE)
    except Exception:
        return

    root = etree.fromstring(ft_part.blob)
    existing = {el.attrib.get(f"{{{w_ns}}}name"): el for el in root.findall(f"{{{w_ns}}}font")}
    for fam, f_cls in font_classes.items():
        w_fam, alt = class_map.get(f_cls, ("swiss", "Arial"))
        el = existing.get(fam)
        if el is None:
            el = etree.SubElement(root, f"{{{w_ns}}}font", {f"{{{w_ns}}}name": fam})
        alt_el = el.find(f"{{{w_ns}}}altName")
        if alt_el is None:
            alt_el = etree.SubElement(el, f"{{{w_ns}}}altName")
        alt_el.attrib[f"{{{w_ns}}}val"] = alt
        fam_el = el.find(f"{{{w_ns}}}family")
        if fam_el is None:
            fam_el = etree.SubElement(el, f"{{{w_ns}}}family")
        fam_el.attrib[f"{{{w_ns}}}val"] = w_fam
    ft_part._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def map_font_family(raw_name: str, substitutions_log: Optional[List[str]] = None) -> str:
    """Return the parsed original PDF font family name (style tokens never select a family)."""
    family, _, _, _ = parse_pdf_font(raw_name)
    return family


def int_to_rgb(color_int: int) -> Tuple[int, int, int]:
    """Convert an integer sRGB color representation into (R, G, B) tuple."""
    r = (color_int >> 16) & 0xFF
    g = (color_int >> 8) & 0xFF
    b = color_int & 0xFF
    return r, g, b


def apply_run_formatting(
    run,
    font_name: str,
    font_size_pt: float,
    is_bold: bool = False,
    is_italic: bool = False,
    color_rgb: Optional[Tuple[int, int, int]] = None,
    substitutions_log: Optional[List[str]] = None,
) -> None:
    """Apply precise typography, font family, and OOXML attributes to a docx run."""
    mapped_font = map_font_family(font_name, substitutions_log)

    # 1. Font Family
    run.font.name = mapped_font

    # Set explicit OOXML font attributes for full Word compatibility
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.append(rFonts)
    rFonts.set(qn("w:ascii"), mapped_font)
    rFonts.set(qn("w:hAnsi"), mapped_font)
    rFonts.set(qn("w:eastAsia"), mapped_font)
    rFonts.set(qn("w:cs"), mapped_font)

    # 2. Font Size (rounded to half points)
    if font_size_pt > 0:
        rounded_pt = round(font_size_pt * 2) / 2
        run.font.size = Pt(rounded_pt)

    # 3. Bold & Italic
    if is_bold:
        run.bold = True
    if is_italic:
        run.italic = True

    # 4. Font Color
    if color_rgb and color_rgb != (0, 0, 0):
        run.font.color.rgb = RGBColor(*color_rgb)


def validate_docx_fonts(doc_obj) -> List[str]:
    """Inspect all text runs in a DOCX document and return any invalid or PDF-internal font names."""
    invalid_fonts: List[str] = []

    for p in doc_obj.paragraphs:
        for r in p.runs:
            if not r.text.strip():
                continue
            name = r.font.name or ""
            if name and INVALID_FONT_PATTERN.search(name):
                invalid_fonts.append(name)

    for table in doc_obj.tables:
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    for r in p.runs:
                        if not r.text.strip():
                            continue
                        name = r.font.name or ""
                        if name and INVALID_FONT_PATTERN.search(name):
                            invalid_fonts.append(name)

    return invalid_fonts
