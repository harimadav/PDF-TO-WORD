"""List detection, marker identification, and native Word numbering markup."""

import re
from typing import Optional, Tuple
from docx.oxml import parse_xml
from docx.shared import Pt

# Standard list marker regexes
BULLET_PATTERNS = [
    re.compile(r"^(?:[\u2022\u00B7\u25E6\u25AA\u25AB\u25CF\u2043\u2219•]|\-{1,2}|\*)\s+"),
    re.compile(r"^•\s*"),
    re.compile(r"^\-{1,2}(?=[A-Za-z])"),
    re.compile(r"^o\s+(?=[A-Za-z])"),
]

NUMBERED_PATTERNS = [
    re.compile(r"^(\d+)[\.\)]\s+"),
    re.compile(r"^([a-zA-Z])[\.\)]\s+"),
    re.compile(r"^\(([a-zA-Z0-9]+)\)\s+"),
]


def detect_list_item(
    text: str,
    is_vector_bullet: bool = False,
) -> Tuple[bool, Optional[str], Optional[str], str]:
    """Detect if a text line is a list item.

    Returns:
        Tuple of (is_list, list_type, marker, stripped_content).
        list_type is 'bullet' or 'numbered' or None.
    """
    stripped = text.strip().lstrip("\t")
    if not stripped:
        return False, None, None, text

    # 1. Vector bullet drawing detected at line start
    if is_vector_bullet:
        return True, "bullet", "•", stripped

    # 2. Check bullet glyph patterns
    for pat in BULLET_PATTERNS:
        m = pat.match(stripped)
        if m:
            marker = m.group(0).strip()
            content = stripped[m.end() :].strip().lstrip("\t")
            return True, "bullet", marker, content

    # 3. Check numbered patterns
    for pat in NUMBERED_PATTERNS:
        m = pat.match(stripped)
        if m:
            marker = m.group(0).strip()
            content = stripped[m.end() :].strip().lstrip("\t")
            return True, "numbered", marker, content

    return False, None, None, text


def apply_native_numbering(
    paragraph,
    list_type: str = "bullet",
    level: int = 0,
    hanging_indent_pt: float = 14.0,
) -> None:
    """Attach native Word OpenXML numbering properties (w:numPr) to paragraph."""
    pPr = paragraph._p.get_or_add_pPr()

    # numId: 1 for standard bullets, 2 for numbers
    num_id = 1 if list_type == "bullet" else 2

    numPr_xml = (
        f'<w:numPr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        f'<w:ilvl w:val="{level}"/>'
        f'<w:numId w:val="{num_id}"/>'
        f"</w:numPr>"
    )
    pPr.append(parse_xml(numPr_xml))

    # Apply hanging indent for clean list presentation
    pf = paragraph.paragraph_format
    total_left = (level + 1) * hanging_indent_pt
    pf.left_indent = Pt(total_left)
    pf.first_line_indent = Pt(-hanging_indent_pt)
    pf.space_before = Pt(0)
    pf.space_after = Pt(2)
    pf.line_spacing = 1.05
