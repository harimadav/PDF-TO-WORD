"""Text normalization, ligature expansion, and garbled content detection."""

import re
import unicodedata
from typing import Dict, List, Tuple

# Comprehensive typographic ligature expansion mapping
LIGATURE_MAP: Dict[str, str] = {
    "ﬁ": "fi",
    "ﬂ": "fl",
    "ﬃ": "ffi",
    "ﬄ": "ffl",
    "ﬅ": "ft",
    "ﬆ": "st",
    "\ufb01": "fi",
    "\ufb02": "fl",
    "\ufb03": "ffi",
    "\ufb04": "ffl",
    "\ufb05": "ft",
    "\ufb06": "st",
}

# Private Use Area (PUA) bullet glyph replacements
PUA_BULLET_MAP: Dict[str, str] = {
    "\uf0b7": "•",
    "\uf0a7": "•",
    "\uf0d8": "•",
    "\u25aa": "•",
    "\u25cf": "•",
    "\u25e6": "•",
    "\u2219": "•",
    "□": "•",
}

# Control characters to strip (preserve \n, \t, \r)
CONTROL_CHAR_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f]")


def normalize_text(text: str) -> str:
    """Normalize a text string using NFKC, ligature expansion, and PUA bullet mapping."""
    if not text:
        return ""

    # 1. NFKC normalization
    text = unicodedata.normalize("NFKC", text)

    # 2. Expand ligatures
    for lig, rep in LIGATURE_MAP.items():
        text = text.replace(lig, rep)

    # 3. Normalize bullet characters
    for pua, rep in PUA_BULLET_MAP.items():
        text = text.replace(pua, rep)

    # 4. Strip non-printable control characters
    text = CONTROL_CHAR_RE.sub("", text)

    return text


def dehyphenate_text(text: str) -> str:
    """De-hyphenate line-end hyphenated words (e.g. 'archi-\ntecture' -> 'architecture')."""
    return re.sub(r"(\b\w+)-\s*\n\s*(\w+\b)", r"\1\2", text)


def detect_garbled_content(text: str) -> Tuple[bool, float]:
    """Detect if text contains an unusually high ratio of PUA or unprintable characters.

    Returns:
        Tuple of (is_garbled, garbled_ratio).
    """
    if not text or len(text.strip()) == 0:
        return False, 0.0

    pua_count = 0
    total_chars = len(text)

    for char in text:
        cp = ord(char)
        # Private Use Areas: E000-F8FF, F0000-FFFFD, 100000-10FFFD
        if (0xE000 <= cp <= 0xF8FF) or (0xF0000 <= cp <= 0xFFFFD) or (0x100000 <= cp <= 0x10FFFD):
            pua_count += 1
        elif unicodedata.category(char) in ("Co", "Cs"):
            pua_count += 1

    ratio = pua_count / total_chars
    is_garbled = ratio > 0.25  # More than 25% unmapped glyphs indicates corrupted ToUnicode CMap
    return is_garbled, round(ratio, 4)
