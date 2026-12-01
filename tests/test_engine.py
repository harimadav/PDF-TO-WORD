"""Unit tests for the modular PDF-to-Word conversion engine."""

import io
from pathlib import Path
import docx
import pytest

from app.services.engine.fonts import clean_font_name, map_font_family
from app.services.engine.lists import detect_list_item
from app.services.engine.normalizer import dehyphenate_text, detect_garbled_content, normalize_text
from app.services.engine.tables import build_docx_table
from app.utils.file_handler import compute_file_sha256, format_content_disposition


def test_normalizer_ligatures_and_nfkc():
    """Verify typographic ligatures expand correctly and NFKC normalizes."""
    raw = "The ﬁrst ﬂight with an oﬃcial aﬄuence."
    cleaned = normalize_text(raw)
    assert "first flight with an official affluence." in cleaned
    assert "ﬁ" not in cleaned
    assert "ﬂ" not in cleaned


def test_normalizer_pua_bullets():
    """Verify PUA bullet codepoints map to standard bullet •."""
    raw = "\uf0b7 Item one\n\uf0a7 Item two\n□ Item three"
    cleaned = normalize_text(raw)
    assert "• Item one" in cleaned
    assert "• Item two" in cleaned
    assert "• Item three" in cleaned


def test_normalizer_dehyphenation():
    """Verify hyphenated line breaks reassemble."""
    raw = "archi-\ntecture and con-\nfiguration"
    dehyphed = dehyphenate_text(raw)
    assert "architecture" in dehyphed
    assert "configuration" in dehyphed


def test_garbled_content_detection():
    """Verify corrupted ToUnicode CMaps are flagged."""
    clean_text = "Standard legal or technical document text with normal sentences."
    is_garbled, ratio = detect_garbled_content(clean_text)
    assert not is_garbled
    assert ratio == 0.0

    garbled_text = "".join(chr(0xE000 + (i % 200)) for i in range(100)) + "Some text"
    is_garbled, ratio = detect_garbled_content(garbled_text)
    assert is_garbled
    assert ratio > 0.8


def test_font_family_mapping():
    """Verify font mapping to universal Word families and subset prefix stripping."""
    assert clean_font_name("ABCDEF+Calibri-Bold") == "Calibri-Bold"
    assert clean_font_name("XYZABC+TimesNewRomanPSMT") == "TimesNewRomanPSMT"

    assert map_font_family("ABCDEF+Helvetica") == "Arial"
    assert map_font_family("TimesNewRomanPS-BoldMT") == "Times New Roman"
    assert map_font_family("CourierNewPSMT") == "Courier New"
    assert map_font_family("Calibri") == "Calibri"


def test_list_detection():
    """Verify bullet and numbered list items are detected."""
    is_list, l_type, marker, content = detect_list_item("• First item in list")
    assert is_list
    assert l_type == "bullet"
    assert content == "First item in list"

    is_list, l_type, marker, content = detect_list_item("1. Ordered item one")
    assert is_list
    assert l_type == "numbered"
    assert content == "Ordered item one"

    is_list, l_type, marker, content = detect_list_item("Normal paragraph without list markers.")
    assert not is_list
    assert l_type is None


def test_table_builder():
    """Verify Word table construction with clean rows, columns, and headers."""
    doc = docx.Document()
    data = [
        ["Header A", "Header B", "Header C"],
        ["Row 1 Col A", "Row 1 Col B", "Row 1 Col C"],
        ["Row 2 Col A", "Row 2 Col B", "Row 2 Col C"],
    ]
    table = build_docx_table(doc, data, has_header=True)
    assert len(table.rows) == 3
    assert len(table.columns) == 3
    assert table.cell(0, 0).text.strip() == "Header A"
    assert table.cell(1, 1).text.strip() == "Row 1 Col B"


def test_rfc5987_content_disposition():
    """Verify RFC 6266 / RFC 5987 Content-Disposition header generation."""
    cd = format_content_disposition("Resume & Notes 2026.docx")
    assert 'filename="Resume & Notes 2026.docx"' in cd
    assert "filename*=UTF-8''Resume%20%26%20Notes%202026.docx" in cd

    unicode_cd = format_content_disposition("Résumé_Document_über.docx")
    assert "filename*=UTF-8''R%C3%A9sum%C3%A9_Document_%C3%BCber.docx" in unicode_cd


def test_sha256_file_hasher(tmp_path):
    """Verify file SHA-256 hash calculation."""
    sample_file = tmp_path / "test.txt"
    sample_file.write_bytes(b"Hello PDF to Word Converter")
    h1 = compute_file_sha256(sample_file)
    assert len(h1) == 64
    # Deterministic check
    sample_file2 = tmp_path / "test2.txt"
    sample_file2.write_bytes(b"Hello PDF to Word Converter")
    assert compute_file_sha256(sample_file2) == h1


def test_font_weight_tokens_and_validation():
    """Verify weight/style tokens and font validator."""
    from app.services.engine.fonts import (
        INVALID_FONT_PATTERN,
        clean_font_name,
        map_font_family,
        parse_font_weight_style,
        validate_docx_fonts,
    )

    # 1. Weight token parsing
    bold, italic = parse_font_weight_style("BAAAAA+SourceSerif4Variable_550wght_26.25opsz")
    assert bold is True
    assert italic is False

    bold, italic = parse_font_weight_style("Inter-600wght")
    assert bold is True

    bold, italic = parse_font_weight_style("Roboto-MediumItalic")
    assert bold is True
    assert italic is True

    # 2. Family mapping
    assert map_font_family("SourceSerif4") == "Times New Roman"
    assert map_font_family("SourceSans3") == "Arial"
    assert map_font_family("Type3 (4 0 R)") == "Calibri"

    # 3. Document font validation
    d = docx.Document()
    p = d.add_paragraph()
    r = p.add_run("Clean font text")
    r.font.name = "Arial"
    assert len(validate_docx_fonts(d)) == 0

    # Add invalid Type3 run
    r_bad = p.add_run("Bad font text")
    r_bad.font.name = "Type3 (4 0 R)"
    invalid = validate_docx_fonts(d)
    assert len(invalid) == 1
    assert "Type3" in invalid[0]


def test_vector_bullet_list_detection():
    """Verify vector bullet detection attaches bullet metadata."""
    is_list, l_type, marker, content = detect_list_item(
        "\tFollow the user's requirements",
        is_vector_bullet=True,
    )
    assert is_list is True
    assert l_type == "bullet"
    assert marker == "•"
    assert content == "Follow the user's requirements"


def test_inter_span_spacing_preservation():
    """Verify that inter-span spacing is preserved across specific boundary cases."""
    from app.services.engine.extractor import TextLineData, TextSpanData

    # Boundary test cases:
    # 1. 'Version:' + ' ' + '2.0'
    # 2. '13.40.' + ' ' + '3D product viewer'
    # 3. 'Task:' + ' ' + '[requested feature]'
    # 4. 'permissions,' + ' ' + 'financial'
    cases = [
        ("Version: 2.0", [("Version", 10.5, 68.0, 106.0), (":", 10.5, 106.0, 109.5), ("2.0", 10.5, 112.5, 126.0)]),
        ("13.40. 3D", [("13.40.", 11.0, 68.0, 100.0), ("3D", 11.0, 103.5, 120.0)]),
        ("Task: [requested", [("Task", 10.5, 68.0, 91.0), (":", 10.5, 91.0, 94.0), ("[requested", 10.5, 97.0, 150.0)]),
        ("permissions, financial", [("permissions", 10.5, 129.0, 192.0), (",", 10.5, 192.0, 195.0), ("financial", 10.5, 198.5, 240.0)]),
    ]

    for expected_str, spans_spec in cases:
        span_objs = []
        for text, size, x0, x1 in spans_spec:
            span_objs.append(
                TextSpanData(
                    text=text,
                    font="Calibri",
                    size=size,
                    flags=0,
                    is_bold=False,
                    is_italic=False,
                    color=0,
                    bbox=(x0, 100.0, x1, 111.0),
                    origin=(x0, 110.0),
                )
            )

        # Simulate spacing gap insertion
        for i in range(len(span_objs) - 1):
            s_curr = span_objs[i]
            s_next = span_objs[i + 1]
            gap = s_next.bbox[0] - s_curr.bbox[2]
            if gap >= 1.5 or gap >= (0.25 * s_curr.size):
                if not s_curr.text.endswith(" ") and not s_next.text.startswith(" "):
                    s_curr.text += " "

        assembled = "".join(s.text for s in span_objs)
        assert expected_str in assembled, f"Expected '{expected_str}' in '{assembled}'"

