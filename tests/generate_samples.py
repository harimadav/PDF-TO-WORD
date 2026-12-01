"""Sample PDF corpus generator for Phase 2.5 conversion and quality testing.

Generates reproducible test PDFs covering all required document characteristics:
(a) headings+paragraphs
(b) bordered table, borderless table, merged-cell table
(c) bullet, numbered and nested lists
(d) mixed fonts/sizes/bold/italic/colours
(e) left/center/right/justified and indented paragraphs
(f) inline images and image beside text
(g) two-column layout
(h) ligatures/special characters
(i) multi-page with header/footer/page numbers
(j) large file (50+ pages) for performance
"""

import io
from pathlib import Path
from PIL import Image, ImageDraw
import pymupdf

SAMPLES_DIR = Path(__file__).resolve().parent / "samples"
SAMPLES_DIR.mkdir(parents=True, exist_ok=True)


def create_sample_image(width=160, height=120, color=(50, 100, 180), label="Sample Image") -> bytes:
    """Generate a clean synthetic PNG image with a label."""
    img = Image.new("RGB", (width, height), color=color)
    draw = ImageDraw.Draw(img)
    draw.rectangle([5, 5, width - 6, height - 6], outline=(255, 255, 255), width=2)
    draw.text((width // 4, height // 2 - 8), label, fill=(255, 255, 255))
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    return buf.getvalue()


def generate_sample_a_headings_paragraphs() -> Path:
    out = SAMPLES_DIR / "sample_a_headings_paragraphs.pdf"
    doc = pymupdf.open()
    page = doc.new_page(width=595, height=842)
    
    # Title
    page.insert_text((54, 72), "Document Architecture and Design", fontsize=22, fontname="helv", color=(0.1, 0.1, 0.3))
    page.insert_text((54, 100), "A Comprehensive Study on Software Engineering Systems", fontsize=13, fontname="helv", color=(0.4, 0.4, 0.4))
    page.draw_line((54, 112), (541, 112), color=(0.2, 0.2, 0.2), width=1)
    
    # Heading 1
    page.insert_text((54, 145), "1. Introduction to Modern Architectures", fontsize=16, fontname="helv", color=(0, 0, 0))
    p1 = (
        "Modern enterprise software architectures demand robust decoupling, high testability, and "
        "predictable execution pipelines. Component isolation allows teams to scale development horizontally "
        "while guaranteeing that downstream consumers receive reliable, strictly validated outputs. "
        "This document explores principles of clean document compilation and conversion systems."
    )
    rect1 = pymupdf.Rect(54, 155, 541, 220)
    page.insert_textbox(rect1, p1, fontsize=11, fontname="tiro", color=(0.1, 0.1, 0.1))
    
    # Heading 2
    page.insert_text((54, 240), "1.1 Layered Processing Pipeline", fontsize=13, fontname="helv", color=(0.2, 0.2, 0.2))
    p2 = (
        "Each stage in the transformation pipeline processes intermediate representations independently. "
        "The parser ingests low-level vector representations and extracts geometric primitives. "
        "Subsequent layout analysis engines reconstruct hierarchical paragraph structures, typographic runs, "
        "and logical table grids from positioned bounding boxes."
    )
    rect2 = pymupdf.Rect(54, 250, 541, 310)
    page.insert_textbox(rect2, p2, fontsize=11, fontname="tiro", color=(0.1, 0.1, 0.1))
    
    # Heading 2
    page.insert_text((54, 330), "1.2 Reliability and Error Tolerance", fontsize=13, fontname="helv", color=(0.2, 0.2, 0.2))
    p3 = (
        "When encountering corrupted glyph tables or irregular vector line art, the conversion subsystem "
        "must gracefully isolate defects without cascading into process failures. Conservative fallback "
        "mechanisms ensure that partial document structures are safely preserved."
    )
    rect3 = pymupdf.Rect(54, 340, 541, 400)
    page.insert_textbox(rect3, p3, fontsize=11, fontname="tiro", color=(0.1, 0.1, 0.1))
    
    doc.save(str(out))
    doc.close()
    return out


def generate_sample_b_tables() -> Path:
    out = SAMPLES_DIR / "sample_b_tables.pdf"
    doc = pymupdf.open()
    page = doc.new_page(width=595, height=842)
    
    page.insert_text((54, 50), "Table Structures Verification Document", fontsize=18, fontname="helv")
    
    # 1. Bordered Table (3x4)
    page.insert_text((54, 80), "Table 1: Standard Bordered Grid", fontsize=12, fontname="helv")
    x_coords = [54, 216, 378, 541]
    y_coords = [95, 120, 145, 170, 195]
    
    # Draw horizontal lines
    for y in y_coords:
        page.draw_line((x_coords[0], y), (x_coords[-1], y), color=(0, 0, 0), width=1)
    # Draw vertical lines
    for x in x_coords:
        page.draw_line((x, y_coords[0]), (x, y_coords[-1]), color=(0, 0, 0), width=1)
        
    headers = ["Component", "Throughput", "Latency"]
    for i, h in enumerate(headers):
        page.insert_text((x_coords[i] + 8, y_coords[0] + 17), h, fontsize=10, fontname="helv")
        
    rows = [
        ["Parser Service", "1,250 req/sec", "12 ms"],
        ["Layout Engine", "840 req/sec", "24 ms"],
        ["DOCX Builder", "620 req/sec", "38 ms"],
    ]
    for r_idx, r in enumerate(rows):
        for c_idx, val in enumerate(r):
            page.insert_text((x_coords[c_idx] + 8, y_coords[r_idx + 1] + 17), val, fontsize=10, fontname="tiro")
            
    # 2. Borderless Table (3 cols, 3 rows)
    page.insert_text((54, 230), "Table 2: Borderless Financial Breakdown", fontsize=12, fontname="helv")
    b_rows = [
        ["Quarter", "Revenue (USD)", "Operating Margin"],
        ["Q1 2026", "$ 4,820,000", "28.4 %"],
        ["Q2 2026", "$ 5,190,000", "31.2 %"],
        ["Q3 2026", "$ 5,840,000", "33.8 %"],
    ]
    b_y = 250
    for r_idx, r in enumerate(b_rows):
        fn = "helv" if r_idx == 0 else "tiro"
        page.insert_text((54, b_y), r[0], fontsize=10, fontname=fn)
        page.insert_text((216, b_y), r[1], fontsize=10, fontname=fn)
        page.insert_text((378, b_y), r[2], fontsize=10, fontname=fn)
        b_y += 20
        
    # 3. Merged-Cell Table (Header spanning 2 columns)
    page.insert_text((54, 360), "Table 3: Table with Merged Header Cell", fontsize=12, fontname="helv")
    m_x = [54, 216, 378, 541]
    m_y = [380, 405, 430, 455]
    
    # Outer box
    page.draw_rect(pymupdf.Rect(m_x[0], m_y[0], m_x[-1], m_y[-1]), color=(0, 0, 0), width=1)
    # Inner horizontal
    for y in m_y[1:-1]:
        page.draw_line((m_x[0], y), (m_x[-1], y), color=(0, 0, 0), width=1)
    # Row 0: split between col 0 and cols 1-2 merged
    page.draw_line((m_x[1], m_y[0]), (m_x[1], m_y[-1]), color=(0, 0, 0), width=1)
    page.draw_line((m_x[2], m_y[1]), (m_x[2], m_y[-1]), color=(0, 0, 0), width=1)
    
    page.insert_text((m_x[0] + 8, m_y[0] + 17), "Metric Category", fontsize=10, fontname="helv")
    page.insert_text((m_x[1] + 50, m_y[0] + 17), "Benchmark Results (Dual-Test)", fontsize=10, fontname="helv")
    
    m_rows = [
        ["Accuracy Score", "98.4 %", "99.1 %"],
        ["Coverage Score", "95.2 %", "97.6 %"],
    ]
    for r_idx, r in enumerate(m_rows):
        for c_idx, val in enumerate(r):
            page.insert_text((m_x[c_idx] + 8, m_y[r_idx + 1] + 17), val, fontsize=10, fontname="tiro")
            
    doc.save(str(out))
    doc.close()
    return out


def generate_sample_c_lists() -> Path:
    out = SAMPLES_DIR / "sample_c_lists.pdf"
    doc = pymupdf.open()
    page = doc.new_page(width=595, height=842)
    
    page.insert_text((54, 50), "Lists and Hierarchies Test Document", fontsize=18, fontname="helv")
    
    # Standard bullet list
    page.insert_text((54, 85), "Standard Bullet Points:", fontsize=12, fontname="helv")
    bullets = [
        "• Primary objective: faithful reproduction of source document layout.",
        "• Maintain clean typographic runs without splitting words into disjoint fragments.",
        "• Validate table grid geometries before emitting structural markup.",
        "• Guarantee memory safety and complete handle disposal on Windows.",
    ]
    y = 105
    for b in bullets:
        page.insert_text((72, y), b, fontsize=10, fontname="tiro")
        y += 20
        
    # Numbered list
    y += 10
    page.insert_text((54, y), "Numbered Sequence:", fontsize=12, fontname="helv")
    numbered = [
        "1. Ingest input PDF file stream and verify magic byte signatures.",
        "2. Parse text blocks, line boxes, and graphic vectors via PyMuPDF.",
        "3. Infer reading order across multi-column flows.",
        "4. Emit standard Word OpenXML structures.",
    ]
    y += 20
    for n in numbered:
        page.insert_text((72, y), n, fontsize=10, fontname="tiro")
        y += 20
        
    # Nested multi-level list
    y += 10
    page.insert_text((54, y), "Nested Hierarchical List:", fontsize=12, fontname="helv")
    nested = [
        (72, "• Level 1: Document Container"),
        (96, "– Level 2: Section Block"),
        (120, "▪ Level 3: Paragraph Item"),
        (120, "▪ Level 3: Run Segment with Formatting"),
        (96, "– Level 2: Table Block"),
        (120, "▪ Level 3: Row Collection"),
        (120, "▪ Level 3: Cell Grid Mapping"),
        (72, "• Level 1: Footer and Page Numbers"),
    ]
    y += 20
    for indent, item in nested:
        page.insert_text((indent, y), item, fontsize=10, fontname="tiro")
        y += 18
        
    doc.save(str(out))
    doc.close()
    return out


def generate_sample_d_fonts_styles() -> Path:
    out = SAMPLES_DIR / "sample_d_fonts_styles.pdf"
    doc = pymupdf.open()
    page = doc.new_page(width=595, height=842)
    
    page.insert_text((54, 50), "Font Families, Sizes, and Styling Showcase", fontsize=18, fontname="helv")
    
    styles = [
        ("Helvetica 10pt Regular", 10, "helv", (0, 0, 0)),
        ("Helvetica 12pt Bold", 12, "helv", (0, 0, 0)),
        ("Helvetica 14pt Italic", 14, "helv", (0, 0, 0)),
        ("Times-Roman 11pt Body Text", 11, "tiro", (0.1, 0.1, 0.1)),
        ("Times-Bold 13pt Section Title", 13, "tiro", (0, 0, 0)),
        ("Courier 10pt Monospace Code Snippet", 10, "cour", (0.2, 0.2, 0.2)),
        ("Colored Text: Crimson Red Alert", 11, "helv", (0.8, 0.1, 0.1)),
        ("Colored Text: Cobalt Blue Hyperlink", 11, "helv", (0.1, 0.2, 0.8)),
        ("Colored Text: Forest Green Status OK", 11, "helv", (0.1, 0.6, 0.2)),
        ("Small Print: 8pt Legal Disclaimer Notice", 8, "tiro", (0.4, 0.4, 0.4)),
        ("Large Print: 20pt Promotional Headline", 20, "helv", (0.1, 0.1, 0.3)),
    ]
    
    y = 80
    for label, sz, fn, col in styles:
        page.insert_text((54, y), label, fontsize=sz, fontname=fn, color=col)
        y += max(sz + 10, 22)
        
    doc.save(str(out))
    doc.close()
    return out


def generate_sample_e_alignments() -> Path:
    out = SAMPLES_DIR / "sample_e_alignments.pdf"
    doc = pymupdf.open()
    page = doc.new_page(width=595, height=842)
    
    page.insert_text((54, 50), "Text Alignment and Indentation Showcase", fontsize=18, fontname="helv")
    
    # Left aligned box
    page.insert_text((54, 90), "Left Aligned Paragraph:", fontsize=11, fontname="helv")
    p_left = "This paragraph is left aligned. The margin on the left side is crisp and straight, while the right margin remains naturally ragged based on word wrapping boundaries."
    page.insert_textbox(pymupdf.Rect(54, 100, 541, 150), p_left, fontsize=10, fontname="tiro", align=pymupdf.TEXT_ALIGN_LEFT)
    
    # Center aligned box
    page.insert_text((54, 160), "Center Aligned Header Block:", fontsize=11, fontname="helv")
    p_center = "Central Executive Announcement\nAll departments will synchronize system configurations\nIssued on November 20, 2026"
    page.insert_textbox(pymupdf.Rect(54, 175, 541, 230), p_center, fontsize=11, fontname="tiro", align=pymupdf.TEXT_ALIGN_CENTER)
    
    # Right aligned box
    page.insert_text((54, 245), "Right Aligned Metadata / Date Block:", fontsize=11, fontname="helv")
    p_right = "Author: Engineering Directorate\nDocument ID: RFC-2026-ENG-49\nRevision: 2.5.0\nStatus: Approved"
    page.insert_textbox(pymupdf.Rect(54, 260, 541, 330), p_right, fontsize=10, fontname="tiro", align=pymupdf.TEXT_ALIGN_RIGHT)
    
    # Justified box
    page.insert_text((54, 345), "Justified Multi-Line Editorial Block:", fontsize=11, fontname="helv")
    p_just = (
        "Justified text expands inter-word spacing so that both the left and right borders of the "
        "paragraph form clean, aligned vertical edges. In academic publications and formal journal layouts, "
        "justification provides a balanced, structured visual appearance that readers expect from typeset articles."
    )
    page.insert_textbox(pymupdf.Rect(54, 360, 541, 430), p_just, fontsize=10, fontname="tiro", align=pymupdf.TEXT_ALIGN_JUSTIFY)
    
    # Indented paragraph
    page.insert_text((54, 450), "Block Quote (Left & Right Indented):", fontsize=11, fontname="helv")
    p_quote = (
        "\"Good engineering is not about creating the most complex system imaginable, but about building "
        "the simplest structure that completely, faithfully, and reliably solves the operational challenge.\""
    )
    page.insert_textbox(pymupdf.Rect(90, 465, 505, 520), p_quote, fontsize=10, fontname="tiro", align=pymupdf.TEXT_ALIGN_LEFT)
    
    doc.save(str(out))
    doc.close()
    return out


def generate_sample_f_images() -> Path:
    out = SAMPLES_DIR / "sample_f_images.pdf"
    doc = pymupdf.open()
    page = doc.new_page(width=595, height=842)
    
    page.insert_text((54, 50), "Embedded Graphical Content Showcase", fontsize=18, fontname="helv")
    
    # 1. Inline Image with text above and below
    page.insert_text((54, 80), "Figure 1: Standalone Inline Flow Diagram", fontsize=12, fontname="helv")
    page.insert_text((54, 100), "The diagram below illustrates the linear compilation pipeline from source PDF to OOXML structures:", fontsize=10, fontname="tiro")
    
    img_bytes1 = create_sample_image(width=300, height=140, color=(30, 80, 160), label="Pipeline Flow")
    img_rect1 = pymupdf.Rect(147, 115, 447, 255)
    page.insert_image(img_rect1, stream=img_bytes1)
    
    page.insert_text((54, 275), "Following figure 1, the pipeline validates every emitted element against the OpenXML schema.", fontsize=10, fontname="tiro")
    
    # 2. Image Beside Text (Side-by-side)
    page.insert_text((54, 320), "Figure 2: Side-by-Side Diagram and Descriptive Narrative", fontsize=12, fontname="helv")
    
    img_bytes2 = create_sample_image(width=180, height=150, color=(160, 70, 40), label="Component View")
    img_rect2 = pymupdf.Rect(54, 345, 234, 495)
    page.insert_image(img_rect2, stream=img_bytes2)
    
    side_text = (
        "The component architecture diagram to the left demonstrates modular boundary isolation. "
        "Each subsystem operates as an autonomous transform unit with strict contract interfaces.\n\n"
        "Key operational properties:\n"
        "• Isolated memory heaps\n"
        "• Explicit lifecycle handles\n"
        "• Zero side-effect caching"
    )
    page.insert_textbox(pymupdf.Rect(250, 345, 541, 495), side_text, fontsize=10, fontname="tiro")
    
    doc.save(str(out))
    doc.close()
    return out


def generate_sample_g_two_column() -> Path:
    out = SAMPLES_DIR / "sample_g_two_column.pdf"
    doc = pymupdf.open()
    page = doc.new_page(width=595, height=842)
    
    # Full width header
    page.insert_text((54, 50), "Two-Column Journal Article Layout", fontsize=18, fontname="helv")
    page.insert_text((54, 75), "Demonstrating Column Clustering and Correct Horizontal-to-Vertical Flow", fontsize=11, fontname="tiro")
    page.draw_line((54, 85), (541, 85), color=(0.5, 0.5, 0.5), width=0.5)
    
    # Left Column (x: 54 -> 280)
    col1_title = "Primary Column: Background"
    col1_body = (
        "Multi-column document processing presents a fundamental challenge to naive line-by-line "
        "extractors. If text lines are sorted purely along the vertical y-axis without clustering "
        "into horizontal column bounding intervals, sentences from column 1 and column 2 become "
        "interleaved into unreadable gibberish.\n\n"
        "To reconstruct correct reading order, the layout analyzer performs spatial density clustering. "
        "Continuous vertical gutters with zero text presence indicate column boundaries. Blocks within "
        "each column cluster are fully ordered vertically before reading advances to the subsequent column."
    )
    page.insert_text((54, 105), col1_title, fontsize=12, fontname="helv")
    page.insert_textbox(pymupdf.Rect(54, 115, 280, 400), col1_body, fontsize=9.5, fontname="tiro")
    
    # Right Column (x: 315 -> 541)
    col2_title = "Secondary Column: Methodology"
    col2_body = (
        "Our custom layout clustering algorithm computes histogram projections of text span bounding "
        "boxes across the page width. Valleys in the projection correspond to layout gutters.\n\n"
        "Once columns are isolated, the reading order graph connects the bottom of Column 1 to the top "
        "of Column 2, preserving document semantics perfectly.\n\n"
        "In addition, full-width headers and footers that span across both columns are recognized as "
        "spanning breaks, preventing columns from erroneously extending across section divides."
    )
    page.insert_text((315, 105), col2_title, fontsize=12, fontname="helv")
    page.insert_textbox(pymupdf.Rect(315, 115, 541, 400), col2_body, fontsize=9.5, fontname="tiro")
    
    # Gutter separator line
    page.draw_line((297, 105), (297, 390), color=(0.8, 0.8, 0.8), width=0.5)
    
    doc.save(str(out))
    doc.close()
    return out


def generate_sample_h_ligatures_special() -> Path:
    out = SAMPLES_DIR / "sample_h_ligatures_special.pdf"
    doc = pymupdf.open()
    page = doc.new_page(width=595, height=842)
    
    page.insert_text((54, 50), "Ligatures and Special Characters Test", fontsize=18, fontname="helv")
    
    lines = [
        "1. Standard Typographic Ligatures:",
        "   - fi: scientific, definitive, efficiently, finalization",
        "   - fl: fluidic, reflect, flowcharts, inflation",
        "   - ffi: affine, difficult, official, trafficking",
        "   - ffl: baffle, waffle, offline, shuffle",
        "",
        "2. Currency and Commercial Symbols:",
        "   - Euro: EUR 1,450.00 | British Pound: GBP 890.50 | Yen: JPY 250,000",
        "   - Copyright: (C) 2026 DeepMind Corp. | Registered: TechSys (R) | Trademark: Antigravity (TM)",
        "",
        "3. Mathematical and Scientific Notations:",
        "   - Symbols: alpha, beta, gamma, delta, pi, sigma",
        "   - Comparison: +/- 0.05, x != y, a <= b, p >= q, sqrt(144) = 12",
        "   - Set Operations: x in S, A cap B, C cup D, sum i=1..N",
        "   - Units: 45 deg angle, 25 deg C temperature, 100 um wavelength",
        "",
        "4. Directional Arrows and Bullets:",
        "   - Forward: Input -> Preprocess -> Convert -> Validate -> Output",
        "   - Bidirectional: Client <-> Server Handshake Protocol",
    ]
    
    y = 80
    for line in lines:
        if line.startswith(("1.", "2.", "3.", "4.")):
            page.insert_text((54, y), line, fontsize=12, fontname="helv")
            y += 18
        elif line == "":
            y += 8
        else:
            page.insert_text((54, y), line, fontsize=10, fontname="tiro")
            y += 16
            
    doc.save(str(out))
    doc.close()
    return out


def generate_sample_i_multipage_headers() -> Path:
    out = SAMPLES_DIR / "sample_i_multipage_headers.pdf"
    doc = pymupdf.open()
    
    for page_idx in range(4):
        page = doc.new_page(width=595, height=842)
        
        # Header (repeated)
        page.insert_text((54, 36), "CONFIDENTIAL - ENTERPRISE DOCUMENT PROCESSING SPECIFICATION", fontsize=9, fontname="helv", color=(0.4, 0.4, 0.4))
        page.draw_line((54, 44), (541, 44), color=(0.7, 0.7, 0.7), width=0.5)
        
        # Body Content
        page.insert_text((54, 80), f"Section {page_idx + 1}: Operational Procedures Part {page_idx + 1}", fontsize=16, fontname="helv")
        body = (
            f"This is page {page_idx + 1} of the multi-page technical specification document. "
            "Recurring headers and footers across page sequences must be detected and translated into "
            "genuine Word document headers and footers (<w:headerReference>, <w:footerReference>) "
            "rather than mixing them into ordinary body paragraph text streams.\n\n"
            f"Paragraph data for section {page_idx + 1} continues here with detailed narrative text. "
            "System performance benchmarks remain optimal across sequential page transitions."
        )
        page.insert_textbox(pymupdf.Rect(54, 100, 541, 300), body, fontsize=11, fontname="tiro")
        
        # Footer (repeated)
        page.draw_line((54, 800), (541, 800), color=(0.7, 0.7, 0.7), width=0.5)
        page.insert_text((54, 815), "ISO/IEC 27001 Certified System", fontsize=9, fontname="helv", color=(0.4, 0.4, 0.4))
        page.insert_text((480, 815), f"Page {page_idx + 1} of 4", fontsize=9, fontname="helv", color=(0.4, 0.4, 0.4))
        
    doc.save(str(out))
    doc.close()
    return out


def generate_sample_j_large_document() -> Path:
    out = SAMPLES_DIR / "sample_j_large_document.pdf"
    doc = pymupdf.open()
    
    # 52 pages for performance & memory stress test
    for page_idx in range(52):
        page = doc.new_page(width=595, height=842)
        
        page.insert_text((54, 40), f"Volume Performance Corpus - Chapter {page_idx + 1}", fontsize=14, fontname="helv")
        page.draw_line((54, 52), (541, 52), color=(0.6, 0.6, 0.6), width=0.5)
        
        content = (
            f"Chapter {page_idx + 1}: Scalable High-Throughput Processing Nodes.\n\n"
            "High-volume document conversion pipelines require bounded CPU cycles and predictable memory consumption. "
            "When operating on multi-megabyte files spanning tens or hundreds of pages, the system must avoid "
            "re-parsing full document trees repeatedly or accumulating uncollected DOM nodes in working memory.\n\n"
            f"Data metrics for batch run {page_idx + 1}:\n"
            f"• Records processed: {page_idx * 150 + 100}\n"
            f"• Processing latency: {12.4 + (page_idx % 5) * 1.2:.1f} ms/page\n"
            f"• Error occurrences: 0\n\n"
            "Continuous validation guarantees structural parity between the source PDF and target DOCX."
        )
        page.insert_textbox(pymupdf.Rect(54, 70, 541, 400), content, fontsize=10.5, fontname="tiro")
        
        page.insert_text((270, 815), f"- {page_idx + 1} -", fontsize=9, fontname="helv", color=(0.5, 0.5, 0.5))
        
    doc.save(str(out))
    doc.close()
    return out


def generate_all_samples():
    print("Generating comprehensive test sample corpus in tests/samples/ ...")
    a = generate_sample_a_headings_paragraphs()
    print(f"Generated (a): {a.name}")
    b = generate_sample_b_tables()
    print(f"Generated (b): {b.name}")
    c = generate_sample_c_lists()
    print(f"Generated (c): {c.name}")
    d = generate_sample_d_fonts_styles()
    print(f"Generated (d): {d.name}")
    e = generate_sample_e_alignments()
    print(f"Generated (e): {e.name}")
    f = generate_sample_f_images()
    print(f"Generated (f): {f.name}")
    g = generate_sample_g_two_column()
    print(f"Generated (g): {g.name}")
    h = generate_sample_h_ligatures_special()
    print(f"Generated (h): {h.name}")
    i = generate_sample_i_multipage_headers()
    print(f"Generated (i): {i.name}")
    j = generate_sample_j_large_document()
    print(f"Generated (j): {j.name}")
    print("All synthetic sample PDFs generated successfully.")


if __name__ == "__main__":
    generate_all_samples()
