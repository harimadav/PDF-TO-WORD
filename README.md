# Intelligent PDF-to-Word Converter — Production Release (v1.0.0)

An enterprise-ready Python and FastAPI backend service engineered to convert complex PDF documents into genuinely editable Microsoft Word (`.docx`) files with layout, typography, table, image, diagram, and section fidelity.

---

## 1. Architecture & Pipeline Overview

The service features a modular, document-independent OpenXML conversion engine backed by document intelligence and dual-engine OCR:

```
[Uploaded PDF]
      │
      ▼
1. Security & Validation Gate
   ├── Magic bytes (%PDF-) & file extension validation
   ├── Size limit (<= 50 MB) & path traversal prevention
   └── Corrupted / Encrypted / Empty PDF detection
      │
      ▼
2. Document Intelligence & Classification
   ├── Page-level classification (Native, Scanned, Mixed)
   └── OCR requirement determination
      │
      ▼
3. Extraction & Reconstruction Pipeline
   ├── Native text line & span extraction (character-weighted baseline)
   ├── PaddleOCR / RapidOCR fallback for scanned pages & embedded diagrams
   ├── Table detection, cell merging, padding, alignment, and repeated headers
   ├── Vector graphic clustering (flowcharts, diagrams) & raster image extraction
   ├── Multi-column gutter analysis & Word continuous section breaks (<w:cols>)
   └── Cross-page running header/footer normalization (Word section headers/footers)
      │
      ▼
4. OpenXML DOCX Generation & Quality Gate
   ├── Native Word document generation (docx_writer.py)
   ├── Similarity & structural quality gate evaluation
   └── Automated enhanced fallback (pdf2docx) if custom threshold fails
      │
      ▼
[Generated .docx / .zip Download]
```

---

## 2. Key Capabilities by Engineering Phase

- **Phase 1 — High-Performance Local OCR:**
  - CPU-optimized PaddleOCR integration with RapidOCR fallback.
  - Zero external cloud dependencies; all processing remains 100% local.
- **Phase 2 — Document Classification & Routing:**
  - Automated detection of digital native, purely scanned, and mixed-content pages.
  - Spatial deduplication prevents duplicate text between native layers and OCR boxes.
- **Phase 3 — Heading Classification & Typography:**
  - 3-level heading hierarchy (`Heading 1`, `Heading 2`, `Heading 3`) populating the Word navigation pane.
  - Character-weighted font sizing immune to PDF font-jitter.
  - OpenXML native bullet lists with hanging indents (`w:numPr`).
  - Mid-sentence paragraph re-wrapping and colon-separated intro detection.
- **Phase 4 — Table Extraction & Reconstruction:**
  - PyMuPDF tables with `refine=True` and multiline `<br/>` conversion.
  - Exact cell merging, column widths, and cell padding (`w:tcMar`).
  - OpenXML repeated header rows (`w:tblHeader`) and row-split prevention (`w:cantSplit`).
  - Typographic cell alignment (numbers right, codes/tags center, text left).
- **Phase 5 — Image & Diagram Preservation:**
  - Vector diagram clustering for flowcharts, decision trees, and schemas.
  - Bidirectional image-caption binding (`keep_with_next`) prevents orphaned figures.
  - Proportional dual-constraint aspect ratio scaling (width & height).
  - Background image filtering separates canvas scans from inline graphics.
- **Phase 6 — Column Layout, Margins & Section Fidelity:**
  - Gutter-crossing detection separates full-width titles from column flows.
  - Native Word continuous sections (`<w:cols w:num="2" w:space="720"/>`) and column breaks (`<w:br w:type="column"/>`).
  - Orientation transitions (Portrait vs Landscape) via `NEW_PAGE` section breaks without empty pages.
  - Dynamic margins clamped between 28.8 pt (0.4 in) and 72.0 pt (1.0 in).
  - Running headers and footers placed in Word native `section.header`/`footer`, removing duplicate headings from body text.
  - Multi-line text justification (`WD_PARAGRAPH_ALIGNMENT.JUSTIFY`) and block quote indentation.
- **Phase 7 — Production Hardening & Reliability:**
  - Defense-in-depth against path traversal and malicious filenames.
  - Memory-bounded LRU report caching.
  - Strict resource cleanup and file handle management on Windows.
  - Internal error and filesystem path masking.

---

## 3. API Reference

### Health Check
- **`GET /`** — Welcome message and service status.
- **`GET /health`** — Operational health check:
  ```json
  {
    "status": "healthy",
    "service": "PDF-to-Word Converter API"
  }
  ```

### Document Conversion
- **`POST /api/convert`** — Accepts `multipart/form-data`:
  - `file`: Single PDF file $\rightarrow$ returns direct `.docx` download URL.
  - `files`: Multiple PDF files $\rightarrow$ batch-converts and packages into a single `.zip` archive.
  - **Headers returned:**
    - `X-Conversion-Engine`: `custom`, `pdf2docx_enhanced`, or `batch`
    - `X-Quality-Score`: Float 0.0–100.0
    - `X-Quality-Verdict`: `PASS` or `WARN`
  - **Response body:**
    ```json
    {
      "status": "success",
      "message": "PDF converted successfully",
      "original_filename": "Document.pdf",
      "output_filename": "abc123_Document.docx",
      "file_id": "abc123",
      "download_url": "/api/download/abc123",
      "files_converted": [
        {
          "original_filename": "Document.pdf",
          "output_filename": "Document.docx"
        }
      ]
    }
    ```

### Document Download
- **`GET /api/download/{file_id}`** — Streams the converted `.docx` or `.zip` file.
  - Compliant with RFC 6266 / RFC 5987 `Content-Disposition`.
  - Preserves original clean filename without server-side identifiers.

### Quality Report
- **`GET /api/report/{file_id}`** — Retrieves quality metrics, text similarity, page classification breakdown, and font substitutions.

---

## 4. Local Installation & Setup

### Prerequisites
- Python 3.12 (or 3.10+)
- Microsoft C++ Build Tools (for native dependencies if compiling from source)

### Installation Steps

1. **Clone the repository and navigate to the project directory:**
   ```bash
   cd "c:\COLLEGE PROJECTS\PDF TO WORD"
   ```

2. **Create and activate a virtual environment:**
   ```bash
   python -m venv venv
   .\venv\Scripts\activate   # On Windows
   # source venv/bin/activate  # On Linux/macOS
   ```

3. **Install dependencies:**
   ```bash
   pip install -r requirements.txt
   ```

4. **Configure environment:**
   ```bash
   copy .env.example .env
   ```

5. **Start the FastAPI backend server:**
   ```bash
   python -m uvicorn app.main:app --host 127.0.0.1 --port 8000 --reload
   ```
   The interactive API documentation will be available at:
   - Swagger UI: `http://127.0.0.1:8000/docs`
   - ReDoc: `http://127.0.0.1:8000/redoc`

---

## 5. Running the Test Suite

The project includes targeted unit tests for each engineering phase and a consolidated cross-phase regression suite:

```bash
# Run all unit and regression tests across all phases
pytest tests/ -v

# Run targeted Phase 7 tests
pytest tests/test_phase7_targeted.py -v
```

---

## 6. Configuration Parameters (`.env`)

| Variable | Default | Description |
| :--- | :--- | :--- |
| `APP_TITLE` | `Intelligent PDF-to-Word Converter` | Application title |
| `HOST` | `127.0.0.1` | Server host bind |
| `PORT` | `8000` | Server port bind |
| `UPLOAD_DIR` | `uploads` | Storage directory for temporary uploads |
| `OUTPUT_DIR` | `outputs` | Storage directory for generated documents |
| `MAX_FILE_SIZE_BYTES` | `52428800` (50 MB) | Maximum permitted file upload size |
| `MAX_PAGES` | `100` | Maximum page count per document |
| `ENGINE_MODE` | `auto` | Engine selection: `auto`, `custom`, `pdf2docx` |
| `QUALITY_GATE_ENABLED`| `True` | Automatically triggers fallback if score < 70% |
| `OCR_ENABLED` | `True` | Enables OCR for scanned/mixed pages |
| `OCR_DPI` | `150` | Resolution for OCR rendering |
| `PADDLE_OCR_ENABLED` | `True` | Enables local PaddleOCR engine |
| `RETENTION_HOURS` | `24` | Auto-cleanup retention threshold |
| `CACHE_ENABLED` | `True` | SHA-256 result caching for repeat conversions |
