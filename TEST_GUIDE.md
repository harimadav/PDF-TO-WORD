# PDF-to-Word Converter — User Test Guide

## (a) Start the Server
```powershell
cd "c:\COLLEGE PROJECTS\PDF TO WORD"
.\venv\Scripts\python.exe -m uvicorn app.main:app --host 127.0.0.1 --port 8000
```

## (b) Postman Steps
1. **Single PDF:**
   - Method: `POST` `http://127.0.0.1:8000/api/convert`
   - Body -> `form-data`: key `file` (type **File**), select your `.pdf`
   - Optional: key `layout_mode` = `exact` (default)
   - Click **Send**. Response is JSON with `download_url` and `report_url`.
2. **Multiple PDFs (ZIP):**
   - Method: `POST` `http://127.0.0.1:8000/api/convert`
   - Body -> `form-data`: key `files` (type **File**), repeat `files` for each `.pdf`
   - Click **Send and Download** to save `converted_files.zip` (or add `output` = `json` to get JSON links + `zip_url`).

## (c) `curl` Equivalents
Single PDF:
```bash
curl -X POST http://127.0.0.1:8000/api/convert -F "file=@sample.pdf"
```
Multiple PDFs (ZIP):
```bash
curl -X POST http://127.0.0.1:8000/api/convert -F "files=@a.pdf" -F "files=@b.pdf" -o converted_files.zip
```

## (d) Reading `manifest.json`
Inside `converted_files.zip`, `manifest.json` lists one object per uploaded file:
`{ original_name, docx_name, status, error, pages_in, pages_out, page_modes, accuracy, editable_share, seconds }`.
Failed files (e.g. `corrupt`, `encrypted`, `empty`, `too_many_pages (51 > 50)`, `too_large`) have `status: "failed"`, `docx_name: null`, and `error` populated.

## (e) Verifying Page Count & Opening in Microsoft Word
- Check `pages_out == pages_in` in `manifest.json` or `GET /api/report/{file_id}`.
- Open the `.docx` in Microsoft Word and inspect: text colour (e.g. blue headings), images, tables, and page numbers.

## (f) Understanding `V` Pages (`page_modes`)
- `GET /api/report/{file_id}` (and `manifest.json`) reports `page_modes` (`"F"` = editable positioned frames, `"V"` = visual fallback).
- On a `"V"` page, a full-page PNG is placed on top of hidden (`w:vanish`) text. To edit a `"V"` page in Word, click and delete the top picture.

## (g) Known Limitations
- `"V"` pages are not directly editable without deleting the overlay image.
- Fonts not installed on the machine are substituted during LibreOffice verification.
- Documents with a high share of `"V"` pages produce larger `.docx` files.
- Formulas/scans were verified on synthetic fixtures; real Microsoft Word rendering is not automated in this test suite.

## (h) Visual Gallery
See [reports/visual/index.md](reports/visual/index.md) for side-by-side PDF vs rendered DOCX comparisons.
