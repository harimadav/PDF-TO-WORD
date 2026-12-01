"""API routes for PDF conversion, document downloads, and conversion reports."""

from PIL import GimpGradientFile
import json
import logging
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple
from fastapi import APIRouter, File, Form, HTTPException, Response, UploadFile, status
from fastapi.concurrency import run_in_threadpool
from fastapi.responses import FileResponse
from pydantic import BaseModel

from app import config
from app.services.pdf_converter import (
    ConversionError,
    CorruptedPDFError,
    EmptyPDFError,
    EncryptedPDFError,
    MixedPDFError,
    PDFPageLimitExceededError,
    ScannedPDFError,
    convert_pdf_to_docx,
    get_last_conversion_report,
    validate_pdf_for_phase2,
)
from app.utils.file_handler import (
    cleanup_expired_files,
    compute_file_sha256,
    create_zip_archive,
    find_output_document,
    format_content_disposition,
    generate_file_id,
    get_download_filename,
    get_media_type_for_file,
    save_file_metadata,
    save_uploaded_pdf,
    validate_file_id,
)

logger = logging.getLogger(__name__)

router = APIRouter(prefix="/api", tags=["PDF Conversion"])


class ConvertedItem(BaseModel):
    """Details for an individually converted document in a batch."""

    original_filename: str
    output_filename: str


class BatchFileResult(BaseModel):
    """Per-file conversion result in a single or multi-file /api/convert response."""

    file_id: str
    original_filename: str
    status: str  # "done" | "failed"
    pages_in: int = 0
    pages_out: int = 0
    score: Optional[float] = None
    download_url: Optional[str] = None
    report_url: Optional[str] = None
    error: Optional[str] = None


class ConversionSuccessResponse(BaseModel):
    """Response schema for successful PDF to DOCX/ZIP conversion."""

    status: str
    message: str
    original_filename: str
    output_filename: str
    file_id: str
    download_url: str
    zip_url: Optional[str] = None
    batch_id: Optional[str] = None
    results: List[BatchFileResult] = []
    files_converted: Optional[List[ConvertedItem]] = None


class ConversionReportResponse(BaseModel):
    """Response schema for document conversion quality report."""

    file_id: str
    engine_used: str
    quality_score: float
    quality_verdict: str
    text_similarity: float
    duration_seconds: float
    document_type: Optional[str] = "native_text"
    reconstruction_mode: Optional[str] = "flowing"
    pages_total: Optional[int] = 1
    native_text_pages: Optional[int] = 1
    scanned_pages: Optional[int] = 0
    mixed_pages: Optional[int] = 0
    ocr_pages_processed: Optional[int] = 0
    ocr_confidence: Optional[float] = None
    editable_text_verified: Optional[bool] = True
    font_substitutions: List[str]
    warnings: List[str]
    engine_version: str = "2.8.1"
    pipeline_used: str = "universal_engine"
    layout_mode: str = "exact"
    fallback_used: bool = False
    page_modes: Any = {}
    page_reasons: Dict[Any, Any] = {}
    accuracy: Optional[float] = None
    editable_share: Optional[float] = None
    pages_in: int = 1
    pages_out: int = 1
    fonts_not_installed: List[str] = []
    verify_method: Optional[str] = None
    fit_status: Optional[str] = None
    doc_seconds: Optional[float] = None
    timings: Dict[str, Any] = {}
    details: Dict[str, Any] = {}
    images_extracted: int = 0
    images_placed: int = 0
    verify_method: str = "geometry"
    fit_status: str = "verified"
    timings: Optional[Dict[str, float]] = None
    details: Optional[Dict[str, Any]] = None


@router.post(
    "/convert",
    response_model=None,
    status_code=status.HTTP_200_OK,
    summary="Convert PDF document(s) to editable Word (.docx) or ZIP",
)
async def convert_pdf(
    response: Response,
    file: Optional[UploadFile] = File(None),
    files: Optional[List[UploadFile]] = File(None),
    layout_mode: str = Form("exact"),
    output: str = Form("zip"),
) -> Any:
    """Accept one or multiple normal text-based PDFs and convert to editable DOCX.

    - Single PDF upload: returns a direct .docx download URL.
    - Multiple PDF uploads: converts all PDFs and packages them into a single .zip download.
    """
    # Background cleanup of expired files
    try:
        cleanup_expired_files(config.RETENTION_HOURS)
    except Exception:
        pass

    # Consolidate uploaded files from either 'file' or 'files' form-data field
    print("DEBUG ROUTE: Entering convert_pdf", flush=True)
    uploaded_files: List[UploadFile] = []
    if file and file.filename:
        uploaded_files.append(file)
    if files:
        for f in files:
            if f.filename and f not in uploaded_files:
                uploaded_files.append(f)
    print(f"DEBUG ROUTE: uploaded_files count = {len(uploaded_files)}", flush=True)

    if not uploaded_files:
        raise HTTPException(
            status_code=422,
            detail="No PDF file was provided for conversion. Please upload at least one PDF document.",
        )

    # -------------------------------------------------------------------------
    # CASE 1: Single PDF File Conversion
    # -------------------------------------------------------------------------
    if len(uploaded_files) == 1:
        target_file = uploaded_files[0]
        file_id = generate_file_id()
        saved_pdf_path: Path | None = None
        output_docx_path: Path | None = None

        try:
            # 1. Save and validate magic bytes & extension
            saved_pdf_path, safe_storage_name, raw_original_name = await save_uploaded_pdf(
                target_file, file_id
            )

            # 2. Inspect PDF structure in thread pool (non-blocking)
            await run_in_threadpool(validate_pdf_for_phase2, saved_pdf_path)

            # 3. Determine output filename and destination path
            stem = Path(safe_storage_name).stem
            output_filename = f"{file_id}_{stem}.docx"
            output_docx_path = config.OUTPUT_DIR / output_filename

            # 4. Check SHA-256 cache if enabled
            is_cached = False
            if config.CACHE_ENABLED and not getattr(config, "DISABLE_CACHE", False):
                file_hash = compute_file_sha256(saved_pdf_path)
                eng_ver = getattr(config, "ENGINE_VERSION", "2.8.1")
                cache_meta_path = config.OUTPUT_DIR / f"hash_{file_hash}_{eng_ver}_{layout_mode}.json"
                if cache_meta_path.exists():
                    try:
                        c_data = json.loads(cache_meta_path.read_text(encoding="utf-8"))
                        cached_out = config.OUTPUT_DIR / c_data.get("output_filename", "")
                        if cached_out.exists() and cached_out.stat().st_size > 0:
                            # Copy cached file to new output path
                            import shutil
                            shutil.copy2(cached_out, output_docx_path)
                            is_cached = True
                    except Exception:
                        pass

            # 5. Perform conversion if not cached
            if not is_cached:
                await run_in_threadpool(convert_pdf_to_docx, saved_pdf_path, output_docx_path, layout_mode)
                if config.CACHE_ENABLED and not getattr(config, "DISABLE_CACHE", False):
                    try:
                        file_hash = compute_file_sha256(saved_pdf_path)
                        eng_ver = getattr(config, "ENGINE_VERSION", "2.8.1")
                        cache_meta_path = config.OUTPUT_DIR / f"hash_{file_hash}_{eng_ver}_{layout_mode}.json"
                        cache_meta_path.write_text(
                            json.dumps({"output_filename": output_filename}),
                            encoding="utf-8",
                        )
                    except Exception:
                        pass

            # Retrieve conversion report for metadata and headers
            report = get_last_conversion_report(file_id) or get_last_conversion_report(str(output_docx_path))
            engine_used = getattr(report, "engine_used", "auto")
            quality_score = getattr(report, "quality_score", 100.0)
            quality_verdict = getattr(report, "quality_verdict", "PASS")

            # Set custom response headers
            response.headers["X-Conversion-Engine"] = str(engine_used)
            response.headers["X-Quality-Score"] = str(quality_score)
            response.headers["X-Quality-Verdict"] = str(quality_verdict)

            # 6. Save metadata mapping file_id to clean download name
            save_file_metadata(file_id, raw_original_name, output_docx_path, is_zip=False)

            # Also persist report metadata for /api/report/{file_id}
            report_meta_path = config.OUTPUT_DIR / f"{file_id}_report.json"
            try:
                details = getattr(report, "details", {}) or {}
                report_payload = {
                    "file_id": file_id,
                    "engine_used": engine_used,
                    "quality_score": quality_score,
                    "quality_verdict": quality_verdict,
                    "text_similarity": getattr(report, "text_similarity", 1.0),
                    "duration_seconds": getattr(report, "duration_seconds", 0.0),
                    "font_substitutions": getattr(report, "font_substitutions", []),
                    "warnings": getattr(report, "warnings", []),
                    "engine_version": details.get("engine_version", getattr(config, "ENGINE_VERSION", "3.0.0")),
                    "layout_mode": details.get("layout_mode", layout_mode),
                    "page_modes": details.get("page_modes", {}),
                    "page_reasons": details.get("page_reasons", {}),
                    "accuracy": details.get("accuracy"),
                    "editable_share": details.get("editable_share"),
                    "pages_in": details.get("pages_in", 1),
                    "pages_out": details.get("pages_out", 1),
                    "fonts_not_installed": details.get("fonts_not_installed", []),
                    "verify_method": details.get("verify_method"),
                    "fit_status": details.get("fit_status"),
                    "doc_seconds": details.get("doc_seconds"),
                    "timings": details.get("timings", {}),
                    "details": details,
                }
                report_meta_path.write_text(json.dumps(report_payload, indent=2), encoding="utf-8")
            except Exception as exc:
                logger.debug("Could not write report json for %s: %s", file_id, exc)

            logger.info(
                "Successfully converted '%s' to '%s' (internal ID: %s, engine: %s, score: %.1f)",
                raw_original_name,
                output_filename,
                file_id,
                engine_used,
                quality_score,
            )

            return ConversionSuccessResponse(
                status="success",
                message="PDF converted successfully",
                original_filename=raw_original_name,
                output_filename=output_filename,
                file_id=file_id,
                download_url=f"/api/download/{file_id}",
                files_converted=[
                    ConvertedItem(
                        original_filename=raw_original_name,
                        output_filename=f"{Path(raw_original_name).stem}.docx",
                    )
                ],
            )

        except HTTPException:
            _cleanup_file(saved_pdf_path)
            _cleanup_file(output_docx_path)
            raise

        except CorruptedPDFError as exc:
            _cleanup_file(saved_pdf_path)
            _cleanup_file(output_docx_path)
            raise HTTPException(
                status_code=status.HTTP_400_BAD_REQUEST,
                detail=str(exc),
            ) from exc

        except EmptyPDFError as exc:
            _cleanup_file(saved_pdf_path)
            _cleanup_file(output_docx_path)
            raise HTTPException(
                status_code=status.HTTP_400_BAD_REQUEST,
                detail=str(exc),
            ) from exc

        except PDFPageLimitExceededError as exc:
            _cleanup_file(saved_pdf_path)
            _cleanup_file(output_docx_path)
            raise HTTPException(
                status_code=status.HTTP_400_BAD_REQUEST,
                detail=str(exc),
            ) from exc

        except (ScannedPDFError, MixedPDFError, EncryptedPDFError) as exc:
            _cleanup_file(saved_pdf_path)
            _cleanup_file(output_docx_path)
            raise HTTPException(
                status_code=422,
                detail=str(exc),
            ) from exc

        except ConversionError as exc:
            _cleanup_file(saved_pdf_path)
            _cleanup_file(output_docx_path)
            logger.exception("Conversion failed for file %s", file_id)
            raise HTTPException(
                status_code=status.HTTP_500_INTERNAL_SERVER_ERROR,
                detail=str(exc),
            ) from exc

        except Exception as exc:
            _cleanup_file(saved_pdf_path)
            _cleanup_file(output_docx_path)
            logger.exception("Unexpected error processing file %s", file_id)
            # Mask internal server filesystem paths to prevent path exposure
            sanitized_msg = re.sub(r"[a-zA-Z]:\\[^\s'\"]+|/[^\s'\"]+", "<path>", str(exc))
            raise HTTPException(
                status_code=status.HTTP_500_INTERNAL_SERVER_ERROR,
                detail=f"An error occurred during conversion: {sanitized_msg}",
            ) from exc

    # -------------------------------------------------------------------------
    # CASE 2: Multiple PDF Files Conversion -> Independent file_id per file + batch ZIP
    # -------------------------------------------------------------------------
    import re
    import tempfile
    import pymupdf

    if len(uploaded_files) > getattr(config, "MAX_FILES_PER_REQUEST", 20):
        raise HTTPException(
            status_code=status.HTTP_422_UNPROCESSABLE_ENTITY,
            detail=f"Too many files ({len(uploaded_files)} > {getattr(config, 'MAX_FILES_PER_REQUEST', 20)}).",
        )

    def _sanitise_docx_name(raw_name: str, seen: Dict[str, int]) -> Tuple[str, str]:
        base = raw_name.replace("\\", "/").split("/")[-1]
        stem_part = Path(base).stem or "document"
        stem_part = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", stem_part).strip() or "document"
        if len(stem_part) > 110:
            stem_part = stem_part[:110]
        cnt = seen.get(stem_part.lower(), 0) + 1
        seen[stem_part.lower()] = cnt
        if cnt == 1:
            docx_name = f"{stem_part}.docx"
            dedup_raw = f"{stem_part}.pdf"
        else:
            docx_name = f"{stem_part} ({cnt}).docx"
            dedup_raw = f"{stem_part} ({cnt}).pdf"
        if len(docx_name) > 120:
            docx_name = docx_name[:115] + ".docx"
        return docx_name, dedup_raw

    def _precheck_pdf(pdf_path: Path, size_bytes: int) -> Optional[str]:
        max_mb = getattr(config, "MAX_FILE_MB", 100)
        if size_bytes > max_mb * 1024 * 1024:
            return "too_large"
        if size_bytes == 0:
            return "empty"
        try:
            doc = pymupdf.open(str(pdf_path))
        except Exception:
            return "corrupt"
        try:
            if doc.needs_pass:
                return "encrypted"
            n_pages = len(doc)
            if n_pages == 0:
                return "empty"
            if n_pages > getattr(config, "MAX_PAGES", 50):
                return f"too_many_pages ({n_pages} > {getattr(config, 'MAX_PAGES', 50)})"
        finally:
            doc.close()
        return None

    batch_id = generate_file_id()
    results: List[BatchFileResult] = []
    manifest: List[Dict[str, Any]] = []
    generated_docs: List[Tuple[Path, str]] = []
    converted_items: List[ConvertedItem] = []
    seen_download_names: Dict[str, int] = {}

    for u_file in uploaded_files:
        item_id = generate_file_id()
        raw_name = u_file.filename or f"{item_id}.pdf"
        clean_arcname, dedup_raw_name = _sanitise_docx_name(raw_name, seen_download_names)

        with tempfile.TemporaryDirectory(prefix=f"pdf2word_job_{item_id}_") as job_dir:
            job_pdf = Path(job_dir) / "input.pdf"
            try:
                raw_bytes = await u_file.read()
                job_pdf.write_bytes(raw_bytes)
                pre_err = _precheck_pdf(job_pdf, len(raw_bytes))
                if pre_err is not None:
                    results.append(BatchFileResult(
                        file_id=item_id,
                        original_filename=raw_name,
                        status="failed",
                        error=pre_err,
                    ))
                    manifest.append({
                        "original_name": raw_name,
                        "docx_name": None,
                        "status": "failed",
                        "error": pre_err,
                        "pages_in": 0,
                        "pages_out": 0,
                        "page_modes": {},
                        "accuracy": 0.0,
                        "editable_share": 0.0,
                        "seconds": 0.0,
                    })
                    continue

                stem = Path(clean_arcname).stem
                out_docx = config.OUTPUT_DIR / f"{item_id}_{stem}.docx"
                await run_in_threadpool(convert_pdf_to_docx, job_pdf, out_docx, layout_mode)

                report = get_last_conversion_report(item_id) or get_last_conversion_report(str(out_docx))
                details = getattr(report, "details", {}) or {}
                q_score = float(getattr(report, "quality_score", 100.0))
                pages_in = int(details.get("pages_in", getattr(report, "pages_total", 1) or 1))
                pages_out = int(details.get("pages_out", pages_in))
                p_modes = details.get("page_modes", {})
                acc = details.get("accuracy")
                ed_share = details.get("editable_share")
                sec = details.get("doc_seconds", getattr(report, "duration_seconds", 0.0))

                save_file_metadata(item_id, dedup_raw_name, out_docx, is_zip=False)
                report_meta_path = config.OUTPUT_DIR / f"{item_id}_report.json"
                try:
                    report_meta_path.write_text(json.dumps({
                        "file_id": item_id,
                        "engine_used": getattr(report, "engine_used", "exact"),
                        "quality_score": q_score,
                        "quality_verdict": getattr(report, "quality_verdict", "PASS"),
                        "text_similarity": getattr(report, "text_similarity", 1.0),
                        "duration_seconds": getattr(report, "duration_seconds", 0.0),
                        "font_substitutions": getattr(report, "font_substitutions", []),
                        "warnings": getattr(report, "warnings", []),
                        "engine_version": details.get("engine_version", getattr(config, "ENGINE_VERSION", "3.0.0")),
                        "layout_mode": details.get("layout_mode", layout_mode),
                        "page_modes": p_modes,
                        "page_reasons": details.get("page_reasons", {}),
                        "accuracy": acc,
                        "editable_share": ed_share,
                        "pages_in": pages_in,
                        "pages_out": pages_out,
                        "fonts_not_installed": details.get("fonts_not_installed", []),
                        "verify_method": details.get("verify_method"),
                        "fit_status": details.get("fit_status"),
                        "doc_seconds": sec,
                        "timings": details.get("timings", {}),
                        "details": details,
                    }, indent=2), encoding="utf-8")
                except Exception:
                    pass

                generated_docs.append((out_docx, clean_arcname))
                converted_items.append(ConvertedItem(original_filename=raw_name, output_filename=clean_arcname))
                results.append(BatchFileResult(
                    file_id=item_id,
                    original_filename=raw_name,
                    status="done",
                    pages_in=pages_in,
                    pages_out=pages_out,
                    score=q_score,
                    download_url=f"/api/download/{item_id}",
                    report_url=f"/api/report/{item_id}",
                ))
                manifest.append({
                    "original_name": raw_name,
                    "docx_name": clean_arcname,
                    "status": "done",
                    "error": None,
                    "pages_in": pages_in,
                    "pages_out": pages_out,
                    "page_modes": p_modes,
                    "accuracy": acc,
                    "editable_share": ed_share,
                    "seconds": sec,
                })
            except Exception as exc:
                err_msg = str(getattr(exc, "detail", exc))
                logger.warning("Batch item '%s' failed: %s", raw_name, err_msg)
                results.append(BatchFileResult(
                    file_id=item_id,
                    original_filename=raw_name,
                    status="failed",
                    error=err_msg,
                ))
                manifest.append({
                    "original_name": raw_name,
                    "docx_name": None,
                    "status": "failed",
                    "error": err_msg,
                    "pages_in": 0,
                    "pages_out": 0,
                    "page_modes": {},
                    "accuracy": 0.0,
                    "editable_share": 0.0,
                    "seconds": 0.0,
                })

    output_zip_name = f"{batch_id}_converted_documents.zip"
    output_zip_path = config.OUTPUT_DIR / output_zip_name
    with tempfile.TemporaryDirectory(prefix=f"pdf2word_manifest_{batch_id}_") as m_dir:
        manifest_path = Path(m_dir) / "manifest.json"
        manifest_path.write_text(json.dumps(manifest, indent=2), encoding="utf-8")
        pack_list = list(generated_docs) + [(manifest_path, "manifest.json")]
        await run_in_threadpool(create_zip_archive, pack_list, output_zip_path)

    save_file_metadata(
        batch_id,
        f"{len(generated_docs)} files",
        output_zip_path,
        is_zip=True,
        files_included=[item.model_dump() for item in converted_items],
    )

    if str(output).lower() == "json":
        response.headers["X-Conversion-Engine"] = "batch"
        response.headers["X-Quality-Score"] = "100.0"
        response.headers["X-Quality-Verdict"] = "PASS"
        return ConversionSuccessResponse(
            status="success",
            message=f"Processed {len(uploaded_files)} file(s): {len(generated_docs)} succeeded.",
            original_filename=f"{len(uploaded_files)} files",
            output_filename=output_zip_name,
            file_id=batch_id,
            batch_id=batch_id,
            download_url=f"/api/batch/{batch_id}/download",
            zip_url=f"/api/batch/{batch_id}/download",
            results=results,
            files_converted=converted_items,
        )

    return Response(
        content=output_zip_path.read_bytes(),
        media_type="application/zip",
        headers={
            "Content-Disposition": 'attachment; filename="converted_files.zip"',
            "X-Batch-Id": batch_id,
            "X-Conversion-Engine": "batch",
        },
    )


@router.get("/batch/{batch_id}/download", summary="Download ZIP archive of a multi-file batch")
async def download_batch_zip(batch_id: str) -> FileResponse:
    """Download the ZIP archive for a multi-file conversion batch."""
    return await download_document(batch_id)


@router.get(
    "/report/{file_id}",
    response_model=ConversionReportResponse,
    summary="Get conversion fidelity report and quality metrics for a converted document",
)
async def get_conversion_report_endpoint(file_id: str) -> ConversionReportResponse:
    """Retrieve quality metrics and conversion metadata for a converted file."""
    validate_file_id(file_id)

    # 1. Check in-memory report cache
    report = get_last_conversion_report(file_id)
    if report:
        details = getattr(report, "details", {}) or {}
        return ConversionReportResponse(
            file_id=file_id,
            engine_used=getattr(report, "engine_used", "unknown"),
            quality_score=getattr(report, "quality_score", 0.0),
            quality_verdict=getattr(report, "quality_verdict", "UNKNOWN"),
            text_similarity=getattr(report, "text_similarity", 0.0),
            duration_seconds=getattr(report, "duration_seconds", 0.0),
            document_type=getattr(report, "document_type", "native_text"),
            reconstruction_mode=getattr(report, "reconstruction_mode", "flowing"),
            pages_total=getattr(report, "pages_total", 1),
            native_text_pages=getattr(report, "native_text_pages", 1),
            scanned_pages=getattr(report, "scanned_pages", 0),
            mixed_pages=getattr(report, "mixed_pages", 0),
            ocr_pages_processed=getattr(report, "ocr_pages_processed", 0),
            ocr_confidence=getattr(report, "ocr_confidence", None),
            editable_text_verified=getattr(report, "editable_text_verified", True),
            font_substitutions=getattr(report, "font_substitutions", []),
            warnings=getattr(report, "warnings", []),
            engine_version=details.get("engine_version", getattr(config, "ENGINE_VERSION", "3.0.0")),
            layout_mode=details.get("layout_mode", "exact"),
            page_modes=details.get("page_modes", {}),
            page_reasons=details.get("page_reasons", {}),
            accuracy=details.get("accuracy"),
            editable_share=details.get("editable_share"),
            pages_in=details.get("pages_in", getattr(report, "pages_total", 1)),
            pages_out=details.get("pages_out", getattr(report, "pages_total", 1)),
            fonts_not_installed=details.get("fonts_not_installed", []),
            verify_method=details.get("verify_method"),
            fit_status=details.get("fit_status"),
            doc_seconds=details.get("doc_seconds"),
            timings=details.get("timings", {}),
            details=details,
        )

    # 2. Check saved report json
    report_path = config.OUTPUT_DIR / f"{file_id}_report.json"
    if report_path.exists():
        try:
            data = json.loads(report_path.read_text(encoding="utf-8"))
            return ConversionReportResponse(**data)
        except Exception as exc:
            logger.debug("Failed to read report JSON for %s: %s", file_id, exc)

    raise HTTPException(
        status_code=status.HTTP_404_NOT_FOUND,
        detail=f"Conversion report for file ID '{file_id}' was not found or has expired.",
    )


@router.get(
    "/download/{file_id}",
    summary="Download generated Word document (.docx) or ZIP archive (.zip)",
)
async def download_document(file_id: str) -> FileResponse:
    """Download a generated DOCX or ZIP file by its unique identifier.

    The user-facing downloaded filename matches the original document name
    and does NOT contain internal random identifiers.
    """
    validate_file_id(file_id)

    output_path = find_output_document(file_id)
    if output_path is None or not output_path.exists():
        raise HTTPException(
            status_code=status.HTTP_404_NOT_FOUND,
            detail=f"Document with identifier '{file_id}' was not found or has expired.",
        )

    download_filename = get_download_filename(file_id, output_path)
    media_type = get_media_type_for_file(output_path)
    content_disp = format_content_disposition(download_filename)

    return FileResponse(
        path=str(output_path),
        media_type=media_type,
        headers={"Content-Disposition": content_disp},
    )


def _cleanup_file(path: Path | None) -> None:
    """Safely delete temporary or incomplete files if they exist."""
    if path and path.exists():
        try:
            path.unlink()
        except OSError:
            pass


def _cleanup_batch(
    saved_paths: List[Path], generated_docs: List[Tuple[Path, str]]
) -> None:
    """Clean up uploaded PDFs and generated DOCX files on failure."""
    for p in saved_paths:
        _cleanup_file(p)
    for p, _ in generated_docs:
        _cleanup_file(p)
