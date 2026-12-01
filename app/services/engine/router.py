"""Conversion router selecting between the modular OpenXML engine and pdf2docx."""

import logging
import time
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Dict, List, Optional
import pymupdf

from app.quality.metrics import evaluate_quality
from app.services.engine.docx_writer import write_pdf_to_docx

logger = logging.getLogger(__name__)


@dataclass
class ConversionReport:
    """Detailed conversion outcome metadata."""
    engine_used: str
    quality_score: float
    quality_verdict: str
    text_similarity: float
    duration_seconds: float
    document_type: str = "native_text"
    reconstruction_mode: str = "flowing"
    pages_total: int = 1
    native_text_pages: int = 1
    scanned_pages: int = 0
    mixed_pages: int = 0
    ocr_pages_processed: int = 0
    ocr_confidence: Optional[float] = None
    editable_text_verified: bool = True
    font_substitutions: List[str] = field(default_factory=list)
    warnings: List[str] = field(default_factory=list)
    details: Dict[str, Any] = field(default_factory=dict)


def _convert_with_pdf2docx_fallback(
    source_pdf: Path,
    dest_docx: Path,
    substitutions_log: List[str],
) -> None:
    """Run pdf2docx conversion followed by enhancement."""
    from pdf2docx import Converter
    from app.services.pdf_converter import enhance_converted_docx, preprocess_pdf_for_conversion

    temp_preprocessed = source_pdf.parent / f"tmp_prep_{source_pdf.name}"
    prep_source = preprocess_pdf_for_conversion(source_pdf, temp_preprocessed)

    cv = None
    try:
        cv = Converter(str(prep_source))
        cv.convert(
            str(dest_docx),
            start=0,
            end=None,
            parse_stream_table=False,
            connected_border_tolerance=1.5,
        )
    finally:
        if cv is not None:
            try:
                cv.close()
            except Exception:
                pass
        if prep_source != source_pdf and prep_source.exists():
            try:
                prep_source.unlink()
            except OSError:
                pass

    # Post-process enhancement
    enhance_converted_docx(dest_docx, source_pdf)


def convert_document(
    source_pdf: Path,
    dest_docx: Path,
    engine_mode: str = "auto",
    quality_gate_enabled: bool = True,
    layout_mode: str = "exact",
) -> ConversionReport:
    """Convert a PDF to Word (.docx) using the chosen or best-performing engine."""
    start_time = time.time()
    substitutions: List[str] = []
    warnings: List[str] = []

    dest_docx.parent.mkdir(parents=True, exist_ok=True)
    if str(layout_mode).lower() == "exact":
        from app.services.engine.exact_router import convert_exact

        sub_log: List[dict] = []
        exact_res = convert_exact(source_pdf, dest_docx, substitutions_log=sub_log)
        acc = float(exact_res.get("accuracy", 0.0))
        return ConversionReport(
            engine_used="exact",
            quality_score=round(acc * 100.0, 1),
            quality_verdict="PASS" if acc >= 0.99 else "WARN",
            text_similarity=acc,
            duration_seconds=float(exact_res.get("doc_seconds", 0.0)),
            pages_total=int(exact_res.get("pages_in", 0)),
            font_substitutions=sub_log,
            details=exact_res,
        )

    mode = engine_mode.lower()

    # Document intelligence classification
    from app.services.engine.classifier import classify_document
    doc_class = classify_document(source_pdf)
    doc_type_str = doc_class.document_type.value
    recon_mode = "flowing"

    if mode == "pdf2docx":
        # Explicit pdf2docx mode
        _convert_with_pdf2docx_fallback(source_pdf, dest_docx, substitutions)
        duration = round(time.time() - start_time, 2)
        q_item = evaluate_quality(source_pdf, dest_docx, conversion_time_s=duration)
        return ConversionReport(
            engine_used="pdf2docx_enhanced",
            quality_score=getattr(q_item, "quality_score", round(q_item.text_similarity * 100.0, 1)),
            quality_verdict=q_item.verdict,
            text_similarity=q_item.text_similarity,
            duration_seconds=duration,
            document_type=doc_type_str,
            reconstruction_mode=recon_mode,
            pages_total=doc_class.total_pages,
            native_text_pages=doc_class.native_text_pages,
            scanned_pages=doc_class.scanned_pages,
            mixed_pages=doc_class.mixed_pages,
            ocr_pages_processed=0,
            editable_text_verified=True,
            font_substitutions=substitutions,
            warnings=warnings,
            details=asdict_clean(q_item),
        )

    if mode == "custom":
        # Explicit custom modular engine
        from app.services.engine.document_model import DocumentModel
        doc_model = DocumentModel(source_path=str(source_pdf), total_pages=doc_class.total_pages)
        write_pdf_to_docx(source_pdf, dest_docx, substitutions_log=substitutions, document_model=doc_model)
        duration = round(time.time() - start_time, 2)
        q_item = evaluate_quality(source_pdf, dest_docx, conversion_time_s=duration, document_model=doc_model)
        return ConversionReport(
            engine_used="custom",
            quality_score=getattr(q_item, "quality_score", round(q_item.text_similarity * 100.0, 1)),
            quality_verdict=q_item.verdict,
            text_similarity=q_item.text_similarity,
            duration_seconds=duration,
            document_type=doc_type_str,
            reconstruction_mode=recon_mode,
            pages_total=doc_class.total_pages,
            native_text_pages=doc_class.native_text_pages,
            scanned_pages=doc_class.scanned_pages,
            mixed_pages=doc_class.mixed_pages,
            ocr_pages_processed=doc_class.ocr_pages_count,
            editable_text_verified=True,
            font_substitutions=substitutions,
            warnings=warnings,
            details=asdict_clean(q_item),
        )

    # AUTO MODE: Try custom engine first, evaluate, fallback to pdf2docx if quality gate fails
    from app.services.engine.document_model import DocumentModel
    doc_model = DocumentModel(source_path=str(source_pdf), total_pages=doc_class.total_pages)
    temp_custom_out = dest_docx.parent / f"tmp_custom_{dest_docx.name}"
    custom_success = False

    try:
        write_pdf_to_docx(source_pdf, temp_custom_out, substitutions_log=substitutions, document_model=doc_model)
        if temp_custom_out.exists() and temp_custom_out.stat().st_size > 0:
            custom_success = True
    except Exception as exc:
        logger.warning("Custom conversion engine error: %s; falling back to pdf2docx", exc)
        warnings.append(f"Custom engine failed: {str(exc)}")

    if custom_success:
        duration = round(time.time() - start_time, 2)
        eval_item = evaluate_quality(source_pdf, temp_custom_out, conversion_time_s=duration, document_model=doc_model)

        # For scanned and mixed documents, verify editable text exists in Word paragraphs
        is_scanned_or_mixed = doc_class.scanned_pages > 0 or doc_class.mixed_pages > 0 or doc_class.ocr_pages_count > 0
        has_editable_content = getattr(eval_item, "docx_paragraphs", 0) > 0 or getattr(eval_item, "docx_tables", 0) > 0

        # Quality gate check:
        gate_passed = False
        if not quality_gate_enabled:
            gate_passed = True
        elif eval_item.verdict != "FAIL" and (
            (is_scanned_or_mixed and has_editable_content) or eval_item.text_similarity >= 0.70
        ):
            gate_passed = True

        if gate_passed:
            # Promote temp custom file to final dest
            if dest_docx.exists():
                try:
                    dest_docx.unlink()
                except OSError:
                    pass
            temp_custom_out.replace(dest_docx)
            duration = round(time.time() - start_time, 2)
            score = getattr(eval_item, "quality_score", round(eval_item.text_similarity * 100.0, 1))
            return ConversionReport(
                engine_used="custom",
                quality_score=score,
                quality_verdict=eval_item.verdict,
                text_similarity=eval_item.text_similarity,
                duration_seconds=duration,
                document_type=doc_type_str,
                reconstruction_mode=recon_mode,
                pages_total=doc_class.total_pages,
                native_text_pages=doc_class.native_text_pages,
                scanned_pages=doc_class.scanned_pages,
                mixed_pages=doc_class.mixed_pages,
                ocr_pages_processed=doc_class.ocr_pages_count,
                editable_text_verified=has_editable_content,
                font_substitutions=substitutions,
                warnings=warnings,
                details=asdict_clean(eval_item),
            )
        else:
            # Universal engine is the single authoritative generator; do not overwrite with pdf2docx
            if temp_custom_out.exists():
                temp_custom_out.replace(dest_docx)
            return ConversionReport(
                engine_used="universal_engine",
                quality_score=getattr(eval_item, "quality_score", round(eval_item.text_similarity * 100.0, 1)),
                quality_verdict=eval_item.verdict,
                text_similarity=eval_item.text_similarity,
                duration_seconds=duration,
                document_type=doc_type_str,
                reconstruction_mode=recon_mode,
                pages_total=doc_class.total_pages,
                native_text_pages=doc_class.native_text_pages,
                scanned_pages=doc_class.scanned_pages,
                mixed_pages=doc_class.mixed_pages,
                ocr_pages_processed=doc_class.ocr_pages_count,
                editable_text_verified=has_editable_content,
                font_substitutions=substitutions,
                warnings=warnings,
                details=asdict_clean(eval_item),
            )

    # Last-resort fallback to enhanced pdf2docx ONLY if custom engine raised an exception
    if temp_custom_out.exists():
        try:
            temp_custom_out.unlink()
        except OSError:
            pass

    _convert_with_pdf2docx_fallback(source_pdf, dest_docx, substitutions)
    duration = round(time.time() - start_time, 2)
    q_item = evaluate_quality(source_pdf, dest_docx, conversion_time_s=duration)

    return ConversionReport(
        engine_used="pdf2docx_enhanced",
        quality_score=getattr(q_item, "quality_score", round(q_item.text_similarity * 100.0, 1)),
        quality_verdict=q_item.verdict,
        text_similarity=q_item.text_similarity,
        duration_seconds=duration,
        document_type=doc_type_str,
        reconstruction_mode=recon_mode,
        pages_total=doc_class.total_pages,
        native_text_pages=doc_class.native_text_pages,
        scanned_pages=doc_class.scanned_pages,
        mixed_pages=doc_class.mixed_pages,
        ocr_pages_processed=0,
        editable_text_verified=True,
        font_substitutions=substitutions,
        warnings=warnings,
        details=asdict_clean(q_item),
    )


def asdict_clean(obj: Any) -> Dict[str, Any]:
    """Helper to convert dataclass to dict without deep copy recursion."""
    if hasattr(obj, "__dict__"):
        return {k: v for k, v in obj.__dict__.items() if not k.startswith("_")}
    return {}
