"""File handling, validation, ZIP packaging, and metadata utilities."""

import hashlib
import json
import logging
import os
import re
import time
import urllib.parse
import uuid
import zipfile
from pathlib import Path
from typing import List, Optional, Tuple
from fastapi import HTTPException, UploadFile, status

from app import config

logger = logging.getLogger(__name__)

# Chunk size for reading file streams (64 KB)
CHUNK_SIZE = 64 * 1024
SAFE_ID_PATTERN = re.compile(r"^[a-zA-Z0-9_-]{4,64}$")


def generate_file_id() -> str:
    """Generate a clean, collision-resistant unique identifier."""
    return uuid.uuid4().hex[:12]


def sanitize_filename(filename: Optional[str]) -> str:
    """Sanitize original filename to prevent path traversal and filesystem issues for internal storage."""
    if not filename:
        return "document.pdf"
    # Extract only the base name (strip any client path components)
    clean_name = Path(filename).name
    # Replace unsafe characters for filesystem storage
    clean_name = re.sub(r"[^a-zA-Z0-9_.-]", "_", clean_name)
    clean_name = clean_name.lstrip(".-")
    return clean_name or "document.pdf"


def validate_file_extension(filename: Optional[str]) -> None:
    """Validate that the uploaded file has a supported PDF extension."""
    if not filename:
        raise HTTPException(
            status_code=422,
            detail="Filename is missing or empty.",
        )

    suffix = Path(filename).suffix.lower()
    if suffix not in config.ALLOWED_EXTENSIONS:
        raise HTTPException(
            status_code=status.HTTP_415_UNSUPPORTED_MEDIA_TYPE,
            detail=f"Unsupported file type '{suffix}'. Only PDF (.pdf) documents are accepted.",
        )


async def save_uploaded_pdf(file: UploadFile, file_id: str) -> Tuple[Path, str, str]:
    """Save an uploaded PDF in controlled chunks while verifying size and header magic bytes.

    Returns:
        Tuple of (saved_file_path, sanitized_storage_name, raw_original_filename).
    """
    raw_original_name = Path(file.filename).name if file.filename else "document.pdf"
    validate_file_extension(raw_original_name)
    safe_name = sanitize_filename(raw_original_name)
    dest_path = (config.UPLOAD_DIR / f"{file_id}_{safe_name}").resolve()

    # Enforce strict path confinement to prevent path traversal
    try:
        dest_path.relative_to(config.UPLOAD_DIR.resolve())
    except ValueError:
        raise HTTPException(
            status_code=status.HTTP_400_BAD_REQUEST,
            detail="Invalid filename: path traversal attempt detected.",
        )

    total_bytes = 0
    header_checked = False

    try:
        with open(dest_path, "wb") as destination:
            while True:
                chunk = await file.read(CHUNK_SIZE)
                if not chunk:
                    break

                total_bytes += len(chunk)
                if total_bytes > config.MAX_FILE_SIZE_BYTES:
                    raise HTTPException(
                        status_code=status.HTTP_413_REQUEST_ENTITY_TOO_LARGE,
                        detail=(
                            f"File size exceeds the maximum allowed limit of "
                            f"{config.MAX_FILE_SIZE_BYTES // (1024 * 1024)} MB."
                        ),
                    )

                # Verify PDF magic bytes within the first chunk
                if not header_checked and total_bytes >= 4:
                    if b"%PDF-" not in chunk[:1024]:
                        raise HTTPException(
                            status_code=status.HTTP_415_UNSUPPORTED_MEDIA_TYPE,
                            detail="Invalid file format. The uploaded file does not contain a valid PDF signature.",
                        )
                    header_checked = True

                destination.write(chunk)

        if total_bytes == 0:
            if dest_path.exists():
                dest_path.unlink()
            raise HTTPException(
                status_code=status.HTTP_400_BAD_REQUEST,
                detail="The uploaded file is empty (0 bytes).",
            )

        if not header_checked:
            if dest_path.exists():
                dest_path.unlink()
            raise HTTPException(
                status_code=status.HTTP_415_UNSUPPORTED_MEDIA_TYPE,
                detail="Invalid file format. The file is too short to be a valid PDF.",
            )

        return dest_path, safe_name, raw_original_name

    except HTTPException:
        if dest_path.exists():
            dest_path.unlink()
        raise
    except Exception as exc:
        if dest_path.exists():
            dest_path.unlink()
        raise HTTPException(
            status_code=status.HTTP_500_INTERNAL_SERVER_ERROR,
            detail=f"Failed to save uploaded file: {str(exc)}",
        ) from exc


def create_zip_archive(files_to_pack: List[Tuple[Path, str]], dest_zip_path: Path) -> Path:
    """Pack multiple generated documents into a single clean ZIP archive.

    Args:
        files_to_pack: List of (source_file_path, archive_arcname)
        dest_zip_path: Output path for the generated .zip file
    """
    with zipfile.ZipFile(dest_zip_path, "w", zipfile.ZIP_DEFLATED) as zipf:
        for file_path, arcname in files_to_pack:
            if file_path.exists():
                zipf.write(file_path, arcname=arcname)
    return dest_zip_path


def save_file_metadata(
    file_id: str,
    original_filename: str,
    output_path: Path,
    is_zip: bool = False,
    files_included: Optional[List[dict]] = None,
) -> None:
    """Save metadata mapping unique file_id to user-facing download filename and media info."""
    if is_zip:
        download_filename = "converted_documents.zip"
    else:
        stem = Path(original_filename).stem
        download_filename = f"{stem}.docx"

    meta_path = config.OUTPUT_DIR / f"{file_id}.json"

    meta_payload = {
        "file_id": file_id,
        "original_filename": original_filename,
        "download_filename": download_filename,
        "output_filename": output_path.name,
        "is_zip": is_zip,
        "files_included": files_included or [],
    }

    try:
        meta_path.write_text(json.dumps(meta_payload, indent=2), encoding="utf-8")
    except Exception as exc:
        logger.warning("Could not write file metadata for %s: %s", file_id, exc)


def get_download_filename(file_id: str, default_path: Optional[Path] = None) -> str:
    """Retrieve the clean user-facing download filename (without server-side random ID)."""
    valid_id = validate_file_id(file_id)
    meta_path = config.OUTPUT_DIR / f"{valid_id}.json"

    if meta_path.exists():
        try:
            data = json.loads(meta_path.read_text(encoding="utf-8"))
            if "download_filename" in data:
                return data["download_filename"]
        except Exception as exc:
            logger.warning("Error reading metadata for %s: %s", valid_id, exc)

    # Fallback: strip leading `{file_id}_` from internal filename
    if default_path is not None:
        name = default_path.name
        if name.startswith(f"{valid_id}_"):
            return name[len(valid_id) + 1 :]
        return name

    return f"{valid_id}.docx"


def get_media_type_for_file(file_path: Path) -> str:
    """Determine the HTTP response media type for the given file extension."""
    suffix = file_path.suffix.lower()
    if suffix == ".zip":
        return "application/zip"
    return config.DOCX_MEDIA_TYPE


def validate_file_id(file_id: str) -> str:
    """Validate that the file_id format is safe and prevent path traversal."""
    if not file_id or not SAFE_ID_PATTERN.match(file_id):
        raise HTTPException(
            status_code=status.HTTP_400_BAD_REQUEST,
            detail="Invalid file identifier format.",
        )
    return file_id


def find_output_document(file_id: str) -> Optional[Path]:
    """Locate a generated DOCX or ZIP in the outputs directory matching the given file ID.

    Ensures strict path confinement to config.OUTPUT_DIR.
    """
    valid_id = validate_file_id(file_id)
    output_dir = config.OUTPUT_DIR.resolve()

    # 1. Check if metadata file specifies exact output_filename
    meta_path = output_dir / f"{valid_id}.json"
    if meta_path.exists():
        try:
            data = json.loads(meta_path.read_text(encoding="utf-8"))
            if "output_filename" in data:
                exact_path = (output_dir / data["output_filename"]).resolve()
                if exact_path.is_file() and exact_path.stat().st_size > 0:
                    try:
                        exact_path.relative_to(output_dir)
                        return exact_path
                    except ValueError:
                        pass
        except Exception as exc:
            logger.warning("Error reading metadata in find_output_document for %s: %s", valid_id, exc)

    # 2. Check for zip files first (batch conversions)
    zip_matches = list(output_dir.glob(f"{valid_id}*.zip"))
    if zip_matches:
        zip_path = zip_matches[0].resolve()
        try:
            zip_path.relative_to(output_dir)
            if zip_path.is_file() and zip_path.stat().st_size > 0:
                return zip_path
        except ValueError:
            pass

    # 3. Check for docx matches
    docx_matches = list(output_dir.glob(f"{valid_id}*.docx"))
    if docx_matches:
        docx_path = docx_matches[0].resolve()
        try:
            docx_path.relative_to(output_dir)
            if docx_path.is_file() and docx_path.stat().st_size > 0:
                return docx_path
        except ValueError:
            pass

    return None


def compute_file_sha256(file_path: Path) -> str:
    """Compute SHA-256 hash of a file for caching purposes."""
    hasher = hashlib.sha256()
    with open(file_path, "rb") as f:
        while chunk := f.read(CHUNK_SIZE):
            hasher.update(chunk)
    return hasher.hexdigest()


def format_content_disposition(filename: str) -> str:
    """Format RFC 6266 / RFC 5987 compliant Content-Disposition header with ASCII fallback."""
    clean_ascii = re.sub(r"[^\x20-\x7E]", "_", filename).replace('"', '\\"')
    encoded_utf8 = urllib.parse.quote(filename, encoding="utf-8")
    return f'attachment; filename="{clean_ascii}"; filename*=UTF-8\'\'{encoded_utf8}'


def cleanup_expired_files(retention_hours: int = 24) -> int:
    """Purge files from uploads and outputs directories older than retention_hours.

    Returns the number of deleted files.
    """
    cutoff = time.time() - (retention_hours * 3600)
    deleted_count = 0

    for directory in (config.UPLOAD_DIR, config.OUTPUT_DIR):
        if not directory.exists():
            continue
        for item in directory.glob("*"):
            if item.is_file():
                try:
                    mtime = item.stat().st_mtime
                    if mtime < cutoff:
                        item.unlink()
                        deleted_count += 1
                except Exception as exc:
                    logger.debug("Could not purge expired file %s: %s", item.name, exc)

    return deleted_count
