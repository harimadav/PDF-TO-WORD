"""Application configuration module."""

import os
from pathlib import Path

# Base directory of the project
BASE_DIR = Path(__file__).resolve().parent.parent

# Application metadata
APP_TITLE = os.getenv("APP_TITLE", "Intelligent PDF-to-Word Converter")
APP_DESCRIPTION = os.getenv(
    "APP_DESCRIPTION",
    "FastAPI backend service for converting PDF documents into editable Microsoft Word (.docx) files.",
)
APP_VERSION = os.getenv("APP_VERSION", "0.2.5")

# Server settings
HOST = os.getenv("HOST", "127.0.0.1")
PORT = int(os.getenv("PORT", "8000"))
DEBUG = os.getenv("DEBUG", "False").lower() in ("true", "1", "yes")

# Storage directories
UPLOAD_DIR = BASE_DIR / os.getenv("UPLOAD_DIR", "uploads")
OUTPUT_DIR = BASE_DIR / os.getenv("OUTPUT_DIR", "outputs")

# File upload constraints
MAX_FILE_SIZE_BYTES = int(os.getenv("MAX_FILE_SIZE_BYTES", str(50 * 1024 * 1024)))  # 50 MB
ALLOWED_EXTENSIONS = {".pdf"}
DOCX_MEDIA_TYPE = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"

# Phase 2.5 Engine & Reliability Configuration
ENGINE_MODE = os.getenv("ENGINE_MODE", "auto")  # "auto", "custom", or "pdf2docx"
QUALITY_GATE_ENABLED = os.getenv("QUALITY_GATE_ENABLED", "True").lower() in ("true", "1", "yes")
MAX_PAGES = int(os.getenv("MAX_PAGES", "50"))
MAX_FILES_PER_REQUEST = int(os.getenv("MAX_FILES_PER_REQUEST", "20"))
MAX_FILE_MB = int(os.getenv("MAX_FILE_MB", "100"))
CONVERSION_TIMEOUT_S = int(os.getenv("CONVERSION_TIMEOUT_S", "300"))
RETENTION_HOURS = int(os.getenv("RETENTION_HOURS", "24"))
CACHE_ENABLED = os.getenv("CACHE_ENABLED", "True").lower() in ("true", "1", "yes")
OCR_ENABLED = os.getenv("OCR_ENABLED", "True").lower() in ("true", "1", "yes")
OCR_DPI = int(os.getenv("OCR_DPI", "150"))
PADDLE_OCR_ENABLED = os.getenv("PADDLE_OCR_ENABLED", "True").lower() in ("true", "1", "yes")
PADDLE_STRUCTURE_ENABLED = os.getenv("PADDLE_STRUCTURE_ENABLED", "True").lower() in ("true", "1", "yes")
RECONSTRUCTION_MODE = os.getenv("RECONSTRUCTION_MODE", "auto")  # "auto", "flowing", "continuous", "exact"

# Ensure required directories exist
UPLOAD_DIR.mkdir(parents=True, exist_ok=True)
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
ENGINE_VERSION = "3.0.1"
DISABLE_CACHE = os.getenv("DISABLE_CACHE", "false").lower() in ("1", "true", "yes")
VISUAL_DPI = int(os.getenv("VISUAL_DPI", "150"))
VISUAL_JPEG_QUALITY = int(os.getenv("VISUAL_JPEG_QUALITY", "90"))
DOC_TIME_BUDGET_S = float(os.getenv("DOC_TIME_BUDGET_S", "300"))
UNVERIFIED_POLICY = os.getenv("UNVERIFIED_POLICY", "frame")
