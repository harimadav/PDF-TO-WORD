"""Health and status check routes."""

from typing import Dict
from fastapi import APIRouter

router = APIRouter(tags=["Health & Status"])


@router.get("/", summary="Root Welcome Endpoint")
async def root() -> Dict[str, str]:
    """Return welcome message confirming the PDF-to-Word Converter API is running."""
    return {
        "message": "PDF-to-Word Converter API is running",
        "status": "success",
    }


@router.get("/health", summary="Health Check Endpoint")
async def health_check() -> Dict[str, str]:
    """Verify backend operational status."""
    return {
        "status": "healthy",
        "service": "PDF-to-Word Converter API",
    }
