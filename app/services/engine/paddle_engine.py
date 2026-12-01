"""PaddleOCR and PP-StructureV3 engine manager.

Provides thread-safe singleton access to PaddleOCR text recognition and PP-StructureV3
document layout and table structure recognition.
"""

import logging
import os
import threading
from pathlib import Path
from typing import Any, Dict, List, Optional, Union
import numpy as np

from app.config import BASE_DIR

logger = logging.getLogger(__name__)

# Configure local workspace cache paths and flags before importing paddle
_CACHE_ROOT = BASE_DIR / ".paddle_cache"
_CACHE_ROOT.mkdir(parents=True, exist_ok=True)
os.environ.setdefault("PADDLE_PDX_CACHE_HOME", str(_CACHE_ROOT / "paddlex"))
os.environ.setdefault("PADDLE_HOME", str(_CACHE_ROOT / "paddle"))
os.environ.setdefault("PADDLE_PDX_ENABLE_MKLDNN_BYDEFAULT", "0")
os.environ.setdefault("FLAGS_use_mkldnn", "0")
os.environ.setdefault("PADDLE_PDX_DISABLE_MODEL_SOURCE_CHECK", "True")

_LOCK = threading.Lock()
_PADDLE_OCR_INSTANCE = None
_PP_STRUCTURE_INSTANCE = None
_PADDLE_AVAILABLE: Optional[bool] = None


def is_paddle_available() -> bool:
    """Check if PaddlePaddle and PaddleOCR are available and can be imported."""
    global _PADDLE_AVAILABLE
    if _PADDLE_AVAILABLE is not None:
        return _PADDLE_AVAILABLE

    try:
        import paddle
        import paddleocr
        _PADDLE_AVAILABLE = True
    except Exception as exc:
        logger.info("PaddleOCR is not available: %s", exc)
        _PADDLE_AVAILABLE = False

    return _PADDLE_AVAILABLE


def get_paddle_ocr_engine():
    """Retrieve or initialize singleton PaddleOCR instance for text recognition."""
    global _PADDLE_OCR_INSTANCE
    if _PADDLE_OCR_INSTANCE is None:
        with _LOCK:
            if _PADDLE_OCR_INSTANCE is None:
                if not is_paddle_available():
                    raise RuntimeError("PaddleOCR is not installed or available.")
                try:
                    from paddleocr import PaddleOCR
                    logger.info("Initializing PaddleOCR text engine...")
                    _PADDLE_OCR_INSTANCE = PaddleOCR(
                        use_doc_orientation_classify=False,
                        use_doc_unwarping=False,
                        use_textline_orientation=False,
                        lang="en",
                    )
                    logger.info("PaddleOCR text engine initialized successfully.")
                except Exception as exc:
                    logger.error("Failed to initialize PaddleOCR: %s", exc)
                    raise RuntimeError(f"PaddleOCR init failed: {exc}") from exc
    return _PADDLE_OCR_INSTANCE


def get_pp_structure_engine():
    """Retrieve or initialize singleton PPStructureV3 instance for layout and tables."""
    global _PP_STRUCTURE_INSTANCE
    if _PP_STRUCTURE_INSTANCE is None:
        with _LOCK:
            if _PP_STRUCTURE_INSTANCE is None:
                if not is_paddle_available():
                    raise RuntimeError("PaddleOCR is not installed or available.")
                try:
                    from paddleocr import PPStructureV3
                    logger.info("Initializing PP-StructureV3 engine...")
                    _PP_STRUCTURE_INSTANCE = PPStructureV3(
                        use_table_recognition=True,
                        use_formula_recognition=False,
                        use_chart_recognition=False,
                        use_seal_recognition=False,
                        use_doc_orientation_classify=False,
                        use_doc_unwarping=False,
                        use_textline_orientation=False,
                        lang="en",
                    )
                    logger.info("PP-StructureV3 engine initialized successfully.")
                except Exception as exc:
                    logger.error("Failed to initialize PPStructureV3: %s", exc)
                    raise RuntimeError(f"PPStructureV3 init failed: {exc}") from exc
    return _PP_STRUCTURE_INSTANCE


def run_paddle_ocr_direct(image_input: Union[str, np.ndarray]) -> Optional[Dict[str, Any]]:
    """Run PaddleOCR text recognition directly on an image path or numpy array.
    
    Uses direct synchronous sub-pipeline execution to prevent multiprocessing hangs on Windows.
    """
    temp_file = None
    try:
        engine = get_paddle_ocr_engine()
        sub_pipeline = getattr(engine.paddlex_pipeline, "_pipeline", engine.paddlex_pipeline)
        
        if isinstance(image_input, np.ndarray):
            import cv2, tempfile
            with tempfile.NamedTemporaryFile(suffix=".png", delete=False) as tmp:
                temp_file = tmp.name
            cv2.imwrite(temp_file, image_input)
            actual_input = temp_file
        else:
            actual_input = str(image_input)

        results = list(sub_pipeline.predict([actual_input]))
        if results:
            return results[0]
        return None
    except Exception as exc:
        logger.warning("PaddleOCR prediction error: %s", exc)
        return None
    finally:
        if temp_file and os.path.exists(temp_file):
            try:
                os.remove(temp_file)
            except Exception:
                pass


def run_pp_structure_direct(image_input: Union[str, np.ndarray]) -> Optional[Dict[str, Any]]:
    """Run PP-StructureV3 layout and table parsing directly on an image path or numpy array.
    
    Uses direct synchronous sub-pipeline execution to prevent multiprocessing hangs on Windows.
    """
    temp_file = None
    try:
        engine = get_pp_structure_engine()
        sub_pipeline = getattr(engine.paddlex_pipeline, "_pipeline", engine.paddlex_pipeline)
        
        if isinstance(image_input, np.ndarray):
            import cv2, tempfile
            with tempfile.NamedTemporaryFile(suffix=".png", delete=False) as tmp:
                temp_file = tmp.name
            cv2.imwrite(temp_file, image_input)
            actual_input = temp_file
        else:
            actual_input = str(image_input)

        results = list(sub_pipeline.predict([actual_input]))
        if results:
            return results[0]
        return None
    except Exception as exc:
        logger.warning("PP-StructureV3 prediction error: %s", exc)
        return None
    finally:
        if temp_file and os.path.exists(temp_file):
            try:
                os.remove(temp_file)
            except Exception:
                pass
