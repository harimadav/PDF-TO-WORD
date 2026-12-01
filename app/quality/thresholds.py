"""Quality thresholds and verdicts for document conversion evaluation."""

from dataclasses import dataclass


@dataclass(frozen=True)
class QualityThresholds:
    """Evaluation threshold targets for fidelity verification."""

    # Minimum text content similarity ratio (0.0 to 1.0)
    min_text_similarity: float = 0.95
    # Strict threshold for full PASS verdict
    min_text_pass: float = 0.98

    # Style matching ratio (proportion of fonts/sizes/colors preserved)
    min_style_match: float = 0.85
    min_style_pass: float = 0.90

    # Alignment matching ratio
    min_alignment_match: float = 0.80

    # Minimum visual SSIM score (when soffice is available)
    min_visual_score: float = 0.85

    # Structure matching tolerances
    max_table_count_diff: int = 0
    max_image_count_diff: int = 0

    # Extended typography and structure gates
    max_invalid_fonts: int = 0
    max_tiny_images: int = 0
    min_bold_run_ratio: float = 0.01


DEFAULT_THRESHOLDS = QualityThresholds()
