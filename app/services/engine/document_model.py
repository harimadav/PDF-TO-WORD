"""Unified Document Understanding Engine internal representation (Module A).

Provides a document-agnostic data model for pages, regions, spatial ownership,
confidence scoring, preservation strategies, and shared per-page render caching
so PyMuPDF text dictionaries, drawings, and raster renders are computed once per page.
"""

from dataclasses import dataclass, field
from enum import Enum
import logging
from typing import Any, Dict, List, Optional, Tuple
import cv2
import numpy as np
import pymupdf

logger = logging.getLogger(__name__)


class RegionType(Enum):
    """Canonical region types identified on a PDF page."""
    TEXT = "text"
    HEADING = "heading"
    LIST_ITEM = "list_item"
    IMAGE = "image"
    TABLE = "table"
    DIAGRAM = "diagram"
    FORMULA = "formula"
    CALLOUT = "callout"
    HEADER = "header"
    FOOTER = "footer"


class PreservationStrategy(Enum):
    """Strategy used to reconstruct a region into editable Word OpenXML."""
    NATIVE_TEXT = "native_text"
    OCR_TEXT = "ocr_text"
    EDITABLE_TABLE = "editable_table"
    BORDERLESS_TABLE = "borderless_table"
    OMML_MATH = "omml_math"
    IMAGE_CROP = "image_crop"
    STYLED_CONTAINER = "styled_container"
    EXCLUDE = "exclude"


@dataclass
class Region:
    """Unified spatial and semantic region on a PDF page."""
    region_id: str
    element_type: RegionType
    bbox: Tuple[float, float, float, float]
    confidence: float
    source_method: str
    reading_order: int = 0
    parent_id: Optional[str] = None
    children_ids: List[str] = field(default_factory=list)
    preservation_strategy: PreservationStrategy = PreservationStrategy.NATIVE_TEXT
    payload: Any = None
    metadata: Dict[str, Any] = field(default_factory=dict)

    @property
    def width(self) -> float:
        return max(0.0, self.bbox[2] - self.bbox[0])

    @property
    def height(self) -> float:
        return max(0.0, self.bbox[3] - self.bbox[1])

    @property
    def area(self) -> float:
        return self.width * self.height


@dataclass
class PageMetadata:
    """Geometric and classification metadata for a single PDF page."""
    page_number: int
    width: float
    height: float
    rotation: int = 0
    is_landscape: bool = False
    has_raster_canvas: bool = False
    body_font_size: float = 11.0
    num_columns: int = 1
    ocr_mode: str = "none"  # "none", "selective_region", "full_page"
    text_quality_score: float = 1.0


@dataclass
class PageModel:
    """Complete structured understanding of a single PDF page."""
    metadata: PageMetadata
    text_regions: List[Region] = field(default_factory=list)
    image_regions: List[Region] = field(default_factory=list)
    table_regions: List[Region] = field(default_factory=list)
    diagram_regions: List[Region] = field(default_factory=list)
    formula_regions: List[Region] = field(default_factory=list)
    callout_regions: List[Region] = field(default_factory=list)
    header_footer_regions: List[Region] = field(default_factory=list)
    layout_relationships: List[Tuple[str, str, str]] = field(default_factory=list)  # (parent_id, child_id, rel_type)

    def all_regions(self) -> List[Region]:
        """Return all non-excluded regions sorted in top-to-bottom reading order."""
        combined = (
            self.table_regions
            + self.diagram_regions
            + self.formula_regions
            + self.callout_regions
            + self.image_regions
            + self.text_regions
            + self.header_footer_regions
        )
        return sorted(combined, key=lambda r: (r.reading_order, r.bbox[1], r.bbox[0]))

    def visual_regions(self) -> List[Region]:
        """Return meaningful non-text visual/structural regions (diagrams, images, cropped formulas, callouts)."""
        return self.diagram_regions + self.image_regions + [
            f for f in self.formula_regions if f.preservation_strategy == PreservationStrategy.IMAGE_CROP
        ]


@dataclass
class DocumentModel:
    """Complete unified representation of a converted/analyzed PDF document."""
    source_path: str
    total_pages: int
    pages: List[PageModel] = field(default_factory=list)
    body_font_size: float = 11.0

    def summary_counts(self) -> Dict[str, int]:
        """Return document-wide counts of detected region categories."""
        return {
            "pages": len(self.pages),
            "tables": sum(len(p.table_regions) for p in self.pages),
            "diagrams": sum(len(p.diagram_regions) for p in self.pages),
            "images": sum(len(p.image_regions) for p in self.pages),
            "formulas": sum(len(p.formula_regions) for p in self.pages),
            "callouts": sum(len(p.callout_regions) for p in self.pages),
            "text_blocks": sum(len(p.text_regions) for p in self.pages),
        }


class PageRenderContext:
    """Lazy, single-pass per-page extraction cache to avoid redundant PyMuPDF/OpenCV work."""

    def __init__(self, page: pymupdf.Page, dpi: int = 150) -> None:
        self.page = page
        self.dpi = dpi
        self._text_dict: Optional[Dict[str, Any]] = None
        self._drawings: Optional[List[Dict[str, Any]]] = None
        self._images: Optional[List[Any]] = None
        self._bgr: Optional[np.ndarray] = None
        self._gray: Optional[np.ndarray] = None
        self._thresh_inv: Optional[np.ndarray] = None

    @property
    def rect(self) -> pymupdf.Rect:
        return self.page.rect

    @property
    def text_dict(self) -> Dict[str, Any]:
        if self._text_dict is None:
            self._text_dict = self.page.get_text("dict")
        return self._text_dict

    @property
    def drawings(self) -> List[Dict[str, Any]]:
        if self._drawings is None:
            try:
                self._drawings = self.page.get_drawings() or []
            except Exception:
                self._drawings = []
        return self._drawings

    @property
    def images(self) -> List[Any]:
        if self._images is None:
            try:
                self._images = self.page.get_images() or []
            except Exception:
                self._images = []
        return self._images

    def get_bgr(self) -> np.ndarray:
        """Render the page once at self.dpi and return BGR numpy array."""
        if self._bgr is None:
            pix = self.page.get_pixmap(dpi=self.dpi)
            arr = np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.height, pix.width, pix.n)
            if pix.n == 4:
                self._bgr = cv2.cvtColor(arr, cv2.COLOR_BGRA2BGR)
            elif pix.n == 1:
                self._bgr = cv2.cvtColor(arr, cv2.COLOR_GRAY2BGR)
            else:
                self._bgr = cv2.cvtColor(arr, cv2.COLOR_RGB2BGR)
            pix = None
        return self._bgr

    def get_gray(self) -> np.ndarray:
        if self._gray is None:
            self._gray = cv2.cvtColor(self.get_bgr(), cv2.COLOR_BGR2GRAY)
        return self._gray

    def get_thresh_inv(self, threshold: int = 230) -> np.ndarray:
        if self._thresh_inv is None or threshold != 230:
            _, th = cv2.threshold(self.get_gray(), threshold, 255, cv2.THRESH_BINARY_INV)
            if threshold == 230:
                self._thresh_inv = th
            return th
        return self._thresh_inv

    def release(self) -> None:
        """Release cached raster buffers to prevent memory accumulation on large PDFs."""
        self._bgr = None
        self._gray = None
        self._thresh_inv = None
        self._text_dict = None
        self._drawings = None


def bbox_intersection_area(
    b1: Tuple[float, float, float, float],
    b2: Tuple[float, float, float, float],
) -> float:
    """Compute intersection area between two (x0, y0, x1, y1) bounding boxes."""
    x0 = max(b1[0], b2[0])
    y0 = max(b1[1], b2[1])
    x1 = min(b1[2], b2[2])
    y1 = min(b1[3], b2[3])
    if x1 <= x0 or y1 <= y0:
        return 0.0
    return (x1 - x0) * (y1 - y0)


def bbox_overlap_ratio(
    inner: Tuple[float, float, float, float],
    outer: Tuple[float, float, float, float],
) -> float:
    """Fraction of `inner` bounding box area covered by `outer`."""
    inner_area = max(1e-6, max(0.0, inner[2] - inner[0]) * max(0.0, inner[3] - inner[1]))
    return bbox_intersection_area(inner, outer) / inner_area


# Ownership priority: higher priority wins overlapping content ownership
_TYPE_PRIORITY = {
    RegionType.TABLE: 6,
    RegionType.DIAGRAM: 5,
    RegionType.IMAGE: 4,
    RegionType.FORMULA: 3,
    RegionType.CALLOUT: 2,
    RegionType.HEADER: 1,
    RegionType.FOOTER: 1,
    RegionType.HEADING: 0,
    RegionType.LIST_ITEM: 0,
    RegionType.TEXT: 0,
}


def resolve_region_ownership(
    regions: List[Region],
    containment_threshold: float = 0.55,
) -> List[Region]:
    """Resolve overlapping regions with parent-child support for legitimate nested elements.

    - Same-type duplicates are suppressed via symmetric overlap.
    - TABLE / DIAGRAM / IMAGE / FORMULA own and suppress overlapping subordinate text/fragments.
    - CALLOUT can legitimately host nested TABLE or FORMULA children without deleting them.
    """
    if not regions:
        return []

    ordered = sorted(
        regions,
        key=lambda r: (_TYPE_PRIORITY.get(r.element_type, 0), r.confidence, r.area),
        reverse=True,
    )

    accepted: List[Region] = []
    for cand in ordered:
        duplicate_or_suppressed = False
        for owner in accepted:
            overlap_in_owner = bbox_overlap_ratio(cand.bbox, owner.bbox)
            owner_in_cand = bbox_overlap_ratio(owner.bbox, cand.bbox)

            if cand.element_type == owner.element_type:
                if overlap_in_owner >= containment_threshold or owner_in_cand >= containment_threshold:
                    duplicate_or_suppressed = True
                    break
            else:
                # Case 1: Outer CALLOUT encloses higher-priority TABLE or FORMULA (cand has higher priority, so owner is cand?
                # No: ordered puts TABLE/FORMULA before CALLOUT. So check if outer cand CALLOUT wraps inner owner TABLE/FORMULA!)
                if cand.element_type == RegionType.CALLOUT and owner.element_type in (RegionType.TABLE, RegionType.FORMULA):
                    if owner_in_cand >= containment_threshold:
                        # Legitimate nested element inside a callout container: preserve both and link parent-child!
                        owner.parent_id = cand.region_id
                        cand.children_ids.append(owner.region_id)
                        continue

                # Case 2: Outer DIAGRAM/IMAGE/TABLE/FORMULA suppresses overlapping subordinate extractions
                if overlap_in_owner >= containment_threshold:
                    if owner.element_type in (RegionType.TABLE, RegionType.DIAGRAM, RegionType.IMAGE, RegionType.FORMULA):
                        cand.parent_id = owner.region_id
                        owner.children_ids.append(cand.region_id)
                        duplicate_or_suppressed = True
                        break

                # Case 3: Vector-cluster diagram wrapping an already-detected TABLE is table border/underline artifact
                if (
                    owner.element_type == RegionType.TABLE
                    and cand.element_type == RegionType.DIAGRAM
                    and cand.source_method == "vector_cluster"
                    and owner_in_cand >= 0.60
                ):
                    duplicate_or_suppressed = True
                    break

        if not duplicate_or_suppressed:
            accepted.append(cand)

    return accepted
