"""Per-page fidelity metrics for rendered PDF-to-DOCX verification."""

from dataclasses import asdict, dataclass, field
import difflib
import math
import unicodedata
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple
import cv2
import numpy as np
import pymupdf


@dataclass
class PageResult:
    page: int
    mode: str
    words_src: int
    words_matched: int
    recall: float
    dup_rate: float
    disp_median_pt: float
    disp_max_pt: float
    word_disp_median_pt: float
    word_disp_max_pt: float
    gfx_missing: float
    gfx_extra: float
    sim: float
    reasons: List[str] = field(default_factory=list)
    passed: bool = True
    trusted: bool = True

    def to_dict(self) -> Dict[str, Any]:
        return asdict(self)


def _render_gray(page: pymupdf.Page, dpi: int = 100) -> np.ndarray:
    pix = page.get_pixmap(dpi=dpi, alpha=False)
    arr = np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.height, pix.width, pix.n)
    if pix.n == 3:
        return cv2.cvtColor(arr, cv2.COLOR_RGB2GRAY)
    return arr[:, :, 0] if arr.ndim == 3 else arr


def evaluate_pages(
    src_pdf_path: Path,
    out_pdf_path: Path,
    page_modes: Optional[Dict[int, str]] = None,
) -> List[PageResult]:
    """Evaluate per-page word recall, duplicate rate, line-anchor/word-centre displacement, and graphics fidelity.

    DUP rule: extra output words (not in SequenceMatcher equal blocks) that duplicate a source word
    within the page, divided by max(1, len(out_words)).
    """
    d_src = pymupdf.open(str(src_pdf_path))
    d_out = pymupdf.open(str(out_pdf_path))
    n_src, n_out = len(d_src), len(d_out)
    results: List[PageResult] = []
    count_mismatch = (n_src != n_out)

    for p_idx in range(n_src):
        mode = (page_modes or {}).get(p_idx + 1, "F")
        sp = d_src[p_idx]
        sw = sp.get_text("words")
        words_src = len(sw)

        if p_idx >= n_out:
            results.append(PageResult(
                page=p_idx + 1, mode=mode, words_src=words_src, words_matched=0,
                recall=0.0, dup_rate=0.0, disp_median_pt=999.0, disp_max_pt=999.0,
                word_disp_median_pt=999.0, word_disp_max_pt=999.0,
                gfx_missing=1.0, gfx_extra=0.0, sim=0.0, reasons=["COUNT"], passed=False, trusted=False,
            ))
            continue

        op = d_out[p_idx]
        ow = op.get_text("words")
        reasons: List[str] = []
        if count_mismatch or abs(sp.rect.width - op.rect.width) > 2.0 or abs(sp.rect.height - op.rect.height) > 2.0:
            reasons.append("COUNT")

        s_toks = [unicodedata.normalize("NFKC", w[4]).lower() for w in sw]
        o_toks = [unicodedata.normalize("NFKC", w[4]).lower() for w in ow]
        sm = difflib.SequenceMatcher(None, s_toks, o_toks, autojunk=False)
        matched_pairs: List[Tuple[int, int]] = []
        matched_out_indices = set()
        for tag, i1, i2, j1, j2 in sm.get_opcodes():
            if tag == "equal":
                for k in range(i2 - i1):
                    matched_pairs.append((i1 + k, j1 + k))
                    matched_out_indices.add(j1 + k)

        words_matched = len(matched_pairs)
        recall = round(words_matched / max(1, words_src), 4) if words_src > 0 else 1.0
        s_set = set(s_toks)
        dup_extra = sum(1 for j, tok in enumerate(o_toks) if j not in matched_out_indices and tok in s_set)
        dup_rate = round(dup_extra / max(1, len(o_toks)), 4) if o_toks else 0.0

        # Line-anchor (first matched word per source line, x0 & y1) and word-centre displacement
        line_disps: List[float] = []
        word_disps: List[float] = []
        seen_lines = set()
        for si, oi in matched_pairs:
            sx0, sy0, sx1, sy1 = sw[si][:4]
            ox0, oy0, ox1, oy1 = ow[oi][:4]
            word_disps.append(math.hypot((sx0 + sx1) / 2.0 - (ox0 + ox1) / 2.0, (sy0 + sy1) / 2.0 - (oy0 + oy1) / 2.0))
            line_key = (sw[si][5], sw[si][6])
            if line_key not in seen_lines:
                seen_lines.add(line_key)
                line_disps.append(math.hypot(ox0 - sx0, oy1 - sy1))

        word_disps.sort()
        line_disps.sort()
        w_med = round(word_disps[len(word_disps) // 2], 2) if word_disps else 0.0
        w_max = round(word_disps[-1], 2) if word_disps else 0.0
        l_med = round(line_disps[len(line_disps) // 2], 2) if line_disps else 0.0
        l_max = round(line_disps[-1], 2) if line_disps else 0.0
        trusted = (words_matched >= 10) or (words_src < 10 and words_matched == words_src)

        # Graphics fidelity (100 dpi grayscale mask)
        gfx_missing, gfx_extra, sim = 0.0, 0.0, 1.0
        if "COUNT" not in reasons:
            g_src = _render_gray(sp, 100)
            g_out = _render_gray(op, 100)
            h = min(g_src.shape[0], g_out.shape[0])
            w = min(g_src.shape[1], g_out.shape[1])
            g_src = g_src[:h, :w]
            g_out = g_out[:h, :w]
            sim = round(1.0 - float(np.mean(np.abs(g_src.astype(np.float32) - g_out.astype(np.float32)))) / 255.0, 4)

            if mode == "V":
                s_blur = cv2.GaussianBlur(g_src.astype(np.float32), (0, 0), 1.5)
                o_blur = cv2.GaussianBlur(g_out.astype(np.float32), (0, 0), 1.5)
                sim = round(1.0 - float(np.mean(np.abs(s_blur - o_blur)) / 255.0), 4)
                if sim < 0.985:
                    reasons.append("V_FAILED_SANITY")
            else:
                mask = np.zeros((h, w), dtype=bool)
                scale = 100.0 / 72.0
                pad = int(round(2.0 * scale))
                for sx0, sy0, sx1, sy1, *_ in sw:
                    x0 = max(0, int(sx0 * scale) - pad)
                    y0 = max(0, int(sy0 * scale) - pad)
                    x1 = min(w, int(sx1 * scale) + pad)
                    y1 = min(h, int(sy1 * scale) + pad)
                    mask[y0:y1, x0:x1] = True
                ink_src = (g_src < 200) & ~mask
                ink_out = (g_out < 200) & ~mask
                k3 = np.ones((3, 3), np.uint8)
                dil_out = cv2.dilate(ink_out.astype(np.uint8), k3, iterations=1).astype(bool)
                dil_src = cv2.dilate(ink_src.astype(np.uint8), k3, iterations=1).astype(bool)
                miss_px = int((ink_src & ~dil_out).sum())
                ext_px = int((ink_out & ~dil_src).sum())
                gfx_missing = round(miss_px / max(1, int(ink_src.sum())), 4) if ink_src.any() else 0.0
                gfx_extra = round(ext_px / max(1, int(ink_out.sum())), 4) if ink_out.any() else 0.0
                if gfx_missing > 0.05:
                    reasons.append("GFX_MISSING")
                if gfx_extra > 0.05:
                    reasons.append("GFX_EXTRA")

        if mode != "V":
            if words_src > 0 and recall < 0.99:
                reasons.append("RECALL")
            if dup_rate > 0.01:
                reasons.append("DUP")
            if trusted and (l_med > 4.0 or l_max > 12.0):
                reasons.append("DISP")

        passed = len(reasons) == 0
        results.append(PageResult(
            page=p_idx + 1, mode=mode, words_src=words_src, words_matched=words_matched,
            recall=recall, dup_rate=dup_rate, disp_median_pt=l_med, disp_max_pt=l_max,
            word_disp_median_pt=w_med, word_disp_max_pt=w_max,
            gfx_missing=gfx_missing, gfx_extra=gfx_extra, sim=sim,
            reasons=reasons, passed=passed, trusted=trusted,
        ))

    d_src.close()
    d_out.close()
    return results
