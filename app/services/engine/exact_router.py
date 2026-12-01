"""Exact-mode routing loop (F by default, V guarantee, up to 3 attempts)."""
from __future__ import annotations

import json
import logging
import os
import shutil
import subprocess
import tempfile
import time
from dataclasses import asdict
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import cv2
import numpy as np
import pymupdf

from app import config as _cfg
from app.config import DOC_TIME_BUDGET_S, ENGINE_VERSION
from app.quality.page_metrics import PageResult, evaluate_pages
from app.services.engine.docx_writer import write_pdf_to_docx

logger = logging.getLogger(__name__)

MAX_EXACT_DIM_PT = 1584.0
_PF_SOFFICE_PATHS = [
    r"C:\Program Files\LibreOffice\program\soffice.exe",
    r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
]
_LAST_RENDER_META: Dict[str, Any] = {"render_error": None, "soffice_version": None}


def _find_soffice() -> Optional[str]:
    env_p = os.getenv("SOFFICE_PATH")
    if env_p and Path(env_p).exists():
        return env_p
    for cand in _PF_SOFFICE_PATHS:
        if Path(cand).exists():
            return cand
    for name in ("soffice", "soffice.exe"):
        found = shutil.which(name)
        if found:
            return found
    return None


def _get_soffice_version(soffice: str) -> Optional[str]:
    if _LAST_RENDER_META.get("soffice_version"):
        return _LAST_RENDER_META["soffice_version"]
    try:
        kwargs: Dict[str, Any] = {
            "stdout": subprocess.PIPE,
            "stderr": subprocess.PIPE,
            "stdin": subprocess.DEVNULL,
            "timeout": 10.0,
            "check": False,
        }
        if os.name == "nt":
            kwargs["creationflags"] = getattr(subprocess, "CREATE_NO_WINDOW", 0x08000000)
        res = subprocess.run(
            ["powershell", "-NoProfile", "-Command", f"(Get-Item '{soffice}').VersionInfo.ProductVersion"],
            **kwargs,
        )
        txt = res.stdout.decode("utf-8", errors="ignore").strip()
        if txt:
            _LAST_RENDER_META["soffice_version"] = txt
            return txt
    except Exception:
        pass
    return None


def detect_special_pages(
    pdf_path: Path, max_pages: Optional[int] = None
) -> Tuple[Dict[int, str], Dict[int, List[str]]]:
    """Classify pages into initial 'F' or special 'V' (ROTATED, SCANNED, OVERSIZED)."""
    modes: Dict[int, str] = {}
    reasons_map: Dict[int, List[str]] = {}
    doc = pymupdf.open(str(pdf_path))
    try:
        total = len(doc)
        if max_pages is not None and max_pages > 0:
            total = min(total, max_pages)
        for idx in range(total):
            pno = idx + 1
            page = doc[idx]
            reasons: List[str] = []
            if page.rotation != 0:
                reasons.append("ROTATED")
            rect = page.rect
            if rect.width > MAX_EXACT_DIM_PT or rect.height > MAX_EXACT_DIM_PT:
                reasons.append("OVERSIZED")
            words = page.get_text("words")
            if len(words) < 5:
                page_area = max(1.0, rect.width * rect.height)
                for img in page.get_image_info(xrefs=False):
                    bbox = img.get("bbox")
                    if bbox and len(bbox) == 4:
                        iw = max(0.0, bbox[2] - bbox[0])
                        ih = max(0.0, bbox[3] - bbox[1])
                        if (iw * ih) >= 0.5 * page_area:
                            reasons.append("SCANNED")
                            break
            if reasons:
                modes[pno] = "V"
                reasons_map[pno] = reasons
            else:
                modes[pno] = "F"
    finally:
        doc.close()
    return modes, reasons_map


def render_docx_with_soffice(
    docx_path: Path, out_dir: Path, timeout_s: float = 120.0
) -> Optional[Path]:
    """Render DOCX to PDF using LibreOffice with an isolated user profile."""
    _LAST_RENDER_META["render_error"] = None
    soffice = _find_soffice()
    if not soffice:
        _LAST_RENDER_META["render_error"] = {
            "returncode": -1,
            "stderr": "LibreOffice binary not found",
            "timeout": False,
        }
        return None
    if _LAST_RENDER_META.get("soffice_version") is None:
        _LAST_RENDER_META["soffice_version"] = _get_soffice_version(soffice)

    profile_dir = tempfile.mkdtemp(prefix="lo_profile_")
    proc: Optional[subprocess.Popen] = None
    try:
        profile_uri = Path(profile_dir).resolve().as_uri()
        cmd = [
            soffice,
            f"-env:UserInstallation={profile_uri}",
            "--headless",
            "--norestore",
            "--nologo",
            "--nodefault",
            "--nolockcheck",
            "--invisible",
            "--convert-to",
            "pdf",
            "--outdir",
            str(out_dir),
            str(docx_path),
        ]
        popen_kw: Dict[str, Any] = {
            "stdout": subprocess.PIPE,
            "stderr": subprocess.PIPE,
            "stdin": subprocess.DEVNULL,
        }
        if os.name == "nt":
            popen_kw["creationflags"] = getattr(subprocess, "CREATE_NO_WINDOW", 0x08000000)
            si = subprocess.STARTUPINFO()
            si.dwFlags |= subprocess.STARTF_USESHOWWINDOW
            si.wShowWindow = subprocess.SW_HIDE
            popen_kw["startupinfo"] = si

        proc = subprocess.Popen(cmd, **popen_kw)
        _, stderr_b = proc.communicate(timeout=max(10.0, timeout_s))
        pdf_out = out_dir / f"{docx_path.stem}.pdf"
        if proc.returncode == 0 and pdf_out.exists():
            try:
                rd = pymupdf.open(str(pdf_out))
                prod = (rd.metadata or {}).get("producer")
                rd.close()
                if prod:
                    _LAST_RENDER_META["soffice_version"] = prod
            except Exception:
                pass
            return pdf_out
        stderr_snip = (stderr_b or b"").decode("utf-8", errors="ignore")[:300]
        _LAST_RENDER_META["render_error"] = {
            "returncode": proc.returncode,
            "stderr": stderr_snip,
            "timeout": False,
        }
        logger.warning("soffice render failed rc=%s stderr=%s", proc.returncode, stderr_snip)
        return None
    except subprocess.TimeoutExpired:
        if proc is not None and os.name == "nt":
            subprocess.run(
                ["taskkill", "/F", "/T", "/PID", str(proc.pid)],
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
                stdin=subprocess.DEVNULL,
                creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0x08000000),
                check=False,
            )
        elif proc is not None:
            proc.kill()
        _LAST_RENDER_META["render_error"] = {
            "returncode": -1,
            "stderr": f"Timed out after {timeout_s:.1f}s",
            "timeout": True,
        }
        logger.warning("soffice render timed out after %.1fs", timeout_s)
        return None
    except Exception as exc:
        _LAST_RENDER_META["render_error"] = {
            "returncode": -1,
            "stderr": str(exc)[:300],
            "timeout": False,
        }
        logger.warning("soffice render error: %s", exc)
        return None
    finally:
        shutil.rmtree(profile_dir, ignore_errors=True)


def _save_debug_artifacts(
    debug_root: Path,
    attempt: int,
    source_pdf: Path,
    dest_docx: Path,
    rendered_pdf: Optional[Path],
    page_results: List[PageResult],
    writer_args: Dict[str, Any],
) -> None:
    att_dir = debug_root / f"attempt_{attempt}"
    att_dir.mkdir(parents=True, exist_ok=True)
    if dest_docx.exists():
        shutil.copy2(dest_docx, att_dir / "output.docx")
    (att_dir / "writer_args.json").write_text(
        json.dumps(writer_args, indent=2, default=str), encoding="utf-8"
    )
    (att_dir / "page_results.json").write_text(
        json.dumps([asdict(r) for r in page_results], indent=2), encoding="utf-8"
    )
    if rendered_pdf and rendered_pdf.exists():
        shutil.copy2(rendered_pdf, att_dir / "rendered.pdf")
        d_src = pymupdf.open(str(source_pdf))
        d_out = pymupdf.open(str(rendered_pdf))
        try:
            for idx in range(min(len(d_src), len(d_out))):
                mat = pymupdf.Matrix(100 / 72.0, 100 / 72.0)
                spix = d_src[idx].get_pixmap(matrix=mat, alpha=False)
                opix = d_out[idx].get_pixmap(matrix=mat, alpha=False)
                spix.save(str(att_dir / f"src_p{idx + 1}.png"))
                opix.save(str(att_dir / f"out_p{idx + 1}.png"))

                s_arr = np.frombuffer(spix.samples, dtype=np.uint8).reshape(spix.height, spix.width, 3).copy()
                o_arr = np.frombuffer(opix.samples, dtype=np.uint8).reshape(opix.height, opix.width, 3)
                oh, ow = min(s_arr.shape[0], o_arr.shape[0]), min(s_arr.shape[1], o_arr.shape[1])
                sg = cv2.cvtColor(s_arr[:oh, :ow], cv2.COLOR_RGB2GRAY)
                og = cv2.cvtColor(o_arr[:oh, :ow], cv2.COLOR_RGB2GRAY)
                s_ink = sg < 245
                o_ink = cv2.dilate((og < 245).astype(np.uint8), np.ones((3, 3), np.uint8)) > 0
                missing = s_ink & (~o_ink)
                overlay = s_arr[:oh, :ow].copy()
                overlay[missing] = [255, 0, 0]
                cv2.imwrite(str(att_dir / f"missing_ink_p{idx + 1}.png"), cv2.cvtColor(overlay, cv2.COLOR_RGB2BGR))
        finally:
            d_src.close()
            d_out.close()


def _find_diverging_f_pages(
    source_pdf: Path, rendered_pdf: Path, modes: Dict[int, str]
) -> List[int]:
    """Locate the first F page(s) whose text diverges from source when pages_out != pages_in."""
    d_src = pymupdf.open(str(source_pdf))
    d_out = pymupdf.open(str(rendered_pdf))
    try:
        for idx in range(min(len(d_src), len(d_out))):
            pno = idx + 1
            if modes.get(pno) != "F":
                continue
            s_words = [w[4].lower() for w in d_src[idx].get_text("words")]
            o_words = [w[4].lower() for w in d_out[idx].get_text("words")]
            if s_words != o_words:
                return [pno]
    finally:
        d_src.close()
        d_out.close()
    return [p for p, m in modes.items() if m == "F"]


def _detect_fonts_not_installed(
    source_pdf: Path, rendered_pdf: Optional[Path]
) -> List[str]:
    """Return original PDF font families not installed on the render machine."""
    from app.services.engine.fonts import parse_pdf_font

    src_fams: set[str] = set()
    d_src = pymupdf.open(str(source_pdf))
    try:
        for page in d_src:
            for f in page.get_fonts(full=False):
                if len(f) >= 4 and f[3]:
                    fam, _, _, _ = parse_pdf_font(str(f[3]))
                    src_fams.add(fam)
    finally:
        d_src.close()

    installed: set[str] = set()
    fc = shutil.which("fc-list")
    if fc:
        try:
            res = subprocess.run([fc, ":", "family"], stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=5.0, check=False)
            for line in res.stdout.decode("utf-8", errors="ignore").splitlines():
                for part in line.split(","):
                    if part.strip():
                        installed.add(part.strip().lower())
        except Exception:
            pass
    if not installed and rendered_pdf and rendered_pdf.exists():
        d_out = pymupdf.open(str(rendered_pdf))
        try:
            for page in d_out:
                for f in page.get_fonts(full=False):
                    if len(f) >= 4 and f[3]:
                        fam, _, _, _ = parse_pdf_font(str(f[3]))
                        installed.add(fam.lower())
        finally:
            d_out.close()

    return sorted(f for f in src_fams if f.lower() not in installed)


def convert_exact(
    source_pdf: Path,
    dest_docx: Path,
    substitutions_log: Optional[List[Dict[str, Any]]] = None,
    page_stats: Optional[List[Dict[str, Any]]] = None,
    max_pages: Optional[int] = None,
) -> Dict[str, Any]:
    """Run exact-mode conversion with F-by-default and V-fallback verification loop."""
    t0 = time.monotonic()
    modes, page_reasons = detect_special_pages(source_pdf, max_pages=max_pages)
    n_pages = len(modes)
    doc_budget = float(DOC_TIME_BUDGET_S)
    timings: Dict[str, float] = {}
    last_results: List[PageResult] = []
    pages_out = n_pages
    verify_method = "soffice"
    fit_status = "exact"
    last_rendered_pdf: Optional[Path] = None
    debug_env = os.getenv("EXACT_DEBUG_DIR")
    debug_root = Path(debug_env) if debug_env else None

    for attempt in range(1, 4):
        elapsed = time.monotonic() - t0
        if attempt > 1 and elapsed >= doc_budget:
            for pno, m in list(modes.items()):
                if m == "F":
                    modes[pno] = "V"
                    page_reasons.setdefault(pno, []).append("TIMEOUT")
            t_emit = time.monotonic()
            write_pdf_to_docx(
                source_pdf,
                dest_docx,
                substitutions_log=substitutions_log,
                page_stats=page_stats,
                max_pages=max_pages,
                auto_frame_fallback=False,
                page_modes=modes,
            )
            timings["emit_timeout_s"] = round(time.monotonic() - t_emit, 3)
            fit_status = "timeout_visual_fallback"
            break

        writer_args = {
            "source_pdf": str(source_pdf),
            "dest_docx": str(dest_docx),
            "max_pages": max_pages,
            "auto_frame_fallback": False,
            "page_modes": dict(modes),
        }
        t_emit = time.monotonic()
        write_pdf_to_docx(
            source_pdf,
            dest_docx,
            substitutions_log=substitutions_log,
            page_stats=page_stats,
            max_pages=max_pages,
            auto_frame_fallback=False,
            page_modes=modes,
        )
        timings[f"emit_attempt_{attempt}_s"] = round(time.monotonic() - t_emit, 3)

        rem_budget = max(15.0, doc_budget - (time.monotonic() - t0))
        with tempfile.TemporaryDirectory(prefix="exact_verify_") as tmp_dir:
            t_ren = time.monotonic()
            rendered_pdf = render_docx_with_soffice(
                dest_docx, Path(tmp_dir), timeout_s=rem_budget
            )
            timings[f"render_attempt_{attempt}_s"] = round(time.monotonic() - t_ren, 3)

            if rendered_pdf is None:
                verify_method = "unverified"
                policy = os.getenv("UNVERIFIED_POLICY", getattr(_cfg, "UNVERIFIED_POLICY", "frame")).lower()
                if policy == "visual":
                    for pno, m in list(modes.items()):
                        if m == "F":
                            modes[pno] = "V"
                            page_reasons.setdefault(pno, []).append("RENDER_FAILED")
                    write_pdf_to_docx(
                        source_pdf,
                        dest_docx,
                        substitutions_log=substitutions_log,
                        page_stats=page_stats,
                        max_pages=max_pages,
                        auto_frame_fallback=False,
                        page_modes=modes,
                    )
                    fit_status = "unverified_visual_fallback"
                else:
                    fit_status = "unverified_frame"
                if debug_root:
                    _save_debug_artifacts(debug_root, attempt, source_pdf, dest_docx, None, last_results, writer_args)
                break

            rdoc = pymupdf.open(str(rendered_pdf))
            try:
                pages_out = len(rdoc)
            finally:
                rdoc.close()

            if pages_out != n_pages:
                div_pages = _find_diverging_f_pages(source_pdf, rendered_pdf, modes)
                escalated = False
                for pno in div_pages:
                    if modes.get(pno) == "F":
                        modes[pno] = "V"
                        page_reasons.setdefault(pno, []).append("COUNT")
                        escalated = True
                if debug_root:
                    _save_debug_artifacts(debug_root, attempt, source_pdf, dest_docx, rendered_pdf, last_results, writer_args)
                if not escalated or attempt == 3:
                    break
                continue

            t_eval = time.monotonic()
            last_results = evaluate_pages(source_pdf, rendered_pdf, page_modes=modes)
            last_rendered_pdf = rendered_pdf
            timings[f"eval_attempt_{attempt}_s"] = round(time.monotonic() - t_eval, 3)
            if debug_root:
                _save_debug_artifacts(debug_root, attempt, source_pdf, dest_docx, rendered_pdf, last_results, writer_args)

            failing_f = [r for r in last_results if r.mode == "F" and not r.passed]
            if not failing_f:
                break

            for r in failing_f:
                modes[r.page] = "V"
                page_reasons[r.page] = list(r.reasons) if r.reasons else ["VERIFY_FAIL"]

            if attempt == 3:
                write_pdf_to_docx(
                    source_pdf,
                    dest_docx,
                    substitutions_log=substitutions_log,
                    page_stats=page_stats,
                    max_pages=max_pages,
                    auto_frame_fallback=False,
                    page_modes=modes,
                )
                with tempfile.TemporaryDirectory(prefix="exact_final_verify_") as f_dir:
                    f_pdf = render_docx_with_soffice(dest_docx, Path(f_dir), timeout_s=max(30.0, doc_budget - (time.monotonic() - t0)))
                    if f_pdf is not None:
                        last_results = evaluate_pages(source_pdf, f_pdf, page_modes=modes)
                        last_rendered_pdf = f_pdf

    editable_share = sum(1 for m in modes.values() if m in ("F", "L")) / max(1, n_pages)
    if last_results:
        accuracy = sum(1 for r in last_results if r.passed) / max(1, len(last_results))
    elif verify_method == "unverified":
        accuracy = 0.0
    elif all(m == "V" for m in modes.values()) and pages_out == n_pages:
        accuracy = 1.0
    else:
        accuracy = 0.0

    doc_seconds = round(time.monotonic() - t0, 3)
    fonts_not_installed = _detect_fonts_not_installed(source_pdf, last_rendered_pdf)
    return {
        "engine_version": ENGINE_VERSION,
        "layout_mode": "exact",
        "page_modes": modes,
        "page_reasons": page_reasons,
        "accuracy": round(accuracy, 4),
        "editable_share": round(editable_share, 4),
        "pages_in": n_pages,
        "pages_out": pages_out,
        "verify_method": verify_method,
        "fit_status": fit_status,
        "fonts_not_installed": fonts_not_installed,
        "render_error": _LAST_RENDER_META.get("render_error"),
        "soffice_version": _LAST_RENDER_META.get("soffice_version"),
        "doc_seconds": doc_seconds,
        "timings": timings,
    }
