"""CLI entrypoint for running the Quality Verification Harness.

Usage:
    python -m app.quality.run tests/samples --out quality/report.json
    python -m app.quality.run tests/samples --out quality/baseline.json
"""

import argparse
import json
import logging
import sys
import time
from dataclasses import asdict
from pathlib import Path
from typing import Any, Dict, List

from app.quality.metrics import evaluate_quality
from app.quality.thresholds import DEFAULT_THRESHOLDS
from app.services.pdf_converter import convert_pdf_to_docx

logging.basicConfig(level=logging.INFO, format="%(levelname)s: %(message)s")
logger = logging.getLogger("quality_harness")


def run_harness(
    corpus_dir: Path,
    out_file: Path,
    mode: str = "full",
) -> Dict[str, Any]:
    """Run conversion and quality evaluation across all PDF files in corpus_dir."""
    if not corpus_dir.exists():
        raise FileNotFoundError(f"Corpus directory not found: {corpus_dir}")

    out_file.parent.mkdir(parents=True, exist_ok=True)
    temp_dir = corpus_dir / "_temp_eval_outputs"
    temp_dir.mkdir(parents=True, exist_ok=True)

    pdf_files = sorted(list(corpus_dir.glob("*.pdf")))
    if not pdf_files:
        logger.warning("No PDF files found in %s", corpus_dir)
        return {"total": 0, "results": []}

    print(f"\n=========================================================================")
    print(f" PDF-TO-WORD FIDELITY & QUALITY HARNESS: {len(pdf_files)} SAMPLES")
    print(f" Corpus: {corpus_dir} | Output: {out_file} | Mode: {mode.upper()}")
    print(f"=========================================================================\n")

    results: List[Dict[str, Any]] = []
    header = f"{'Sample Name':<32} | {'Text':<6} | {'Tbl (P/D)':<9} | {'Img (P/D)':<9} | {'Style':<6} | {'Verdict':<7} | {'Time'}"
    print(header)
    print("-" * len(header))

    total_start = time.perf_counter()

    for pdf_path in pdf_files:
        docx_path = temp_dir / f"{pdf_path.stem}.docx"
        conv_time = 0.0
        try:
            t0 = time.perf_counter()
            convert_pdf_to_docx(pdf_path, docx_path)
            conv_time = time.perf_counter() - t0

            item = evaluate_quality(
                pdf_path,
                docx_path,
                mode=mode,
                thresholds=DEFAULT_THRESHOLDS,
                conversion_time_s=conv_time,
            )
            item_dict = asdict(item)
            results.append(item_dict)

            tbl_str = f"{item.pdf_tables}/{item.docx_tables}"
            img_str = f"{item.pdf_images}/{item.docx_images}"
            print(
                f"{item.filename[:32]:<32} | "
                f"{item.text_similarity*100:5.1f}% | "
                f"{tbl_str:<9} | "
                f"{img_str:<9} | "
                f"{item.style_match_ratio*100:5.1f}% | "
                f"{item.verdict:<7} | "
                f"{conv_time:5.2f}s"
            )

        except Exception as exc:
            logger.error("Failed evaluating %s: %s", pdf_path.name, exc)
            results.append({
                "filename": pdf_path.name,
                "text_similarity": 0.0,
                "missing_words_count": 0,
                "extra_words_count": 0,
                "pdf_tables": 0,
                "docx_tables": 0,
                "table_match": False,
                "pdf_images": 0,
                "docx_images": 0,
                "image_match": False,
                "style_match_ratio": 0.0,
                "alignment_score": 0.0,
                "visual_score": None,
                "visual_status": "error",
                "verdict": "FAIL",
                "conversion_time_s": round(conv_time, 2),
                "error": str(exc),
            })
            print(f"{pdf_path.name[:32]:<32} | ERROR: {str(exc)[:40]}")

    total_elapsed = time.perf_counter() - total_start
    print("-" * len(header))
    passed_count = sum(1 for r in results if r["verdict"] == "PASS")
    warn_count = sum(1 for r in results if r["verdict"] == "WARN")
    fail_count = sum(1 for r in results if r["verdict"] == "FAIL")

    print(
        f"TOTAL: {len(results)} samples | PASS: {passed_count} | WARN: {warn_count} | FAIL: {fail_count} | "
        f"Total Time: {total_elapsed:.2f}s\n"
    )

    summary_payload = {
        "timestamp": time.strftime("%Y-%m-%dT%H:%M:%SZ", time.gmtime()),
        "corpus_dir": str(corpus_dir),
        "mode": mode,
        "total_samples": len(results),
        "pass_count": passed_count,
        "warn_count": warn_count,
        "fail_count": fail_count,
        "total_elapsed_s": round(total_elapsed, 2),
        "results": results,
    }

    out_file.write_text(json.dumps(summary_payload, indent=2), encoding="utf-8")
    print(f"Quality report successfully saved to: {out_file}\n")
    return summary_payload


def main():
    parser = argparse.ArgumentParser(description="PDF-to-Word Quality Verification Harness")
    parser.add_argument("corpus_dir", nargs="?", default="tests/samples", help="Path to PDF samples directory")
    parser.add_argument("--out", default="quality/report.json", help="Path to write JSON quality report")
    parser.add_argument("--mode", choices=["fast", "full"], default="full", help="Harness mode: fast or full")
    args = parser.parse_args()

    run_harness(Path(args.corpus_dir), Path(args.out), mode=args.mode)


if __name__ == "__main__":
    main()
