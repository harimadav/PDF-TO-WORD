import subprocess
import sys
import tempfile
from pathlib import Path
import cv2
import numpy as np
import pymupdf

SOFFICE = r"C:\Program Files\LibreOffice\program\soffice.exe"


def _to_bgr(page: pymupdf.Page, dpi: int = 100) -> np.ndarray:
    pix = page.get_pixmap(dpi=dpi)
    arr = np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.height, pix.width, pix.n)
    if pix.n == 4:
        return cv2.cvtColor(arr, cv2.COLOR_BGRA2BGR)
    if pix.n == 1:
        return cv2.cvtColor(arr, cv2.COLOR_GRAY2BGR)
    return cv2.cvtColor(arr, cv2.COLOR_RGB2BGR)


def main():
    pdf_path = Path(sys.argv[1])
    out_path = Path(sys.argv[2])
    out_dir = Path(sys.argv[3])
    out_dir.mkdir(parents=True, exist_ok=True)

    with tempfile.TemporaryDirectory(ignore_cleanup_errors=True) as td:
        if out_path.suffix.lower() == ".docx":
            subprocess.run(
                [SOFFICE, f"-env:UserInstallation={(Path(td) / 'p').as_uri()}", "--headless", "--convert-to", "pdf", "--outdir", td, str(out_path)],
                check=True, capture_output=True, timeout=180,
            )
            ren_pdf = Path(td) / f"{out_path.stem}.pdf"
        else:
            ren_pdf = out_path

        d_src = pymupdf.open(str(pdf_path))
        d_ren = pymupdf.open(str(ren_pdf))
        n = max(len(d_src), len(d_ren))
        md_lines = [f"# Side-by-Side: {pdf_path.name}", ""]
        for i in range(n):
            im1 = _to_bgr(d_src[i], 100) if i < len(d_src) else np.full((792, 594, 3), 240, np.uint8)
            im2 = _to_bgr(d_ren[i], 100) if i < len(d_ren) else np.full_like(im1, 240)
            h = max(im1.shape[0], im2.shape[0])
            w = max(im1.shape[1], im2.shape[1])
            p1 = cv2.copyMakeBorder(im1, 0, h - im1.shape[0], 0, w - im1.shape[1], cv2.BORDER_CONSTANT, value=(255, 255, 255))
            p2 = cv2.copyMakeBorder(im2, 0, h - im2.shape[0], 0, w - im2.shape[1], cv2.BORDER_CONSTANT, value=(255, 255, 255))
            sbs = np.hstack([p1, p2])
            hdr = np.full((20, sbs.shape[1], 3), 30, np.uint8)
            cv2.putText(hdr, f"{pdf_path.name} | Page {i+1}/{n}", (8, 15), cv2.FONT_HERSHEY_SIMPLEX, 0.45, (255, 255, 255), 1)
            combined = np.vstack([hdr, sbs])
            out_png = out_dir / f"page_{i+1:03d}.png"
            cv2.imwrite(str(out_png), combined)
            md_lines.append(f"- `{out_png.name}`")
        (out_dir / "index.md").write_text("\n".join(md_lines), encoding="utf-8")
        d_src.close()
        d_ren.close()


if __name__ == "__main__":
    main()
