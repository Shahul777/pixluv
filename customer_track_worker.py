"""
Subprocess Worker for Parallel Customer Tracking PDF Scanning
=============================================================
Designed to be launched across multiple CPU cores by ``customer_tracking.py``.
Reads one JSON line from stdin: ``{"pdf_path": "...", "pages": [0, ...]}``.
Writes one JSON line per processed page to stdout:
    ``{"type": "page", "page": <int>, "texts": [<quad_text_0>, ...]}``

Sets single-thread BLAS/OMP hints per worker process so N parallel processes
do not over-subscribe ONNX Runtime threads across CPU cores.
"""

from __future__ import annotations

import json
import os
import re
import sys

# Prevent N processes x N ONNX/OMP threads oversubscription before importing numpy/rapidocr
os.environ.setdefault("OMP_NUM_THREADS", "1")
os.environ.setdefault("OPENBLAS_NUM_THREADS", "1")
os.environ.setdefault("MKL_NUM_THREADS", "1")
os.environ.setdefault("NUMEXPR_NUM_THREADS", "1")


def _quadrants(page):
    r = page.rect
    hw, hh = r.width / 2.0, r.height / 2.0
    import fitz

    return [
        fitz.Rect(0, 0, hw, hh),
        fitz.Rect(hw, 0, r.width, hh),
        fitz.Rect(0, hh, hw, r.height),
        fitz.Rect(hw, hh, r.width, r.height),
    ]


def _extract_ocr_lines(ocr_engine, np_mod, pix) -> str:
    arr = np_mod.frombuffer(pix.samples, dtype=np_mod.uint8).reshape(pix.height, pix.width, pix.n)
    # Fast blank-quadrant check (trailing slots on partial pages)
    if float(arr[::4, ::4].std()) < 3.0:
        return ""
    res, _ = ocr_engine(arr)
    if not res:
        return ""
    return "\n".join(str(item[1]).strip() for item in res if len(item) >= 2 and str(item[1]).strip())


def main() -> None:
    raw_cfg = sys.stdin.readline()
    if not raw_cfg:
        return
    cfg = json.loads(raw_cfg)
    pdf_path = cfg["pdf_path"]
    pages = cfg.get("pages") or []

    import fitz

    doc = fitz.open(pdf_path)
    ocr_engine = None
    np_mod = None
    mat = fitz.Matrix(150.0 / 72.0, 150.0 / 72.0)

    for pno in pages:
        if pno < 0 or pno >= len(doc):
            continue
        page = doc[pno]
        texts: list[str] = []
        for clip in _quadrants(page):
            txt = page.get_text("text", clip=clip).strip()
            if len(txt) >= 35 and re.search(r"\d{3}[-\s]?\d{7}[-\s]?\d{7}|\d{17}", txt):
                texts.append(txt)
                continue

            if ocr_engine is None:
                import numpy as _np
                from rapidocr_onnxruntime import RapidOCR

                np_mod = _np
                ocr_engine = RapidOCR()

            clip_h = clip.y1 - clip.y0
            # Primary band contains Ship To, Name, Address/Pin/State, Order Id, and Ship Date
            sub = fitz.Rect(clip.x0, clip.y0 + clip_h * 0.06, clip.x1, clip.y0 + clip_h * 0.66)
            pix = page.get_pixmap(matrix=mat, clip=sub, alpha=False)
            ocr_txt = _extract_ocr_lines(ocr_engine, np_mod, pix)

            # Fallback if non-empty label had Order Id positioned lower than 0.66
            if ocr_txt and not re.search(r"(?:\d{3}[-\s]?\d{7}[-\s]?\d{7}|[O0]rder\s*[Iil1]d)", ocr_txt, re.IGNORECASE):
                sub_low = fitz.Rect(clip.x0, clip.y0 + clip_h * 0.52, clip.x1, clip.y0 + clip_h * 0.90)
                pix_low = page.get_pixmap(matrix=mat, clip=sub_low, alpha=False)
                low_txt = _extract_ocr_lines(ocr_engine, np_mod, pix_low)
                if low_txt:
                    ocr_txt = f"{ocr_txt}\n{low_txt}"

            if ocr_txt:
                texts.append(ocr_txt)

        sys.stdout.write(json.dumps({"type": "page", "page": pno, "texts": texts}, ensure_ascii=False) + "\n")
        sys.stdout.flush()

    doc.close()


if __name__ == "__main__":
    main()
