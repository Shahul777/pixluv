import io
import json
import logging
import re
import sys

import fitz
from PIL import Image as PILImage

RESULT_MARK = "@@LBL "

# Multiple regex patterns for matching Amazon order IDs
# Format: 406 - 7255673 - 1278755 → last-4 = 8755
AMAZON_RE_STRICT = re.compile(
    r"\d{3}\s*[-\u2013]\s*\d{7}\s*[-\u2013]\s*\d{3}(\d{4})"
)
# OCR-friendly: handles garbled dashes, extra spaces, dots
AMAZON_RE_LOOSE = re.compile(
    r"(\d{3})\s*\S?\s*(\d{7})\s*\S?\s*\d{3}(\d{4})"
)
# With "Order" anchor (OCR may read "Id" as "ld", "1d", etc.)
AMAZON_RE_ORDER = re.compile(
    r"[Oo]rder\s*[Il1]?[dD]?\s*[:\.]?\s*(\d{3})\s*\S?\s*(\d{7})\s*\S?\s*\d{3}(\d{4})"
)


def find_oid4(text: str, oid_to_serial: dict) -> str | None:
    """Try multiple strategies to extract 4-digit order ID from text."""
    # Strategy 1: "Order Id:" anchor (most reliable with OCR)
    m = AMAZON_RE_ORDER.search(text)
    if m:
        return m.group(3)
    # Strategy 2: strict 3-7-7 pattern
    m = AMAZON_RE_STRICT.search(text)
    if m:
        return m.group(1)
    # Strategy 3: loose 3-7-7 pattern
    m = AMAZON_RE_LOOSE.search(text)
    if m:
        return m.group(3)
    # Strategy 4: only if "Order" keyword is present somewhere in text,
    # do a direct lookup of known 4-digit IDs (avoids false matches
    # on invoices/random text that happen to contain a 4-digit number)
    if re.search(r"[Oo]rder", text):
        for known_oid in oid_to_serial:
            if known_oid in text:
                return known_oid
    return None


def init_ocr_engine(threads: int | None = None):
    """Return (RapidOCR engine, numpy module).  Raises on failure.

    `threads` caps onnxruntime's per-session thread pool so several worker
    processes can share the CPU without oversubscribing it.
    """
    import numpy as np_mod
    from rapidocr_onnxruntime import RapidOCR
    if threads:
        import rapidocr_onnxruntime.utils as ort_utils
        base_options = ort_utils.SessionOptions

        def _limited_options():
            opts = base_options()
            opts.intra_op_num_threads = threads
            opts.inter_op_num_threads = 1
            return opts

        ort_utils.SessionOptions = _limited_options
    return RapidOCR(), np_mod


def label_quadrants(page) -> list:
    pw = page.rect.width
    ph = page.rect.height
    half_w = pw / 2
    half_h = ph / 2

    # 4 labels per page: top-left, bottom-left, top-right, bottom-right
    return [
        ("top-left",     fitz.Rect(0,      0,      half_w, half_h)),
        ("bottom-left",  fitz.Rect(0,      half_h, half_w, ph)),
        ("top-right",    fitz.Rect(half_w, 0,      pw,     half_h)),
        ("bottom-right", fitz.Rect(half_w, half_h, pw,     ph)),
    ]


def detect_quadrant(page, page_num: int, quad_name: str, clip,
                    oid_to_serial: dict, ocr_engine, np_mod, log,
                    extra_out: dict | None = None) -> str | None:
    """Find the 4-digit order ID of one label quadrant (text, then OCR)."""
    oid4 = None
    clip_h = clip.y1 - clip.y0

    # ── Strategy A: text extraction ─────────────────────────────
    text = page.get_text("text", clip=clip).strip()
    if text:
        if extra_out is not None:
            extra_out["text"] = text
        oid4 = find_oid4(text, oid_to_serial)
        if oid4:
            log.info("P%d %s: TEXT match → %s", page_num+1, quad_name, oid4)
        else:
            log.info("P%d %s: text found but no ID. Preview: %.100s",
                     page_num+1, quad_name, text.replace('\n', ' '))

    # ── Strategy B: OCR on the Order Id region (or Ship To..ShipDate band) ──
    if not oid4 and ocr_engine is not None:
        try:
            # Expand crop upward when extra_out is provided so Customer Tracking captures
            # Ship To, Name, City/Pincode/State, Order Id, and Ship Date in the same OCR pass.
            top_frac = 0.06 if extra_out is not None else 0.30
            bot_frac = 0.65 if extra_out is not None else 0.55
            ocr_clip = fitz.Rect(
                clip.x0, clip.y0 + clip_h * top_frac,
                clip.x1, clip.y0 + clip_h * bot_frac,
            )
            scale = 2.2 if extra_out is not None else 3.0
            pix = page.get_pixmap(matrix=fitz.Matrix(scale, scale), clip=ocr_clip, alpha=False)
            arr = np_mod.frombuffer(pix.samples, dtype=np_mod.uint8).reshape(pix.height, pix.width, pix.n)
            result, _ = ocr_engine(arr)
            if result:
                ocr_text = "\n".join(line[1] for line in result)
                if extra_out is not None and ocr_text:
                    extra_out["text"] = ocr_text
                oid4 = find_oid4(ocr_text, oid_to_serial)
                if oid4:
                    log.info("P%d %s: OCR-region match → %s (text: %.80s)",
                             page_num+1, quad_name, oid4, ocr_text)
        except Exception as exc:
            log.warning("P%d %s: OCR-region failed: %s", page_num+1, quad_name, exc)

    # ── Strategy C: OCR on full label quadrant (fallback) ────
    if not oid4 and ocr_engine is not None:
        try:
            pix = page.get_pixmap(matrix=fitz.Matrix(2, 2), clip=clip, alpha=False)
            arr = np_mod.frombuffer(pix.samples, dtype=np_mod.uint8).reshape(pix.height, pix.width, pix.n)
            result, _ = ocr_engine(arr)
            if result:
                ocr_text = "\n".join(line[1] for line in result)
                if extra_out is not None and ocr_text and not extra_out.get("text"):
                    extra_out["text"] = ocr_text
                oid4 = find_oid4(ocr_text, oid_to_serial)
                if oid4:
                    log.info("P%d %s: OCR-full match → %s",
                             page_num+1, quad_name, oid4)
                else:
                    log.info("P%d %s: OCR-full NO match. Text: %.150s",
                             page_num+1, quad_name, ocr_text)
            else:
                log.info("P%d %s: OCR returned no results", page_num+1, quad_name)
        except Exception as exc:
            log.warning("P%d %s: OCR-full failed: %s", page_num+1, quad_name, exc)

    return oid4


def stamp_quadrant(page, clip, serial_text: str) -> None:
    """Place the serial number at the bottom-right of a label quadrant."""
    # ATSPL is at the very bottom-right of each label.
    # Place serial number just above it, near the right edge.
    x = clip.x1 - 45          # near right edge of label quadrant
    y = clip.y1 - 35          # well above bottom edge (above ATSPL)

    # Also try text search for ATSPL (works if text layer exists)
    atspl_hits = page.search_for("ATSPL", clip=clip)
    if atspl_hits:
        ar = atspl_hits[0]
        x = ar.x0
        y = ar.y0 - 12

    # Draw white background + black serial number
    serial_fs = 14
    tw = fitz.get_text_length(serial_text, fontname="helv",
                              fontsize=serial_fs)
    bg = fitz.Rect(x - 2, y - serial_fs - 1, x + tw + 3, y + 3)
    page.draw_rect(bg, color=None, fill=(1, 1, 1))
    page.insert_text((x, y), serial_text,
                     fontsize=serial_fs, fontname="helv",
                     color=(0, 0, 0))


class LogRecorder:
    """Collects log calls so a worker can send them back to the main process."""

    def __init__(self):
        self.records: list = []

    def _add(self, level: int, msg: str, args) -> None:
        self.records.append([level, msg, [
            a if isinstance(a, (int, float, str)) else str(a) for a in args]])

    def info(self, msg, *args):
        self._add(logging.INFO, msg, args)

    def warning(self, msg, *args):
        self._add(logging.WARNING, msg, args)


def scan_page(doc, page_num: int, oid_to_serial: dict,
              ocr_engine, np_mod, capture_text: bool = False) -> list:
    """Detect every quadrant of one page, stamping matches as it goes (so
    later quadrants see exactly the same page as the sequential scan).
    Returns [[oid4, log_records], ...] (or +[text] if capture_text) in quadrant order."""
    page = doc[page_num]
    out = []
    for quad_name, clip in label_quadrants(page):
        rec = LogRecorder()
        extra = {} if capture_text else None
        oid4 = detect_quadrant(page, page_num, quad_name, clip,
                               oid_to_serial, ocr_engine, np_mod, rec,
                               extra_out=extra)
        if capture_text:
            out.append([oid4, rec.records, (extra or {}).get("text", "")])
        else:
            out.append([oid4, rec.records])
        if oid4 and oid4 in oid_to_serial:
            stamp_quadrant(page, clip, f"{oid_to_serial[oid4]}.")
    return out


def _reply(obj: dict) -> None:
    sys.stdout.write(RESULT_MARK + json.dumps(obj) + "\n")
    sys.stdout.flush()


def _worker_main() -> None:
    """First line: {"pdf", "oid_to_serial", "threads"}; then one {"page": n}
    per line.  Replies with one result line per input line."""
    init = json.loads(sys.stdin.readline())
    capture_text = bool(init.get("capture_text"))
    try:
        oid_to_serial = init["oid_to_serial"]
        doc = fitz.open(init["pdf"])
        ocr_engine, np_mod = init_ocr_engine(init.get("threads"))
    except Exception as exc:
        _reply({"ok": False, "error": str(exc)})
        return
    _reply({"ok": True})

    for line in sys.stdin:
        line = line.strip()
        if not line:
            continue
        page_num = json.loads(line)["page"]
        try:
            quads = scan_page(doc, page_num, oid_to_serial, ocr_engine, np_mod,
                              capture_text=capture_text)
            _reply({"page": page_num, "ok": True, "quads": quads})
        except Exception as exc:
            _reply({"page": page_num, "ok": False, "error": str(exc)})
    doc.close()


if __name__ == "__main__":
    _worker_main()