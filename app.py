
import io
import json
import os
import re
import time
import queue
import logging
import string as _string
import threading
from pathlib import Path
from collections import OrderedDict
import subprocess
import sys
import pdf_index_worker
import label_scan_worker
import math
import shutil
import tempfile
import pdf_combine_worker
import fitz
import wetransfer_upload
from flask import (
    Flask, render_template, request, Response, jsonify, send_file,
)
from db import get_setting, set_setting

app = Flask(__name__)
app.secret_key = os.urandom(32)
app.config["MAX_CONTENT_LENGTH"] = 1024 * 1024 * 1024

_progress_queues: dict[str, queue.Queue] = {}
_progress_lock = threading.Lock()


def _new_progress_queue(task_id: str) -> queue.Queue:
    q: queue.Queue = queue.Queue()
    with _progress_lock:
        _progress_queues[task_id] = q
    return q


def _get_progress_queue(task_id: str) -> queue.Queue | None:
    with _progress_lock:
        return _progress_queues.get(task_id)


def _remove_progress_queue(task_id: str):
    with _progress_lock:
        _progress_queues.pop(task_id, None)


def _emit(q: queue.Queue, *, stage: str, pct: int, detail: str,
          eta_sec: float | None = None, done: bool = False,
          error: str | None = None, result: dict | None = None):
    payload = {
        "stage": stage,
        "pct": pct,
        "detail": detail,
        "done": done,
    }
    if eta_sec is not None:
        payload["eta_sec"] = round(eta_sec, 1)
    if error:
        payload["error"] = error
    if result:
        payload["result"] = result
    q.put(payload)


VARIANT_ORDER = {"4x3": 0, "3x2": 1, "3x3": 2, "4x4": 3, "4x6": 4,"5x7": 5, "magnet": 6,"poster" : 7}
VARIANT_RE = re.compile(r"(3x2|3x3|4x[46]|5x7|magnet|poster)", re.IGNORECASE)
FOUR_DIGIT_RE = re.compile(r"-(\d{4})(?!\d)")
COMPLEX_INDICATORS = re.compile(r"[&]|1_2|2_2|\bset\b", re.IGNORECASE)

COMBINED_RE = re.compile(r"combined", re.IGNORECASE)

PREFIX_RE = re.compile(r"^\d{2,}_")

def _extract_name_from_filename(filename: str) -> str | None:
    """Extract the name portion before the 4-digit order ID from a filename.
    E.g. '01_mike-1239.pdf' -> 'mike', '03_shahul-1239-3x2.pdf' -> 'shahul'."""
    stem = Path(filename).stem
    # Strip numeric prefix (e.g. '01_')
    stem = PREFIX_RE.sub("", stem)
    m = FOUR_DIGIT_RE.search(stem)
    if not m:
        return None
    prefix = stem[:m.start()]
    return prefix.rstrip("-").lower() if prefix else None
def extract_four_digit_id(filename: str) -> str | None:
    m = FOUR_DIGIT_RE.search(filename)
    return m.group(1) if m else None


def extract_all_four_digit_ids(filename: str) -> list[str]:
    return FOUR_DIGIT_RE.findall(filename)
def _get_item_order_ids(item: dict, idx: int) -> list[str]:
    """Return de-duplicated order IDs for a sorted item, preserving order.

    Uses `four_digit_ids` when available, falls back to `four_digit_id`.
    Files with no ID get a synthetic `__unk{idx}` placeholder.
    """
    ids = item.get("four_digit_ids")
    if isinstance(ids, list):
        clean = [str(x) for x in ids if x]
        if clean:
            return list(dict.fromkeys(clean))
    single = item.get("four_digit_id")
    if single:
        return [str(single)]
    return [f"__unk{idx}"]

def detect_variant(filename: str) -> str:
    m = VARIANT_RE.search(filename)
    return m.group(1).lower() if m else "4x3"


def is_complex(filename: str) -> bool:
    return bool(COMPLEX_INDICATORS.search(Path(filename).stem))


def sort_key(filename: str):
    variant = detect_variant(filename)
    complexity = 1 if is_complex(filename) else 0
    alpha = Path(filename).stem.lower()
    return (VARIANT_ORDER.get(variant, 99), complexity, alpha)


def _strip_prefix(filename: str) -> str:
    return PREFIX_RE.sub("", filename)


def _is_combined(filename: str) -> bool:
    return bool(COMBINED_RE.search(filename))
_m1_log = logging.getLogger("module1")
_m1_log.setLevel(logging.INFO)
if not _m1_log.handlers:
    _h = logging.StreamHandler()
    _h.setFormatter(logging.Formatter("%(asctime)s %(name)s %(message)s"))
    _m1_log.addHandler(_h)

def _add_index_to_pdfs(folder: Path, sorted_list: list[dict],
                       q: queue.Queue | None = None) -> dict[str, int]:
# assign a unique serial per order id (first-appearance order) —
    # Every order ID present in a filename gets its own serial, so a
    # combined PDF like "shahul-1234-hameed-3434" registers both 1234
    # and 3434 in the mapping and downstream label numbering.
    # `serial_lookup` also tracks synthetic placeholders for filenames
    # with no detectable ID; `oid_to_serial` only exposes real IDs.
    serial_lookup: dict[str, int] = {}
    oid_to_serial: dict[str, int] = {}
    serial = 0
    for i, item in enumerate(sorted_list):
        for oid in _get_item_order_ids(item, i):
            if oid not in serial_lookup:
                serial += 1
                serial_lookup[oid] = serial
                if not oid.startswith("__unk"):
                    oid_to_serial[oid] = serial_lookup[oid]

    # — group single-order PDFs by order id (for a/b/c suffixes) —
    # Only single-order PDFs get the a)/b) sub-letter treatment.
    # Multi-order combined PDFs get a joined "s1/s2." prefix instead.
    order_groups: dict[str, list[int]] = {}
    for i, item in enumerate(sorted_list):
        ids = _get_item_order_ids(item, i)
        if len(ids) == 1:
            order_groups.setdefault(ids[0], []).append(i)
    oid_sub: dict[str, int] = {}                        # tracks sub-letter
    idx_to_prefix: dict[int, str] = {}
    for i, item in enumerate(sorted_list):
        ids = _get_item_order_ids(item, i)
        if not ids:
            continue

        if len(ids) > 1:
            serials = [str(serial_lookup[oid]) for oid in ids if oid in serial_lookup]
            if serials:
                idx_to_prefix[i] = f"{'/'.join(serials)}."
            continue

        oid = ids[0]
        s = serial_lookup.get(oid)
        if s is None:
            continue
        grp = order_groups.get(oid, [i])
        if len(grp) == 1:
            idx_to_prefix[i] = f"{s}."
        else:
            sub = oid_sub.get(oid, 0)
            letter = _string.ascii_lowercase[sub] if sub < 26 else str(sub)
            idx_to_prefix[i] = f"{s}.{letter})"
            oid_sub[oid] = sub + 1

    # --- stamp each PDF -------------------------------------------------
    total = len(sorted_list)
    jobs: list[tuple[int, str, str]] = []



    for i, item in enumerate(sorted_list):
        pdf_path = folder / item["new_name"]
        if not pdf_path.exists():
            continue
        prefix = idx_to_prefix.get(i, "")
        if not prefix:
            continue
        jobs.append((i, str(pdf_path), prefix))

    done_lock = threading.Lock()
    done_count = 0

    def _report(i: int, error: str | None) -> None:
        nonlocal done_count
        item = sorted_list[i]
        if error is not None:
            _m1_log.warning("Index skip %s: %s", item["new_name"], error)
            return
        if q:
            with done_lock:
                done_count += 1
                n = done_count
            pct = 30 + int(n / total * 10)
            _emit(q, stage="index", pct=pct,
                  detail=f"Indexed {n}/{total}: {idx_to_prefix[i]}{item['new_name']}")

    if len(jobs) >= _INDEX_PARALLEL_MIN:
        jobs = _stamp_index_parallel(jobs, _report)  # returns jobs left undone

    for i, path, prefix in jobs:
        try:
            pdf_index_worker.stamp_index(path, prefix)
            _report(i, None)
        except Exception as exc:
            _report(i, str(exc))

    return oid_to_serial


# Index stamping runs in separate worker processes (PyMuPDF is not
# thread-safe).  Below this many PDFs the process start-up isn't worth it.
_INDEX_PARALLEL_MIN = 4
_INDEX_WORKER_SCRIPT = str(Path(__file__).with_name("pdf_index_worker.py"))


def _stamp_index_parallel(jobs: list[tuple[int, str, str]],
                          report) -> list[tuple[int, str, str]]:
    """Stamp `jobs` across several worker processes.  Calls report(i, error)
    for each finished job and returns any jobs a worker could not run (the
    caller stamps those in-process, exactly as before)."""
    job_q: queue.Queue = queue.Queue()
    for job in jobs:
        job_q.put(job)
    undone: list[tuple[int, str, str]] = []
    undone_lock = threading.Lock()
    n_workers = min(len(jobs), 8, max(2, (os.cpu_count() or 2) - 1))
    creationflags = getattr(subprocess, "CREATE_NO_WINDOW", 0)

    def _worker_thread() -> None:
        try:
            proc = subprocess.Popen(
                [sys.executable, _INDEX_WORKER_SCRIPT],
                stdin=subprocess.PIPE, stdout=subprocess.PIPE,
                text=True, encoding="utf-8", creationflags=creationflags)
        except Exception as exc:
            _m1_log.warning("Index worker failed to start: %s", exc)
            return
        try:
            while True:
                try:
                    job = job_q.get_nowait()
                except queue.Empty:
                    break
                i, path, prefix = job
                try:
                    proc.stdin.write(json.dumps(
                        {"i": i, "path": path, "prefix": prefix}) + "\n")
                    proc.stdin.flush()
                    reply = None
                    for line in proc.stdout:
                        if line.startswith(pdf_index_worker.RESULT_MARK):
                            reply = json.loads(line[len(pdf_index_worker.RESULT_MARK):])
                            break
                    if reply is None:
                        raise RuntimeError("worker exited unexpectedly")
                except Exception as exc:
                    _m1_log.warning("Index worker failed on %s: %s", path, exc)
                    with undone_lock:
                        undone.append(job)
                    return
                report(i, None if reply.get("ok") else
                       reply.get("error", "unknown error"))
        finally:
            try:
                proc.stdin.close()
            except Exception:
                pass
            try:
                proc.wait(timeout=10)
            except Exception:
                proc.kill()

    threads = [threading.Thread(target=_worker_thread, daemon=True)
               for _ in range(n_workers)]
    for t in threads:
        t.start()
    for t in threads:
        t.join()

    # Anything still queued (e.g. every worker failed) is done in-process
    while True:
        try:
            undone.append(job_q.get_nowait())
        except queue.Empty:
            break
    undone.sort()
    return undone


# Amazon label OCR runs in separate worker processes, one page per job.
# Each worker gets a share of the CPU threads so they don't oversubscribe.
_LABEL_PARALLEL_MIN = 2
_LABEL_MAX_WORKERS = 8
_LABEL_WORKER_SCRIPT = str(Path(__file__).with_name("label_scan_worker.py"))


def _scan_label_pages_parallel(label_pdf: Path, total_pages: int,
                               oid_to_serial: dict[str, int],
                               progress, capture_text: bool = False) -> dict[int, list]:
    """Scan label pages across worker processes.  Returns {page_num: quads}
    for every page a worker finished; missing pages are scanned in-process
    by the caller.  Calls progress(n_done) as pages finish."""
    cpu = os.cpu_count() or 2
    n_workers = min(total_pages, _LABEL_MAX_WORKERS, max(2, cpu // 2))
    threads = max(1, cpu // n_workers)
    _m1_log.info("Label OCR: %d worker processes x %d threads", n_workers, threads)

    page_q: queue.Queue = queue.Queue()
    for page_num in range(total_pages):
        page_q.put(page_num)
    results: dict[int, list] = {}
    results_lock = threading.Lock()
    creationflags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
    init_line = json.dumps({"pdf": str(label_pdf),
                            "oid_to_serial": oid_to_serial,
                            "threads": threads,
                            "capture_text": capture_text}) + "\n"

    def _read_reply(proc) -> dict:
        for line in proc.stdout:
            if line.startswith(label_scan_worker.RESULT_MARK):
                return json.loads(line[len(label_scan_worker.RESULT_MARK):])
        raise RuntimeError("worker exited unexpectedly")

    def _worker_thread() -> None:
        try:
            proc = subprocess.Popen(
                [sys.executable, _LABEL_WORKER_SCRIPT],
                stdin=subprocess.PIPE, stdout=subprocess.PIPE,
                text=True, encoding="utf-8", creationflags=creationflags)
        except Exception as exc:
            _m1_log.warning("Label worker failed to start: %s", exc)
            return
        try:
            proc.stdin.write(init_line)
            proc.stdin.flush()
            reply = _read_reply(proc)
            if not reply.get("ok"):
                _m1_log.warning("Label worker init failed: %s", reply.get("error"))
                return
            while True:
                try:
                    page_num = page_q.get_nowait()
                except queue.Empty:
                    break
                try:
                    proc.stdin.write(json.dumps({"page": page_num}) + "\n")
                    proc.stdin.flush()
                    reply = _read_reply(proc)
                except Exception as exc:
                    _m1_log.warning("Label worker failed on page %d: %s",
                                    page_num + 1, exc)
                    return
                if not reply.get("ok"):
                    _m1_log.warning("Label worker error on page %d: %s",
                                    page_num + 1, reply.get("error"))
                    continue
                with results_lock:
                    results[page_num] = reply["quads"]
                    n_done = len(results)
                progress(n_done)
        except Exception as exc:
            _m1_log.warning("Label worker failed: %s", exc)
        finally:
            try:
                proc.stdin.close()
            except Exception:
                pass
            try:
                proc.wait(timeout=10)
            except Exception:
                proc.kill()

    threads_list = [threading.Thread(target=_worker_thread, daemon=True)
                    for _ in range(n_workers)]
    for t in threads_list:
        t.start()
    for t in threads_list:
        t.join()
    return results
    

def _number_shipping_labels(output_folder: Path,
                            oid_to_serial: dict[str, int],
                           q: queue.Queue | None = None,
                            sorted_list: list[dict] | None = None) -> dict | None:
    """Stamp serial numbers on each label inside the shipping-labels PDF.

    Looks for  <output_folder>/label/optimized_shipping_labels.pdf.
    Returns a result dict with filename and match stats, or None.
    """

    label_dir = output_folder / "label"
    label_pdf = label_dir / "optimized_shipping_labels.pdf"
    if not label_pdf.exists():
        label_pdf = output_folder / "optimized_shipping_labels.pdf"
        if not label_pdf.exists():
            _m1_log.info("No shipping label PDF found in %s or %s",
                         output_folder / "label", output_folder)
            return None
        label_dir = output_folder

    _m1_log.info("Found label PDF: %s", label_pdf)


    try:
        doc = fitz.open(str(label_pdf))
    except Exception as exc:
        _m1_log.warning("Cannot open label PDF: %s", exc)
        return None

    labeled_count = 0
    total_pages = len(doc)

    matched_oids: set[str] = set()
    all_label_oids: set[str] = set()
    unrecognised_labels: list[str] = []
    scanned: dict[int, list] = {}
    parallel_scan = total_pages >= _LABEL_PARALLEL_MIN
    if parallel_scan:
        _m1_log.info("Label scan: %d pages, %d known order IDs: %s",
                 total_pages, len(oid_to_serial), list(oid_to_serial.keys()))

        def _scan_progress(n: int) -> None:
            if q:
                _emit(q, stage="labels", pct=40 + int(n / total_pages * 7),
                  detail=f"Labels: scanned page {n}/{total_pages}")

        scanned = _scan_label_pages_parallel(label_pdf, total_pages,
                                         oid_to_serial, _scan_progress)

    _ocr_engine = None
    _np_mod = None
    if not parallel_scan or len(scanned) < total_pages:
    # Pre-init OCR engine once
        try:
            _ocr_engine, _np_mod = label_scan_worker.init_ocr_engine()
            _m1_log.info("OCR engine initialized for label scanning")
        except Exception as exc:
            _m1_log.warning("OCR engine init failed: %s", exc)

    if not parallel_scan:


        _m1_log.info("Label scan: %d pages, %d known order IDs: %s",
                 total_pages, len(oid_to_serial), list(oid_to_serial.keys()))

    for page_num in range(total_pages):
        page = doc[page_num]
        page_scan = scanned.get(page_num)

        for qi, (quad_name, clip) in enumerate(
            label_scan_worker.label_quadrants(page)):

            if page_scan is not None:
                entry = page_scan[qi]
                oid4, log_records = entry[0], entry[1]
                for level, msg, args in log_records:

                    _m1_log.log(level, msg, *args)
            else:
                oid4 = label_scan_worker.detect_quadrant(
        page, page_num, quad_name, clip, oid_to_serial,
        _ocr_engine, _np_mod, _m1_log)


            if not oid4:
                _m1_log.info("P%d %s: UNMATCHED", page_num+1, quad_name)
                unrecognised_labels.append(f"Page {page_num+1} {quad_name}")
                continue

            all_label_oids.add(oid4)

            if oid4 not in oid_to_serial:
                _m1_log.info("P%d %s: found %s but NOT in output PDFs (excess)",
                             page_num+1, quad_name, oid4)
                continue

            matched_oids.add(oid4)
            serial_text = f"[{oid_to_serial[oid4]}]."

            label_scan_worker.stamp_quadrant(page,clip,serial_text)

         
            labeled_count += 1
            _m1_log.info("P%d %s: stamped '%s' for order %s",
                         page_num+1, quad_name, serial_text, oid4)

        if q:
            pct = 48 if parallel_scan else 40 + int((page_num+1) / total_pages * 8)
            _emit(q, stage="labels", pct=pct,
                      detail=f"Labels: page {page_num+1}/{total_pages} "
                             f"({labeled_count} numbered)")

    if labeled_count == 0:
        doc.close()
        return None

    out_name = "numbered_shipping_labels.pdf"
    out_path = label_dir / out_name
    try:
        doc.save(str(out_path))
    except Exception as exc:
        _m1_log.warning("Cannot save numbered labels: %s", exc)
        doc.close()
        return None
    doc.close()
    _m1_log.info("Numbered %d labels -> %s", labeled_count, out_path)

    # Queue asynchronous Amazon customer extraction so PDF stamping returns at full speed
    try:
        import customer_tracking as _ct
        _ct.enqueue_amazon_label_tracking(label_pdf, output_folder)
    except Exception as _ct_exc:
        _m1_log.warning("Customer tracking update (Amazon labels) skipped: %s", _ct_exc)

    # --- Build report data ----------------------------------------------
    output_oids = set(oid_to_serial.keys())
    missed_oids = output_oids - matched_oids           # in PDFs but no label found
    excess_oids = all_label_oids - output_oids         # in labels but no output PDF

    report_lines = [
        "Label Matching Report",
        "=" * 55,
        f"Date: {time.strftime('%Y-%m-%d %H:%M:%S')}",
        f"Label PDF: {label_pdf.name}",
        f"Output Folder: {output_folder.name}",
        "",
        f"Total labels processed:   {labeled_count}",
        f"Total output order IDs:   {len(output_oids)}",
        f"Matched (numbered):       {len(matched_oids)}",
        f"Missed (no label found):  {len(missed_oids)}",
        f"Excess (label only):      {len(excess_oids)}",
        ""
    ]

    # Matched section
    report_lines.append("MATCHED ORDERS (serial -> order ID):")
    report_lines.append("-" * 40)
    for oid in sorted(matched_oids):
        report_lines.append(f"  {oid_to_serial[oid]:>3}. -> {oid}")
    report_lines.append("")

    # Missed section
    if missed_oids:
        report_lines.append("MISSED ORDERS (output PDF exists, no matching label):")
        report_lines.append("-" * 40)
        for oid in sorted(missed_oids):
            report_lines.append(f"  {oid_to_serial[oid]:>3}. -> {oid}  ⚠ NO LABEL")
        report_lines.append("")

    # Excess section
    if excess_oids:
        report_lines.append("EXCESS LABELS (label exists, no matching output PDF):")
        report_lines.append("-" * 40)
        for oid in sorted(excess_oids):
            report_lines.append(f"  {oid}  ⚠ NO OUTPUT PDF")
        report_lines.append("")

    # Unrecognised positions
    if unrecognised_labels:
        report_lines.append("UNREADABLE LABEL POSITIONS (could not extract order ID):")
        report_lines.append("-" * 40)
        for pos in unrecognised_labels:
            report_lines.append(f"  {pos}")
            
            
            
            
            
            
     
        
        
        report_lines.append("")

    # Repeated order IDs (same 4-digit ID, different names)
    if sorted_list:
        oid_to_files: dict[str, list[str]] = {}
        for item in sorted_list:
            item_ids = item.get("four_digit_ids")
            if isinstance(item_ids, list) and item_ids:
                ids = list(dict.fromkeys([str(x) for x in item_ids if x]))
            else:
                oid = item.get("four_digit_id")
                ids = [str(oid)] if oid else []
            for oid in ids:
                oid_to_files.setdefault(oid, []).append(item["new_name"])
        repeated_ids: dict[str, list[str]] = {}
        for oid, files in oid_to_files.items():
            distinct_names = set()
            for fname in files:
                name_part = _extract_name_from_filename(fname)
                if name_part:
                    distinct_names.add(name_part)
            if len(distinct_names) > 1:
                repeated_ids[oid] = files
        if repeated_ids:
            report_lines.append("⚠ REPEATED ORDER IDs (same 4-digit ID, different names):")
            report_lines.append("-" * 40)
            for oid, files in repeated_ids.items():
                report_lines.append(f"  Order ID {oid}:")
                for fn in files:
                    report_lines.append(f"    - {fn}")
            report_lines.append("")
        
        
        
        
        
        
        

    report_path = label_dir / "amazon_label_report.txt"
    report_path.write_text("\n".join(report_lines) + "\n", encoding="utf-8")

    return {
        "filename": out_name,
        "matched": len(matched_oids),
        "missed": len(missed_oids),
        "excess": len(excess_oids),
        "unreadable": len(unrecognised_labels),
        "report": "amazon_label_report.txt",
    }
    
_FK_ORDER_RE = re.compile(r"OD\d{4}(\d{4})\d+")

def _number_flipkart_labels(output_folder: Path,
                            oid_to_serial: dict[str, int],
                            q: queue.Queue | None = None,
                            sorted_list: list[dict] | None = None) -> dict | None:

    label_dir = output_folder / "label"
    label_pdf = label_dir / "flipkart_shipping_labels.pdf"
    if not label_pdf.exists():
        label_pdf = output_folder / "flipkart_shipping_labels.pdf"
        if not label_pdf.exists():
            _m1_log.info("No Flipkart label PDF found in %s or %s",
                         output_folder / "label", output_folder)
            return None
        label_dir = output_folder

    _m1_log.info("Found Flipkart label PDF: %s", label_pdf)

    try:
        doc = fitz.open(str(label_pdf))
    except Exception as exc:
        _m1_log.warning("Cannot open Flipkart label PDF: %s", exc)
        return None
    
    labeled_count = 0
    total_pages = len(doc)

    matched_oids: set[str] = set()
    all_label_oids: set[str] = set()
    unrecognised_labels: list[str] = []

    def _find_fk_oid4(text: str) -> str | None:
        
        for m in _FK_ORDER_RE.finditer(text):
            return m.group(1)
        # Fallback: direct lookup of known 4-digit IDs if "OD" present
        if "OD" in text.upper():
            for known_oid in oid_to_serial:
                if known_oid in text:
                    return known_oid
        return None
    
    _m1_log.info("Flipkart label scan: %d pages, %d known order IDs: %s",
                 total_pages, len(oid_to_serial), list(oid_to_serial.keys()))
    fk_label_texts: list[str] = []
    
    for page_num in range(total_pages):
        page = doc[page_num]
        pw = page.rect.width
        ph = page.rect.height
        half_w = pw / 2
        half_h = ph / 2

        # 4 labels per page (2x2): top-left, top-right, bottom-left, bottom-right
        quadrants = [
            ("top-left",     fitz.Rect(0,      0,      half_w, half_h)),
            ("top-right",    fitz.Rect(half_w, 0,      pw,     half_h)),
            ("bottom-left",  fitz.Rect(0,      half_h, half_w, ph)),
            ("bottom-right", fitz.Rect(half_w, half_h, pw,     ph)),
        ]

        for quad_name, clip in quadrants:
            oid4 = None

            # --- Extract text from this quadrant ---
            text = page.get_text("text", clip=clip).strip()
            if text:
                fk_label_texts.append(text)
                oid4 = _find_fk_oid4(text)
                if oid4:
                    _m1_log.info("P%d %s: Flipkart TEXT match -> %s",
                                 page_num+1, quad_name, oid4)
                else:
                    _m1_log.info("P%d %s: text found but no FK order ID. Preview: %.100s",
                                 page_num+1, quad_name, text.replace('\n', ' '))
            
            if not oid4:
                _m1_log.info("P%d %s: UNMATCHED (Flipkart)", page_num+1, quad_name)
                unrecognised_labels.append(f"Page {page_num+1} {quad_name}")
                continue
            
            all_label_oids.add(oid4)

            if oid4 not in oid_to_serial:
                _m1_log.info("P%d %s: found %s but NOT in output PDFs (excess)",
                             page_num+1, quad_name, oid4)
                continue
            
            matched_oids.add(oid4)
            serial_text = f"{oid_to_serial[oid4]}."

            stamp_x = None
            stamp_y = None

            gifts_hits = page.search_for("Personalized Gifts", clip=clip)
            if gifts_hits:
                # Place serial number below the last "Personalized Gifts" hit
                last_hit = gifts_hits[-1]
                stamp_x = last_hit.x0
                stamp_y = last_hit.y1 + 12  # below the text
            else:
                # Fallback: search for "Polaroid Mini" or the QTY column area
                polaroid_hits = page.search_for("Polaroid Mini", clip=clip)
                if polaroid_hits:
                    last_hit = polaroid_hits[-1]
                    stamp_x = last_hit.x0
                    stamp_y = last_hit.y1 + 24
                else:
                    # Last fallback: place near the bottom of the shipping
                    # label portion (roughly 60% down in the quadrant)
                    stamp_x = clip.x0 + 10
                    stamp_y = clip.y0 + (clip.y1 - clip.y0) * 0.55
            
            # Draw white background + black serial number
            serial_fs = 14
            tw = fitz.get_text_length(serial_text, fontname="helv",
                                      fontsize=serial_fs)
            bg = fitz.Rect(stamp_x - 2, stamp_y - 2,
                           stamp_x + tw + 3, stamp_y + serial_fs + 2)
            page.draw_rect(bg, color=None, fill=(1, 1, 1))
            page.insert_text((stamp_x, stamp_y + serial_fs - 2), serial_text,
                             fontsize=serial_fs, fontname="helv",
                             color=(0, 0, 0))
            
            labeled_count += 1
            _m1_log.info("P%d %s: stamped '%s' for FK order %s",
                         page_num+1, quad_name, serial_text, oid4)
        
        if q:
            pct = 40 + int((page_num + 1) / total_pages * 8)
            _emit(q, stage="labels", pct=pct,
                  detail=f"FK Labels: page {page_num+1}/{total_pages} "
                         f"({labeled_count} numbered)")

    if labeled_count == 0:
        doc.close()
        return None
    
    out_name = "numbered_flipkart_labels.pdf"
    out_path = label_dir / out_name
    try:
        doc.save(str(out_path))
    except Exception as exc:
        _m1_log.warning("Cannot save numbered Flipkart labels: %s", exc)
        doc.close()
        return None
    doc.close()
    _m1_log.info("Numbered %d Flipkart labels -> %s", labeled_count, out_path)

    # Record extracted Flipkart customer details + sibling folder mobiles asynchronously
    try:
        if fk_label_texts:
            import customer_tracking as _ct
            _ct.enqueue_flipkart_label_tracking(fk_label_texts, output_folder)
    except Exception as _ct_exc:
        _m1_log.warning("Customer tracking update (Flipkart labels) skipped: %s", _ct_exc)

    # --- Build report data ---
    output_oids = set(oid_to_serial.keys())
    missed_oids = output_oids - matched_oids
    excess_oids = all_label_oids - output_oids

    report_lines = [
        "Flipkart Label Matching Report",
        "=" * 55,
        f"Date: {time.strftime('%Y-%m-%d %H:%M:%S')}",
        f"Label PDF: {label_pdf.name}",
        f"Output Folder: {output_folder.name}",
        "",
        f"Total labels processed:   {labeled_count}",
        f"Total output order IDs:   {len(output_oids)}",
        f"Matched (numbered):       {len(matched_oids)}",
        f"Missed (no label found):  {len(missed_oids)}",
        f"Excess (label only):      {len(excess_oids)}",
        "",
    ]

    report_lines.append("MATCHED ORDERS (serial -> order ID):")
    report_lines.append("-" * 40)
    for oid in sorted(matched_oids):
        report_lines.append(f"  {oid_to_serial[oid]:>3}. -> {oid}")
    report_lines.append("")

    if missed_oids:
        report_lines.append("MISSED ORDERS (output PDF exists, no matching label):")
        report_lines.append("-" * 40)
        for oid in sorted(missed_oids):
            report_lines.append(f"  {oid_to_serial[oid]:>3}. -> {oid} ⚠ NO LABEL")
        report_lines.append("")

    if excess_oids:
        report_lines.append("EXCESS LABELS (label exists, no matching output PDF):")
        report_lines.append("-" * 40)
        for oid in sorted(excess_oids):
            report_lines.append(f"  {oid}  ⚠ NO OUTPUT PDF")
        report_lines.append("")
    
    if unrecognised_labels:
        report_lines.append("UNREADABLE LABEL POSITIONS:")
        report_lines.append("-" * 40)
        for pos in unrecognised_labels:
            report_lines.append(f"  {pos}")
        report_lines.append("")
    
    report_path = label_dir / "flipkart_label_report.txt"
    report_path.write_text("\n".join(report_lines) + "\n", encoding="utf-8")

    return {
        "filename": out_name,
        "matched": len(matched_oids),
        "missed": len(missed_oids),
        "excess": len(excess_oids),
        "unreadable": len(unrecognised_labels),
        "report": "flipkart_label_report.txt",
    }





# chunk files are stitched together in order, so page order is unchanged.
_COMBINE_PARALLEL_MIN = 8
_COMBINE_MIN_CHUNK = 4
_COMBINE_MAX_WORKERS = 8
_COMBINE_WORKER_SCRIPT = str(Path(__file__).with_name("pdf_combine_worker.py"))


def _run_combine_jobs(jobs: list[tuple[int, list[str], str]], n_workers: int,
                      report) -> list[tuple[int, list[str], str]]:
    """Run merge `jobs` (i, srcs, out) across worker processes.  Calls
    report(i) for each finished job and returns jobs that did not succeed
    (the caller merges those in-process so real errors surface as before)."""
    job_q: queue.Queue = queue.Queue()
    for job in jobs:
        job_q.put(job)
    undone: list[tuple[int, list[str], str]] = []
    undone_lock = threading.Lock()
    creationflags = getattr(subprocess, "CREATE_NO_WINDOW", 0)

    def _worker_thread() -> None:
        try:
            proc = subprocess.Popen(
                [sys.executable, _COMBINE_WORKER_SCRIPT],
                stdin=subprocess.PIPE, stdout=subprocess.PIPE,
                text=True, encoding="utf-8", creationflags=creationflags)
        except Exception as exc:
            _m1_log.warning("Combine worker failed to start: %s", exc)
            return
        try:
            while True:
                try:
                    job = job_q.get_nowait()
                except queue.Empty:
                    break
                i, srcs, out = job
                try:
                    proc.stdin.write(json.dumps(
                        {"i": i, "srcs": srcs, "out": out}) + "\n")
                    proc.stdin.flush()
                    reply = None
                    for line in proc.stdout:
                        if line.startswith(pdf_combine_worker.RESULT_MARK):
                            reply = json.loads(line[len(pdf_combine_worker.RESULT_MARK):])
                            break
                    if reply is None:
                        raise RuntimeError("worker exited unexpectedly")
                except Exception as exc:
                    _m1_log.warning("Combine worker failed on %s: %s", out, exc)
                    with undone_lock:
                        undone.append(job)
                    return
                if reply.get("ok"):
                    report(i)
                else:
                    with undone_lock:
                        undone.append(job)
        finally:
            try:
                proc.stdin.close()
            except Exception:
                pass
            try:
                proc.wait(timeout=30)
            except Exception:
                proc.kill()

    threads = [threading.Thread(target=_worker_thread, daemon=True)
               for _ in range(max(1, min(n_workers, len(jobs))))]
    for t in threads:
        t.start()
    for t in threads:
        t.join()

    while True:
        try:
            undone.append(job_q.get_nowait())
        except queue.Empty:
            break
    undone.sort(key=lambda j: j[0])
    return undone


def _combine_groups(groups: list[tuple[str, list[str]]], label_dir: Path,
                    total: int, q, t0: float) -> None:
    """Merge each (out_name, src_paths) group into label_dir/out_name.
    Output pages/order are the same as the original sequential loop."""
    groups = [(name, paths) for name, paths in groups if paths]
    done_count = 0
    done_lock = threading.Lock()

    def _progress(n_files: int, pct_span: int = 28) -> None:
        nonlocal done_count
        with done_lock:
            done_count += n_files
            n = done_count
        pct = 48 + int((n / total) * pct_span) if total else 48
        elapsed = time.perf_counter() - t0
        rate = n / elapsed if elapsed > 0 else 1
        remaining = (total - n) / rate if rate > 0 else 0
        _emit(q, stage="combine", pct=pct,
              detail=f"Combined {n}/{total} PDFs", eta_sec=remaining)

    n_files = sum(len(p) for _, p in groups)
    if n_files < _COMBINE_PARALLEL_MIN:
        for name, paths in groups:
            pdf_combine_worker.merge_files(
                paths, str(label_dir / name),
                on_file=lambda: _progress(1, 32))
        return

    # A group with no existing files fails on save ... exactly as before
    existing_groups: list[tuple[str, list[str]]] = []
    failing_group: str | None = None
    for name, paths in groups:
        existing = [p for p in paths if os.path.exists(p)]
        if not existing:
            failing_group = name
            break
        existing_groups.append((name, existing))

    cpu = os.cpu_count() or 2
    n_workers = min(_COMBINE_MAX_WORKERS, max(2, cpu - 1))
    n_existing = sum(len(p) for _, p in existing_groups)
    chunk_size = max(_COMBINE_MIN_CHUNK, math.ceil(n_existing / n_workers)) \
        if n_existing else _COMBINE_MIN_CHUNK
    _m1_log.info("Combine: %d files, %d worker processes, chunk size %d",
                 n_existing, n_workers, chunk_size)

    tmp_dir = Path(tempfile.mkdtemp(prefix="__combine_tmp_", dir=str(label_dir)))
    try:
        jobs: list[tuple[int, list[str], str]] = []
        stitch_jobs: list[tuple[int, list[str], str]] = []
        for g, (name, paths) in enumerate(existing_groups):
            out_path = str(label_dir / name)
            chunks = [paths[s:s + chunk_size]
                      for s in range(0, len(paths), chunk_size)]
            if len(chunks) == 1:
                jobs.append((len(jobs), chunks[0], out_path))
                continue
            parts = []
            for k, chunk in enumerate(chunks):
                part = str(tmp_dir / f"g{g}_{k:04d}.pdf")
                jobs.append((len(jobs), chunk, part))
                parts.append(part)
            stitch_jobs.append((len(stitch_jobs), parts, out_path))

        job_sizes = {i: len(srcs) for i, srcs, _ in jobs}
        undone = _run_combine_jobs(jobs, n_workers,
                                   lambda i: _progress(job_sizes[i]))
        for i, srcs, out in undone:
            pdf_combine_worker.merge_files(srcs, out)
            _progress(len(srcs))

        if stitch_jobs:
            _emit(q, stage="combine", pct=76,
                  detail="Joining combined parts...")
            undone = _run_combine_jobs(stitch_jobs, len(stitch_jobs),
                                       lambda i: None)
            for i, srcs, out in undone:
                pdf_combine_worker.merge_files(srcs, out)
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)

    if failing_group is not None:
        pdf_combine_worker.merge_files([], str(label_dir / failing_group))
def _run_module1(folder_path: str, task_id: str, run_wetransfer: bool = False):
    q = _get_progress_queue(task_id)
    if q is None:
        return

    t0 = time.perf_counter()

    try:
        folder = Path(folder_path)
        if not folder.is_dir():
            _emit(q, stage="error", pct=0, detail="", done=True,
                  error=f"Folder not found: {folder_path}")
            return

        label_dir = folder / "label"
        required_labels = (
            label_dir / "optimized_shipping_labels.pdf",
            label_dir / "flipkart_shipping_labels.pdf",
        )
        if not label_dir.is_dir() or not any(p.is_file() for p in required_labels):
            _emit(q, stage="error", pct=0, detail="", done=True,
                  error="Not able to run due to missing LABEL PDFs for stamping")
            return

        _emit(q, stage="cleanup", pct=0,
              detail="Deleting old combined PDFs and ZIP files...")

        for d in (folder, label_dir):
            if not d.is_dir():
                continue
            for f in d.iterdir():
                if f.is_file() and f.suffix.lower() == ".pdf" and (_is_combined(f.stem) or wetransfer_upload.SPLIT_RE.match(f.name)):
                    f.unlink()

        _emit(q, stage="cleanup", pct=5, detail="Old files cleaned up.")

        _emit(q, stage="scan", pct=5, detail="Scanning folder for PDFs...")

        pdf_files = []
        for f in folder.iterdir():
            if not f.is_file():
                continue
            if f.suffix.lower() != ".pdf":
                continue
            if _is_combined(f.stem):
                continue
            clean_name = _strip_prefix(f.name)
            if clean_name != f.name:
                new_path = folder / clean_name
                if new_path.exists() and new_path != f:
                    pdf_files.append(f.name)
                else:
                    f.rename(new_path)
                    pdf_files.append(clean_name)
            else:
                pdf_files.append(f.name)

        if not pdf_files:
            _emit(q, stage="error", pct=0, detail="", done=True,
                  error="No PDF files found (after excluding 'combined').")
            return

        _emit(q, stage="scan", pct=10,
              detail=f"Found {len(pdf_files)} PDFs (excluded 'combined').")

        _emit(q, stage="sort", pct=10, detail="Sorting PDFs...")
        pdf_files.sort(key=sort_key)

        sorted_list = []
        for idx, fname in enumerate(pdf_files, start=1):
            prefix = f"{idx:02d}_"
            all_ids = list(dict.fromkeys(extract_all_four_digit_ids(fname)))
            sorted_list.append({
                "original": fname,
                "new_name": f"{prefix}{fname}",
                "four_digit_id": all_ids[0] if all_ids else None,
                "four_digit_ids": all_ids,
                "variant": detect_variant(fname),
            })

        _emit(q, stage="sort", pct=15,
              detail=f"Sorted {len(sorted_list)} PDFs.")

        _emit(q, stage="rename", pct=15, detail="Renaming files...")
        total = len(sorted_list)

        temp_map: dict[str, str] = {}
        for item in sorted_list:
            src = folder / item["original"]
            if src.exists():
                tmp_name = f"__tmp_{item['new_name']}"
                src.rename(folder / tmp_name)
                temp_map[tmp_name] = item["new_name"]

        renamed_count = 0
        for tmp_name, final_name in temp_map.items():
            (folder / tmp_name).rename(folder / final_name)
            renamed_count += 1
            pct = 15 + int((renamed_count / total) * 15)
            _emit(q, stage="rename", pct=pct,
                  detail=f"Renamed {renamed_count}/{total}")

        _emit(q, stage="rename", pct=30,
              detail=f"All {total} files renamed.")
        _emit(q, stage="index", pct=30,
              detail="Adding serial index to PDF labels...")
        try:
            oid_to_serial = _add_index_to_pdfs(folder, sorted_list, q)
            _emit(q, stage="index", pct=40,
                  detail=f"Indexed {total} PDFs ({len(oid_to_serial)} unique orders).")
        except Exception as exc:
            _m1_log.warning("Index stage failed, skipping: %s", exc)
            oid_to_serial = {}
            _emit(q, stage="index", pct=40,
                  detail="Index step skipped (error).")

        _emit(q, stage="labels", pct=40,
              detail="Looking for shipping labels...")
        try:
            label_result = _number_shipping_labels(folder, oid_to_serial, q, sorted_list)
            if label_result:
                _emit(q, stage="labels", pct=45,
                      detail=f"Created {label_result['filename']} - "
                             f"matched: {label_result['matched']}, "
                             f"missed: {label_result['missed']}, "
                             f"excess: {label_result['excess']}")
            else:
                label_result = None
                _emit(q, stage="labels", pct=45,
                      detail="No Amazon shipping labels found or nothing to number.")
        except Exception as exc:
            _m1_log.warning("Labels stage failed, skipping: %s", exc)
            label_result = None
            _emit(q, stage="labels", pct=45,
                  detail="Labels step skipped (error).")

        try:
            fk_label_result = _number_flipkart_labels(folder, oid_to_serial, q, sorted_list)
            if fk_label_result:
                _emit(q, stage="labels", pct=48,
                      detail=f"Created {fk_label_result['filename']} - "
                             f"matched: {fk_label_result['matched']}, "
                             f"missed: {fk_label_result['missed']}, "
                             f"excess: {fk_label_result['excess']}")
            else:
                _emit(q, stage="labels", pct=48,
                      detail="No Flipkart shipping labels found."
                             if not label_result else
                             "Amazon labels done. No Flipkart labels.")
        except Exception as exc:
            _m1_log.warning("Flipkart labels stage failed, skipping: %s", exc)
            _emit(q, stage="labels", pct=48,
                  detail="Flipkart labels step skipped (error).")

        _emit(q, stage="combine", pct=48,
              detail="Combining PDFs (lossless)...")

        main_items = [item for item in sorted_list if item["variant"] != "4x6"]
        items_4x6 = [item for item in sorted_list if item["variant"] == "4x6"]
        non_4x3_count = sum(1 for item in main_items if item["variant"] != "4x3")
        combined_name = (f"{len(main_items)}-combined-{non_4x3_count}.pdf"
                         if main_items else "")
        combined_name_4x6 = (f"{len(items_4x6)}-combined-4x6.pdf"
                             if items_4x6 else "")

        label_dir.mkdir(exist_ok=True)

        done_count = 0
        for out_name, group_items in ((combined_name, main_items),
                                      (combined_name_4x6, items_4x6)):
            if not group_items:
                continue
            combined_doc = fitz.open()
            for item in group_items:
                done_count += 1
                src_path = folder / item["new_name"]
                if not src_path.exists():
                    continue
                src_doc = fitz.open(str(src_path))
                combined_doc.insert_pdf(src_doc)
                src_doc.close()

                pct = 48 + int((done_count / total) * 32)
                elapsed = time.perf_counter() - t0
                rate = done_count / elapsed if elapsed > 0 else 1
                remaining = (total - done_count) / rate if rate > 0 else 0
                _emit(q, stage="combine", pct=pct,
                      detail=f"Combined {done_count}/{total} PDFs",
                      eta_sec=remaining)

            combined_doc.save(str(label_dir / out_name), deflate=False, garbage=0)
            combined_doc.close()

        _emit(q, stage="combine", pct=80,
              detail="Created in label folder" + " and ".join(
                  n for n in (combined_name, combined_name_4x6) if n))

        _emit(q, stage="report", pct=85,
              detail="Generating pdf output report.txt...")
        id_info: OrderedDict[str, dict] = OrderedDict()
        for item in sorted_list:
            ids = extract_all_four_digit_ids(item["new_name"])
            variant = item["variant"]
            n = len(ids) if ids else 1
            for oid in ids:
                if oid not in id_info:
                    id_info[oid] = {"variant": variant, "count": 0.0, "files": []}
                id_info[oid]["count"] += 1.0 / n
                id_info[oid]["files"].append(item["new_name"])

        report_lines: list[str] = []
        for oid, info in id_info.items():
            c = info["count"]
            count_str = str(int(c)) if c == int(c) else f"{c:.1f}"
            report_lines.append(f"{oid}\t{info['variant']}\t{count_str}")

        repeated_ids: dict[str, list[str]] = {}
        for oid, info in id_info.items():
            distinct_names = set()
            for fname in info["files"]:
                name_part = _extract_name_from_filename(fname)
                if name_part:
                    distinct_names.add(name_part)
            if len(distinct_names) > 1:
                repeated_ids[oid] = info["files"]

        repeated_section = ""
        if repeated_ids:
            repeated_section = "\n⚠ REPEATED ORDER IDs (same 4-digit ID, different names):\n"
            repeated_section += "-" * 50 + "\n"
            for oid, files in repeated_ids.items():
                repeated_section += f"  Order ID {oid}:\n"
                for fn in files:
                    repeated_section += f"    - {fn}\n"
            repeated_section += "\n"

        num_orders = len(id_info)
        total_boards = total
        boards_4x3 = sum(1 for item in sorted_list if item["variant"] == "4x3")
        boards_3x2 = sum(1 for item in sorted_list if item["variant"] == "3x2")
        boards_3x3 = sum(1 for item in sorted_list if item["variant"] == "3x3")
        boards_4x6 = sum(1 for item in sorted_list if item["variant"] == "4x6")
        summary_header = (
            f"Orders: {num_orders}\n"
            f"Total Boards: {total_boards}\n"
            f"4x3 Boards: {boards_4x3}\n"
            f"3x2 Boards: {boards_3x2}\n"
            f"3x3 Boards: {boards_3x3}\n"
            f"4x6 Boards: {boards_4x6}\n"
            f"{'=' * 40}\n"
        )

        report_path = folder / "pdf_output_report.txt"
        report_path.write_text(
            summary_header + "Order ID\tVariant\tCount\n" + "\n".join(report_lines) + "\n" + repeated_section,
            encoding="utf-8",
        )

        _emit(q, stage="report", pct=98,
              detail=f"pdf output report.txt written ({num_orders} orders, {total_boards} boards)")

        wetransfer_info: dict = {}
        if run_wetransfer:
            try:
                wetransfer_info["wetransfer_task_id"] = wetransfer_upload.start_job(folder)
            except ValueError as exc:
                wetransfer_info["wetransfer_error"] = str(exc)

        elapsed_total = round(time.perf_counter() - t0, 1)
        try:
            from db import log_activity
            log_activity("module1", "combine_and_labels", json.dumps({
                "folder": str(folder),
                "orders": num_orders,
                "boards": total_boards,
                "wetransfer": bool(run_wetransfer),
                "elapsed": elapsed_total,
            }))
        except Exception:
            pass
        _emit(q, stage="done", pct=100, done=True,
              detail=f"Completed in {elapsed_total}s",
              result={
                  "sorted_list": sorted_list,
                  "combined_pdf": combined_name,
                  "combined_pdf_4x6": combined_name_4x6,
                  "unique_ids": num_orders,
                  "total_boards": total_boards,
                  "boards_4x3": boards_4x3,
                  "boards_3x2": boards_3x2,
                  "boards_3x3": boards_3x3,
                  "boards_4x6": boards_4x6,
                  "elapsed": elapsed_total,
                  **wetransfer_info,
              })

    except Exception as exc:
        _emit(q, stage="error", pct=0, detail="", done=True,
              error=str(exc))

_preview_cache: dict[str, dict] = {}
_preview_cache_lock = threading.Lock()


@app.route("/", methods=["GET"])
def index():
    return render_template("index.html")


@app.route("/module1/start", methods=["POST"])
def module1_start():
    data = request.get_json(silent=True) or {}
    folder_path = data.get("folder_path", "").strip()
    if not folder_path:
        return jsonify({"error": "folder_path is required"}), 400

    folder_path = os.path.normpath(folder_path)
    run_wetransfer = bool(data.get("run_wetransfer"))

    task_id = f"m1_{int(time.time()*1000)}"
    _new_progress_queue(task_id)

    thread = threading.Thread(
        target=_run_module1, args=(folder_path, task_id, run_wetransfer), daemon=True,
    )
    thread.start()

    return jsonify({"task_id": task_id})


@app.route("/module1/progress/<task_id>")
def module1_progress(task_id: str):
    def generate():
        q = _get_progress_queue(task_id)
        if q is None:
            yield f"data: {json.dumps({'error': 'Unknown task_id', 'done': True})}\n\n"
            return
        while True:
            try:
                msg = q.get(timeout=30)
            except queue.Empty:
                yield ": keepalive\n\n"
                continue
            yield f"data: {json.dumps(msg)}\n\n"
            if msg.get("done"):
                _remove_progress_queue(task_id)
                break
    return Response(generate(), mimetype="text/event-stream",
                    headers={"Cache-Control": "no-cache",
                             "X-Accel-Buffering": "no"})

_M1_SETTING_BASE = "m1_base_folder"
_OUTPUT_FOLDER_RE = re.compile(r"ship.*output", re.IGNORECASE)

@app.route("/module1/base-folder", methods=["GET"])
def m1_get_base_folder():
    folder = get_setting(_M1_SETTING_BASE, "")
    return jsonify({"folder": folder})

@app.route("/module1/base-folder", methods=["POST"])
def m1_set_base_folder():
    data = request.get_json(silent=True) or {}
    folder = data.get("folder", "").strip()
    if not folder:
        return jsonify({"error": "Folder path is required."}), 400
    p = Path(folder)
    if not p.is_dir():
        return jsonify({"error": f"Folder not found: {folder}"}), 400
    
    set_setting(_M1_SETTING_BASE, str(p))
    return jsonify({"ok": True, "folder": str(p)})

@app.route("/module1/output-folders", methods=["GET"])
def m1_list_output_folders():
    base = get_setting(_M1_SETTING_BASE, "")
    if not base or not Path(base).is_dir():
        return jsonify({"error": "Base folder not set or not found."}), 400
    
    folders = []
    for d in sorted(Path(base).iterdir(), key=lambda x: x.name.lower()):
        if d.is_dir() and _OUTPUT_FOLDER_RE.search(d.name):
            pdf_count = sum(1 for f in d.iterdir() if f.is_file() and f.suffix.lower() == ".pdf")
            folders.append({"name": d.name, "path": str(d), "pdf_count": pdf_count})
            
    return jsonify({"folders": folders})
A4_WIDTH = 595.28
A4_HEIGHT = 841.89
HALF_WIDTH = A4_WIDTH / 2
HALF_HEIGHT = A4_HEIGHT / 2

LEFT_HALF_RECT = fitz.Rect(0, 0, HALF_WIDTH, A4_HEIGHT)


def _process_shipping_labels(file_streams: list) -> io.BytesIO:
    merged = fitz.open()
    for stream in file_streams:
        src = fitz.open(stream=stream.read(), filetype="pdf")
        merged.insert_pdf(src)
        src.close()

    left_halves = fitz.open()
    for page_num in range(len(merged)):
        page = merged[page_num]
        new_page = left_halves.new_page(width=HALF_WIDTH, height=A4_HEIGHT)
        new_page.show_pdf_page(fitz.Rect(0, 0, HALF_WIDTH, A4_HEIGHT),
                               merged, page_num,
                               clip=LEFT_HALF_RECT)

    merged.close()

    output = fitz.open()
    total_halves = len(left_halves)

    for i in range(0, total_halves, 2):
        new_page = output.new_page(width=A4_WIDTH, height=A4_HEIGHT)

        dest_left = fitz.Rect(0, 0, HALF_WIDTH, A4_HEIGHT)
        new_page.show_pdf_page(dest_left, left_halves, i)

        if i + 1 < total_halves:
            dest_right = fitz.Rect(HALF_WIDTH, 0, A4_WIDTH, A4_HEIGHT)
            new_page.show_pdf_page(dest_right, left_halves, i + 1)

    left_halves.close()

    buf = io.BytesIO()
    output.save(buf)
    output.close()
    buf.seek(0)
    return buf


@app.route("/shipping-labels", methods=["POST"])
def shipping_labels():
    files = request.files.getlist("pdfs")
    if not files or all(f.filename == "" for f in files):
        return jsonify({"error": "No PDF files uploaded."}), 400

    pdf_files = [f for f in files if f.filename and f.filename.lower().endswith(".pdf")]
    if not pdf_files:
        return jsonify({"error": "No valid PDF files found."}), 400

    buf = _process_shipping_labels(pdf_files)

    return send_file(
        buf,
        mimetype="application/pdf",
        as_attachment=True,
        download_name="optimized_shipping_labels.pdf",
    )

def _process_flipkart_labels(file_streams: list) -> io.BytesIO:
    """Extract shipping label (top half) from each Flipkart page, 4-up on landscape A4."""
    # Merge all uploaded PDFs
    merged = fitz.open()
    for stream in file_streams:
        src = fitz.open(stream=stream.read(), filetype="pdf")
        merged.insert_pdf(src)
        src.close()

    if len(merged) == 0:
        merged.close()
        raise ValueError("No pages found in uploaded PDFs.")

    # Clip the full top half (label area matches quadrant aspect ratio)
    first_page = merged[0]
    page_w = first_page.rect.width
    page_h = first_page.rect.height
    clip_rect = fitz.Rect(0, 0, page_w, page_h / 2)  # 595 x 421

    # Portrait A4, 2x2 grid - labels at 120% of proportional fit (20% extra fill)
    cols, rows = 2, 2
    cell_w = A4_WIDTH / cols    # 297.64
    cell_h = A4_HEIGHT / rows   # 420.95
    zoom = 2.1  # 110% extra fill
    dest_w = cell_w * zoom
    dest_h = cell_h * zoom
    labels_per_page = cols * rows
    total_labels = len(merged)

    # Build output PDF
    output = fitz.open()

    for i in range(0, total_labels, labels_per_page):
        new_page = output.new_page(width=A4_WIDTH, height=A4_HEIGHT)
        for idx in range(labels_per_page):
            if i + idx >= total_labels:
                break
            col = idx % cols
            row = idx // cols
            # Center the zoomed dest_rect within each cell
            cx = col * cell_w + cell_w / 2
            cy = row * cell_h + cell_h / 2
            dest_rect = fitz.Rect(cx - dest_w / 2, cy - dest_h / 2,
                                  cx + dest_w / 2, cy + dest_h / 2)
            new_page.show_pdf_page(dest_rect, merged, i + idx, clip=clip_rect)

    merged.close()

    buf = io.BytesIO()
    output.save(buf)
    output.close()
    buf.seek(0)
    return buf
@app.route("/flipkart-shipping-labels", methods=["POST"])
def flipkart_shipping_labels():
    files = request.files.getlist("pdfs")
    if not files or all(f.filename == "" for f in files):
        return jsonify({"error": "No PDF files uploaded."}), 400

    pdf_files = [f for f in files if f.filename and f.filename.lower().endswith(".pdf")]
    if not pdf_files:
        return jsonify({"error": "No valid PDF files found."}), 400

    buf = _process_flipkart_labels(pdf_files)

    return send_file(
        buf,
        mimetype="application/pdf",
        as_attachment=True,
        download_name="flipkart_shipping_labels.pdf",
    )
_M3_SETTING_BASE = "m3_base_folder"

@app.route("/module3/base-folder", methods=["GET"])
def m3_get_base_folder():
    folder = get_setting(_M3_SETTING_BASE, "")
    return jsonify({"folder": folder})

@app.route("/module3/base-folder", methods=["POST"])
def m3_set_base_folder():
    data = request.get_json(silent=True) or {}
    folder = data.get("folder", "").strip()
    if not folder:
        return jsonify({"error": "Folder path is required."}), 400
    p = Path(folder)
    if not p.is_dir():
        return jsonify({"error": f"Folder not found: {folder}"}), 400
    set_setting(_M3_SETTING_BASE, str(p))
    return jsonify({"ok": True, "folder": str(p)})
@app.route("/module3/search", methods=["POST"])
def module3_search():
    data = request.get_json(silent=True) or {}
    order_id = data.get("order_id", "").strip()

    if not re.fullmatch(r"\d{4}", order_id):
        return jsonify({"error": "Order ID must be exactly 4 digits."}), 400

    base = get_setting(_M3_SETTING_BASE, "")
    if not base or not Path(base).is_dir():
        return jsonify({"error": "Base folder not set or not found."}), 400

    base_path = Path(base)
    matches = []
    match_folders = [] # track which folder each match came from

    for d in sorted(base_path.iterdir(), key=lambda x: x.name.lower()):
        if not d.is_dir() or not _OUTPUT_FOLDER_RE.search(d.name):
            continue
            
        for f in sorted(d.iterdir(), key=lambda x: x.name.lower()):
            if not f.is_file() or f.suffix.lower() != ".pdf":
                continue

            ids_in_name = FOUR_DIGIT_RE.findall(f.name)
            if order_id in ids_in_name:
                try:
                    doc = fitz.open(str(f))
                    page_count = len(doc)
                    doc.close()
                    matches.append({
                        "filename": f.name,
                        "page_count": page_count,
                        "folder_name": d.name,
                    })
                    match_folders.append(str(d))
                except Exception:
                    continue

    if not matches:
        return jsonify({"error": f"No PDFs found with order ID {order_id} in any output folder."}), 404





    _part_re = re.compile(r"[-_\s]*\(?\d+[-_/]\d+\)?")
    # Variants contain 'x': 3x2, 3x3, 4x3, 4x6
    _variant_re_name = re.compile(r"(4x3|4x6|3x2|3x3)", re.IGNORECASE)
    order_keys = set()
    for m in matches:
        fname = m["filename"].rsplit(".", 1)[0]  # strip .pdf
        # Remove part indicators like "(1_2)", "(2_2)", "1-2", "1/2"
        fname_clean = _part_re.sub("", fname).strip().rstrip("-_").strip()
        # Find the order_id position and split into name_part and variant_part
        idx = fname_clean.find(order_id)
        if idx >= 0:
            name_part = fname_clean[:idx].rstrip("-_ ").lower()
            after_id = fname_clean[idx + len(order_id):].strip("-_ ")
            # Only extract known variants (must contain 'x')
            v_match = _variant_re_name.search(after_id)
            variant = v_match.group(1).lower() if v_match else "default"
        else:
            name_part = fname_clean.lower()
            variant = "default"
        order_keys.add((name_part, variant))

    is_multi_order = len(order_keys) > 1



    search_id = f"pv_{int(time.time() * 1000)}"
    with _preview_cache_lock:
        _preview_cache[search_id] = {
            "folders": match_folders,
            "matches": matches,
            "created": time.time(),
        }
        
        # Cleanup old cache entries
        cutoff = time.time() - 1800
        for k in [k for k, v in _preview_cache.items() if v["created"] < cutoff]:
            del _preview_cache[k]

    return jsonify({"search_id": search_id, "matches": matches, "is_multi_order": is_multi_order})


@app.route("/module3/page/<search_id>/<int:match_idx>/<int:page_num>")
def module3_page(search_id: str, match_idx: int, page_num: int):
    with _preview_cache_lock:
        entry = _preview_cache.get(search_id)

    if entry is None:
        return jsonify({"error": "Search expired. Please search again."}), 404
    if match_idx < 0 or match_idx >= len(entry["matches"]):
        return jsonify({"error": "Invalid PDF index."}), 400

    info = entry["matches"][match_idx]
    pdf_path = Path(entry["folders"][match_idx]) / info["filename"]

    if not pdf_path.is_file():
        return jsonify({"error": "PDF file no longer exists."}), 404

    try:
        doc = fitz.open(str(pdf_path))
        if page_num < 0 or page_num >= len(doc):
            doc.close()
            return jsonify({"error": "Invalid page number."}), 400
        pix = doc[page_num].get_pixmap(matrix=fitz.Matrix(1, 1), alpha=False)
        img_data = pix.tobytes("jpeg", jpg_quality=55)
        doc.close()

        return Response(img_data, mimetype="image/jpeg",
                        headers={"Cache-Control": "public, max-age=300"})
    except Exception as exc:
        return jsonify({"error": str(exc)}), 500

from PIL import Image as PILImage


def _compute_dhash(pil_img, hash_size=16):
    img = pil_img.convert("L").resize((hash_size + 1, hash_size), PILImage.LANCZOS)
    pixels = list(img.getdata())
    bits = []
    for row in range(hash_size):
        offset = row * (hash_size + 1)
        for col in range(hash_size):
            bits.append(1 if pixels[offset + col] > pixels[offset + col + 1] else 0)
    return bits


def _hamming(h1, h2):
    return sum(a != b for a, b in zip(h1, h2))


@app.route("/module4/search", methods=["POST"])
def module4_search():
    folder_path = request.form.get("folder_path", "").strip()
    if not folder_path:
        return jsonify({"error": "Folder path is required."}), 400

    folder = Path(os.path.normpath(folder_path))
    if not folder.is_dir():
        return jsonify({"error": f"Folder not found: {folder_path}"}), 400

    if "image" not in request.files:
        return jsonify({"error": "No image uploaded."}), 400
    img_file = request.files["image"]
    if not img_file.filename:
        return jsonify({"error": "No image selected."}), 400

    try:
        query_img = PILImage.open(img_file.stream)
        query_hash = _compute_dhash(query_img)
    except Exception:
        return jsonify({"error": "Could not read the uploaded image."}), 400

    MATCH_THRESHOLD = 64
    results = []

    pdf_files = sorted(
        [f for f in folder.iterdir() if f.is_file() and f.suffix.lower() == ".pdf"],
        key=lambda x: x.name.lower(),
    )

    for pdf_file in pdf_files:
        try:
            doc = fitz.open(str(pdf_file))
            best_dist = 256
            seen_xrefs = set()

            for page in doc:
                for img_info in page.get_images(full=True):
                    xref = img_info[0]
                    if xref in seen_xrefs:
                        continue
                    seen_xrefs.add(xref)
                    try:
                        raw = doc.extract_image(xref)
                        pil = PILImage.open(io.BytesIO(raw["image"]))
                        dist = _hamming(query_hash, _compute_dhash(pil))
                        if dist < best_dist:
                            best_dist = dist
                    except Exception:
                        continue

            if not seen_xrefs:
                for page_num in range(min(len(doc), 5)):
                    try:
                        pix = doc[page_num].get_pixmap(
                            matrix=fitz.Matrix(0.5, 0.5), alpha=False,
                        )
                        pil = PILImage.open(io.BytesIO(pix.tobytes("png")))
                        dist = _hamming(query_hash, _compute_dhash(pil))
                        if dist < best_dist:
                            best_dist = dist
                    except Exception:
                        continue

            page_count = len(doc)
            doc.close()

            if best_dist <= MATCH_THRESHOLD:
                results.append({
                    "filename": pdf_file.name,
                    "page_count": page_count,
                    "distance": best_dist,
                    "similarity": round((1 - best_dist / 256) * 100, 1),
                })
        except Exception:
            continue

    results.sort(key=lambda x: x["distance"])

    if not results:
        return jsonify({"error": "No matching PDFs found for the uploaded image."}), 404

    search_id = f"m4_{int(time.time() * 1000)}"
    with _preview_cache_lock:
        _preview_cache[search_id] = {
            "folder": str(folder),
            "matches": [
                {"filename": m["filename"], "page_count": m["page_count"]}
                for m in results
            ],
            "created": time.time(),
        }

        cutoff = time.time() - 1800
        for k in [k for k, v in _preview_cache.items() if v["created"] < cutoff]:
            del _preview_cache[k]

    return jsonify({"search_id": search_id, "matches": results})

from wholesome_report import wholesome_bp
app.register_blueprint(wholesome_bp)
# --- Register Polaroid bulk-processing blueprint ---
from polaroid_tool import polaroid_bp        # noqa: E402
app.register_blueprint(polaroid_bp)

# --- Module 6: Final Label ---
from amazon_download import amazon_bp        # noqa: E402
app.register_blueprint(amazon_bp)


from flipkart_orders import flipkart_bp        # noqa: E402
app.register_blueprint(flipkart_bp)
from flipkart_ticket import flipkart_ticket_bp
app.register_blueprint(flipkart_ticket_bp)
app.register_blueprint(wetransfer_upload.wetransfer_bp)


from whatsapp_flipkart import flipkart_whatsapp_bp
app.register_blueprint(flipkart_whatsapp_bp)
_M6_SETTING_BASE = "m6_base_folder"
from flipkart_final_report import fk_final_report_bp
app.register_blueprint(fk_final_report_bp)

from reports_tool import reports_bp
app.register_blueprint(reports_bp)
from customer_tracking import customer_tracking_bp  # noqa: E402
app.register_blueprint(customer_tracking_bp)
from amazon_ct_scraper import amazon_ct_bp  # noqa: E402
app.register_blueprint(amazon_ct_bp)
from copilot_ai import copilot_bp  # noqa: E402
app.register_blueprint(copilot_bp)
import telegram_remote  # noqa: E402
app.register_blueprint(telegram_remote.telegram_bp)
telegram_remote.init_app(app)
# Regex to find Amazon-style order IDs like 407-6518891-4216357
_AMAZON_ORDER_RE = re.compile(r"(\d{3})\s*[-—]\s*(\d{7})\s*[-—]\s*(\d{4})\d{3}")

def _extract_label_order_ids_from_page(doc, page_num: int) -> list[dict]:
    """Extract order IDs from a page that may have 1 or 2 labels (left+right halves).
    Returns list of dicts: {'order_id_4': str, 'half': 'left'|'right'|'full'}"""
    page = doc[page_num]
    pw = page.rect.width
    ph = page.rect.height
    results = []

    # Try left half
    left_rect = fitz.Rect(0, 0, pw / 2, ph)
    left_text = page.get_text("text", clip=left_rect)
    left_ids = _AMAZON_ORDER_RE.findall(left_text)
    if left_ids:
        results.append({"order_id_4": left_ids[0], "half": "left"})

    # Try right half
    right_rect = fitz.Rect(pw / 2, 0, pw, ph)
    right_text = page.get_text("text", clip=right_rect)
    right_ids = _AMAZON_ORDER_RE.findall(right_text)
    if right_ids:
        results.append({"order_id_4": right_ids[0], "half": "right"})

    # If nothing found in halves, try full page
    if not results:
        full_text = page.get_text("text")
        full_ids = _AMAZON_ORDER_RE.findall(full_text)
        if full_ids:
            for fid in full_ids:
                results.append({"order_id_4": fid, "half": "full"})

    return results

@app.route("/final-label/base-folder", methods=["GET"])
def fl_get_base_folder():
    folder = get_setting(_M6_SETTING_BASE, "")
    return jsonify({"folder": folder})

@app.route("/final-label/base-folder", methods=["POST"])
def fl_set_base_folder():
    data = request.get_json(silent=True) or {}
    folder = data.get("folder", "").strip()
    if not folder:
        return jsonify({"error": "Folder path is required."}), 400
    p = Path(folder)
    if not p.is_dir():
        return jsonify({"error": f"Folder not found: {folder}"}), 400
    set_setting(_M6_SETTING_BASE, str(p))
    return jsonify({"ok": True, "folder": str(p)})

@app.route("/final-label/process", methods=["POST"])
def fl_process():
    """Process uploaded label PDFs against all output folders in the base folder."""
    base = get_setting(_M6_SETTING_BASE, "")
    if not base or not Path(base).is_dir():
        return jsonify({"error": "Base folder not set or not found."}), 400

    files = request.files.getlist("pdfs")
    if not files or all(f.filename == "" for f in files):
        return jsonify({"error": "No PDF files uploaded."}), 400

    pdf_files = [f for f in files if f.filename and f.filename.lower().endswith(".pdf")]
    if not pdf_files:
        return jsonify({"error": "No valid PDF files found."}), 400

    base_path = Path(base)

    # --- Step 1: Parse all labels from uploaded PDFs ---
    label_docs = []
    label_map: dict[str, list[dict]] = {} # oid4 -> [{ doc_idx, page_num, half }]

    for f in pdf_files:
        doc = fitz.open(stream=f.read(), filetype="pdf")
        doc_idx = len(label_docs)
        label_docs.append(doc)

        for pn in range(len(doc)):
            entries = _extract_label_order_ids_from_page(doc, pn)
            for entry in entries:
                oid4 = entry["order_id_4"]
                if oid4 not in label_map:
                    label_map[oid4] = []
                label_map[oid4].append({
                    "doc_idx": doc_idx,
                    "page_num": pn,
                    "half": entry["half"],
                })

    # --- Step 2: Find all output folders ---
    output_dirs = []
    for d in sorted(base_path.iterdir(), key=lambda x: x.name.lower()):
        if d.is_dir() and _OUTPUT_FOLDER_RE.search(d.name):
            output_dirs.append(d)

    if not output_dirs:
        for doc in label_docs:
            doc.close()
        return jsonify({"error": "No output folders found in base folder."}), 400

    # --- Step 3: For each output folder, match labels ---
    overall_results = []
    total_matched = 0
    total_cancelled = 0
    total_label_pdfs = 0

    for out_dir in output_dirs:
        folder_order_ids: set[str] = set()
        for f in out_dir.iterdir():
            if f.is_file() and f.suffix.lower() == ".pdf":
                ids = FOUR_DIGIT_RE.findall(f.name)
                folder_order_ids.update(ids)

        if not folder_order_ids:
            continue

        matched_ids = []
        cancelled_ids = []
        matched_labels: list[dict] = []

        for oid in sorted(folder_order_ids):
            if oid in label_map:
                matched_ids.append(oid)
                matched_labels.extend(label_map[oid])
            else:
                cancelled_ids.append(oid)

        matched_labels.sort(key=lambda x: (x["doc_idx"], x["page_num"]))

        if matched_labels:
            filtered_doc = fitz.open()

            for lbl in matched_labels:
                src_doc = label_docs[lbl["doc_idx"]]
                src_page = src_doc[lbl["page_num"]]
                pw = src_page.rect.width
                ph = src_page.rect.height

                if lbl["half"] == "left":
                    clip = fitz.Rect(0, 0, pw / 2, ph)
                    new_page = filtered_doc.new_page(width=pw / 2, height=ph)
                    new_page.show_pdf_page(
                        fitz.Rect(0, 0, pw / 2, ph), src_doc, lbl["page_num"],
                        clip=clip
                    )
                elif lbl["half"] == "right":
                    clip = fitz.Rect(pw / 2, 0, pw, ph)
                    new_page = filtered_doc.new_page(width=pw / 2, height=ph)
                    new_page.show_pdf_page(
                        fitz.Rect(0, 0, pw / 2, ph), src_doc, lbl["page_num"],
                        clip=clip
                    )
                else:
                    filtered_doc.insert_pdf(src_doc, from_page=lbl["page_num"],
                                            to_page=lbl["page_num"])

            single_labels = fitz.open()
            for pn in range(len(filtered_doc)):
                pg = filtered_doc[pn]
                new_pg = single_labels.new_page(width=HALF_WIDTH, height=A4_HEIGHT)
                new_pg.show_pdf_page(
                    fitz.Rect(0, 0, HALF_WIDTH, A4_HEIGHT),
                    filtered_doc, pn
                )
            filtered_doc.close()

            final_doc = fitz.open()
            total_singles = len(single_labels)
            for i in range(0, total_singles, 2):
                new_page = final_doc.new_page(width=A4_WIDTH, height=A4_HEIGHT)
                dest_left = fitz.Rect(0, 0, HALF_WIDTH, A4_HEIGHT)
                new_page.show_pdf_page(dest_left, single_labels, i)
                if i + 1 < total_singles:
                    dest_right = fitz.Rect(HALF_WIDTH, 0, A4_WIDTH, A4_HEIGHT)
                    new_page.show_pdf_page(dest_right, single_labels, i + 1)
            single_labels.close()

            label_pdf_name = f"labels-{out_dir.name}.pdf"
            label_pdf_path = out_dir / label_pdf_name
            final_doc.save(str(label_pdf_path))
            final_doc.close()
            total_label_pdfs += 1

        report_lines = []
        report_lines.append(f"Label Report for: {out_dir.name}")
        report_lines.append("=" * 50)
        report_lines.append(f"Total orders in folder: {len(folder_order_ids)}")
        report_lines.append(f"Labels matched: {len(matched_ids)}")
        report_lines.append(f"Cancelled (no label found): {len(cancelled_ids)}")
        report_lines.append("")

        if matched_ids:
            report_lines.append("MATCHED ORDERS:")
            for oid in matched_ids:
                report_lines.append(f" {oid} - Label found")

        if cancelled_ids:
            report_lines.append("")
            report_lines.append("CANCELLED ORDERS (no label found):")
            for oid in cancelled_ids:
                report_lines.append(f" {oid} - CANCELLED")

        report_path = out_dir / "label-report.txt"
        report_path.write_text("\n".join(report_lines) + "\n", encoding="utf-8")

        total_matched += len(matched_ids)
        total_cancelled += len(cancelled_ids)

        overall_results.append({
            "folder": out_dir.name,
            "total_orders": len(folder_order_ids),
            "matched": len(matched_ids),
            "cancelled": len(cancelled_ids),
            "cancelled_ids": cancelled_ids,
            "label_pdf": label_pdf_name if matched_labels else None,
        })

    for doc in label_docs:
        doc.close()

    return jsonify({
        "results": overall_results,
        "summary": {
            "output_folders_processed": len(overall_results),
            "total_matched": total_matched,
            "total_cancelled": total_cancelled,
            "label_pdfs_created": total_label_pdfs,
            "total_labels_parsed": sum(len(v) for v in label_map.values()),
            "unique_label_ids": len(label_map),
        }
    })



from pdf_handler import split_combined_pdf, split_pdf_parts,merge_pdfs

_file_dialog_lock = threading.Lock()

def _native_pick_pdf(multiple: bool) -> list[str]:
    """Open a native file-open dialog on the host and return selected paths."""
    picked: list[str] = []
    failure: list[str] = []

    def _run():
        root = None
        try:
            import tkinter as tk
            from tkinter import filedialog

            root = tk.Tk()
            root.withdraw()
            root.attributes("-topmost", True)
            root.update()
            kwargs = {
                "parent": root,
                "title": "Select PDF file" + ("s" if multiple else ""),
                "filetypes": [("PDF files", "*.pdf"), ("All files", "*.*")],
            }
            if multiple:
                picked.extend(list(filedialog.askopenfilenames(**kwargs) or ()))
            else:
                sel = filedialog.askopenfilename(**kwargs)
                if sel:
                    picked.append(sel)
        except Exception as exc:
            failure.append(str(exc))
        finally:
            if root is not None:
                try:
                    root.destroy()
                except Exception:
                    pass

    # Tk must own its thread; Flask worker threads can't be reused for it
    t = threading.Thread(target=_run, daemon=True)
    t.start()
    t.join(timeout=300)

    if failure:
        raise RuntimeError(failure[0])
    return [os.path.normpath(p) for p in picked]

@app.route("/pick-pdf", methods=["POST"])
def pick_pdf():
    """Show the OS file picker so the user can choose PDFs without typing paths."""
    data = request.get_json(silent=True) or {}
    multiple = bool(data.get("multiple"))

    if not _file_dialog_lock.acquire(blocking=False):
        return jsonify({"error": "A file dialog is already open."}), 409
    try:
        paths = _native_pick_pdf(multiple)
    except Exception as exc:
        return jsonify({"error": f"File picker unavailable: {exc}"}), 500
    finally:
        _file_dialog_lock.release()

    return jsonify({"paths": paths, "cancelled": not paths})

@app.route("/pdf-handler/split", methods=["POST"])
def pdf_handler_split():
    """Split a combined PDF by variant groups."""
    data = request.get_json(silent=True) or {}
    pdf_path = data.get("pdf_path", "").strip().strip('"')
    if not pdf_path:
        return jsonify({"error": "pdf_path is required"}), 400
    pdf_path = os.path.normpath(pdf_path)
    if not os.path.isfile(pdf_path):
        return jsonify({"error": f"File not found: {pdf_path}"}), 400
    result = split_combined_pdf(pdf_path)
    if "error" in result:
        return jsonify(result), 400
    return jsonify(result)
@app.route("/pdf-handler/split-parts", methods=["POST"])
def pdf_handler_split_parts():
    """Split a PDF into two equal halves."""
    data = request.get_json(silent=True) or {}
    pdf_path = data.get("pdf_path", "").strip().strip('"')
    if not pdf_path:
        return jsonify({"error": "pdf_path is required"}), 400
    pdf_path = os.path.normpath(pdf_path)
    if not os.path.isfile(pdf_path):
        return jsonify({"error": f"File not found: {pdf_path}"}), 400
    try:
        parts = int(str(data.get("parts", 2)).strip())
    except ValueError:
        return jsonify({"error": "Number of parts must be a whole number."}), 400
    prefix = str(data.get("prefix") or "")
    result = split_pdf_parts(pdf_path, parts, prefix)
    if "error" in result:
        return jsonify(result), 400
    return jsonify(result)

@app.route("/pdf-handler/merge", methods=["POST"])
def pdf_handler_merge():
    """Merge multiple PDFs into the first one."""
    data = request.get_json(silent=True) or {}
    pdf_paths = data.get("pdf_paths", [])
    if not pdf_paths or not isinstance(pdf_paths, list):
        return jsonify({"error": "pdf_paths array is required"}), 400
    # Normalize paths
    pdf_paths = [os.path.normpath(p.strip().strip('"')) for p in pdf_paths if p.strip()]
    if len(pdf_paths) < 2:
        return jsonify({"error": "At least 2 PDF paths are required"}), 400
    result = merge_pdfs(pdf_paths)
    if "error" in result:
        return jsonify(result), 400
    return jsonify(result)


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=6200, threaded=True)










    
                        