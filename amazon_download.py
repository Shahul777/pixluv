import datetime
import json
import logging
import math
import os
import queue
import re
import shutil
import threading
import time
from pathlib import Path
from urllib.parse import parse_qsl, urlencode, urlsplit, urlunsplit


from flask import Blueprint, Response, jsonify, request

from db import get_setting, set_setting, log_activity

amazon_bp = Blueprint("amazon_download", __name__)
log = logging.getLogger("amazon_download")
log.setLevel(logging.INFO)
if not log.handlers:
    _h = logging.StreamHandler()
    _h.setFormatter(logging.Formatter("%(asctime)s %(name)s %(message)s"))
    log.addHandler(_h)

# --- Settings -----------------------------------------------------------------
SETTING_BASE_FOLDER = "amazon_download_base_folder"
BROWSER_DATA_DIR = Path(__file__).parent / ".amazon_browser_data"
SELLER_CENTRAL_URL = "https://sellercentral.amazon.in"
ORDERS_URL = f"{SELLER_CENTRAL_URL}/orders-v3/ref=xx_myo_favb_xx?page=1"
_SHIP_FOLDER_RE = re.compile(r"ship.*image", re.IGNORECASE)
# --- Progress infrastructure --------------------------------------------------
_pq: dict[str, queue.Queue] = {}
_pq_lock = threading.Lock()
_stop_flags: dict[str, bool] = {}

# --- Browser state ------------------------------------------------------------
_browser_context = None
_browser_instance = None
_playwright_instance = None
_browser_lock = threading.Lock()
_launch_thread: threading.Thread | None = None
_launch_close_event: threading.Event | None = None
_launch_state: dict = {"running": False, "logged_in": False, "url": ""}

# --- Day-of-week mapping ------------------------------------------------------
DAY_ABBREVS = {
    "Mon": ["Mon", "Monday"],
    "Tue": ["Tue", "Tuesday"],
    "Wed": ["Wed", "Wednesday"],
    "Thu": ["Thu", "Thursday"],
    "Fri": ["Fri", "Friday"],
    "Sat": ["Sat", "Saturday"],
    "Sun": ["Sun", "Sunday"],
}

# --- Variant detection --------------------------------------------------------
# Matches "4 x 3", "4x3", "4 x 3", "3 x 2" etc. in product title
_VARIANT_RE = re.compile(r"(\d)\s*[xX]\s*(\d)")
_VARIANT_PRIORITY = ["magnet", "4x6", "3x2", "3x3"]
_KNOWN_VARIANTS = {"4x3", "4x6", "3x2", "3x3", "magnet"}


def _detect_variant_from_title(title: str) -> str:

    # Normalize: replace various separators to standard form for matching
    normalized = re.sub(r'(\d)\s*[xX×]\s*(\d)', r'\1x\2', title)
    normalized_lower = normalized.lower()

    if "magnet" in normalized_lower:
        return "magnet"

    # Check non-default variants first (priority)
    for v in _VARIANT_PRIORITY:
        if v in normalized_lower:
            return v

    # Check for 4x3 (default)
    if "4x3" in normalized_lower:
        return "4x3"
    # Fallback: regex scan
    matches = _VARIANT_RE.findall(title)
    for w, h in matches:
        key = f"{w}x{h}"
        if key in _KNOWN_VARIANTS and key != "4x3":
            return key

    return "4x3"  # default


def _extract_photo_count_from_title(title: str) -> str:
    """Extract the photo quantity from an Amazon product title.
    Ignores variant dimensions (e.g. 4 X 3) and paper weight (e.g. 300 GSM).
    Returns the count as a string (e.g. '90') or '' if not found.
    """
    if not title:
        return ""

    # 1. Explicit "Customised 90" / "Customized 90"
    m = re.search(r"Customi[sz]ed\s+(\d+)", title, re.IGNORECASE)
    if m:
        return m.group(1)

    # 2. Parenthetical quantity like "(90, 4 X 3)" or "(50 Photos)"
    m = re.search(r"\(\s*(\d+)\s*(?:,|photos?|prints?|pcs?)\b", title, re.IGNORECASE)
    if m:
        return m.group(1)

    # 3. Quantity before photo keywords or after "Pack/Set of"
    m = re.search(
        r"\b(\d+)\s+(?:Mini\s+)?(?:Photo|Polaroid|Print|Magnet)s?\b"
        r"|(?:Pack|Set)\s+of\s+(\d+)\b",
        title,
        re.IGNORECASE,
    )
    if m:
        return m.group(1) or m.group(2)

    # 4. Fallback: strip variant sizes (4x3, 4 X 3) and GSM (300 GSM), take first number left
    cleaned = re.sub(r"\b\d+\s*[xX×]\s*\d+\b", " ", title)
    cleaned = re.sub(r"\b\d+\s*GSM\b", " ", cleaned, flags=re.IGNORECASE)
    m = re.search(r"\b(\d+)\b", cleaned)
    return m.group(1) if m else ""


REPORT_FILENAME = "amazonDownload_report.txt"
_VERSIONED_REPORT_RE = re.compile(
    r"^(\d+)(?:st|nd|rd|th)_run_(?:.*_)?amazonDownload_report\.txt$",
    re.IGNORECASE,
)


def _ordinal(n: int) -> str:
    """Return ordinal string for a positive integer (1 -> '1st', 2 -> '2nd', etc.)."""
    if 11 <= (n % 100) <= 13:
        suffix = "th"
    else:
        suffix = {1: "st", 2: "nd", 3: "rd"}.get(n % 10, "th")
    return f"{n}{suffix}"


def _format_variants_display(variants: list[str] | None, items_detail: list[dict] | None) -> str:
    """Format variants + quantities into a readable string, preserving Qty > 1."""
    if items_detail:
        parts = []
        for it in items_detail:
            v = (it.get("variant") or "4x3").strip()
            qty = int(it.get("quantity", 1) or 1)
            parts.append(f"{v} (Qty: {qty})" if qty > 1 else v)
        if parts:
            return ", ".join(parts)
    if variants:
        return ", ".join(str(v).strip() for v in variants if v)
    return ""


def _parse_variants_display(variants_str: str) -> tuple[list[str], list[dict]]:
    """Parse a variants string like '4x3, 4x6 (Qty: 2)' into (variants, items_detail)."""
    raw = (variants_str or "").strip()
    if not raw or raw == "?":
        return [], []
    tokens = [t.strip() for t in re.split(r",\s*(?![^()]*\))", raw) if t.strip()]
    variants: list[str] = []
    items_detail: list[dict] = []
    for tok in tokens:
        m = re.match(r"^(.*?)\s*\(Qty:\s*(\d+)\)\s*$", tok, re.IGNORECASE)
        if m:
            var_name = m.group(1).strip() or "4x3"
            qty = int(m.group(2))
        else:
            var_name = tok
            qty = 1
        variants.append(var_name)
        items_detail.append({"variant": var_name, "quantity": qty})
    return variants, items_detail


def _load_report_state(base_folder: Path) -> dict:
    """Load combined state from existing amazonDownload_report.txt (supports both
    multi-run combined reports and legacy single-run reports).
    """
    state = {
        "processed_orders": {},   # oid -> dict
        "unresolved_errors": {},  # oid -> dict
        "run_history": [],        # list[dict]
        "error_log": [],          # list[dict]
        "ship_days": [],          # list[str]
    }
    report_path = base_folder / REPORT_FILENAME
    if not report_path.exists():
        return state

    try:
        content = report_path.read_text(encoding="utf-8", errors="replace")
    except Exception:
        return state

    section = None
    has_new_error_sections = False
    legacy_last_updated = ""
    legacy_ship_day = ""
    legacy_summary = {"found": 0, "downloaded": 0, "skipped": 0, "errors": 0, "elapsed": 0.0}
    legacy_this_run_errors: dict[str, dict] = {}
    legacy_qty_hints: list[tuple[str, str, str, int]] = []

    for raw in content.splitlines():
        line = raw.strip()
        if not line or set(line) <= {"=", "-"}:
            continue

        if line.startswith("Last Updated:"):
            legacy_last_updated = line.split(":", 1)[1].strip()
            continue
        if line.startswith("Ship Day"):
            val = line.split(":", 1)[1].strip()
            m_all = re.search(r"\(All runs:\s*([^)]+)\)", val, re.IGNORECASE)
            if m_all:
                for sd in [s.strip() for s in m_all.group(1).split(",") if s.strip()]:
                    if sd not in state["ship_days"]:
                        state["ship_days"].append(sd)
            legacy_ship_day = re.sub(r"\s*\(All runs:.*\)$", "", val, flags=re.IGNORECASE).strip()
            if legacy_ship_day and legacy_ship_day not in state["ship_days"]:
                state["ship_days"].append(legacy_ship_day)
            continue

        if line.startswith("LAST RUN SUMMARY"):
            section = "last_summary"
            continue
        if line.startswith("COMBINED SUMMARY"):
            section = "combined_summary"
            has_new_error_sections = True
            continue
        if line.startswith("RUN HISTORY"):
            section = "run_history"
            has_new_error_sections = True
            continue
        if line.startswith("UNRESOLVED ERRORS"):
            section = "unresolved"
            has_new_error_sections = True
            continue
        if line.startswith("ERROR LOG ACROSS ALL RUNS"):
            section = "error_log"
            has_new_error_sections = True
            continue
        if line.startswith("ALL PROCESSED ORDERS"):
            section = "all"
            continue
        if line.startswith("THIS RUN - NEWLY PROCESSED") or line.startswith("THIS RUN - PROCESSED ORDERS"):
            section = "this_run"
            continue
        if line.startswith("SPECIAL ATTENTION"):
            section = "special"
            continue
        if line.startswith("WHATSAPP ORDERS") or line.startswith("FOLDER ALERTS") or line.startswith("END OF REPORT"):
            section = None
            continue

        if section == "last_summary":
            if line.startswith("Total orders this run"):
                try:
                    legacy_summary["found"] = int(re.sub(r"[^\d]", "", line.split(":", 1)[1]) or 0)
                except ValueError:
                    pass
            elif line.startswith("Downloaded (new)"):
                try:
                    legacy_summary["downloaded"] = int(re.sub(r"[^\d]", "", line.split(":", 1)[1]) or 0)
                except ValueError:
                    pass
            elif line.startswith("Skipped (already in report)"):
                try:
                    legacy_summary["skipped"] = int(re.sub(r"[^\d]", "", line.split(":", 1)[1]) or 0)
                except ValueError:
                    pass
            elif line.startswith("Errors"):
                try:
                    legacy_summary["errors"] = int(re.sub(r"[^\d]", "", line.split(":", 1)[1]) or 0)
                except ValueError:
                    pass
            elif line.startswith("Time Taken"):
                m_t = re.search(r"([\d.]+)", line.split(":", 1)[1])
                if m_t:
                    legacy_summary["elapsed"] = float(m_t.group(1))
        elif section == "run_history":
            m_run = re.match(r"^\d+\.\s*(.+)$", line)
            if m_run:
                parts = [p.strip() for p in m_run.group(1).split("|")]
                run_label = parts[0] if len(parts) > 0 else "1st run"
                m_rn = re.match(r"(\d+)", run_label)
                run_num = int(m_rn.group(1)) if m_rn else len(state["run_history"]) + 1
                entry = {
                    "run_num": run_num,
                    "run_label": run_label,
                    "timestamp": parts[1] if len(parts) > 1 else "",
                    "ship_day": "",
                    "pages_scanned": 1,
                    "found": 0,
                    "downloaded": 0,
                    "skipped": 0,
                    "errors": 0,
                    "elapsed": 0.0,
                    "report_file": "",
                    "stopped": False,
                    "error_notes": [],
                }
                for p in parts[2:]:
                    if p.lower().startswith("ship:"):
                        entry["ship_day"] = p.split(":", 1)[1].strip()
                        if entry["ship_day"] and entry["ship_day"] not in state["ship_days"]:
                            state["ship_days"].append(entry["ship_day"])
                    elif p.lower().startswith("pages:"):
                        entry["pages_scanned"] = int(re.sub(r"[^\d]", "", p.split(":", 1)[1]) or 1)
                    elif p.lower().startswith("found:"):
                        entry["found"] = int(re.sub(r"[^\d]", "", p.split(":", 1)[1]) or 0)
                    elif p.lower().startswith("new:"):
                        entry["downloaded"] = int(re.sub(r"[^\d]", "", p.split(":", 1)[1]) or 0)
                    elif p.lower().startswith("skipped:"):
                        entry["skipped"] = int(re.sub(r"[^\d]", "", p.split(":", 1)[1]) or 0)
                    elif p.lower().startswith("errors:"):
                        entry["errors"] = int(re.sub(r"[^\d]", "", p.split(":", 1)[1]) or 0)
                    elif p.endswith("s") and re.match(r"^[\d.]+s$", p):
                        entry["elapsed"] = float(p[:-1])
                    elif p.lower().endswith(".txt"):
                        entry["report_file"] = p
                    elif "stopped" in p.lower():
                        entry["stopped"] = True
                state["run_history"].append(entry)
            elif state["run_history"] and line.startswith("Errors:"):
                notes_raw = line.split(":", 1)[1].strip()
                if notes_raw:
                    state["run_history"][-1]["error_notes"].append(notes_raw)
        elif section == "unresolved":
            m_err = re.match(r"^\d+\.\s*(.+)$", line)
            if m_err:
                parts = [p.strip() for p in m_err.group(1).split("|")]
                m_oid = re.search(r"\d{3}-\d{7}-\d{7}", parts[0])
                if not m_oid:
                    continue
                oid = m_oid.group(0)
                name = parts[1] if len(parts) > 1 and parts[1] else "?"
                variants_str = parts[2] if len(parts) > 2 else ""
                variants, items_detail = _parse_variants_display(variants_str)
                status = parts[3] if len(parts) > 3 and parts[3] else "error"
                failed_runs: list[str] = []
                reason = ""
                for p in parts[4:]:
                    if p.lower().startswith("failed in:"):
                        failed_runs = [r.strip() for r in p.split(":", 1)[1].split(",") if r.strip()]
                    elif p.lower().startswith("reason:"):
                        reason = p.split(":", 1)[1].strip()
                    elif not reason:
                        reason = p
                state["unresolved_errors"][oid] = {
                    "order_id": oid,
                    "name": name,
                    "variants": variants,
                    "items_detail": items_detail,
                    "status": status,
                    "failed_runs": failed_runs or ["previous run"],
                    "last_run": failed_runs[-1] if failed_runs else "previous run",
                    "last_timestamp": legacy_last_updated,
                    "reason": reason or "Unknown error",
                }
        elif section == "error_log":
            m_el = re.match(r"^\d+\.\s*(.+)$", line)
            if m_el:
                parts = [p.strip() for p in m_el.group(1).split("|")]
                m_oid = re.search(r"\d{3}-\d{7}-\d{7}", parts[0])
                if not m_oid:
                    continue
                oid = m_oid.group(0)
                name = parts[1] if len(parts) > 1 and parts[1] else "?"
                variants_str = parts[2] if len(parts) > 2 else ""
                variants, _ = _parse_variants_display(variants_str)
                status = parts[3] if len(parts) > 3 and parts[3] else "error"
                run_col = parts[4] if len(parts) > 4 else ""
                run_label = run_col
                ts = ""
                m_rt = re.match(r"^(.*?)\s*\(([^)]+)\)\s*$", run_col)
                if m_rt:
                    run_label = m_rt.group(1).strip()
                    ts = m_rt.group(2).strip()
                reason = parts[5] if len(parts) > 5 else "Unknown error"
                resolution = "STILL UNRESOLVED"
                if len(parts) > 6 and parts[6].lower().startswith("status:"):
                    resolution = parts[6].split(":", 1)[1].strip()
                state["error_log"].append({
                    "order_id": oid,
                    "name": name,
                    "variants": variants,
                    "status": status,
                    "run_label": run_label,
                    "timestamp": ts,
                    "reason": reason,
                    "resolution": resolution,
                })
        elif section == "all":
            m_all_row = re.match(r"^\d+\.\s*(.+)$", line)
            if m_all_row:
                parts = [p.strip() for p in m_all_row.group(1).split("|")]
                m_oid = re.search(r"\d{3}-\d{7}-\d{7}", parts[0])
                if not m_oid:
                    continue
                oid = m_oid.group(0)
                name = parts[1] if len(parts) > 1 and parts[1] else "?"
                variants_str = parts[2] if len(parts) > 2 else ""
                variants, items_detail = _parse_variants_display(variants_str)
                status = parts[3] if len(parts) > 3 and parts[3] else "done"
                run_label = parts[4] if len(parts) > 4 and parts[4] else "1st run"
                state["processed_orders"][oid] = {
                    "order_id": oid,
                    "name": name,
                    "variants": variants,
                    "items_detail": items_detail,
                    "status": status,
                    "run_label": run_label,
                }
        elif section == "this_run" and not has_new_error_sections:
            m_tr = re.match(r"^\d+\.\s*(.+)$", line)
            if m_tr:
                parts = [p.strip() for p in m_tr.group(1).split("|")]
                m_oid = re.search(r"\d{3}-\d{7}-\d{7}", parts[0])
                if not m_oid:
                    continue
                oid = m_oid.group(0)
                name = parts[1] if len(parts) > 1 and parts[1] else "?"
                variants_str = parts[2] if len(parts) > 2 else ""
                variants, items_detail = _parse_variants_display(variants_str)
                status = (parts[3] if len(parts) > 3 else "").lower()
                if "error" in status:
                    legacy_this_run_errors[oid] = {
                        "order_id": oid,
                        "name": name,
                        "variants": variants,
                        "items_detail": items_detail,
                        "status": "error",
                        "failed_runs": ["1st run"],
                        "last_run": "1st run",
                        "last_timestamp": legacy_last_updated,
                        "reason": "Failed in previous run (legacy report)",
                    }
                elif oid in state["processed_orders"] and status:
                    state["processed_orders"][oid]["status"] = status
        elif section == "special" and not has_new_error_sections:
            m_qty = re.match(r"^[•\-\*]\s*(.+?)-(\d{4})\s*\(([^)]+)\)\s*->\s*Qty:\s*(\d+)", line)
            if m_qty:
                legacy_qty_hints.append((m_qty.group(1).strip(), m_qty.group(2), m_qty.group(3).strip(), int(m_qty.group(4))))

    # Legacy compatibility: move any errored orders out of processed_orders so they get retried & tracked
    if not has_new_error_sections:
        for oid, err_entry in legacy_this_run_errors.items():
            state["processed_orders"].pop(oid, None)
            state["unresolved_errors"][oid] = err_entry
            state["error_log"].append({
                "order_id": oid,
                "name": err_entry["name"],
                "variants": err_entry["variants"],
                "status": "error",
                "run_label": "1st run",
                "timestamp": legacy_last_updated,
                "reason": err_entry["reason"],
                "resolution": "STILL UNRESOLVED",
            })

        # Restore Qty > 1 hints into legacy processed_orders items_detail
        for h_name, h_oid4, h_var, h_qty in legacy_qty_hints:
            for oid, p_entry in state["processed_orders"].items():
                if oid.endswith(h_oid4) and (not p_entry["name"] or p_entry["name"] == h_name or p_entry["name"] == "?"):
                    updated = False
                    for it in p_entry["items_detail"]:
                        if it.get("variant") == h_var and it.get("quantity", 1) == 1:
                            it["quantity"] = h_qty
                            updated = True
                            break
                    if not updated:
                        p_entry["items_detail"].append({"variant": h_var, "quantity": h_qty})
                    break

        if (state["processed_orders"] or state["unresolved_errors"] or legacy_summary["found"] > 0) and not state["run_history"]:
            err_notes = [
                f"{oid} ({e.get('name', '?')} - {e.get('reason', 'error')})"
                for oid, e in state["unresolved_errors"].items()
            ]
            state["run_history"].append({
                "run_num": 1,
                "run_label": "1st run",
                "timestamp": legacy_last_updated,
                "ship_day": legacy_ship_day,
                "pages_scanned": 1,
                "found": legacy_summary["found"] or (len(state["processed_orders"]) + len(state["unresolved_errors"])),
                "downloaded": legacy_summary["downloaded"] or len(state["processed_orders"]),
                "skipped": legacy_summary["skipped"],
                "errors": legacy_summary["errors"] or len(state["unresolved_errors"]),
                "elapsed": legacy_summary["elapsed"],
                "report_file": f"1st_run_{REPORT_FILENAME}",
                "stopped": False,
                "error_notes": err_notes,
            })

    return state


def _parse_report_order_ids(base_folder: Path) -> set:
    """Return the set of successfully processed full order IDs from amazonDownload_report.txt.
    Errored / unresolved orders are NOT included so subsequent runs automatically retry them."""
    state = _load_report_state(base_folder)
    return set(state["processed_orders"].keys())


def _next_run_number_and_archive_legacy(base_folder: Path) -> int:
    """Determine the next run number from existing *_run_amazonDownload_report.txt files.
    If a legacy amazonDownload_report.txt exists with no versioned run files, archive it
    as 1st_run_amazonDownload_report.txt and start the new run at 2."""
    max_num = 0
    try:
        for f in base_folder.iterdir():
            if not f.is_file():
                continue
            m = _VERSIONED_REPORT_RE.match(f.name)
            if m:
                max_num = max(max_num, int(m.group(1)))
    except OSError:
        pass

    if max_num > 0:
        return max_num + 1

    legacy_report = base_folder / REPORT_FILENAME
    if legacy_report.is_file():
        archived = base_folder / f"1st_run_{REPORT_FILENAME}"
        if not archived.exists():
            try:
                shutil.copy2(legacy_report, archived)
                log.info("Archived existing report as %s", archived.name)
            except OSError as exc:
                log.warning("Could not archive legacy report: %s", exc)
        return 2

    return 1


def _sanitize_name(name: str) -> str:
    """Clean up buyer name for use in folder naming."""
    # Remove special characters, keep alphanumeric and spaces
    name = name.strip()
    # Replace multiple spaces with single
    name = re.sub(r"\s+", " ", name)
    # Remove characters that are invalid in folder names
    name = re.sub(r'[<>:"/\\|?*]', "", name)
    # Convert to lowercase, replace spaces with nothing (or keep as-is)
    # Based on existing convention: shahul-1234, so use lowercase
    return name.strip().lower().replace(" ", "_")


def _build_folder_name(name: str, order_id_4: str, variant: str, photo_count: str = "") -> str:
    """Build folder name based on variant type.
    4x3: name-XXXX
    3x2/3x3: name-XXXX-(count)-variant
    Others: name-XXXX-variant
    """
    clean_name = _sanitize_name(name)
    if variant == "4x3":
        return f"{clean_name}-{order_id_4}"
    elif variant in ("3x2", "3x3") and photo_count:
        return f"{clean_name}-{order_id_4}-({photo_count})-{variant}"

    elif variant == "magnet":
        return f"{clean_name}-{order_id_4}-magnet"
    else:
        return f"{clean_name}-{order_id_4}-{variant}"


def _folder_exists(base_folder: Path, order_id_4: str, name: str, variant: str) -> bool:
    """Check if a folder for this order already exists in base folder or WhatsApp subfolder.
    Matches on name-orderID_last4 pattern only (ignores variant suffix).
    """
    # safe_name = re.sub(r'[<>:"/\\|?*]', '', name).strip().lower()
    # pattern = f"{safe_name}-{order_id_4}"

    safe_name = _sanitize_name(name)
    tag = f"{safe_name}-{order_id_4}"

    def _scan(folder: Path) -> bool:
        if not folder.exists():
            return False
        try:
            for d in folder.iterdir():
                if not d.is_dir():
                    continue
                low = d.name.lower()
                # Matches: name-1234, name-1234-4x6, name-1234-(12)-3x2, etc.
                if low.startswith(tag):
                    return True
        except Exception:
            pass
        return False

    if _scan(base_folder):
        return True
    if _scan(base_folder / "WhatsApp"):
        return True
    return False


# --- Queue helpers ------------------------------------------------------------

def _new_q(task_id: str) -> queue.Queue:
    q: queue.Queue = queue.Queue()
    with _pq_lock:
        _pq[task_id] = q
        _stop_flags[task_id] = False
    return q


def _get_q(task_id: str) -> queue.Queue | None:
    with _pq_lock:
        return _pq.get(task_id)


def _del_q(task_id: str):
    with _pq_lock:
        _pq.pop(task_id, None)
        _stop_flags.pop(task_id, None)


def _is_stopped(task_id: str) -> bool:
    with _pq_lock:
        return _stop_flags.get(task_id, False)


def _emit(q: queue.Queue, **kw):
    q.put(kw)


# --- Browser Management -------------------------------------------------------

def _ensure_browser_dir():
    """Ensure the browser data directory exists."""
    BROWSER_DATA_DIR.mkdir(parents=True, exist_ok=True)


def _launch_browser():
    """Launch a persistent Playwright browser context.
    Returns (playwright, browser, context) tuple.
    """
    global _playwright_instance, _browser_instance, _browser_context

    with _browser_lock:
        if _browser_context is not None:
            try:
                # Test if context is still alive
                _browser_context.pages
                return _playwright_instance, _browser_instance, _browser_context
            except Exception:
                # Context is dead, clean up
                _browser_context = None
                _browser_instance = None
                _playwright_instance = None

        from playwright.sync_api import sync_playwright

        _ensure_browser_dir()

        pw = sync_playwright().start()
        _playwright_instance = pw

        # Launch with persistent context (stores cookies, localStorage, etc.)
        context = pw.chromium.launch_persistent_context(
            user_data_dir=str(BROWSER_DATA_DIR),
            headless=False,
            viewport={"width": 1400, "height": 900},
            args=[
                "--disable-blink-features=AutomationControlled",
                "--no-first-run",
                "--no-default-browser-check",
            ],
            ignore_default_args=["--enable-automation"],
            channel="chromium",
        )
        _browser_context = context
        _browser_instance = None  # persistent context doesn't have separate browser

        log.info("Browser launched with persistent context at %s", BROWSER_DATA_DIR)
        return pw, None, context


def _close_browser():
    """Close the browser and playwright instance cleanly on its owning thread."""
    global _playwright_instance, _browser_instance, _browser_context
    global _launch_thread, _launch_close_event

    with _browser_lock:
        lt = _launch_thread
        ce = _launch_close_event

    if lt is not None and lt.is_alive() and lt is not threading.current_thread():
        if ce is not None:
            ce.set()
        lt.join(timeout=6.0)

    with _browser_lock:
        if _browser_context:
            try:
                _browser_context.close()
            except Exception:
                pass
            _browser_context = None
        if _playwright_instance:
            try:
                _playwright_instance.stop()
            except Exception:
                pass
            _playwright_instance = None
            _browser_instance = None
        _launch_thread = None
        _launch_close_event = None
        _launch_state.update({"running": False, "logged_in": False, "url": ""})


def _is_logged_in(page) -> bool:
    """Check if the current page shows Seller Central logged-in state."""
    try:
        # Check for common logged-in indicators
        # The navbar should have seller name or account menu
        content = page.content()
        if "Sign in" in content and "sellercentral" not in page.url:
            return False
        if "sellercentral.amazon.in" in page.url:
            # Check if we're on a login/auth page
            if "/ap/signin" in page.url or "/ap/oa" in page.url:
                return False
            return True
        return False
    except Exception:
        return False


def _wait_for_login(page, q: queue.Queue, timeout: int = 300) -> bool:
    """Navigate to Seller Central and wait for user to log in if needed."""
    try:
        page.goto(ORDERS_URL, wait_until="domcontentloaded", timeout=20000)
        time.sleep(1)
    except Exception as e:
        log.warning("Navigation timeout, checking state: %s", e)

    # Check if we're already logged in
    if _is_logged_in(page):
        return True

    # We're on a login page - wait for user to manually log in
    _emit(q, stage="login", pct=0,
          detail="Please log in to Amazon Seller Central in the browser window...",
          done=False, needs_login=True)

    start_time = time.time()
    while time.time() - start_time < timeout:
        time.sleep(2)
        try:
            if _is_logged_in(page):
                _emit(q, stage="login", pct=5,
                      detail="Login successful! Proceeding...", done=False)
                return True
            # Also check if URL changed to orders page
            if "orders-v3" in page.url or "sellercentral.amazon.in" in page.url:
                if "/ap/" not in page.url:
                    return True
        except Exception:
            pass

    return False


# --- Scraping Logic -----------------------------------------------------------

def _try_set_100_per_page(page) -> None:
    """Attempt to select 100 results per page if a visible page-size <select> exists."""
    try:
        selects = page.locator("select")
        for i in range(min(selects.count(), 8)):
            sel = selects.nth(i)
            try:
                if not sel.is_visible():
                    continue
            except Exception:
                continue
            opts_data = sel.evaluate(
                """el => Array.from(el.options || []).map(o => ({
                    val: (o.value || '').trim(),
                    txt: (o.textContent || '').trim()
                }))"""
            )
            target_val = None
            for od in (opts_data or []):
                if od["val"] == "100" or re.search(r"\b100\b", od["txt"]):
                    if any(
                        o["val"] in ("15", "25", "50") or re.search(r"\b(?:15|25|50)\b", o["txt"])
                        for o in opts_data
                    ):
                        target_val = od["val"] or od["txt"]
                        break
            if target_val is not None:
                cur_val = str(sel.input_value() or "").strip()
                if cur_val != target_val:
                    sel.select_option(target_val, timeout=3000)
                    time.sleep(1.2)
                    try:
                        page.wait_for_load_state("networkidle", timeout=6000)
                    except Exception:
                        pass
                    try:
                        page.wait_for_selector("a[href*='orders-v3/order/']", timeout=8000)
                    except Exception:
                        pass
                return
    except Exception:
        pass


def _navigate_to_unshipped(page, q: queue.Queue) -> bool:
    """Navigate to the Unshipped orders tab (starting from page 1)."""
    try:
        # Go to orders page if not on orders list (e.g. blank or single order detail URL)
        if "orders-v3" not in page.url or "/orders-v3/order/" in page.url:
            page.goto(ORDERS_URL, wait_until="domcontentloaded", timeout=20000)
            time.sleep(2)

        # Wait for page to be usable
        try:
            page.wait_for_load_state("networkidle", timeout=8000)
        except Exception:
            time.sleep(1)

        # Click on "Unshipped" tab/link if available
        try:
            unshipped_tab = page.locator(
                "a:has-text('Unshipped'), "
                "button:has-text('Unshipped'), "
                "span:has-text('Unshipped'), "
                "[data-test-id*='unshipped'], "
                "li:has-text('Unshipped')"
            )
            if unshipped_tab.count() > 0:
                unshipped_tab.first.click()
                time.sleep(2)
        except Exception:
            pass

        _try_set_100_per_page(page)

        # Verify we can see orders (page loaded successfully)
        time.sleep(1)

        return True
    except Exception as e:
        log.error("Failed to navigate to unshipped: %s", e)
        return False


def _extract_ship_day(ship_text: str) -> str | None:
    # Strategy 1: Look for "Ship by" followed by a day abbreviation
    m = re.search(
        r'Ship\s*by[^:]*:\s*(Mon|Tue|Wed|Thu|Fri|Sat|Sun)',
        ship_text, re.IGNORECASE
    )
    if m:
        raw = m.group(1).strip().capitalize()
        for abbrev in DAY_ABBREVS:
            if raw.startswith(abbrev):
                return abbrev

    # Strategy 2: Parse date like "1 Jul 2026" or "1 Jul, 2026" and get weekday
    date_m = re.search(r'(\d{1,2})\s+(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*[,.]?\s*(\d{4})', ship_text, re.IGNORECASE)
    if date_m:
        try:
            from datetime import datetime
            date_str = f"{date_m.group(1)} {date_m.group(2)[:3]} {date_m.group(3)}"
            dt = datetime.strptime(date_str, "%d %b %Y")
            day_name = dt.strftime("%a")  # Mon, Tue, Wed, ...
            return day_name
        except Exception:
            pass

    # Strategy 3: Direct day abbreviation search (fallback)
    for abbrev in DAY_ABBREVS:
        if re.search(rf'\b{abbrev}\b', ship_text, re.IGNORECASE):
            return abbrev
        for variant in DAY_ABBREVS[abbrev]:
            if variant.lower() in ship_text.lower():
                return abbrev
    return None


def _parse_pagination_snapshot(body_text: str, btn_texts: list[str] | None = None,
                               current_url: str = "", active_page: int = 0) -> dict:
    """Parse Seller Central pagination range, total orders, and total pages."""
    start_idx = 0
    end_idx = 0
    total_orders = 0
    m = re.search(
        r"Showing\s+orders\s+(\d+)\s*[-–]\s*(\d+)\s+of\s+([\d,]+)\s+total\s+orders",
        body_text or "",
        re.IGNORECASE,
    )
    if m:
        start_idx = int(m.group(1))
        end_idx = int(m.group(2))
        total_orders = int(m.group(3).replace(",", ""))

    max_btn_page = 1
    for txt in (btn_texts or []):
        for num in re.findall(r"\b(\d+)\b", str(txt)):
            val = int(num)
            if 1 <= val <= 5000 and val > max_btn_page:
                max_btn_page = val

    url_page = 1
    if current_url:
        m_pg = re.search(r"[?&]page=(\d+)", current_url)
        if m_pg:
            url_page = max(1, int(m_pg.group(1)))

    cur_page = max(active_page or 0, url_page)
    per_page = 0
    if start_idx > 0 and end_idx >= start_idx:
        if total_orders == 0 or end_idx < total_orders:
            # Non-final page: full page span gives exact per_page
            per_page = end_idx - start_idx + 1
        elif start_idx == 1:
            # Single page containing all orders
            per_page = end_idx
        elif cur_page > 1:
            # Last page: infer per_page from orders before this page
            per_page = max(1, (start_idx - 1) // (cur_page - 1))

    if total_orders > 0 and per_page > 0:
        calc_pages = math.ceil(total_orders / per_page)
    else:
        calc_pages = 1

    total_pages = max(1, calc_pages, max_btn_page, cur_page)
    return {
        "start_idx": start_idx,
        "end_idx": end_idx,
        "total_orders": total_orders,
        "per_page": per_page,
        "total_pages": total_pages,
        "url_page": url_page,
    }


def _get_list_page_info(page) -> dict:
    """Read pagination metadata, order IDs on the current page, and Next button state."""
    try:
        raw = page.evaluate(
            """() => {
                const links = Array.from(document.querySelectorAll("a[href*='orders-v3/order/']"));
                const oids = [];
                const seen = new Set();
                for (const a of links) {
                    const href = a.getAttribute('href') || '';
                    const m = href.match(/(\\d{3}-\\d{7}-\\d{7})/);
                    if (m && !seen.has(m[1])) {
                        seen.add(m[1]);
                        oids.push(m[1]);
                    }
                }
                const pgEls = Array.from(document.querySelectorAll(
                    'ul.a-pagination li, .a-pagination a, [class*="pagination"] button, ' +
                    '[class*="pagination"] a, nav[aria-label*="pagination" i] a, nav[aria-label*="pagination" i] button'
                ));
                const btnTexts = pgEls.map(el => (el.innerText || '').trim()).filter(Boolean);
                let activePage = 0;
                const activeEl = document.querySelector(
                    'ul.a-pagination li.a-selected, [aria-current="page"]'
                );
                if (activeEl) {
                    const am = (activeEl.innerText || '').trim().match(/\\b(\\d+)\\b/);
                    if (am) activePage = parseInt(am[1], 10);
                }
                const isDisabled = el => {
                    if (!el) return true;
                    if (el.disabled || el.getAttribute('aria-disabled') === 'true') return true;
                    if (el.classList.contains('a-disabled') || el.classList.contains('disabled')) return true;
                    const li = el.closest('li');
                    if (li && (li.classList.contains('a-disabled') || li.classList.contains('disabled'))) return true;
                    return false;
                };
                const isVisible = el => {
                    const r = el.getBoundingClientRect();
                    return r.width > 0 && r.height > 0;
                };
                let hasNext = false;
                for (const el of pgEls) {
                    const txt = (el.innerText || '').trim();
                    if (/\\bnext\\b/i.test(txt) && isVisible(el) && !isDisabled(el)) {
                        hasNext = true;
                        break;
                    }
                }
                if (!hasNext) {
                    const last = document.querySelector('ul.a-pagination li.a-last:not(.a-disabled)');
                    if (last && isVisible(last)) hasNext = true;
                }
                return {
                    body_text: document.body ? document.body.innerText : '',
                    btn_texts: btnTexts,
                    active_page: activePage,
                    page_order_ids: oids,
                    has_next: hasNext,
                    url: window.location.href || '',
                };
            }"""
        )
    except Exception:
        return {
            "start_idx": 0, "end_idx": 0, "total_orders": 0, "per_page": 0,
            "total_pages": 1, "url_page": 1, "page_order_ids": [], "has_next": False,
        }

    info = _parse_pagination_snapshot(
        raw.get("body_text") or "",
        raw.get("btn_texts") or [],
        raw.get("url") or "",
        active_page=int(raw.get("active_page") or 0),
    )
    info["page_order_ids"] = raw.get("page_order_ids") or []
    info["has_next"] = bool(raw.get("has_next"))
    return info


def _build_page_url(current_url: str, page_num: int) -> str | None:
    """Return `current_url` with `page=<page_num>` updated, or None if not an orders-v3 URL."""
    if not current_url or "orders-v3" not in current_url or "/orders-v3/order/" in current_url:
        return None
    parts = urlsplit(current_url)
    params = [(k, v) for k, v in parse_qsl(parts.query, keep_blank_values=True) if k.lower() != "page"]
    params.append(("page", str(page_num)))
    return urlunsplit((parts.scheme, parts.netloc, parts.path, urlencode(params), parts.fragment))


def _go_to_next_orders_page(page, next_page: int, prev_oids: set[str],
                             prev_range: tuple[int, int], task_id: str | None = None) -> bool:
    """Advance Seller Central orders list to `next_page`.
    Tries clicking the enabled Next/page button first to preserve active tabs/filters,
    and falls back to updating `?page=<next_page>` in the URL if needed."""

    def _page_changed(info: dict) -> bool:
        new_oids = set(info.get("page_order_ids") or [])
        if not new_oids:
            return False
        new_range = (info.get("start_idx", 0), info.get("end_idx", 0))
        if new_range[0] > 0 and new_range != prev_range:
            return True
        if prev_oids and bool(new_oids - prev_oids):
            return True
        return False

    # Strategy 1: Mark & click enabled Next / page-number element in pagination UI
    marked = False
    try:
        marked = bool(page.evaluate(
            """(nextPgStr) => {
                document.querySelectorAll('[data-pixluv-next-page]').forEach(el => {
                    el.removeAttribute('data-pixluv-next-page');
                });
                const isDisabled = el => {
                    if (!el) return true;
                    if (el.disabled || el.getAttribute('aria-disabled') === 'true') return true;
                    if (el.classList.contains('a-disabled') || el.classList.contains('disabled')) return true;
                    const li = el.closest('li');
                    if (li && (li.classList.contains('a-disabled') || li.classList.contains('disabled'))) return true;
                    return false;
                };
                const isVisible = el => {
                    const r = el.getBoundingClientRect();
                    return r.width > 0 && r.height > 0;
                };
                // 1a. Classic AUI Next link
                const auiNext = document.querySelector('ul.a-pagination li.a-last:not(.a-disabled) a')
                             || document.querySelector('ul.a-pagination li.a-last:not(.a-disabled)');
                if (auiNext && isVisible(auiNext) && !isDisabled(auiNext)) {
                    auiNext.setAttribute('data-pixluv-next-page', '1');
                    return true;
                }
                // 1b. Pagination Next button/link
                const pgEls = Array.from(document.querySelectorAll(
                    '[class*="pagination"] a, [class*="pagination"] button, ' +
                    'nav[aria-label*="pagination" i] a, nav[aria-label*="pagination" i] button, ' +
                    'ul.a-pagination a, ul.a-pagination button'
                ));
                for (const el of pgEls) {
                    const txt = (el.innerText || '').trim();
                    if (/\\bnext\\b/i.test(txt) && isVisible(el) && !isDisabled(el)) {
                        el.setAttribute('data-pixluv-next-page', '1');
                        return true;
                    }
                }
                // 1c. Exact next page number button/link
                for (const el of pgEls) {
                    const txt = (el.innerText || '').trim();
                    if (txt === nextPgStr && isVisible(el) && !isDisabled(el)) {
                        el.setAttribute('data-pixluv-next-page', '1');
                        return true;
                    }
                }
                return false;
            }""",
            str(next_page),
        ))
    except Exception:
        marked = False

    if marked:
        try:
            btn = page.locator("[data-pixluv-next-page='1']").first
            btn.scroll_into_view_if_needed()
            btn.click(timeout=5000)

            deadline = time.time() + 12.0
            while time.time() < deadline:
                if task_id and _is_stopped(task_id):
                    return False
                time.sleep(0.35)
                info = _get_list_page_info(page)
                if _page_changed(info):
                    time.sleep(0.6)
                    return True
        except Exception as exc:
            log.warning("Click pagination to page %d failed, trying URL fallback: %s", next_page, exc)

    # Strategy 2: URL navigation fallback (?page=next_page)
    next_url = _build_page_url(page.url, next_page)
    if next_url:
        try:
            page.goto(next_url, wait_until="domcontentloaded", timeout=20000)
            try:
                page.wait_for_load_state("networkidle", timeout=6000)
            except Exception:
                pass
            try:
                page.wait_for_selector("a[href*='orders-v3/order/']", timeout=10000)
            except Exception:
                pass
            time.sleep(1)
            info = _get_list_page_info(page)
            if _page_changed(info):
                return True
        except Exception as exc:
            log.warning("URL pagination to page %d failed: %s", next_page, exc)

    return False


def _scrape_order_list(page, ship_day: str, q: queue.Queue,
                       task_id: str | None = None,
                       scan_meta: dict | None = None) -> list[dict]:
    """Scrape all matching orders across all available pages of unshipped orders.

    Returns list of dicts: {order_id, order_id_4, ship_day, items: [{title, variant, order_item_id}]}
    """
    orders = []
    seen_ids = set()
    pages_scanned = 0
    max_pages = 100

    for page_num in range(1, max_pages + 1):
        if task_id and _is_stopped(task_id):
            break

        # Wait for the orders table to load on this page
        try:
            page.wait_for_selector(
                "a[href*='orders-v3/order/']",
                timeout=10000
            )
        except Exception:
            pass

        time.sleep(1)

        page_info = _get_list_page_info(page)
        total_pages_est = max(page_num, page_info.get("total_pages", 1))
        page_oids_before = set(page_info.get("page_order_ids") or [])
        range_before = (page_info.get("start_idx", 0), page_info.get("end_idx", 0))

        if page_num > 1 and not page_oids_before:
            log.info("Page %d returned no order links; stopping pagination.", page_num)
            break

        pages_scanned = page_num
        if total_pages_est > 1 or page_num > 1:
            _emit(q, stage="scan", pct=min(10, 5 + page_num),
                  detail=f"Scanning unshipped orders (Page {page_num}/{total_pages_est})...",
                  done=False)
        else:
            _emit(q, stage="scan", pct=5, detail="Scanning unshipped orders...", done=False)

        # Find all order rows by looking for order ID links on this page
        order_links = page.locator("a[href*='orders-v3/order/']")
        link_count = order_links.count()
        page_matched = 0

        for li in range(link_count):
            try:
                link_el = order_links.nth(li)
                href = link_el.get_attribute("href") or ""
                m = re.search(r"(\d{3}-\d{7}-\d{7})", href)
                if not m:
                    continue
                order_id = m.group(1)

                # Skip duplicates (same order ID across links or across pages)
                if order_id in seen_ids:
                    continue
                seen_ids.add(order_id)

                order_id_4 = order_id[-4:]

                # Navigate up to the closest <tr> ancestor for THIS order only
                row = link_el.locator("xpath=ancestor::tr[1]")
                if row.count() == 0:
                    row = link_el.locator("xpath=ancestor::div[1]")
                    if row.count() == 0:
                        continue

                row_text = row.first.inner_text()

                # Extract ship date from THIS row's text only
                detected_day = _extract_ship_day(row_text)

                # Extract product title from THIS row
                product_link = row.first.locator(
                    "a[href*='catalog'], a[href*='product'], "
                    "td:nth-child(4) a, td:nth-child(5) a"
                )
                title = ""
                if product_link.count() > 0:
                    title = product_link.first.inner_text().strip()

                if not title:
                    title_m = re.search(
                        r'((?:PixLuv|Pixluv|PIXLUV)[^\|]{10,})',
                        row_text, re.IGNORECASE
                    )
                    if title_m:
                        title = title_m.group(1).strip()

                variant = _detect_variant_from_title(title) if title else "4x3"
                items = [{"title": title[:150], "variant": variant}] if title else []

                if detected_day and detected_day.lower() != ship_day.lower():
                    log.info("  SKIP %s (ship: %s != %s)", order_id, detected_day, ship_day)
                    continue

                if not detected_day and not items:
                    continue

                orders.append({
                    "order_id": order_id,
                    "order_id_4": order_id_4,
                    "ship_day": detected_day,
                    "items": items,
                    "ship_text": row_text[:200],
                })
                page_matched += 1

            except Exception as e:
                log.warning("Error processing order link %d on page %d: %s", li, page_num, e)
                continue

        log.info("Page %d/%d: scanned %d orders (%d matched '%s')",
                 page_num, total_pages_est, len(page_oids_before), page_matched, ship_day)

        # Determine if more pages are available
        end_idx = page_info.get("end_idx", 0)
        total_orders_avail = page_info.get("total_orders", 0)
        if total_orders_avail > 0 and end_idx > 0:
            if end_idx >= total_orders_avail:
                break
        elif not page_info.get("has_next") and page_num >= page_info.get("total_pages", 1):
            break

        if task_id and _is_stopped(task_id):
            break

        next_page = page_num + 1
        _emit(q, stage="scan", pct=min(10, 5 + page_num),
              detail=f"Moving to unshipped orders page {next_page}/{max(total_pages_est, next_page)}...",
              done=False)
        if not _go_to_next_orders_page(page, next_page, page_oids_before, range_before, task_id=task_id):
            log.warning("Could not advance beyond page %d; stopping pagination.", page_num)
            break

    if scan_meta is not None:
        scan_meta["pages_scanned"] = max(1, pages_scanned)

    log.info("=" * 60)
    log.info("SCAN RESULTS: %d orders matched ship day '%s' across %d page(s)",
             len(orders), ship_day, max(1, pages_scanned))
    log.info("-" * 60)
    for i, o in enumerate(orders, 1):
        variants = ", ".join(it.get("variant", "?") for it in o.get("items", [])) or "?"
        log.info("  %d. %s  (ship: %s, variant: %s)",
                 i, o["order_id"], o.get("ship_day", "?"), variants)
    log.info("=" * 60)

    _emit(q, stage="scan", pct=10,
          detail=f"Found {len(orders)} orders matching ship day '{ship_day}' ({max(1, pages_scanned)} page(s))",
          done=False)

    return orders


def _get_order_details(page, order_id: str, q: queue.Queue) -> dict | None:
    """Navigate to order detail page and extract:
- Ship-to name
- All order items with their orderItemId
- Ship-by date (for verification)
    
    Returns dict: {name, ship_day, items: [{title, variant, order_item_id}]}
    """
    detail_url = f"{SELLER_CENTRAL_URL}/orders-v3/order/{order_id}"

    try:
        page.goto(detail_url, wait_until="domcontentloaded", timeout=20000)
        time.sleep(1)
        try:

            page.wait_for_load_state("networkidle", timeout=8000)
        except Exception:
            time.sleep(1)
    except Exception:
        time.sleep(2)

    time.sleep(2)

    # Extract "Ship to" name & shipping address block
    ship_to_name = None
    ship_to_address = ""
    try:
        # The "Ship to" section contains the recipient name
        # Look for the Ship to heading and get the name below it
        ship_to_section = page.locator(
            "div:has(> h2:has-text('Ship to')), "
            "div:has(> h3:has-text('Ship to')), "
            "div:has(> *:has-text('Ship to'))"
        )
        if ship_to_section.count() > 0:
            section_text = ship_to_section.first.inner_text()
            # Name is typically the first line after "Ship to"
            lines = [l.strip() for l in section_text.split("\n") if l.strip()]
            for i, line in enumerate(lines):
                if "ship to" in line.lower():
                    # Next non-empty line should be the name
                    if i + 1 < len(lines):
                        candidate = lines[i + 1].strip()
                        # Skip if it looks like an address part
                        if candidate and not candidate.startswith("#") and \
                           not re.match(r"^\d", candidate) and \
                           len(candidate) < 50:
                            ship_to_name = candidate
                            addr_parts = []
                            for al in lines[i + 2:]:
                                low_al = al.lower()
                                if any(k in low_al for k in ("contact buyer", "more details", "see all", "phone", "address type")):
                                    break
                                addr_parts.append(al)
                            if addr_parts:
                                ship_to_address = ", ".join(addr_parts[:6])
                            break
    except Exception as e:
        log.warning("Could not extract Ship To name: %s", e)

    # Fallback: try to find name directly
    if not ship_to_name:
        try:
            # Look for bold text in the ship-to section
            name_el = page.locator(
                ".ship-to-name, "
                "[data-test-id='ship-to-name'], "
                "div.a-row.a-spacing-none.a-size-base.a-text-bold"
            )
            if name_el.count() > 0:
                ship_to_name = name_el.first.inner_text().strip()
        except Exception:
            pass

    # Another fallback: regex search in page content
    if not ship_to_name:
        try:
            content = page.content()
            # Look for text after "Ship to" header
            m = re.search(
                r"Ship\s+to.*?[<[^>]*>]\s*([A-Z][a-z]+(?:\s+[A-Z][a-z]+)*)",
                content, re.DOTALL
            )
            if m:
                ship_to_name = m.group(1).strip()
        except Exception:
            pass

    if not ship_to_name:
        # Last resort: try the "Contact Buyer" name area
        try:
            buyer_el = page.locator("a:has-text('See all'), span:has-text('Contact Buyer')")
            if buyer_el.count() > 0:
                parent_text = buyer_el.first.locator("xpath=..").inner_text()
                # Extract name near "Contact Buyer"
                lines = parent_text.split("\n")
                for line in lines:
                    line = line.strip()
                    if line and "Contact" not in line and "See all" not in line \
                       and "order" not in line.lower() and len(line) < 30:
                        ship_to_name = line
                        break
        except Exception:
            pass

    # Extract ship-by date
    ship_day = None
    try:
        ship_by_el = page.locator("text=/Ship by/i")
        if ship_by_el.count() > 0:
            ship_text = ship_by_el.first.locator("xpath=..").inner_text()
            ship_day = _extract_ship_day(ship_text)
    except Exception:
        pass

    # Extract order items with their Order Item IDs
    items = []
    try:
        # Each item in "Order contents" section has product title and Order Item ID
        # Look for all product rows
        content = page.content()

        # Find orderItemId values - they appear in links or data attributes
        # Pattern: orderItemId=XXXXXXXXXX
        item_id_pattern = re.compile(r"orderItemId[=:]\s*(\d{10,})")
        found_item_ids = list(set(item_id_pattern.findall(content)))

        # Also look for "Order Item ID:" text patterns
        item_id_text_pattern = re.compile(r"Order\s*Item\s*ID:\s*(\d+)")
        found_item_ids.extend(item_id_text_pattern.findall(content))

        log.info("Order %s: found item IDs: %s", order_id, found_item_ids)

        # For each item, try to get its title/variant
        # Look for product title links on this page
        product_els = page.locator(
            "a[href*='catalog'], a[href*='sellercentral'][href*='product'], "
            "td.product-name-column a, a.product-title"
        )

        titles_found = []
        for i in range(min(product_els.count(), 10)):
            try:
                title = product_els.nth(i).inner_text().strip()
                if title and len(title) > 20 and "PIXLUV" in title.upper() or "photo" in title.lower():
                    titles_found.append(title)
            except Exception:
                continue

        # Also search for product titles via regex
        title_matches = re.findall(
            r"(?:PixLuv|PIXLUV)[^<]{20,200}?(?:photo|print|poster|frame)",
            content, re.IGNORECASE
        )
        for t in title_matches:
            clean_t = re.sub(r"<[^>]+>", "", t).strip()
            if clean_t and clean_t not in titles_found:
                titles_found.append(clean_t)

        # Remove duplicates while preserving order
        seen = set()
        unique_titles = []
        for t in titles_found:
            t_key = t[:50].lower()
            if t_key not in seen:
                seen.add(t_key)
                unique_titles.append(t)

        # Match items with IDs
        # If we have same count, zip them; otherwise, create items with what we have
        if len(unique_titles) == len(found_item_ids):
            for title, item_id in zip(unique_titles, found_item_ids):
                variant = _detect_variant_from_title(title)
                items.append({
                    "title": title,
                    "variant": variant,
                    "order_item_id": item_id,
                })
        elif unique_titles:
            # Try to associate items by finding item IDs near each title
            for title in unique_titles:
                variant = _detect_variant_from_title(title)
                # Try to find the closest orderItemId
                item_id = None

                # Look for "Customisation Information" links which contain orderItemId
                cust_links = page.locator(f"a[href*='orderItemId']")
                for ci in range(cust_links.count()):
                    try:
                        href = cust_links.nth(ci).get_attribute("href")
                        if href:
                            m = re.search(r"orderItemId=(\d+)", href)
                            if m:
                                cid = m.group(1)
                                if cid not in [it.get("order_item_id") for it in items]:
                                    item_id = cid
                                    break
                    except Exception:
                        continue

                if not item_id and found_item_ids:
                    # Use remaining IDs
                    used = {it.get("order_item_id") for it in items}
                    remaining = [x for x in found_item_ids if x not in used]
                    if remaining:
                        item_id = remaining[0]

                items.append({
                    "title": title,
                    "variant": variant,
                    "order_item_id": item_id,
                })
        elif found_item_ids:
            # We have IDs but no titles - create placeholder items
            for item_id in found_item_ids:
                items.append({
                    "title": "Unknown Product",
                    "variant": "4x3",
                    "order_item_id": item_id,
                })
    except Exception as e:
        log.warning("Error extracting order items for %s: %s", order_id, e)

    # Extract quantities for each item from the page
    try:
        # Quantities appear in the "Quantity" column of the order contents table
        qty_matches = re.findall(
            r'(?:Quantity|Qty)[^<]*?</(?:th|td)>[^<]*<(?:td|td)[^>]*>\s*(\d+)',
            page.content(), re.IGNORECASE | re.DOTALL
        )

        # Fallback: look for Quantity column values in table rows
        if not qty_matches:
            rows = page.locator("table tr, div[class*='order-item']")
            for ri in range(rows.count()):
                try:
                    row_text = rows.nth(ri).inner_text()
                    # Look for standalone numbers that likely represent quantity
                    if "Quantity" in row_text:
                        continue  # header row
                    qty_m = re.search(r'\b(\d+)\s*₹', row_text)
                    if qty_m:
                        qty_matches.append(qty_m.group(1))
                except Exception:
                    continue

        # Assign quantities to items (in order)
        for idx, item in enumerate(items):
            if idx < len(qty_matches):
                item["quantity"] = int(qty_matches[idx])
            else:
                item["quantity"] = 1
    except Exception:
        for item in items:
            item.setdefault("quantity", 1)

    # Always click "Show more" buttons to reveal Customisation text (WhatsApp info etc.)
    try:
        show_more_btns = page.locator(
            "button:has-text('Show more'), a:has-text('Show more'), "
            "span:has-text('Show more')"
        )
        for i in range(show_more_btns.count()):
            try:
                show_more_btns.nth(i).click()
                time.sleep(0.3)
            except Exception:
                continue
        if show_more_btns.count() > 0:
            time.sleep(1)
    except Exception:
        pass

    # If we still have no items, look for Customisation Information links
    if not items:
        try:
            # Now look for Customisation Information links
            cust_links = page.locator("a:has-text('Customisation Information')")
            for i in range(cust_links.count()):
                try:
                    href = cust_links.nth(i).get_attribute("href") or ""
                    m = re.search(r"orderItemId=(\d+)", href)
                    item_id = m.group(1) if m else None

                    # Try to get the variant from nearby product title
                    parent = cust_links.nth(i).locator("xpath=ancestor::tr[1]|ancestor::div[contains(@class,'item')]")
                    title = ""
                    if parent.count() > 0:
                        title = parent.first.inner_text()[:200]
                    variant = _detect_variant_from_title(title) if title else "4x3"

                    items.append({
                        "title": title[:100] if title else "Product",
                        "variant": variant,
                        "order_item_id": item_id,
                    })
                except Exception:
                    continue
        except Exception as e:
            log.warning("Fallback item extraction failed: %s", e)

    log.info("Order %s: name=%s, ship_day=%s, items=%d",
             order_id, ship_to_name, ship_day, len(items))

    # --- WhatsApp order detection + non-WhatsApp Customisations phone ---
    # After items are extracted (and "Show more" has been clicked),
    # check if the page contains the WhatsApp pattern or Customisations WhatsApp phone
    whatsapp_info = None
    custom_phone = "-"
    order_dates = {"purchase_date": "", "ship_by_date": "", "deliver_by_date": "", "ship_date": ""}
    try:
        page_text = page.inner_text("body")
        try:
            import customer_tracking as _ct
            order_dates = _ct.extract_amazon_order_dates(page_text)
        except Exception:
            pass
        # Pattern: "SEND PHOTOS WITHIN 1 HOUR: <number>"
        wa_match = re.search(
            r"(?:SEND\s+PHOTOS\s+WITHIN\s+1\s+HOUR|we\s+can\s+contact\s+you\s+easily)[:\s]*(\d{7,15})?",
            page_text, re.IGNORECASE
        )
        if wa_match:
            wa_number = (wa_match.group(1) or "").strip()

            # Extract "Included Components:" value
            inc_match = re.search(
                r"Included\s+Components?:\s*(.+?)(?:\n|SHARE|$)",
                page_text, re.IGNORECASE
            )
            included_component = inc_match.group(1).strip() if inc_match else ""

            whatsapp_info = {
                "whatsapp_number": wa_number,
                "included_component": included_component,
            }
            log.info("Order %s is a WhatsApp order: number=%s, component=%s",
                     order_id, wa_number, included_component)

        try:
            import customer_tracking as _ct
            custom_phone = _ct.extract_amazon_custom_phone(page_text)
        except Exception:
            custom_phone = "-"
    except Exception as e:
        log.warning("WhatsApp detection error for %s: %s", order_id, e)

    return {
        "name": ship_to_name,
        "address": ship_to_address,
        "ship_day": ship_day,
        "items": items,
        "whatsapp": whatsapp_info,
        "custom_phone": custom_phone,
        "purchase_date": order_dates.get("purchase_date", ""),
        "ship_by_date": order_dates.get("ship_by_date", ""),
        "deliver_by_date": order_dates.get("deliver_by_date", ""),
        "ship_date": order_dates.get("ship_date") or order_dates.get("ship_by_date", ""),
    }


def _save_deferred_downloads(deferred: list) -> dict[str, list[str]]:
    """Save downloads queued by _download_zip_for_item(deferred=...).
    Must run on the thread that owns their browser, before it closes.
    Returns {order_id: [error_reason, ...]} for any failed saves."""
    failures: dict[str, list[str]] = {}
    for dl, folder, oid, oiid in deferred:
        try:
            filename = dl.suggested_filename or f"{oid}_{oiid}.zip"
            dl.save_as(str(folder / filename))
            log.info("Download saved: %s → %s", filename, folder)
        except Exception as ex:
            log.error("Background save failed for %s: %s", oid, ex)
            failures.setdefault(oid, []).append(f"Zip save failed ({oiid}): {ex}")
    deferred.clear()
    return failures


def _download_zip_for_item(page, order_id: str, order_item_id: str,
                           dest_folder: Path, q: queue.Queue,
                           wait: bool = False,
                           deferred: list | None = None) -> bool:
    """Navigate to the Customisation Information page and download the zip.
    
    Returns True on success.
    """
    if not order_item_id:
        log.warning("No order_item_id for order %s, cannot download", order_id)
        return False

    # Construct the customisation URL
    cust_url = (
        f"{SELLER_CENTRAL_URL}/gestalt/fulfillment/index.html"
        f"?orderId={order_id}&orderItemId={order_item_id}"
        f"&marketplaceId=A21TJRUUN4KGV"  # Amazon.in marketplace ID
    )

    try:
        page.goto(cust_url, wait_until="domcontentloaded", timeout=20000)
        time.sleep(1)
        try:

            page.wait_for_load_state("networkidle", timeout=8000)
        except Exception:
            time.sleep(1)
    except Exception:
        time.sleep(2)

    # Find and click the "Download zip file" button
    try:
        download_btn = page.locator(
            "button:has-text('Download zip'), a:has-text('Download zip'), "
            "input[value*='Download zip'], span:has-text('Download zip')"
        )

        if download_btn.count() == 0:
            # Try broader selectors
            download_btn = page.locator(
                "[data-action*='download'], .download-btn, "
                "a[href*='download'], button[class*='download']"
            )

        if download_btn.count() == 0:
            log.warning("Download button not found for order %s item %s",
                        order_id, order_item_id)
            # Take a screenshot for debugging
            return False

        # Ensure destination folder exists
        dest_folder.mkdir(parents=True, exist_ok=True)

        # Set up download handling

        def _save_download(dl, folder, oid, oiid) -> bool:
            try:
                filename = dl.suggested_filename or f"{oid}_{oiid}.zip"
                dl.save_as(str(folder / filename))
                log.info("Download saved: %s -> %s", filename, folder)
                return True
            except Exception as ex:
                log.error("Background save failed for %s: %s", oid, ex)
                return False

        with page.expect_download(timeout=30000) as download_info:
            download_btn.first.click()

        download = download_info.value

        if deferred is not None:
            deferred.append((download, dest_folder, order_id, order_item_id))
            log.info("Download started for order %s, saving after this tab's batch", order_id)
        elif wait:
            if not _save_download(download, dest_folder, order_id, order_item_id):
                return False
            log.info("Download completed (sync) for order %s", order_id)
        else:
            save_thread = threading.Thread(
                target=_save_download,
                args=(download, dest_folder, order_id, order_item_id),
                daemon=True
            )
            save_thread.start()
            log.info("Download triggered for order %s, saving in background", order_id)
        return True

    except Exception as e:
        log.error("Download failed for order %s item %s: %s",
                  order_id, order_item_id, e)

        # Fallback: try clicking any download-like element
        try:
            # Look for links with 'zip' in href
            zip_links = page.locator("a[href*='.zip'], a[href*='download']")
            if zip_links.count() > 0:
                dest_folder.mkdir(parents=True, exist_ok=True)
                with page.expect_download(timeout=30000) as download_info:
                    zip_links.first.click()
                download = download_info.value
                if deferred is not None:
                    deferred.append((download, dest_folder, order_id, order_item_id))
                    log.info("Fallback download started: %s", order_id)
                elif wait:
                    if not _save_download(download, dest_folder, order_id, order_item_id):
                        return False
                    log.info("Fallback download completed (sync): %s", order_id)
                else:
                    save_thread = threading.Thread(
                        target=_save_download,
                        args=(download, dest_folder, order_id, order_item_id),
                        daemon=True
                    )
                    save_thread.start()
                    log.info("Fallback download triggered: %s", order_id)

                return True
        except Exception as e2:
            log.error("Fallback download also failed: %s", e2)

        return False


def _scan_folder_state(base_folder: Path) -> tuple[list[str], list[str], list[tuple[str, int]]]:
    """Inspect WhatsApp folders, empty folders, and multi-zip folders inside base_folder."""
    wa_folders: list[str] = []
    wa_dir = base_folder / "WhatsApp"
    if wa_dir.exists():
        for d in sorted(wa_dir.iterdir()):
            if d.is_dir():
                wa_folders.append(d.name)

    empty_folders: list[str] = []
    multi_zip_folders: list[tuple[str, int]] = []
    for d in sorted(base_folder.iterdir(), key=lambda x: x.name.lower()):
        if not d.is_dir() or d.name.lower() in ("whatsapp",):
            continue
        contents = list(d.iterdir())
        if not contents:
            empty_folders.append(d.name)
        else:
            zip_files = [f for f in contents if f.is_file() and f.suffix.lower() == ".zip"]
            if len(zip_files) > 1 and all(f.suffix.lower() == ".zip" for f in contents if f.is_file()):
                multi_zip_folders.append((d.name, len(zip_files)))

    return wa_folders, empty_folders, multi_zip_folders


def _compute_special_attention(entries: list[dict], dup_warnings: list | None = None) -> tuple[list[dict], list[dict], list]:
    """Identify multi-variant orders, quantity > 1 orders, and duplicate last-4 IDs."""
    multi_variant_orders = []
    high_qty_orders = []
    by_id4: dict[str, list[str]] = {}

    for r in entries:
        oid = r.get("order_id", "")
        variants = r.get("variants", [])
        if len(variants) > 1:
            multi_variant_orders.append(r)
        for item in r.get("items_detail", []):
            if int(item.get("quantity", 1) or 1) > 1:
                high_qty_orders.append(r)
                break
        if oid and len(oid) >= 4:
            by_id4.setdefault(oid[-4:], []).append(oid)

    if dup_warnings is None:
        dup_warnings = [
            (oid4, sorted(set(oid_list)))
            for oid4, oid_list in sorted(by_id4.items())
            if len(set(oid_list)) > 1
        ]

    return multi_variant_orders, high_qty_orders, dup_warnings


def _format_special_attention_lines(multi_variant_orders: list[dict],
                                    high_qty_orders: list[dict],
                                    dup_warnings: list) -> list[str]:
    """Format SPECIAL ATTENTION section lines."""
    if not (multi_variant_orders or high_qty_orders or dup_warnings):
        return []

    lines = [
        "-" * 70,
        "  SPECIAL ATTENTION",
        "-" * 70,
    ]
    if multi_variant_orders:
        lines.append("")
        lines.append("  Orders with MULTIPLE VARIANTS:")
        for r in multi_variant_orders:
            name = r.get("name", "?")
            oid4 = r.get("order_id", "?")[-4:]
            variants = r.get("variants", [])
            lines.append(f"    • {name}-{oid4} -> Variants: {', '.join(variants)}")

    if high_qty_orders:
        lines.append("")
        lines.append("  Orders with QUANTITY > 1:")
        for r in high_qty_orders:
            name = r.get("name", "?")
            oid4 = r.get("order_id", "?")[-4:]
            for item in r.get("items_detail", []):
                qty = int(item.get("quantity", 1) or 1)
                if qty > 1:
                    variant = item.get("variant", "4x3")
                    lines.append(f"    • {name}-{oid4} ({variant}) -> Qty: {qty}")

    if dup_warnings:
        lines.append("")
        lines.append("  ⚠ DUPLICATE LAST-4 ORDER IDs (verify manually):")
        for oid4, oid_list in dup_warnings:
            lines.append(f"    • Last-4 '{oid4}' shared by:")
            for oid in oid_list:
                lines.append(f"        {oid}")

    lines.append("")
    return lines


def _format_wa_and_alert_lines(wa_folders: list[str], empty_folders: list[str],
                               multi_zip_folders: list[tuple[str, int]]) -> list[str]:
    """Format WHATSAPP ORDERS and FOLDER ALERTS section lines."""
    lines: list[str] = []
    if wa_folders:
        lines.append("-" * 70)
        lines.append(f"  WHATSAPP ORDERS ({len(wa_folders)})")
        lines.append("-" * 70)
        for i, fname in enumerate(wa_folders, 1):
            lines.append(f"  {i:3}. {fname}")
        lines.append("")

    if empty_folders or multi_zip_folders:
        lines.append("-" * 70)
        lines.append("  FOLDER ALERTS")
        lines.append("-" * 70)
        if empty_folders:
            lines.append("")
            lines.append(f"  ⚠ EMPTY FOLDERS ({len(empty_folders)}) - no files found:")
            for fname in empty_folders:
                lines.append(f"    • {fname}")
        if multi_zip_folders:
            lines.append("")
            lines.append(f"  ⚠ MULTIPLE QUANTITY ORDERS ({len(multi_zip_folders)}) - more than 1 zip:")
            for fname, count in multi_zip_folders:
                lines.append(f"    • {fname} -> {count} zip files")
        lines.append("")
    return lines


def _write_run_report(base_folder: Path, run_num: int, run_label: str, run_filename: str,
                      now_str: str, ship_day: str, results: list[dict],
                      total_orders: int, downloaded: int, skipped: int, errors: int,
                      elapsed: float, pages_scanned: int, stopped: bool,
                      dup_warnings: list, wa_folders: list[str],
                      empty_folders: list[str], multi_zip_folders: list[tuple[str, int]]) -> Path:
    """Write the immutable per-run report snapshot (e.g. 1st_run_amazonDownload_report.txt)."""
    run_path = base_folder / run_filename
    err_results = [r for r in results if r.get("status") in ("error", "partial_error")]
    processed_results = [r for r in results if r.get("status") not in ("skipped", "error", "partial_error")]
    skipped_results = [r for r in results if r.get("status") == "skipped"]

    lines = [
        "=" * 70,
        f"       AMAZON ORDER DOWNLOAD REPORT - {run_label.upper()}",
        "=" * 70,
        f"  Run Number  : {run_num} ({run_label})",
        f"  Run Time    : {now_str}",
        f"  Ship Day    : {ship_day}",
        f"  Run Status  : {'STOPPED BY USER' if stopped else 'COMPLETED'}",
        f"  Base Folder : {base_folder}",
        "",
        "-" * 70,
        "  RUN SUMMARY",
        "-" * 70,
        f"  Pages scanned                : {pages_scanned}",
        f"  Total orders this run        : {total_orders}",
        f"  Downloaded (new / retried)   : {downloaded}",
        f"  Skipped (already in report)  : {skipped}",
        f"  Errors                       : {errors}",
        f"  Time Taken                   : {elapsed}s",
        "",
    ]

    if err_results:
        lines.append("-" * 70)
        lines.append(f"  THIS RUN - ERRORS / FAILED ORDERS ({len(err_results)})")
        lines.append("-" * 70)
        for i, r in enumerate(err_results, 1):
            oid = r.get("order_id", "?")
            name = r.get("name", "?")
            v_disp = _format_variants_display(r.get("variants"), r.get("items_detail")) or "?"
            status = r.get("status", "error")
            reason = r.get("reason") or "Unknown error"
            lines.append(f"  {i:3}. {oid} | {name} | {v_disp} | {status} | {reason}")
        lines.append("")

    lines.append("-" * 70)
    lines.append(f"  THIS RUN - PROCESSED ORDERS ({len(processed_results)})")
    lines.append("-" * 70)
    for i, r in enumerate(processed_results, 1):
        oid = r.get("order_id", "?")
        name = r.get("name", "?")
        v_disp = _format_variants_display(r.get("variants"), r.get("items_detail")) or "?"
        status = r.get("status", "done")
        lines.append(f"  {i:3}. {oid} | {name} | {v_disp} | {status}")
    if not processed_results:
        lines.append("  (none)")
    lines.append("")

    if skipped_results:
        lines.append("-" * 70)
        lines.append(f"  THIS RUN - SKIPPED (ALREADY IN REPORT) ({len(skipped_results)})")
        lines.append("-" * 70)
        for i, r in enumerate(skipped_results, 1):
            oid = r.get("order_id", "?")
            name = r.get("name", "?")
            v_disp = _format_variants_display(r.get("variants"), r.get("items_detail")) or "?"
            lines.append(f"  {i:3}. {oid} | {name} | {v_disp} | skipped")
        lines.append("")

    multi_v, high_q, run_dups = _compute_special_attention(results, dup_warnings=dup_warnings)
    lines.extend(_format_special_attention_lines(multi_v, high_q, run_dups))
    lines.extend(_format_wa_and_alert_lines(wa_folders, empty_folders, multi_zip_folders))
    lines.extend([
        "=" * 70,
        "  END OF REPORT",
        "=" * 70,
    ])
    run_path.write_text("\n".join(lines), encoding="utf-8")
    return run_path


def _generate_report(base_folder: Path, results: list[dict], ship_day: str,
                     total_orders: int, downloaded: int, skipped: int, errors: int,
                     elapsed: float, dup_warnings: list = None,
                     pages_scanned: int = 1, stopped: bool = False,
                     prior_state: dict | None = None):
    """Write both the versioned per-run report (e.g. 1st_run_amazonDownload_report.txt)
    and the updated combined master report (amazonDownload_report.txt)."""
    from datetime import datetime

    report_path = base_folder / REPORT_FILENAME

    # Load combined history/state from existing amazonDownload_report.txt before archiving
    state = prior_state if prior_state is not None else _load_report_state(base_folder)
    run_num = _next_run_number_and_archive_legacy(base_folder)
    ord_str = _ordinal(run_num)
    run_label = f"{ord_str} run"
    run_filename = f"{ord_str}_run_{REPORT_FILENAME}"
    now_str = datetime.now().strftime("%d %b %Y, %I:%M %p")

    wa_folders, empty_folders, multi_zip_folders = _scan_folder_state(base_folder)

    # 1. Write immutable per-run report snapshot
    run_path = _write_run_report(
        base_folder=base_folder,
        run_num=run_num,
        run_label=run_label,
        run_filename=run_filename,
        now_str=now_str,
        ship_day=ship_day,
        results=results,
        total_orders=total_orders,
        downloaded=downloaded,
        skipped=skipped,
        errors=errors,
        elapsed=elapsed,
        pages_scanned=pages_scanned,
        stopped=stopped,
        dup_warnings=dup_warnings,
        wa_folders=wa_folders,
        empty_folders=empty_folders,
        multi_zip_folders=multi_zip_folders,
    )
    log.info("Per-run report written to %s", run_path)

    # 2. Merge current run results into combined state
    processed_orders = dict(state["processed_orders"])
    unresolved_errors = dict(state["unresolved_errors"])
    run_history = list(state["run_history"])
    error_log = list(state["error_log"])
    ship_days = list(state["ship_days"])
    if ship_day and ship_day not in ship_days:
        ship_days.append(ship_day)

    run_error_notes: list[str] = []
    for r in results:
        status = r.get("status", "")
        if status == "skipped":
            continue
        oid = r.get("order_id", "")
        if not oid:
            continue
        name = r.get("name", "?") or "?"
        variants = r.get("variants") or ([r["variant"]] if r.get("variant") else [])
        items_detail = r.get("items_detail") or [{"variant": v, "quantity": 1} for v in variants]

        if status in ("done", "whatsapp_created"):
            processed_orders[oid] = {
                "order_id": oid,
                "name": name,
                "variants": variants,
                "items_detail": items_detail,
                "status": status,
                "run_label": run_label,
            }
            if oid in unresolved_errors:
                unresolved_errors.pop(oid, None)
            for ev in error_log:
                if ev.get("order_id") == oid and ev.get("resolution") == "STILL UNRESOLVED":
                    ev["resolution"] = f"RESOLVED in {run_label}"
        else:
            reason = r.get("reason") or "Unknown error"
            prev_err = unresolved_errors.get(oid, {})
            failed_runs = list(prev_err.get("failed_runs") or [])
            if run_label not in failed_runs:
                failed_runs.append(run_label)
            best_name = name if name != "?" else prev_err.get("name", "?")
            best_variants = variants or prev_err.get("variants", [])
            best_items = items_detail or prev_err.get("items_detail", [])
            unresolved_errors[oid] = {
                "order_id": oid,
                "name": best_name,
                "variants": best_variants,
                "items_detail": best_items,
                "status": status or "error",
                "failed_runs": failed_runs,
                "last_run": run_label,
                "last_timestamp": now_str,
                "reason": reason,
            }
            error_log.append({
                "order_id": oid,
                "name": best_name,
                "variants": best_variants,
                "status": status or "error",
                "run_label": run_label,
                "timestamp": now_str,
                "reason": reason,
                "resolution": "STILL UNRESOLVED",
            })
            run_error_notes.append(f"{oid} ({best_name} - {reason})")

    run_history.append({
        "run_num": run_num,
        "run_label": run_label,
        "timestamp": now_str,
        "ship_day": ship_day,
        "pages_scanned": pages_scanned,
        "found": total_orders,
        "downloaded": downloaded,
        "skipped": skipped,
        "errors": errors,
        "elapsed": elapsed,
        "report_file": run_filename,
        "stopped": stopped,
        "error_notes": run_error_notes,
    })

    resolved_count = sum(1 for ev in error_log if ev.get("resolution", "").startswith("RESOLVED"))
    ship_day_line = ship_day if len(ship_days) <= 1 else f"{ship_day} (All runs: {', '.join(ship_days)})"

    lines = [
        "=" * 70,
        "       AMAZON ORDER DOWNLOAD REPORT (COMBINED)",
        "=" * 70,
        f"  Last Updated: {now_str}",
        f"  Latest Run  : {run_label} ({run_filename})",
        f"  Total Runs  : {len(run_history)}",
        f"  Ship Day    : {ship_day_line}",
        f"  Base Folder : {base_folder}",
        "",
        "-" * 70,
        f"  LAST RUN SUMMARY ({run_label}{' - STOPPED' if stopped else ''})",
        "-" * 70,
        f"  Pages scanned this run       : {pages_scanned}",
        f"  Total orders this run        : {total_orders}",
        f"  Downloaded (new)             : {downloaded}",
        f"  Skipped (already in report)  : {skipped}",
        f"  Errors                       : {errors}",
        f"  Time Taken                   : {elapsed}s",
        f"  Run Report File              : {run_filename}",
        "",
        "-" * 70,
        f"  COMBINED SUMMARY (ALL {len(run_history)} RUNS)",
        "-" * 70,
        f"  Total unique processed       : {len(processed_orders)}",
        f"  Unresolved errors            : {len(unresolved_errors)}",
        f"  Total error events logged    : {len(error_log)}",
        f"  Resolved on retry            : {resolved_count}",
        "",
        "-" * 70,
        f"  RUN HISTORY ({len(run_history)})",
        "-" * 70,
    ]
    for i, rh in enumerate(run_history, 1):
        stop_tag = " | STOPPED" if rh.get("stopped") else ""
        lines.append(
            f"  {i:3}. {rh.get('run_label', '?')} | {rh.get('timestamp', '?')} | "
            f"Ship: {rh.get('ship_day', '?')} | Pages: {rh.get('pages_scanned', 1)} | "
            f"Found: {rh.get('found', 0)} | New: {rh.get('downloaded', 0)} | "
            f"Skipped: {rh.get('skipped', 0)} | Errors: {rh.get('errors', 0)} | "
            f"{rh.get('elapsed', 0)}s | {rh.get('report_file', '')}{stop_tag}"
        )
        for note in rh.get("error_notes") or []:
            lines.append(f"       Errors: {note}")
    lines.append("")

    if unresolved_errors:
        lines.append("-" * 70)
        lines.append(f"  UNRESOLVED ERRORS / FAILED ORDERS ({len(unresolved_errors)})")
        lines.append("-" * 70)
        for i, oid in enumerate(sorted(unresolved_errors), 1):
            ue = unresolved_errors[oid]
            v_disp = _format_variants_display(ue.get("variants"), ue.get("items_detail")) or "?"
            failed_in = ", ".join(ue.get("failed_runs") or [run_label])
            lines.append(
                f"  {i:3}. {oid} | {ue.get('name', '?')} | {v_disp} | "
                f"{ue.get('status', 'error')} | Failed in: {failed_in} | "
                f"Reason: {ue.get('reason', 'Unknown error')}"
            )
        lines.append("")

    if error_log:
        lines.append("-" * 70)
        lines.append(f"  ERROR LOG ACROSS ALL RUNS ({len(error_log)} event(s))")
        lines.append("-" * 70)
        for i, ev in enumerate(error_log, 1):
            v_disp = _format_variants_display(ev.get("variants"), None) or "?"
            lines.append(
                f"  {i:3}. {ev.get('order_id', '?')} | {ev.get('name', '?')} | {v_disp} | "
                f"{ev.get('status', 'error')} | {ev.get('run_label', '?')} ({ev.get('timestamp', '?')}) | "
                f"{ev.get('reason', 'Unknown error')} | Status: {ev.get('resolution', 'STILL UNRESOLVED')}"
            )
        lines.append("")

    lines.append("-" * 70)
    lines.append(f"  ALL PROCESSED ORDERS ({len(processed_orders)})")
    lines.append("-" * 70)
    for i, oid in enumerate(sorted(processed_orders), 1):
        pe = processed_orders[oid]
        name = pe.get("name", "?") or "?"
        v_disp = _format_variants_display(pe.get("variants"), pe.get("items_detail")) or "?"
        st = pe.get("status", "done")
        rl = pe.get("run_label", run_label)
        lines.append(f"  {i:3}. {oid} | {name} | {v_disp} | {st} | {rl}")
    if not processed_orders:
        lines.append("  (none)")
    lines.append("")

    new_results = [r for r in results if r.get("status") != "skipped"]
    if new_results:
        lines.append("-" * 70)
        lines.append(f"  THIS RUN - NEWLY PROCESSED ({len(new_results)})")
        lines.append("-" * 70)
        for i, r in enumerate(new_results, 1):
            oid = r.get("order_id", "?")
            name = r.get("name", "?")
            v_disp = _format_variants_display(r.get("variants"), r.get("items_detail"))
            status = r.get("status", "?")
            reason = r.get("reason")
            status_col = f"{status} ({reason})" if reason and status in ("error", "partial_error") else status
            lines.append(f"  {i:3}. {oid} | {name} | {v_disp} | {status_col}")
        lines.append("")

    combined_entries = list(processed_orders.values()) + list(unresolved_errors.values())
    multi_v, high_q, combined_dups = _compute_special_attention(combined_entries, dup_warnings=None)
    lines.extend(_format_special_attention_lines(multi_v, high_q, combined_dups))
    lines.extend(_format_wa_and_alert_lines(wa_folders, empty_folders, multi_zip_folders))

    lines.append("=" * 70)
    lines.append("  END OF REPORT")
    lines.append("=" * 70)

    report_path.write_text("\n".join(lines), encoding="utf-8")
    log.info("Combined report written to %s (%d processed, %d unresolved errors across %d runs)",
             report_path, len(processed_orders), len(unresolved_errors), len(run_history))


def _get_order_detail_note(folder_name: str, results: list[dict]) -> str:
    """Check if a folder's order has multi-variant or high quantity."""
    # Extract order_id_4 from folder name (pattern: name-XXXX or name-XXXX-variant)
    parts = folder_name.split("-")
    if len(parts) < 2:
        return ""

    # Find 4-digit order ID part
    order_id_4 = None
    for p in parts:
        if re.match(r"^\d{4}$", p):
            order_id_4 = p
            break

    if not order_id_4:
        return ""

    # Find matching result
    for r in results:
        if r.get("order_id", "").endswith(order_id_4):
            notes = []
            variants = r.get("variants", [])
            if len(variants) > 1:
                notes.append(f"Multi-variant: {', '.join(variants)}")
            for item in r.get("items_detail", []):
                qty = item.get("quantity", 1)
                if qty > 1:
                    v = item.get("variant", "4x3")
                    notes.append(f"Qty {qty} ({v})")
            return "; ".join(notes)

    return ""


# ── Per-order processing (shared by sequential and parallel runs) ──────────

def _process_order(page, order: dict, oi: int, total_orders: int, pct: int,
                   base_folder: Path, q: queue.Queue, task_id: str,
                   wait_download: bool, deferred: list | None = None) -> dict:
    """Process one order on `page` (details → WhatsApp folder or zip downloads).
    Returns {stopped, results, downloaded, errors, processed} for this order."""
    out = {"stopped": False, "results": [], "downloaded": 0,
           "errors": 0, "processed": 0}
    results = out["results"]

    order_id = order["order_id"]
    order_id_4 = order["order_id_4"]
    order_t0 = time.perf_counter()

    _emit(q, stage="process", pct=pct,
          detail=f"Processing order {oi+1}/{total_orders}: {order_id}",
          done=False, order_index=oi, order_total=total_orders,
          order_id=order_id)

    # Navigate to order detail to get name and items
    details = _get_order_details(page, order_id, q)

    if not details or not details.get("name"):
        log.warning("Could not get details for order %s", order_id)
        _emit(q, stage="process", pct=pct,
              detail=f"⚠ Could not get details for {order_id}, skipping",
              done=False)
        out["errors"] += 1
        results.append({
            "order_id": order_id,
            "status": "error",
            "reason": "Could not extract order details",
        })
        return out

    buyer_name = details["name"]
    items = details["items"]

    # If detail page items all default to 4x3 but the scan detected
    # a specific variant from the orders list page, use the scan's variant.
    # The scan reads the product title directly from the table row which is reliable.
    scan_variant = None
    scan_items = order.get("items", [])
    if scan_items:
        for si in scan_items:
            sv = si.get("variant", "4x3")
            if sv != "4x3":
                scan_variant = sv
                break

    if scan_variant and items:
        # Check if all detail items are 4x3 (likely failed to detect)
        all_default = all(it.get("variant", "4x3") == "4x3" for it in items)
        if all_default:
            log.info("  Using scan variant '%s' (detail page defaulted to 4x3)", scan_variant)
            for it in items:
                it["variant"] = scan_variant
                # Also update title from scan if detail title is generic
                if scan_items[0].get("title"):
                    it["title"] = scan_items[0]["title"]

    wa_info = details.get("whatsapp")
    variants_str = ", ".join(it.get("variant", "?") for it in items) or "?"
    wa_tag = " [WHATSAPP]" if wa_info else ""
    log.info("ORDER %d/%d: %s  (%s, %s, %s)%s",
             oi + 1, total_orders, order_id, buyer_name, variants_str,
             order.get("ship_day", "?"), wa_tag)

    # Record buyer + WhatsApp/Customisations mobile into Customer Tracking (non-blocking)
    try:
        import customer_tracking as _ct
        from wholesome_report import infer_date_from_base_folder
        _tracked_mob = (wa_info.get("whatsapp_number") if wa_info else None) or details.get("custom_phone") or "-"
        _tracked_ship_date = (
            details.get("ship_date")
            or details.get("ship_by_date")
            or infer_date_from_base_folder(base_folder)
            or ""
        )
        _ct.enqueue_single_order(
            platform="amazon",
            order_id=order_id,
            buyer_name=buyer_name,
            mobile=_tracked_mob,
            ship_date=_tracked_ship_date,
            purchase_date=details.get("purchase_date") or "",
            ship_by_date=details.get("ship_by_date") or "",
            deliver_by_date=details.get("deliver_by_date") or "",
            full_address=details.get("address") or "",
            source="amazon_download",
        )
    except Exception as _ct_exc:
        log.debug("Customer tracking hook skipped for %s: %s", order_id, _ct_exc)

    # --- Handle WhatsApp orders ---
    wa_info = details.get("whatsapp")
    if wa_info:
        wa_number = wa_info["whatsapp_number"]
        inc_component = wa_info["included_component"]

        # Create WhatsApp folder inside base_folder
        wa_base = base_folder / "WhatsApp"
        wa_base.mkdir(parents=True, exist_ok=True)

        # Combine titles from detail page and order-list scan
        all_titles = " ".join(it.get("title", "") for it in items + scan_items)

        safe_name = re.sub(r'[<>:"/\\|?*]', '', buyer_name).strip()
        safe_component = re.sub(r'[<>:"/\\|?*]', '', inc_component).strip()

        # Extract photo count from title -> e.g. "90 Photos"
        wa_photo_count = _extract_photo_count_from_title(all_titles)
        wa_qty_label = ""
        if wa_photo_count and wa_photo_count not in safe_component:
            wa_qty_label = f"{wa_photo_count} Photos"

        wa_variant = next(
            (it.get("variant") for it in items if it.get("variant", "4x3") != "4x3"),
            None) or scan_variant
        if not wa_variant:
            wa_variant = _detect_variant_from_title(all_titles)
        wa_suffix = wa_variant if wa_variant and wa_variant != "4x3" else ""

        # Folder name: name-orderID4-whatsappNumber-includedComponent-90 Photos[-variant]
        wa_folder_name = "-".join(
            p for p in (safe_name, order_id_4, wa_number, safe_component, wa_qty_label, wa_suffix) if p
        )
        wa_folder = wa_base / wa_folder_name
        wa_folder.mkdir(parents=True, exist_ok=True)
        out["downloaded"] += 1
        log.info("Created WhatsApp folder: %s", wa_folder_name)
        wa_variant_label = f"WhatsApp ({wa_qty_label or inc_component})"
        results.append({
            "order_id": order_id,
            "name": buyer_name,
            "variant": wa_variant_label,
            "variants": [wa_variant_label],
            "items_detail": [{"variant": wa_variant_label, "quantity": 1}],
            "status": "whatsapp_created",
        })
        _emit(q, stage="process", pct=pct,
              detail=f"📱 WhatsApp order: created folder {wa_folder_name}",
              done=False,
              order={"order_id": order_id_4, "name": buyer_name,
                     "variant": f"WA: {wa_qty_label or inc_component}", "status": "downloaded"})

        # Skip zip download for WhatsApp orders
        return out

    if not items:
        log.warning("No items found for order %s", order_id)
        _emit(q, stage="process", pct=pct,
              detail=f"⚠ No downloadable items for {order_id}",
              done=False)
        out["errors"] += 1
        results.append({
            "order_id": order_id,
            "name": buyer_name,
            "status": "error",
            "reason": "No items found",
        })
        return out

    # Process each item/variant
    order_downloaded = 0
    order_skipped = 0
    order_errors = 0
    failed_items: list[str] = []

    for item in items:
        if _is_stopped(task_id):
            out["stopped"] = True
            return out

        variant = item.get("variant", "4x3")
        order_item_id = item.get("order_item_id")

        # Extract photo count from title for 3x2/3x3 variants
        photo_count = ""
        if variant in ("3x2", "3x3"):
            title = item.get("title", "")
            pc_match = re.search(r'Customised\s+(\d+)', title, re.IGNORECASE)
            if pc_match:
                photo_count = pc_match.group(1)

        folder_name = _build_folder_name(buyer_name, order_id_4, variant, photo_count)

        # Create the folder
        target_folder = base_folder / folder_name
        target_folder.mkdir(parents=True, exist_ok=True)

        _emit(q, stage="download", pct=pct,
              detail=f"Downloading zip for {buyer_name}-{order_id_4} ({variant})...",
              done=False)

        success = _download_zip_for_item(
            page, order_id, order_item_id, target_folder, q,
            wait=wait_download, deferred=deferred
        )

        if success:
            order_downloaded += 1
            out["downloaded"] += 1
            log.info("Successfully downloaded for %s", folder_name)
        else:
            order_errors += 1
            out["errors"] += 1
            failed_items.append(f"{variant} ({order_item_id or 'no-item-id'})")
            log.warning("Failed to download for %s", folder_name)
            # Remove empty folder if download failed
            try:
                if target_folder.exists() and not any(target_folder.iterdir()):
                    target_folder.rmdir()
            except OSError:
                # Another tab is saving into the same folder right now
                pass

    out["processed"] += 1
    reason = ""
    if order_errors > 0 and order_downloaded > 0:
        status = "partial_error"
        reason = f"Partial failure ({order_downloaded}/{len(items)} downloaded; failed: {', '.join(failed_items)})"
    elif order_downloaded > 0:
        status = "done"
    elif order_skipped > 0:
        status = "skipped"
    else:
        status = "error"
        reason = f"Zip download failed ({', '.join(failed_items) or 'no item downloaded'})"

    result_entry = {
        "order_id": order_id,
        "name": buyer_name,
        "variants": [it.get("variant") for it in items],
        "items_detail": [{"variant": it.get("variant", "4x3"), "quantity": it.get("quantity", 1)} for it in items],
        "downloaded": order_downloaded,
        "skipped": order_skipped,
        "status": status,
    }
    if reason:
        result_entry["reason"] = reason
    results.append(result_entry)

    _emit(q, stage="process", pct=pct,
          detail=f"✓ {buyer_name}-{order_id_4}: "
                 f"{order_downloaded} downloaded, {order_skipped} skipped",
          done=False)

    order_elapsed = round(time.perf_counter() - order_t0, 1)
    log.info("DONE %d/%d: %s  (%s, %s) → %s  [%.1fs]",
             oi + 1, total_orders, order_id, buyer_name, variants_str,
             status, order_elapsed)
    return out


# ── Parallel tabs ───────────────────────────────────────────────────────────
# Playwright's sync API is bound to the thread that started it, so every
# extra tab runs in its own thread with its own Playwright + browser window,
# logged in with the main browser's cookies (storage_state).  The main
# logged-in tab works through the same order queue alongside them.
# Override the tab count with the AMAZON_DL_TABS environment variable.
_MAX_PARALLEL_TABS = max(1, int(os.environ.get("AMAZON_DL_TABS", "3") or 3))
_TAB_LAUNCH_STAGGER_SEC = 0.7


def _parallel_tab_count(total_orders: int, max_tabs: int | None = None) -> int:
    if total_orders < 2:
        return 1
    limit = _MAX_PARALLEL_TABS if max_tabs is None else max(1, min(10, int(max_tabs)))
    return max(1, min(total_orders, limit))


def _apply_deferred_save_failures(slots: list[dict | None],
                                  save_failures: dict[str, list[str]]) -> None:
    """Update slot results when deferred zip saving failed after order processing."""
    if not save_failures:
        return
    for res in slots:
        if not res:
            continue
        for r in res.get("results", []):
            oid = r.get("order_id", "")
            errs = save_failures.get(oid)
            if not errs:
                continue
            fail_cnt = len(errs)
            prev_dl = int(r.get("downloaded", 0) or 0)
            new_dl = max(0, prev_dl - fail_cnt)
            r["downloaded"] = new_dl
            res["downloaded"] = max(0, int(res.get("downloaded", 0) or 0) - (prev_dl - new_dl))
            if r.get("status") not in ("error", "partial_error"):
                res["errors"] = int(res.get("errors", 0) or 0) + fail_cnt
            r["status"] = "partial_error" if new_dl > 0 else "error"
            msg = "; ".join(errs)
            r["reason"] = f"{r['reason']}; {msg}" if r.get("reason") else msg


def _process_orders_parallel(context, main_page, orders: list[dict],
                             slots: list, n_tabs: int, base_folder: Path,
                             q: queue.Queue, task_id: str) -> bool:
    """Process `orders` across `n_tabs` tabs (the main page + extra browser
    windows).  Fills slots[oi] with each order's outcome.  Returns False if
    the user stopped the run."""
    total = len(orders)
    order_q: queue.Queue = queue.Queue()
    for oi, order in enumerate(orders):
        order_q.put((oi, order))
    # Orders an extra tab could not complete are retried by the main tab
    # only, so the final outcome matches the single-tab run.
    retry_q: queue.Queue = queue.Queue()
    started = 0
    started_lock = threading.Lock()
    abort = threading.Event()
    save_failures: dict[str, list[str]] = {}
    save_fail_lock = threading.Lock()

    try:
        state = context.storage_state()
    except Exception as exc:
        log.warning("Could not read browser session for parallel tabs: %s", exc)
        state = None

    def _pct_for_start() -> int:
        nonlocal started
        with started_lock:
            pct = 12 + int((min(started, total - 1) / total) * 80)
            started += 1
        return pct

    def _next_job():
        try:
            oi, order = order_q.get_nowait()
        except queue.Empty:
            return None
        return oi, order, _pct_for_start()

    def _next_main_job():
        try:
            oi, order = retry_q.get_nowait()
        except queue.Empty:
            return _next_job()
        return oi, order, _pct_for_start()

    def _record_save_failures(fails: dict[str, list[str]]) -> None:
        if not fails:
            return
        with save_fail_lock:
            for oid, msgs in fails.items():
                save_failures.setdefault(oid, []).extend(msgs)

    def _run_main_jobs(page, deferred: list) -> None:
        while not abort.is_set() and not _is_stopped(task_id):
            job = _next_main_job()
            if job is None:
                return
            oi, order, pct = job
            try:
                res = _process_order(page, order, oi, total, pct, base_folder,
                                     q, task_id, wait_download=True,
                                     deferred=deferred)
            except Exception as exc:
                oid = order.get("order_id", "?")
                log.warning("Main tab failed on %s: %s", oid, exc)
                slots[oi] = {
                    "stopped": False,
                    "results": [{
                        "order_id": oid,
                        "name": "?",
                        "variants": [it.get("variant", "?") for it in order.get("items", [])],
                        "status": "error",
                        "reason": f"Unexpected error: {exc}",
                    }],
                    "downloaded": 0,
                    "errors": 1,
                    "processed": 0,
                }
                continue
            if res["stopped"]:
                return
            slots[oi] = res

    def _run_tab_jobs(idx: int, page, deferred: list) -> None:
        fails_in_a_row = 0
        while not abort.is_set() and not _is_stopped(task_id):
            job = _next_job()
            if job is None:
                return
            oi, order, pct = job
            try:
                # Zips keep downloading in the browser while this tab moves
                # on; they are saved into their folders when the tab finishes.
                res = _process_order(page, order, oi, total, pct, base_folder,
                                     q, task_id, wait_download=True,
                                     deferred=deferred)
            except Exception as exc:
                log.warning("Tab %d failed on %s, main tab will retry: %s",
                            idx, order.get("order_id"), exc)
                retry_q.put((oi, order))
                return
            if res["stopped"]:
                return
            if res["downloaded"] == 0 and res["errors"] > 0:
                # Nothing was saved for this order here (details or download
                # failed) - let the main tab do it exactly as before.
                log.warning("Tab %d could not complete %s, main tab will retry",
                            idx, order.get("order_id"))
                retry_q.put((oi, order))
                fails_in_a_row += 1
                if fails_in_a_row >= 2:
                    log.warning("Tab %d: repeated failures, closing this tab", idx)
                    return
                continue
            fails_in_a_row = 0
            slots[oi] = res

    def _tab_worker(idx: int) -> None:
        pw = browser = None
        deferred: list = []
        try:
            time.sleep(idx * _TAB_LAUNCH_STAGGER_SEC)
            if abort.is_set() or _is_stopped(task_id) or order_q.empty():
                return
            from playwright.sync_api import sync_playwright
            pw = sync_playwright().start()
            browser = pw.chromium.launch(
                headless=False,
                args=[
                    "--disable-blink-features=AutomationControlled",
                    "--no-first-run",
                    "--no-default-browser-check",
                    # Pages are only read for text and the download button;
                    # skipping page images makes them load faster.  Zip
                    # downloads are unaffected.
                    "--blink-settings=imagesEnabled=false",
                ],
                ignore_default_args=["--enable-automation"],
                channel="chromium",
            )
            ctx = browser.new_context(
                storage_state=state,
                viewport={"width": 1400, "height": 900},
                accept_downloads=True,
            )
            page = ctx.new_page()
            try:
                page.goto(ORDERS_URL, wait_until="domcontentloaded", timeout=20000)
                time.sleep(1)
            except Exception as exc:
                log.warning("Tab %d: navigation issue: %s", idx, exc)
            # Must land on the orders page itself (not sign-in, account
            # picker, captcha...) before this tab is trusted with orders.
            if not _is_logged_in(page) or "orders-v3" not in page.url:
                log.warning("Tab %d: session not accepted (%s), not used",
                            idx, page.url)
                return
            log.info("Tab %d ready, taking orders", idx)
            _run_tab_jobs(idx, page, deferred)
        except Exception as exc:
            log.warning("Tab %d stopped: %s", idx, exc)
        finally:
            if deferred:
                log.info("Tab %d: saving %d downloaded zips", idx, len(deferred))
                _record_save_failures(_save_deferred_downloads(deferred))
            if browser is not None:
                try:
                    browser.close()
                except Exception:
                    pass
            if pw is not None:
                try:
                    pw.stop()
                except Exception:
                    pass

    threads: list[threading.Thread] = []
    if state is not None:
        for idx in range(1, n_tabs):
            t = threading.Thread(target=_tab_worker, args=(idx,),
                                 daemon=True, name=f"amazon-tab-{idx}")
            t.start()
            threads.append(t)
    log.info("Parallel download: %d orders across %d tabs",
             total, 1 + len(threads))

    main_deferred: list = []
    try:
        while True:
            _run_main_jobs(main_page, main_deferred)
            if _is_stopped(task_id):
                abort.set()
                break
            if not any(t.is_alive() for t in threads):
                # Tabs may have handed orders back just before exiting
                if order_q.empty() and retry_q.empty():
                    break
                continue
            time.sleep(0.3)
    except Exception:
        abort.set()
        raise
    finally:
        if main_deferred:
            _emit(q, stage="process", pct=92,
                  detail=f"Saving {len(main_deferred)} downloaded zips...",
                  done=False)
            _record_save_failures(_save_deferred_downloads(main_deferred))
        for t in threads:
            t.join()
        _apply_deferred_save_failures(slots, save_failures)

    return not _is_stopped(task_id)


# ── Main Processing Thread ──────────────────────────────────────────────────

def _run_download(base_folder_path: str, ship_day: str, task_id: str,
                  windows: int = _MAX_PARALLEL_TABS):
    """Main worker thread: process all unshipped orders for the given ship day."""
    q = _get_q(task_id)
    if q is None:
        return

    t0 = time.perf_counter()
    base_folder = Path(base_folder_path)

    try:
        # ── Stage: Launch browser ───────────────────────────────────────────
        _emit(q, stage="browser", pct=0,
              detail="Launching browser...", done=False)

        # Close any browser launched from a different thread (e.g. Launch Browser button)
        _close_browser()

        # Launch fresh browser in THIS thread (Playwright is thread-bound)
        from playwright.sync_api import sync_playwright

        _ensure_browser_dir()
        try:
            pw = sync_playwright().start()
            context = pw.chromium.launch_persistent_context(
                user_data_dir=str(BROWSER_DATA_DIR),
                headless=False,
                viewport={"width": 1400, "height": 900},
                args=[
                    "--disable-blink-features=AutomationControlled",
                    "--no-first-run",
                    "--no-default-browser-check",
                ],
                ignore_default_args=["--enable-automation"],
                channel="chromium",
            )
        except Exception as e:
            _emit(q, stage="error", pct=0, detail="", done=True,
                  error=f"Failed to launch browser: {e}")
            return

        # Store globally so status check works
        global _playwright_instance, _browser_instance, _browser_context
        with _browser_lock:
            _playwright_instance = pw
            _browser_instance = None
            _browser_context = context

        # Get or create a page
        pages = context.pages
        if pages:
            page = pages[0]
        else:
            page = context.new_page()

        # ── Stage: Login check ────────────────────────────────────────────
        _emit(q, stage="login", pct=2,
              detail="Checking login status...", done=False)

        if not _wait_for_login(page, q, timeout=300):
            _emit(q, stage="error", pct=0, detail="", done=True,
                  error="Login timeout. Please log in to Seller Central and try again.")
            return

        if _is_stopped(task_id):
            _emit(q, stage="stopped", pct=0, detail="Stopped by user.", done=True)
            return

        # ── Stage: Navigate to unshipped ──────────────────────────────────
        _emit(q, stage="navigate", pct=5,
              detail="Navigating to Unshipped orders...", done=False)

        if not _navigate_to_unshipped(page, q):
            _emit(q, stage="error", pct=0, detail="", done=True,
                  error="Could not navigate to Unshipped orders page.")
            return

        if _is_stopped(task_id):
            _emit(q, stage="stopped", pct=0, detail="Stopped by user.", done=True)
            return

        # ── Stage: Scan orders ────────────────────────────────────────────
        _emit(q, stage="scan", pct=8,
              detail=f"Scanning orders for ship day: {ship_day}...", done=False)

        scan_meta: dict = {}
        orders = _scrape_order_list(page, ship_day, q, task_id=task_id, scan_meta=scan_meta)
        pages_scanned = scan_meta.get("pages_scanned", 1)

        if _is_stopped(task_id):
            _emit(q, stage="stopped", pct=0, detail="Stopped by user.", done=True)
            return

        if not orders:
            _emit(q, stage="done", pct=100, done=True,
                  detail=f"No orders found for ship day '{ship_day}'.",
                  result={"processed": 0, "skipped": 0, "downloaded": 0,
                          "errors": 0, "orders": []})
            return

        _emit(q, stage="scan", pct=12,
              detail=f"Found {len(orders)} orders for {ship_day} across {pages_scanned} page(s). Processing...",
              done=False)

        # ── Early skip: check which orders already succeeded in the REPORT ──
        # We track processed orders via the report file, not folder names,
        # because user may move/merge folders after downloading.
        # Unresolved errors from earlier runs are NOT skipped so they retry!
        new_orders = []
        early_skipped = []

        report_state = _load_report_state(base_folder)
        previously_processed = set(report_state["processed_orders"].keys())
        log.info("Report contains %d previously processed order IDs (%d unresolved errors to retry)",
                 len(previously_processed), len(report_state["unresolved_errors"]))

        # Group orders by last-4 digits to detect duplicates (for report)
        duplicate_id4 = {}
        for order in orders:
            oid4 = order["order_id_4"]
            duplicate_id4.setdefault(oid4, []).append(order)

        # Report duplicate last-4-digit orders
        dup_warnings = []
        for oid4, oid_list in duplicate_id4.items():
            if len(oid_list) > 1:
                dup_warnings.append((oid4, [o["order_id"] for o in oid_list]))
                log.warning("  ⚠ DUPLICATE LAST-4 '%s': %s", oid4,
                            [o["order_id"] for o in oid_list])

        # For each order, decide: skip (in report) or process (new / retry error)
        for order in orders:
            full_order_id = order["order_id"]
            if full_order_id in previously_processed:
                early_skipped.append(order)
                log.info("  SKIP (in report): %s", full_order_id)
            else:
                new_orders.append(order)

        skipped = len(early_skipped)
        if early_skipped:
            log.info("SKIPPED %d orders (already in report). %d new to process.",
                     len(early_skipped), len(new_orders))
            _emit(q, stage="process", pct=14,
                  detail=f"Skipped {len(early_skipped)} existing orders. Processing {len(new_orders)} new...",
                  done=False)

        # ── Stage: Process each NEW order ─────────────────────────────────
        total_orders = len(new_orders)
        processed = 0
        downloaded = 0
        errors = 0
        results: list[dict] = []

        # Add early-skipped to results (preserving buyer name & variants from report)
        for o in early_skipped:
            prev_info = report_state["processed_orders"].get(o["order_id"], {})
            prev_variants = prev_info.get("variants") or [it.get("variant", "?") for it in o.get("items", [])]
            prev_items = prev_info.get("items_detail") or [{"variant": v, "quantity": 1} for v in prev_variants]
            results.append({
                "order_id": o["order_id"],
                "name": prev_info.get("name") or "?",
                "variants": prev_variants,
                "items_detail": prev_items,
                "status": "skipped",
                "reason": "Already in report",
            })

        # Each order's outcome goes into its own slot so the final results
        # (and the report) keep the original order regardless of which tab
        # finished first.
        slots: list[dict | None] = [None] * total_orders
        n_tabs = _parallel_tab_count(total_orders, windows)
        stopped_mid_run = False

        if n_tabs <= 1:
            for oi, order in enumerate(new_orders):
                if _is_stopped(task_id):
                    stopped_mid_run = True
                    break

                pct = 12 + int((oi / total_orders) * 80)
                try:
                    # Download the zip (wait synchronously for the last order)
                    res = _process_order(page, order, oi, total_orders, pct,
                                         base_folder, q, task_id,
                                         wait_download=(oi == total_orders - 1))
                except Exception as ord_exc:
                    oid = order.get("order_id", "?")
                    log.warning("Order %s raised unexpected error: %s", oid, ord_exc)
                    res = {
                        "stopped": False,
                        "results": [{
                            "order_id": oid,
                            "name": "?",
                            "variants": [it.get("variant", "?") for it in order.get("items", [])],
                            "status": "error",
                            "reason": f"Unexpected error: {ord_exc}",
                        }],
                        "downloaded": 0,
                        "errors": 1,
                        "processed": 0,
                    }
                if res["stopped"]:
                    stopped_mid_run = True
                    break
                slots[oi] = res
        else:
            _emit(q, stage="process", pct=14,
                  detail=f"Opening {n_tabs} parallel tabs for {total_orders} orders...",
                  done=False)
            if not _process_orders_parallel(context, page, new_orders, slots,
                                            n_tabs, base_folder, q, task_id):
                stopped_mid_run = True

        for res in slots:
            if res is None:
                continue
            results.extend(res["results"])
            downloaded += res["downloaded"]
            errors += res["errors"]
            processed += res["processed"]

        elapsed = round(time.perf_counter() - t0, 1)

        if stopped_mid_run:
            # Preserve any downloaded orders or errors encountered before stop
            if any(s is not None for s in slots):
                try:
                    _generate_report(
                        base_folder, results, ship_day,
                        total_orders + len(early_skipped), downloaded, skipped, errors, elapsed,
                        dup_warnings=dup_warnings, pages_scanned=pages_scanned,
                        stopped=True, prior_state=report_state,
                    )
                except Exception as re_err:
                    log.warning("Failed to generate partial report on stop: %s", re_err)
            _emit(q, stage="stopped", pct=0, detail="Stopped by user.", done=True)
            return

        # ── Stage: Done ───────────────────────────────────────────────────
        log_activity("amazon_download", "process_orders", json.dumps({
            "ship_day": ship_day,
            "pages_scanned": pages_scanned,
            "total_orders": total_orders,
            "processed": processed,
            "downloaded": downloaded,
            "skipped": skipped,
            "errors": errors,
            "elapsed": elapsed,
        }))

        # Generate per-run and combined reports
        try:
            _generate_report(
                base_folder, results, ship_day,
                total_orders + len(early_skipped), downloaded, skipped, errors, elapsed,
                dup_warnings=dup_warnings, pages_scanned=pages_scanned,
                stopped=False, prior_state=report_state,
            )
        except Exception as re_err:
            log.warning("Failed to generate report: %s", re_err)

        _emit(q, stage="done", pct=100, done=True,
              detail=f"Completed in {elapsed}s",
              result={
                  "orders": results,
                  "total_orders": total_orders,
                  "processed": processed,
                  "downloaded": downloaded,
                  "skipped": skipped,
                  "errors": errors,
                  "elapsed": elapsed,
                  "base_folder": base_folder_path,
              })

    except Exception as exc:
        log.exception("Amazon download failed")
        _emit(q, stage="error", pct=0, detail="", done=True,
              error=str(exc))


@amazon_bp.route("/amazon-download/base-folder", methods=["GET"])
def ad_get_base_folder():
    folder = get_setting(SETTING_BASE_FOLDER, "")
    return jsonify({"folder": folder})


@amazon_bp.route("/amazon-download/base-folder", methods=["POST"])
def ad_set_base_folder():
    data = request.get_json(silent=True) or {}
    folder = (data.get("base_folder") or data.get("folder") or "").strip()
    if not folder:
        return jsonify({"error": "Folder path is required."}), 400
    p = Path(folder)
    if not p.is_dir():
        try:
            p.mkdir(parents=True, exist_ok=True)
        except Exception:
            return jsonify({"error": f"Folder not found and could not create: {folder}"}), 400
    set_setting(SETTING_BASE_FOLDER, str(p))
    log_activity("amazon_download", "set_base_folder", str(p))
    return jsonify({"status": "ok", "folder": str(p)})


@amazon_bp.route("/amazon-download/ship-folders", methods=["GET"])
def ad_list_ship_folders():
    base = get_setting(SETTING_BASE_FOLDER, "")
    if not base or not Path(base).is_dir():
        return jsonify({"error": "Base folder not set or not found."}), 400

    folders = []
    for d in sorted(Path(base).iterdir(), key=lambda x: x.name.lower()):
        if d.is_dir() and _SHIP_FOLDER_RE.search(d.name):
            order_count = sum(1 for sub in d.iterdir() if sub.is_dir())
            folders.append({"name": d.name, "path": str(d),
                            "order_count": order_count})

    return jsonify({"folders": folders})


@amazon_bp.route("/amazon-download/browser-status", methods=["GET"])
def ad_browser_status():
    """Check if the browser is running and logged in."""
    with _browser_lock:
        lt = _launch_thread
        if lt is not None and lt.is_alive():
            return jsonify({
                "status": "running",
                "logged_in": bool(_launch_state.get("logged_in")),
                "url": _launch_state.get("url", ""),
            })
        if _browser_context is None:
            return jsonify({"status": "not_running", "logged_in": False})
        try:
            pages = _browser_context.pages
            if not pages:
                return jsonify({"status": "running", "logged_in": False})
            page = pages[0]
            logged_in = _is_logged_in(page)
            return jsonify({
                "status": "running",
                "logged_in": logged_in,
                "url": page.url,
            })
        except Exception:
            return jsonify({"status": "error", "logged_in": False})


@amazon_bp.route("/amazon-download/launch-browser", methods=["POST"])
def ad_launch_browser():
    """Launch the browser on a dedicated owner thread so close-browser / download
    can shut it down cleanly without Playwright greenlet cross-thread errors."""
    global _playwright_instance, _browser_instance, _browser_context
    global _launch_thread, _launch_close_event

    try:
        # Close any existing browser first
        _close_browser()

        ready_event = threading.Event()
        close_event = threading.Event()
        launch_result: dict = {"ok": False, "logged_in": False, "url": "", "error": ""}

        def _owner_worker():
            global _playwright_instance, _browser_instance, _browser_context
            global _launch_thread, _launch_close_event
            pw = None
            context = None
            try:
                from playwright.sync_api import sync_playwright

                _ensure_browser_dir()
                pw = sync_playwright().start()
                context = pw.chromium.launch_persistent_context(
                    user_data_dir=str(BROWSER_DATA_DIR),
                    headless=False,
                    viewport={"width": 1400, "height": 900},
                    args=[
                        "--disable-blink-features=AutomationControlled",
                        "--no-first-run",
                        "--no-default-browser-check",
                    ],
                    ignore_default_args=["--enable-automation"],
                    channel="chromium",
                )
                pages = context.pages
                page = pages[0] if pages else context.new_page()

                try:
                    page.goto(SELLER_CENTRAL_URL, wait_until="domcontentloaded", timeout=20000)
                    try:
                        page.wait_for_load_state("networkidle", timeout=4000)
                    except Exception:
                        pass
                except Exception:
                    pass

                logged_in = _is_logged_in(page)
                cur_url = ""
                try:
                    cur_url = page.url or ""
                except Exception:
                    pass

                with _browser_lock:
                    _playwright_instance = pw
                    _browser_instance = None
                    _browser_context = context
                    _launch_state.update({"running": True, "logged_in": logged_in, "url": cur_url})

                launch_result["ok"] = True
                launch_result["logged_in"] = logged_in
                launch_result["url"] = cur_url
                ready_event.set()

                # Stay on this thread pumping events until close-browser or user closes window
                tick = 0
                while not close_event.is_set():
                    try:
                        if not context.pages:
                            break
                        active_p = context.pages[0]
                        active_p.wait_for_timeout(250)
                        tick += 1
                        cur_u = active_p.url or ""
                        _launch_state["url"] = cur_u
                        if tick % 8 == 0:
                            _launch_state["logged_in"] = _is_logged_in(active_p)
                    except Exception:
                        break
            except Exception as exc:
                launch_result["error"] = str(exc)
                ready_event.set()
            finally:
                if context is not None:
                    try:
                        context.close()
                    except Exception:
                        pass
                if pw is not None:
                    try:
                        pw.stop()
                    except Exception:
                        pass
                with _browser_lock:
                    if _browser_context is context:
                        _browser_context = None
                    if _playwright_instance is pw:
                        _playwright_instance = None
                        _browser_instance = None
                    if _launch_close_event is close_event:
                        _launch_thread = None
                        _launch_close_event = None
                    _launch_state.update({"running": False, "logged_in": False, "url": ""})

        t = threading.Thread(target=_owner_worker, daemon=True, name="amazon-launch-owner")
        with _browser_lock:
            _launch_thread = t
            _launch_close_event = close_event
        t.start()

        if not ready_event.wait(timeout=35.0):
            close_event.set()
            return jsonify({"error": "Timed out launching browser."}), 500
        if not launch_result["ok"]:
            return jsonify({"error": f"Failed to launch browser: {launch_result['error']}"}), 500

        return jsonify({
            "status": "ok",
            "message": "Browser launched. Please log in if needed.",
            "logged_in": launch_result["logged_in"],
            "url": launch_result["url"],
        })
    except Exception as e:
        return jsonify({"error": f"Failed to launch browser: {e}"}), 500


@amazon_bp.route("/amazon-download/close-browser", methods=["POST"])
def ad_close_browser():
    """Close the browser."""
    _close_browser()
    return jsonify({"ok": True})


@amazon_bp.route("/amazon-download/start", methods=["POST"])
def ad_start():
    """Start the order download process.
    
    Body JSON: {"ship_day": "Wed", "ship_folder": "<path>"}
    """
    data = request.get_json(silent=True) or {}
    ship_day = data.get("ship_day", "").strip()

    if not ship_day or ship_day not in DAY_ABBREVS:
        return jsonify({
            "error": f"ship_day must be one of: {', '.join(DAY_ABBREVS.keys())}"
        }), 400

    base_folder = get_setting(SETTING_BASE_FOLDER, "")
    if not base_folder or not Path(base_folder).is_dir():
        return jsonify({"error": "Base folder not set or not found."}), 400

    # base_folder = get_setting(SETTING_BASE_FOLDER, "")
    # if not base_folder or not Path(base_folder).is_dir():
    #     return jsonify({"error": "Base folder not set or not found."}), 400

    ship_folder = (data.get("ship_folder") or "").strip()
    if not ship_folder:
        return jsonify({"error": "Select a ship folder."}), 400

    target = Path(os.path.normpath(ship_folder)).resolve()
    base_resolved = Path(base_folder).resolve()
    if base_resolved not in target.parents:
        return jsonify({"error": "Ship folder must be inside the base folder."}), 400
    if not target.is_dir():
        return jsonify({"error": f"Folder not found: {ship_folder}"}), 400

    try:
        req_win = int(data.get("windows") if data.get("windows") is not None else _MAX_PARALLEL_TABS)
    except (TypeError, ValueError):
        req_win = _MAX_PARALLEL_TABS
    windows = max(1, min(10, req_win))

    task_id = f"amz_{int(time.time() * 1000)}"
    _new_q(task_id)

    thread = threading.Thread(
        target=_run_download, args=(str(target), ship_day, task_id, windows), daemon=True,
    )

    thread.start()

    return jsonify({"task_id": task_id, "ship_day": ship_day, "ship_folder": str(target), "windows": windows})


@amazon_bp.route("/amazon-download/progress/<task_id>")
def ad_progress(task_id: str):
    """SSE stream for download progress."""
    def generate():
        q = _get_q(task_id)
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
                _del_q(task_id)
                break

    return Response(generate(), mimetype="text/event-stream",
                    headers={"Cache-Control": "no-cache",
                             "X-Accel-Buffering": "no"})


@amazon_bp.route("/amazon-download/stop/<task_id>", methods=["POST"])
def ad_stop(task_id: str):
    """Stop a running download task."""
    with _pq_lock:
        if task_id in _stop_flags:
            _stop_flags[task_id] = True
            return jsonify({"ok": True, "message": "Stop signal sent."})
        return jsonify({"error": "Task not found."}), 404


WA_BROWSER_DATA_DIR = Path(__file__).parent / ".whatsapp_browser_data"

WA_DOWNLOADS_DIR = Path(__file__).parent / ".wa_downloads"
SETTING_WA_GROUP = "amazon_download_wa_group"
SETTING_WA_BASE_FOLDER = "wa_sync_base_folder"
_wa_playwright = None
_wa_context = None
_wa_lock = threading.Lock()


def _ensure_wa_dir():
    WA_BROWSER_DATA_DIR.mkdir(parents=True, exist_ok=True)
    WA_DOWNLOADS_DIR.mkdir(parents=True, exist_ok=True)


def _close_wa_browser():
    global _wa_playwright, _wa_context
    with _wa_lock:
        if _wa_context:
            try:
                _wa_context.close()
            except Exception:
                pass
            _wa_context = None
        if _wa_playwright:
            try:
                _wa_playwright.stop()
            except Exception:
                pass
            _wa_playwright = None


@amazon_bp.route("/amazon-download/wa-launch", methods=["POST"])
def ad_wa_launch():
    """Launch WhatsApp Web browser for QR login."""
    try:
        _close_wa_browser()

        from playwright.sync_api import sync_playwright

        _ensure_wa_dir()
        pw = sync_playwright().start()
        context = pw.chromium.launch_persistent_context(
            user_data_dir=str(WA_BROWSER_DATA_DIR),
            headless=False,
            viewport={"width": 1300, "height": 850},
            accept_downloads=True,
            downloads_path=str(WA_DOWNLOADS_DIR),
            args=[
                "--disable-blink-features=AutomationControlled",
                "--no-first-run",
                "--no-default-browser-check",
            ],
            ignore_default_args=["--enable-automation"],
            channel="chromium",
        )

        pages = context.pages
        page = pages[0] if pages else context.new_page()
        try:
            page.goto("https://web.whatsapp.com", wait_until="domcontentloaded", timeout=20000)
        except Exception:
            pass

        global _wa_playwright, _wa_context
        with _wa_lock:
            _wa_playwright = pw
            _wa_context = context

        return jsonify({"status": "ok", "message": "WhatsApp Web launched. Scan QR if needed."})
    except Exception as e:
        return jsonify({"error": f"Failed: {e}"}), 500


@amazon_bp.route("/amazon-download/wa-status", methods=["GET"])
def ad_wa_status():
    """Check if WhatsApp Web browser is running."""
    with _wa_lock:
        if _wa_context:
            try:
                _wa_context.pages
                return jsonify({"running": True})
            except Exception:
                pass
        return jsonify({"running": False})


@amazon_bp.route("/amazon-download/wa-group", methods=["POST"])
def ad_wa_set_group():
    """Save the WhatsApp group name."""
    data = request.get_json(silent=True) or {}
    group = (data.get("group_name") or "").strip()
    if not group:
        return jsonify({"error": "Group name required."}), 400

    set_setting(SETTING_WA_GROUP, group)
    return jsonify({"status": "ok", "group": group})


@amazon_bp.route("/amazon-download/wa-group", methods=["GET"])
def ad_wa_get_group():
    """Get saved WhatsApp group name."""
    group = get_setting(SETTING_WA_GROUP, "")
    return jsonify({"group_name": group})


@amazon_bp.route("/amazon-download/wa-base-folder", methods=["GET"])
def ad_wa_get_base_folder():
    """Get saved WhatsApp sync base folder."""
    folder = get_setting(SETTING_WA_BASE_FOLDER, "")
    return jsonify({"folder": folder})


@amazon_bp.route("/amazon-download/wa-base-folder", methods=["POST"])
def ad_wa_set_base_folder():
    """Set the WhatsApp sync base folder."""
    data = request.get_json(silent=True) or {}
    folder = (data.get("folder") or "").strip()
    if not folder:
        return jsonify({"error": "Folder path is required."}), 400
    p = Path(folder)
    if not p.is_dir():
        try:
            p.mkdir(parents=True, exist_ok=True)
        except Exception:
            return jsonify({"error": f"Folder not found and could not create: {folder}"}), 400
    set_setting(SETTING_WA_BASE_FOLDER, str(p))
    return jsonify({"status": "ok", "folder": str(p)})


@amazon_bp.route("/amazon-download/wa-sync", methods=["POST"])
def ad_wa_sync():
    """Start syncing WhatsApp media to order folders."""
    base_folder = get_setting(SETTING_WA_BASE_FOLDER, "")
    if not base_folder or not Path(base_folder).is_dir():
        return jsonify({"error": "Base folder not set or not found."}), 400

    group_name = get_setting(SETTING_WA_GROUP, "")
    if not group_name:
        return jsonify({"error": "WhatsApp group name not set."}), 400

    task_id = f"wasync_{int(time.time() * 1000)}"
    _new_q(task_id)

    thread = threading.Thread(
        target=_run_wa_sync, args=(base_folder, group_name, task_id), daemon=True
    )
    thread.start()

    return jsonify({"task_id": task_id, "group": group_name})


@amazon_bp.route("/amazon-download/wa-progress/<task_id>")
def ad_wa_progress(task_id: str):
    """SSE stream for WhatsApp sync progress."""
    def generate():
        q = _get_q(task_id)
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
                _del_q(task_id)
                break

    return Response(generate(), mimetype="text/event-stream",
                    headers={"Cache-Control": "no-cache",
                             "X-Accel-Buffering": "no"})


def _run_wa_sync(base_folder_path: str, group_name: str, task_id: str):
    """Worker thread: scan WhatsApp group and download media to order folders."""
    q = _get_q(task_id)
    if q is None:
        return

    t0 = time.perf_counter()
    base_folder = Path(base_folder_path)

    try:
        _emit(q, stage="browser", pct=0, detail="Launching WhatsApp Web...", done=False)

        # Close any existing WA browser from another thread
        _close_wa_browser()

        from playwright.sync_api import sync_playwright

        _ensure_wa_dir()
        try:
            pw = sync_playwright().start()
            context = pw.chromium.launch_persistent_context(
                user_data_dir=str(WA_BROWSER_DATA_DIR),
                headless=False,
                viewport={"width": 1300, "height": 850},
                accept_downloads=True,
                downloads_path=str(WA_DOWNLOADS_DIR),

                args=[
                    "--disable-blink-features=AutomationControlled",
                    "--no-first-run",
                    "--no-default-browser-check",
                ],
                ignore_default_args=["--enable-automation"],
                channel="chromium",
            )
        except Exception as e:
            _emit(q, stage="error", pct=0, detail="", done=True,
                  error=f"Failed to launch browser: {e}")
            return

        global _wa_playwright, _wa_context
        with _wa_lock:
            _wa_playwright = pw
            _wa_context = context

        pages = context.pages
        page = pages[0] if pages else context.new_page()

        # Navigate to WhatsApp Web
        page.goto("https://web.whatsapp.com", wait_until="domcontentloaded", timeout=20000)

        # Wait for WhatsApp to be ready (chat list loaded)
        _emit(q, stage="login", pct=2, detail="Waiting for WhatsApp Web to load...", done=False)
        try:
            page.wait_for_selector(
                "div[data-tab='3'], #pane-side, div[aria-label='Chat list']",
                timeout=60000
            )
        except Exception:
            # Maybe user needs to scan QR code
            _emit(q, stage="login", pct=2,
                  detail="Please scan the QR code in WhatsApp Web...", done=False)
            try:
                page.wait_for_selector(
                    "div[data-tab='3'], #pane-side, div[aria-label='Chat list']",
                    timeout=120000
                )
            except Exception:
                _emit(q, stage="error", pct=0, detail="", done=True,
                      error="WhatsApp Web did not load. Please scan QR and try again.")
                return

        time.sleep(2)
        _emit(q, stage="navigate", pct=5, detail=f"Opening group: {group_name}...", done=False)

        # Search for and open the group
        if not _wa_open_group(page, group_name):
            _emit(q, stage="error", pct=0, detail="", done=True,
                  error=f"Could not find group: {group_name}")
            return

        time.sleep(2)
        _emit(q, stage="scan", pct=10, detail="Scanning messages for order IDs...", done=False)

        # Scan messages and build order-media map
        _wa_scroll_to_load_all(page, q)
        order_media_map = _wa_scan_messages(page, q)

        if not order_media_map:
            _emit(q, stage="done", pct=100, done=True,
                  detail="No order IDs with media found in recent messages.",
                  result={"downloaded": 0, "matched": 0, "not_found": 0})
            return

        log.info("WA SYNC: Found %d order IDs with media", len(order_media_map))
        for oid4, media_list in order_media_map.items():
            log.info("  %s: %d media items", oid4, len(media_list))

        # Match order IDs to folders and download
        _emit(q, stage="download", pct=20, detail="Downloading media to folders...", done=False)

        total_orders = len(order_media_map)
        downloaded = 0
        not_found = 0
        matched = 0
        order_idx = 0

        for oid4, media_elements in order_media_map.items():
            if _is_stopped(task_id):
                _emit(q, stage="stopped", pct=0, detail="Stopped by user.", done=True)
                return
            order_idx += 1
            # Find matching folder in base location
            target_folder = _find_folder_for_order(base_folder, oid4)
            if not target_folder:
                log.warning("  No folder found for order ID -%s", oid4)

                not_found += 1

                continue

            matched += 1
            pct = 20 + int((order_idx / total_orders) * 70)
            _emit(q, stage="download", pct=pct,
                  detail=f"Downloading order {oid4} ({order_idx}/{total_orders}) -> {target_folder.name}",
                  done=False)

            # Use "Download all" context menu on the media group
            success = _wa_download_all_for_order(page, media_elements, target_folder)
            if success:
                downloaded += 1
                log.info("  ✓ Downloaded zip for %s -> %s", oid4, target_folder.name)
            else:
                log.warning("  X Failed to download for %s", oid4)

        elapsed = round(time.perf_counter() - t0, 1)
        _emit(q, stage="done", pct=100, done=True,
              detail=f"Done! {downloaded}/{matched} orders downloaded in {elapsed}s",
              result={
                  "downloaded": downloaded,
                  "matched": matched,
                  "not_found": not_found,
                  "total_orders": total_orders,
                  "elapsed": elapsed,
              })

        log.info("WA SYNC DONE: %d downloaded, %d orders matched, %d not found [%.1fs]",
                 downloaded, matched, not_found, elapsed)

    except Exception as exc:
        log.exception("WhatsApp sync failed")
        _emit(q, stage="error", pct=0, detail="", done=True, error=str(exc))


def _wa_open_group(page, group_name: str) -> bool:
    """Open the first chat in the chat list (assumed to be the target group)."""
    try:
        # Simply click the first chat in the list - user keeps the target group on top
        first_chat = page.locator(
            "#pane-side div[role='listitem'], "
            "#pane-side div[role='row'], "
            "#pane-side div[data-testid='cell-frame-container']"
        )
        if first_chat.count() > 1:
            first_chat.nth(1).click()
            time.sleep(2)
            log.info("Opened first chat in list (assumed group: %s)", group_name)
            return True

        # Fallback: try clicking first span with a title in the chat list
        chat_title = page.locator("#pane-side span[title]")
        if chat_title.count() > 1:
            chat_title.nth(1).click()
            time.sleep(2)
            log.info("Opened first chat title in list")
            return True

        return False
    except Exception as e:
        log.error("Failed to open first chat: %s", e)
        return False


def _wa_scroll_to_load_all(page, q: queue.Queue):
    """Scroll the chat upward to load older messages into the DOM.
    Stops when no new messages appear after scrolling.
    """
    _emit(q, stage="scan", pct=8, detail="Scrolling up to load all messages...", done=False)

    # Find the scrollable message container
    scroll_container = page.locator(
        "div[data-tab='8'],"
        "div[role='application']"
    )

    if scroll_container.count() == 0:
        # Fallback: try the main chat pane
        scroll_container = page.locator("div.copyable-area")

    if scroll_container.count() == 0:
        log.warning("Could not find scroll container")
        return

    prev_count = 0
    max_scrolls = 30  # Safety limit
    for attempt in range(max_scrolls):
        # Count current messages
        msg_count = page.locator("div[data-id]").count()
        if msg_count == prev_count and attempt > 0:
            # No new messages loaded - we've reached the top
            log.info("Scroll done: no new messages after %d scrolls (%d messages total)", attempt, msg_count)
            break
        prev_count = msg_count

        scroll_container.first.evaluate("el => el.scrollTop = 0")
        time.sleep(1.5)

    log.info("Finished scrolling: %d messages in DOM", page.locator("div[data-id]").count())


def _wa_scan_messages(page, q: queue.Queue) -> dict:
    """Scan messages in the chat. Returns {order_id_4: [media_msg_indices]}.

    Reads messages from bottom to top. When a 4-digit text message is found,
    the media message(s) directly ABOVE it belong to that order.
    In WhatsApp, grouped photos appear as a single message with multiple images.
    """
    order_media_map = {}

    try:
        time.sleep(1)

        # WhatsApp Web wraps each message in a div with data-id attribute
        messages = page.locator("div[data-id]")

        if messages.count() == 0:
            messages = page.locator("div.message-in, div.message-out")

        if messages.count() == 0:
            messages = page.locator("div[role='row']")

        msg_count = messages.count()
        log.info("WA SCAN: Found %d message elements", msg_count)

        if msg_count == 0:
            return {}

        # Collect messages from bottom (newest) to top (oldest)
        collected = []
        for i in range(msg_count - 1, -1, -1):
            try:
                msg_el = messages.nth(i)
                msg_text = ""
                is_media = False

                # Get text content
                try:
                    full_text = msg_el.inner_text(timeout=2000).strip()
                except Exception:
                    full_text = ""

                # Check for media (images/video/document)
                has_img = msg_el.locator("img").count() > 0
                has_document = msg_el.locator(
                    "span[data-icon='doc'], span[data-icon='document'],"
                    "div[data-testid='document-thumb']"
                ).count() > 0

                if has_img or has_document:
                    is_media = True

                # Extract text for order ID detection
                text_el = msg_el.locator("span.selectable-text")

                if text_el.count() > 0:
                    msg_text = text_el.first.inner_text(timeout=1000).strip()
                elif not is_media and full_text:
                    lines = [l.strip() for l in full_text.split("\n") if l.strip()]
                    for line in lines:
                        if re.match(r"^\d{4}$", line):
                            msg_text = line
                            break
                    if not msg_text and lines:
                        msg_text = lines[0]

                collected.append({
                    "index": i,
                    "text": msg_text,
                    "is_media": is_media,
                })

                if is_media:
                    log.info("  MSG[%d]: MEDIA (img=%s doc=%s)", i, has_img, has_document)
                elif msg_text and re.match(r"^\d{4}$", msg_text):
                    log.info("  MSG[%d]: ORDER MARKER = '%s'", i, msg_text)

            except Exception as ex:
                log.warning("  MSG[%d]: error: %s", i, ex)
                continue

        log.info("WA SCAN: %d messages (%d media, %d text)",
                 len(collected),
                 sum(1 for m in collected if m["is_media"]),
                 sum(1 for m in collected if m["text"] and not m["is_media"]))

        # Process: find 4-digit order markers and assign media above them
        current_order_id = None
        current_media = []

        for msg in collected:  # bottom to top
            text = msg["text"].strip()

            if re.match(r"^\d{4}$", text):
                # Save previous order's media
                if current_order_id and current_media:
                    order_media_map[current_order_id] = current_media

                current_order_id = text
                current_media = []
                log.info("  Found order marker: %s", text)
            elif msg["is_media"] and current_order_id:
                current_media.append(msg)

        # Save last order's media
        if current_order_id and current_media:
            order_media_map[current_order_id] = current_media

    except Exception as e:
        log.error("WA scan failed: %s", e)

    return order_media_map


def _wa_download_all_for_order(page, media_elements: list, target_folder: Path) -> bool:
    """Download all media for an order using WhatsApp's 'Download all' context menu.

    Hovers over the media message -> clicks the down-arrow -> clicks 'Download all'.
    This downloads all grouped images as a zip file.
    Falls back to individual download if 'Download all' is not available.
    """
    target_folder.mkdir(parents=True, exist_ok=True)

    # Use the first (topmost) media message - in WhatsApp, grouped images
    # are typically in a single message element
    # media_elements are in bottom-to-top order, so last = topmost
    first_media = media_elements[-1]  # topmost media message

    # Locate messages
    messages = page.locator("div[data-id]")
    if messages.count() == 0:
        messages = page.locator("div.message-in, div.message-out")
    if messages.count() == 0:
        messages = page.locator("div[role='row']")

    idx = first_media["index"]
    if idx >= messages.count():
        log.warning("    Media index %d out of range", idx)
        return False

    msg_el = messages.nth(idx)

    try:
        # Scroll the message into view
        msg_el.scroll_into_view_if_needed()
        time.sleep(0.5)

        img_el = msg_el.locator("img")
        if img_el.count() > 0:
            img_el.first.click()
            time.sleep(1.5)

            # Navigate through all images using Right arrow to load them
            # Press Right until we loop back or hit the end
            prev_src = ""
            max_nav = 200  # Safety limit
            for nav_i in range(max_nav):
                # Get current image src to detect when we've looped
                try:
                    current_img = page.locator("img[src^='blob:'], img[src^='https://']")
                    current_src = ""
                    for ci in range(current_img.count() - 1, -1, -1):
                        src = current_img.nth(ci).get_attribute("src") or ""
                        if src.startswith("blob:") or "media" in src:
                            current_src = src
                            break
                except Exception:
                    current_src = ""

                page.keyboard.press("ArrowRight")
                time.sleep(0.3)

                # Check if we've looped back to first image (same src as start)
                if nav_i > 0 and current_src == prev_src:
                    break
                if nav_i == 0:
                    first_src = current_src
                elif current_src == first_src and nav_i > 2:
                    break
                prev_src = current_src

            # Close the lightbox
            page.keyboard.press("Escape")
            time.sleep(0.8)

            # Now scroll message back into view (lightbox may have shifted focus)
            msg_el.scroll_into_view_if_needed()
            time.sleep(0.5)

        img_el = msg_el.locator("img")
        if img_el.count() > 0:
            img_el.first.click(button="right")

        else:
            msg_el.click(button="right")

        time.sleep(1)

        # Wait for context menu to fully render
        time.sleep(0.5)

        # Click "Download all" using get_by_text for reliable text matching
        clicked = False

        # Try exact text match first
        try:
            dl_btn = page.get_by_text("Download all", exact=True)
            if dl_btn.count() > 0:
                log.info("    Found 'Download all' via get_by_text (%d matches)", dl_btn.count())
                # Collect downloads triggered by clicking "Download all"

                dl_btn.first.click()
                clicked = True
        except Exception as e:
            log.warning("    get_by_text('Download all') failed: %s", e)

        # Fallback: try broader selectors
        if not clicked:
            try:
                dl_btn = page.locator("li >> text=Download all")
                if dl_btn.count() > 0:

                    dl_btn.first.click()
                    clicked = True
                    log.info("    Found 'Download all' via li>>text selector")
            except Exception as e:
                log.warning("    li>>text selector failed: %s", e)

        if not clicked:
            try:
                # Last resort: look for any element with "Download" text
                dl_btn = page.get_by_text("Download", exact=True)
                if dl_btn.count() > 0:

                    dl_btn.first.click()
                    clicked = True
                    log.info("    Found 'Download' via get_by_text")
            except Exception as e:
                log.warning("    get_by_text('Download') failed: %s", e)

        if not clicked:
            log.warning("    'Download all' menu item not found/clickable")
            page.keyboard.press("Escape")
            time.sleep(0.3)
            return False

        import shutil
        import zipfile
        downloads_folder = WA_DOWNLOADS_DIR
        log.info("    Monitoring Downloads folder: %s", downloads_folder)

        # Snapshot existing files before download starts
        before_files = set()
        if downloads_folder.exists():
            before_files = {f.name for f in downloads_folder.iterdir() if f.is_file()}

        # Wait for downloads to appear (files take time to save)
        time.sleep(8)

        # Wait until no new files are being written (max 60s)
        deadline = time.time() + 60
        prev_new_count = 0
        stable_count = 0
        while time.time() < deadline:
            current_files = {f.name for f in downloads_folder.iterdir() if f.is_file()}
            new_files = current_files - before_files

            if len(new_files) > 0 and len(new_files) == prev_new_count:
                # Check file sizes are stable (not still writing)
                sizes_stable = True
                for fname in new_files:
                    fpath = downloads_folder / fname
                    try:
                        s1 = fpath.stat().st_size
                        time.sleep(0.5)
                        s2 = fpath.stat().st_size
                        if s1 != s2 or s1 == 0:
                            sizes_stable = False
                            break
                    except Exception:
                        sizes_stable = False
                        break
                if sizes_stable:
                    stable_count += 1
                    if stable_count >= 2:  # Stable for 2 checks - download done
                        break
                else:
                    stable_count = 0
            else:
                stable_count = 0
            prev_new_count = len(new_files)
            time.sleep(1)

        # Collect ALL new files (WhatsApp uses UUID names with no extension)
        current_files = {f.name for f in downloads_folder.iterdir() if f.is_file()}
        new_files_list = list(current_files - before_files)

        if not new_files_list:
            log.warning("    No new files found in WA downloads folder")
            return False

        log.info("    Found %d new file(s) in downloads: %s", len(new_files_list), new_files_list)

        # Process each new file - it's likely a ZIP (WhatsApp "Download all" creates a zip)
        extracted = 0
        for fname in new_files_list:
            src = downloads_folder / fname
            try:
                # Try to extract as ZIP first
                if zipfile.is_zipfile(str(src)):
                    log.info("    Extracting ZIP: %s", fname)
                    with zipfile.ZipFile(str(src), 'r') as zf:
                        zf.extractall(str(target_folder))
                        extracted += len(zf.namelist())
                    # Remove the zip after extraction
                    src.unlink()
                    log.info("    Extracted %d files from ZIP -> %s", extracted, target_folder.name)
                else:
                    # Not a zip - move as-is (might be a single image)
                    # Try to detect file type and add extension
                    ext = ""
                    with open(str(src), 'rb') as f:
                        header = f.read(8)
                    if header[:4] == b'\x89PNG':
                        ext = ".png"
                    elif header[:2] == b'\xff\xd8':
                        ext = ".jpg"
                    elif header[:4] == b'RIFF' and header[8:12] == b'WEBP':
                        ext = ".webp"
                    elif header[:4] == b'\x00\x00\x00\x1c' or header[:4] == b'\x00\x00\x00\x20':
                        ext = ".mp4"

                    dst_name = fname + ext if ext else fname
                    dst = target_folder / dst_name
                    shutil.move(str(src), str(dst))
                    extracted += 1
                    log.info("    Moved file: %s -> %s", fname, dst_name)
            except Exception as me:
                log.warning("    Failed to process %s: %s", fname, me)

        log.info("    Total %d files extracted/moved -> %s", extracted, target_folder.name)
        time.sleep(1)
        return extracted > 0

    except Exception as e:
        log.warning("    Download all failed for index %d: %s", idx, e)
        # Make sure any open menu is closed
        try:
            page.keyboard.press("Escape")
        except Exception:
            pass
        return False


def _find_folder_for_order(base_folder: Path, order_id_4: str) -> Path | None:
    """Find the folder in base_folder that matches the given 4-digit order ID."""
    tag = f"-{order_id_4}"

    # Check base folder
    if base_folder.exists():
        for d in base_folder.iterdir():
            if d.is_dir() and d.name != "WhatsApp" and tag in d.name.lower():
                return d

    # Check WhatsApp subfolder
    wa_dir = base_folder / "WhatsApp"
    if wa_dir.exists():
        for d in wa_dir.iterdir():
            if d.is_dir() and tag in d.name.lower():
                return d

    return None