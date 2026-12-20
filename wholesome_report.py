import csv
import json
import logging
import re
from datetime import datetime
from pathlib import Path

from flask import Blueprint, jsonify, request, send_file

from db import get_setting, log_activity
from reports_tool import _discover_reports, _get_effective_base

wholesome_bp = Blueprint("wholesome_report", __name__)
log = logging.getLogger("wholesome_report")

SAFE_REPORTS_DIR = Path(r"C:\PIXLUVREPORTS")
HISTORY_JSON = SAFE_REPORTS_DIR / "wholesome_daily_history.json"
HISTORY_CSV = SAFE_REPORTS_DIR / "wholesome_daily_history.csv"
SNAPSHOTS_DIR = SAFE_REPORTS_DIR / "daily_snapshots"

# Size/platform folders that use ship-X-Y-* naming rather than a calendar DD-MM date.
_NON_DATE_SHIP_PAIRS = {(1, 1), (2, 2), (3, 2), (3, 3), (4, 6)}
_SHIP_DATE_RE = re.compile(r"^ship-(\d{1,2})-(\d{1,2})-(image|output)$", re.I)


def parse_ship_folder_date(folder_name: str, reference_year: int | None = None) -> str | None:
    """Parse Amazon ship folder names like ``ship-11-12-image`` -> ``2026-12-11``.

    Uses ``datetime.now().year`` when ``reference_year`` is omitted, and ignores
    size/platform folders such as ``ship-1-1-*``, ``ship-3-3-*``, ``ship-4-6-*``.
    """
    m = _SHIP_DATE_RE.match((folder_name or "").strip())
    if not m:
        return None
    day = int(m.group(1))
    month = int(m.group(2))
    if (day, month) in _NON_DATE_SHIP_PAIRS:
        return None
    year = reference_year if reference_year is not None else datetime.now().year
    try:
        return datetime(year, month, day).strftime("%Y-%m-%d")
    except ValueError:
        return None


def infer_date_from_base_folder(
    path_or_base: Path | str,
    reference_year: int | None = None,
) -> str | None:
    """Infer ``YYYY-MM-DD`` from an Amazon ship folder name in the Base Folder."""
    p = Path(path_or_base)
    direct = parse_ship_folder_date(p.name, reference_year=reference_year)
    if direct:
        return direct

    search_roots: list[Path] = []
    if p.is_dir():
        search_roots.append(p)
    if p.parent != p and p.parent.is_dir():
        search_roots.append(p.parent)

    candidates: list[tuple[int, float, str]] = []
    for root in search_roots:
        try:
            entries = list(root.iterdir())
        except OSError:
            continue
        for sub in entries:
            if not sub.is_dir():
                continue
            dt_str = parse_ship_folder_date(sub.name, reference_year=reference_year)
            if not dt_str:
                continue
            is_image = 1 if sub.name.lower().endswith("-image") else 0
            try:
                mtime = sub.stat().st_mtime
            except OSError:
                mtime = 0.0
            candidates.append((is_image, mtime, dt_str))
        if candidates:
            break
    if not candidates:
        return None
    candidates.sort(key=lambda item: (item[0], item[1], item[2]), reverse=True)
    return candidates[0][2]

CSV_HEADERS = [
    "date",
    "amazon_boards",
    "flipkart_boards",
    "total_boards",
    "amazon_orders",
    "flipkart_orders",
    "total_orders",
    "amazon_empty",
    "flipkart_empty",
    "total_empty",
    "last_updated",
    "triggered_by",
]


def _ensure_safe_dir() -> None:
    SAFE_REPORTS_DIR.mkdir(parents=True, exist_ok=True)
    SNAPSHOTS_DIR.mkdir(parents=True, exist_ok=True)


def _load_history() -> dict[str, dict]:
    if not HISTORY_JSON.is_file():
        return {}
    try:
        data = json.loads(HISTORY_JSON.read_text(encoding="utf-8"))
        return data if isinstance(data, dict) else {}
    except Exception as exc:
        log.warning("Could not read %s: %s", HISTORY_JSON, exc)
        return {}


def _save_history(history: dict[str, dict]) -> None:
    _ensure_safe_dir()
    ordered = {k: history[k] for k in sorted(history.keys())}
    HISTORY_JSON.write_text(json.dumps(ordered, indent=2), encoding="utf-8")

    # Sync master CSV for Excel
    with open(HISTORY_CSV, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=CSV_HEADERS, extrasaction="ignore")
        writer.writeheader()
        for date_key in sorted(ordered.keys()):
            writer.writerow(ordered[date_key])


def _write_daily_snapshot(entry: dict) -> Path:
    _ensure_safe_dir()
    snap_path = SNAPSHOTS_DIR / f"wholesome_{entry['date']}.txt"
    lines = [
        "=" * 68,
        f"       PIXLUV WHOLESOME DAILY REPORT — {entry['date']}",
        "=" * 68,
        f"  Last Updated : {entry['last_updated']}",
        f"  Triggered By : {entry['triggered_by']}",
        f"  Base Folder  : {entry.get('base_folder', '')}",
        "",
        "-" * 68,
        f"  {'Metric':<22} | {'Amazon':>10} | {'Flipkart':>10} | {'Total':>10}",
        "  " + "-" * 60,
        f"  {'Total Boards':<22} | {entry['amazon_boards']:>10} | {entry['flipkart_boards']:>10} | {entry['total_boards']:>10}",
        f"  {'Total Orders':<22} | {entry['amazon_orders']:>10} | {entry['flipkart_orders']:>10} | {entry['total_orders']:>10}",
        f"  {'Total Empty Orders':<22} | {entry['amazon_empty']:>10} | {entry['flipkart_empty']:>10} | {entry['total_empty']:>10}",
        "  " + "-" * 60,
        "=" * 68,
    ]
    snap_path.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return snap_path


def _compute_today_summary(base_path: Path, triggered_by: str, date_str: str | None = None) -> dict:
    # Refresh both final/empty reports so numbers are always fresh before aggregating
    try:
        from flipkart_final_report import generate_final_flipkart_report
        generate_final_flipkart_report(base_path)
    except Exception as exc:
        log.warning("Flipkart final report refresh skipped: %s", exc)

    try:
        from amazon_empty_report import generate_amazon_empty_report
        generate_amazon_empty_report(base_path, triggered_by=triggered_by)
    except Exception as exc:
        log.warning("Amazon empty report refresh skipped: %s", exc)

    reports = _discover_reports(base_path)

    amazon_boards = 0
    flipkart_boards = 0
    amazon_orders = 0
    flipkart_orders = 0
    amazon_empty = 0
    flipkart_empty = 0

    has_fk_final = False
    has_amz_pdf_orders = False

    for r in reports:
        rtype = r.get("type")
        cat = r.get("category")
        m = r.get("metrics") or {}

        # 1. Boards from pdf_output_report.txt
        if rtype == "pdf_output":
            boards = int(m.get("total_boards", 0) or 0)
            orders = int(m.get("orders", 0) or 0)
            if cat == "flipkart":
                flipkart_boards += boards
            else:
                # amazon, amazon_wa, orders_4x6
                amazon_boards += boards
                amazon_orders += orders
                has_amz_pdf_orders = True

        # 2. Flipkart processed & empty orders from Final_FLIPKART_PROCESSED_REPORT.txt
        elif rtype == "flipkart_final_processed":
            has_fk_final = True
            flipkart_orders = int(m.get("processed", 0) or 0)
            flipkart_empty = int(m.get("empty", 0) or 0)

        # 3. Amazon empty orders from amazon_EmptyOrder.txt
        elif rtype == "amazon_empty":
            amazon_empty = int(m.get("empty", 0) or 0)

    # Fallbacks if Final Flipkart or Amazon PDF reports aren't generated yet
    if not has_fk_final:
        for r in reports:
            m = r.get("metrics") or {}
            if r.get("type") == "pdf_output" and r.get("category") == "flipkart":
                flipkart_orders += int(m.get("orders", 0) or 0)
            elif r.get("type") == "flipkart_empty":
                flipkart_empty = int(m.get("empty", 0) or 0)

    if not has_amz_pdf_orders:
        for r in reports:
            if r.get("type") == "amazon_download":
                amazon_orders += int((r.get("metrics") or {}).get("all_processed", 0) or 0)

    today = date_str or infer_date_from_base_folder(base_path) or datetime.now().strftime("%Y-%m-%d")
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    return {
        "date": today,
        "amazon_boards": amazon_boards,
        "flipkart_boards": flipkart_boards,
        "total_boards": amazon_boards + flipkart_boards,
        "amazon_orders": amazon_orders,
        "flipkart_orders": flipkart_orders,
        "total_orders": amazon_orders + flipkart_orders,
        "amazon_empty": amazon_empty,
        "flipkart_empty": flipkart_empty,
        "total_empty": amazon_empty + flipkart_empty,
        "last_updated": now_str,
        "triggered_by": triggered_by,
        "base_folder": str(base_path),
    }


def export_wholesome_daily_report(
    base_folder: Path | str,
    triggered_by: str = "Manual Export",
    date_str: str | None = None,
) -> dict:
    """Compute today's wholesome summary and replace that day's entry in C:\\PIXLUVREPORTS."""
    base_path = Path(base_folder)
    entry = _compute_today_summary(base_path, triggered_by=triggered_by, date_str=date_str)

    history = _load_history()
    history[entry["date"]] = entry
    _save_history(history)
    snap_path = _write_daily_snapshot(entry)

    log.info("Wholesome report saved for %s (%s)", entry["date"], triggered_by)
    log_activity("reports", "wholesome_export", f"{entry['date']} ({triggered_by})")

    return {
        "ok": True,
        "entry": entry,
        "safe_dir": str(SAFE_REPORTS_DIR),
        "snapshot_file": str(snap_path),
        "history_csv": str(HISTORY_CSV),
    }


# ==================== ROUTES ====================

@wholesome_bp.route("/reports/wholesome/export", methods=["POST"])
def route_wholesome_export():
    data = request.get_json(silent=True) or {}
    folder = (data.get("base_folder") or "").strip() or _get_effective_base()
    if not folder or not Path(folder).is_dir():
        return jsonify({"error": "Base folder not set or not found."}), 400
    date_str = (data.get("date") or "").strip() or None
    try:
        res = export_wholesome_daily_report(folder, triggered_by="Manual Export (Reports Tab)", date_str=date_str)
        return jsonify(res)
    except Exception as exc:
        log.exception("Wholesome export failed")
        return jsonify({"error": str(exc)}), 500


@wholesome_bp.route("/reports/wholesome/query", methods=["GET"])
def route_wholesome_query():
    mode = (request.args.get("mode") or "month").strip().lower()
    day = (request.args.get("date") or "").strip()
    month = (request.args.get("month") or "").strip()
    start = (request.args.get("start") or "").strip()
    end = (request.args.get("end") or "").strip()

    history = _load_history()
    rows = []

    for date_key in sorted(history.keys(), reverse=True):
        if mode == "day" and day:
            if date_key != day:
                continue
        elif mode == "month" and month:
            if not date_key.startswith(month):
                continue
        elif mode == "range":
            if start and date_key < start:
                continue
            if end and date_key > end:
                continue
        rows.append(history[date_key])

    totals = {
        "days": len(rows),
        "amazon_boards": sum(int(r.get("amazon_boards", 0)) for r in rows),
        "flipkart_boards": sum(int(r.get("flipkart_boards", 0)) for r in rows),
        "total_boards": sum(int(r.get("total_boards", 0)) for r in rows),
        "amazon_orders": sum(int(r.get("amazon_orders", 0)) for r in rows),
        "flipkart_orders": sum(int(r.get("flipkart_orders", 0)) for r in rows),
        "total_orders": sum(int(r.get("total_orders", 0)) for r in rows),
        "amazon_empty": sum(int(r.get("amazon_empty", 0)) for r in rows),
        "flipkart_empty": sum(int(r.get("flipkart_empty", 0)) for r in rows),
        "total_empty": sum(int(r.get("total_empty", 0)) for r in rows),
    }

    return jsonify({
        "safe_dir": str(SAFE_REPORTS_DIR),
        "rows": rows,
        "totals": totals,
    })


@wholesome_bp.route("/reports/wholesome/download-csv", methods=["GET"])
def route_wholesome_download_csv():
    if not HISTORY_CSV.is_file():
        return jsonify({"error": "No wholesome report CSV found yet. Export at least one day first."}), 404
    return send_file(
        str(HISTORY_CSV),
        mimetype="text/csv",
        as_attachment=True,
        download_name="PIXLUV_Wholesome_Reports.csv",
    )