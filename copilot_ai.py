"""
PixLuv PRO Copilot AI Agent
===========================
Standalone, zero-overhead AI assistant & automation brain for PixLuv:
  1. Dual-Engine Chat & Function Calling:
     - Google Gemini API (Google AI Studio Free/Paid key from user's Gmail)
     - Built-in Zero-Cost Local Smart Engine fallback (works 100% offline/without key)
  2. Live Workspace Auditor ("Guide Me", Flipkart/Amazon counts, expected PDFs,
     un-unzipped folders, empty orders, repeated 4-digit IDs, missing shipping labels,
     missing WeTransfer triggers, today's Excel/CSV files, & photo-count excess/shortfall).
  3. Reports & Customer Tracking Queries (Wholesome boards spent by month/day,
     Amazon/Flipkart regular customers past N months, order lookup).
  4. Async Non-Blocking Process Timing & Opt-In "Track My Moves" Behavior Memory
     (`copilot_memory.db` WAL, separate queue thread so main workflows stay untouched).
  5. OpenCV Face-Safe & Habit-Aware Polaroid Auto-Framer (`/copilot/polaroid-analyze`).
"""

from __future__ import annotations

import io
import json
import logging
import math
import os
import queue
import re
import sqlite3
import threading
import time
import urllib.error
import urllib.request
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime, timedelta
from pathlib import Path
from typing import Any

from flask import Blueprint, current_app, jsonify, request

copilot_bp = Blueprint("copilot_ai", __name__, url_prefix="/copilot")
log = logging.getLogger("copilot_ai")
log.setLevel(logging.INFO)
if not log.handlers:
    _h = logging.StreamHandler()
    _h.setFormatter(logging.Formatter("%(asctime)s %(name)s %(message)s"))
    log.addHandler(_h)

ROOT_DIR = Path(__file__).parent
MEM_DB_PATH = ROOT_DIR / "copilot_memory.db"
INSTRUCTIONS_PATH = ROOT_DIR / "PIXLUV_AI_AGENT_INSTRUCTIONS.md"

_MEM_LOCK = threading.Lock()
_WRITE_Q: queue.Queue = queue.Queue()
_WRITER_STARTED = False
_WRITER_LOCK = threading.Lock()

_IGNORED_FILES = {"thumbs.db", "desktop.ini", ".ds_store"}
_IMAGE_EXTS = {".jpg", ".jpeg", ".png", ".webp", ".bmp", ".tiff", ".tif", ".heic", ".heif"}
_ORDER_4_RE = re.compile(r"-(\d{4})(?:-|_|$)")
_EXP_PHOTOS_RE = re.compile(r"(?:^|[-\s])(\d{1,3})\s*photos?\b", re.IGNORECASE)
_VARIANT_SUFFIX_RE = re.compile(r"-(3x[23]|4x[46]|5x7|magnet|poster)\s*$", re.IGNORECASE)
_UPS = {
    "4x3": 18,
    "3x2": 36,
    "3x3": 24,
    "4x6": 9,
    "4x4": 12,
    "5x7": 4,
    "magnet": 18,
    "poster": 100,
}

_DEFAULT_CONFIG = {
    "gemini_api_key": "",
    "gemini_model": "gemini-3.5-flash-lite",
    "track_moves": "1",
    "auto_assistant": "0",
    "wake_word": "0",
    "voice_reply": "0",
    "custom_instructions": "",
    "telegram_enabled": "0",
    "telegram_bot_token": "",
    "telegram_allowed_chat_ids": "",
    "telegram_notify_all": "1",
}


def _normalize_gemini_model(model: str) -> str:
    m = (model or "").strip()
    if not m or m == "gemini-2.5-flash":
        return "gemini-3.5-flash-lite"
    return m

_FACE_LOCAL = threading.local()
_FACE_LOCK = threading.Lock()
_FACE_XML_PATH: str | None = None

_WORKFLOW_ACTIONS = {
    "extract_images": "Extract Images",
    "polaroid_process": "Run Polaroid Placement / Processing",
    "polaroid_auto_place": "Polaroid Auto-Placement & Save",
    "open_gallery": "Open Photo Gallery",
    "close_gallery": "Close Photo Gallery",
    "filter_empty_orders": "Filter Empty Orders",
    "sort_variants": "Sort Variants (3x2 / Magnet / 4x6)",
    "flipkart_ticket": "Filter Empty Orders & Raise Flipkart Tickets",
    "order_search": "Order Folder & Output Search (Tab 5)",
    "order_pdf_preview": "Order PDF Preview (Tab 3)",
    "reset_base_modal": "Open Reset Base Folder Confirmation",
    "pdf_combine": "Run PDF Combine & Labels",
    "wetransfer_upload": "Run WeTransfer Upload",
    "pdf_split_variants": "Split Combined PDF by Variant",
    "pdf_split_half": "Split PDF in Equal Parts",
    "amazon_launch_browser": "Launch Amazon Seller Central Browser",
    "amazon_download_orders": "Run Amazon Order Download",
    "amazon_download_stop": "Stop Amazon Order Download",
    "flipkart_process_csv": "Process Flipkart Order CSV & Create Folders",
    "flipkart_wa_check": "Check Flipkart WhatsApp Login & Chats",
    "flipkart_whatsapp": "Run Flipkart WhatsApp Automation",
    "flipkart_wa_report": "View Flipkart WhatsApp Media Report",
    "scan_reports": "Scan All Reports (Reporting Hub)",
    "generate_final_flipkart_report": "Generate Final Flipkart Report",
    "export_wholesome": "Export Wholesome Daily Report",
    "view_wholesome_report": "View Wholesome Report",
    "ct_refresh": "Refresh Customer Tracking Insights",
    "ct_export_csv": "Export Customer Tracking CSV",
    "ct_toggle_import": "Open Customer Tracking Bulk Historical Import",
    "ct_amz_launch_browser": "Launch Customer Tracking Seller Scraper Browser",
    "ct_amz_start_scrape": "Start Customer Tracking Amazon Bulk Scrape",
    "ct_amz_stop_scrape": "Stop Customer Tracking Amazon Bulk Scrape",
    "move_wa_filled": "Move Filled WA Orders to Amazon",
    "move_4x6_pdfs": "Move 4x6 Output PDFs to Amazon Output",
    "create_shipping_labels": "Create & Place Shipping Labels",
    "open_shipping_labels": "Open Shipping Labels Tool (Tab 2)",
    "open_find_pdf_by_image": "Open Find PDF by Image Tool (Tab 4)",
    "open_tab": "Open Tab",
}


# ── Database & Non-Blocking Writer ────────────────────────────────────────
def _connect_mem() -> sqlite3.Connection:
    conn = sqlite3.connect(str(MEM_DB_PATH), timeout=15, check_same_thread=False)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA journal_mode=WAL")
    conn.execute("PRAGMA synchronous=NORMAL")
    return conn


def init_memory_db() -> None:
    """Create copilot_memory.db tables if missing and seed default config."""
    with _MEM_LOCK:
        with _connect_mem() as conn:
            conn.execute(
                """
                CREATE TABLE IF NOT EXISTS copilot_config (
                    key TEXT PRIMARY KEY,
                    value TEXT NOT NULL,
                    updated_at TEXT NOT NULL
                )
                """
            )
            conn.execute(
                """
                CREATE TABLE IF NOT EXISTS process_timings (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    module TEXT NOT NULL,
                    label TEXT NOT NULL,
                    folder TEXT NOT NULL DEFAULT '',
                    status TEXT NOT NULL DEFAULT 'done',
                    duration_sec REAL NOT NULL DEFAULT 0.0,
                    summary_json TEXT NOT NULL DEFAULT '{}',
                    run_date TEXT NOT NULL,
                    created_at TEXT NOT NULL
                )
                """
            )
            conn.execute(
                "CREATE INDEX IF NOT EXISTS idx_pt_date ON process_timings(run_date, id DESC)"
            )
            conn.execute(
                """
                CREATE TABLE IF NOT EXISTS behavior_events (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    category TEXT NOT NULL,
                    action TEXT NOT NULL,
                    folder TEXT NOT NULL DEFAULT '',
                    detail_json TEXT NOT NULL DEFAULT '{}',
                    created_at TEXT NOT NULL
                )
                """
            )
            conn.execute(
                """
                CREATE TABLE IF NOT EXISTS polaroid_habits (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    variant TEXT NOT NULL,
                    aspect_bucket TEXT NOT NULL,
                    sample_count INTEGER NOT NULL DEFAULT 0,
                    sum_zoom REAL NOT NULL DEFAULT 0.0,
                    fill_count INTEGER NOT NULL DEFAULT 0,
                    fit_count INTEGER NOT NULL DEFAULT 0,
                    sum_ox REAL NOT NULL DEFAULT 0.0,
                    sum_oy REAL NOT NULL DEFAULT 0.0,
                    rot_adjust_count INTEGER NOT NULL DEFAULT 0,
                    updated_at TEXT NOT NULL,
                    UNIQUE(variant, aspect_bucket)
                )
                """
            )
            conn.execute(
                """
                CREATE TABLE IF NOT EXISTS chat_history (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    role TEXT NOT NULL,
                    content TEXT NOT NULL,
                    engine TEXT NOT NULL DEFAULT '',
                    actions_json TEXT NOT NULL DEFAULT '[]',
                    created_at TEXT NOT NULL
                )
                """
            )
            conn.execute(
                """
                CREATE TABLE IF NOT EXISTS remote_runs (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    run_uid TEXT UNIQUE NOT NULL,
                    source TEXT NOT NULL DEFAULT 'desktop',
                    chat_id TEXT NOT NULL DEFAULT '',
                    action TEXT NOT NULL,
                    label TEXT NOT NULL,
                    target_folder TEXT NOT NULL DEFAULT '',
                    hint TEXT NOT NULL DEFAULT '',
                    status TEXT NOT NULL DEFAULT 'queued',
                    pct INTEGER NOT NULL DEFAULT 0,
                    stage TEXT NOT NULL DEFAULT 'queued',
                    detail TEXT NOT NULL DEFAULT '',
                    summary_json TEXT NOT NULL DEFAULT '{}',
                    error TEXT NOT NULL DEFAULT '',
                    started_at TEXT NOT NULL,
                    finished_at TEXT NOT NULL DEFAULT '',
                    updated_at TEXT NOT NULL
                )
                """
            )
            conn.execute(
                "CREATE INDEX IF NOT EXISTS idx_rr_started ON remote_runs(id DESC)"
            )
            conn.execute(
                """
                CREATE TABLE IF NOT EXISTS remote_logs (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    run_uid TEXT NOT NULL,
                    level TEXT NOT NULL DEFAULT 'info',
                    message TEXT NOT NULL,
                    created_at TEXT NOT NULL
                )
                """
            )
            conn.execute(
                "CREATE INDEX IF NOT EXISTS idx_rl_uid ON remote_logs(run_uid, id ASC)"
            )
            now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            for k, v in _DEFAULT_CONFIG.items():
                conn.execute(
                    "INSERT OR IGNORE INTO copilot_config(key, value, updated_at) VALUES (?, ?, ?)",
                    (k, v, now),
                )
            # Automatically migrate retired gemini-2.5-flash default -> gemini-3.5-flash-lite
            conn.execute(
                "UPDATE copilot_config SET value='gemini-3.5-flash-lite', updated_at=? "
                "WHERE key='gemini_model' AND value='gemini-2.5-flash'",
                (now,),
            )
            conn.commit()


def _ensure_writer_thread() -> None:
    global _WRITER_STARTED
    if _WRITER_STARTED:
        return
    with _WRITER_LOCK:
        if _WRITER_STARTED:
            return
        init_memory_db()

        def _worker() -> None:
            while True:
                item = _WRITE_Q.get()
                if item is None:
                    break
                kind, payload = item
                try:
                    _flush_write_item(kind, payload)
                except Exception as exc:
                    log.debug("Copilot async writer skipped %s: %s", kind, exc)

        t = threading.Thread(target=_worker, daemon=True, name="copilot-mem-writer")
        t.start()
        _WRITER_STARTED = True


def _flush_write_item(kind: str, payload: dict[str, Any]) -> None:
    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    today = now[:10]
    with _MEM_LOCK:
        with _connect_mem() as conn:
            if kind == "timing":
                conn.execute(
                    """
                    INSERT INTO process_timings(module, label, folder, status, duration_sec, summary_json, run_date, created_at)
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?)
                    """,
                    (
                        str(payload.get("module") or "workflow"),
                        str(payload.get("label") or payload.get("module") or "Task"),
                        str(payload.get("folder") or ""),
                        str(payload.get("status") or "done"),
                        float(payload.get("duration_sec") or 0.0),
                        json.dumps(payload.get("summary") or {}, ensure_ascii=False),
                        str(payload.get("run_date") or today),
                        str(payload.get("created_at") or now),
                    ),
                )
            elif kind == "move":
                row = conn.execute(
                    "SELECT value FROM copilot_config WHERE key='track_moves'"
                ).fetchone()
                if not row or row["value"] != "1":
                    return
                conn.execute(
                    """
                    INSERT INTO behavior_events(category, action, folder, detail_json, created_at)
                    VALUES (?, ?, ?, ?, ?)
                    """,
                    (
                        str(payload.get("category") or "ui"),
                        str(payload.get("action") or "event"),
                        str(payload.get("folder") or ""),
                        json.dumps(payload.get("detail") or {}, ensure_ascii=False),
                        now,
                    ),
                )
                samples = payload.get("polaroid_samples") or []
                for s in samples:
                    variant = str(s.get("variant") or "4x3").lower()
                    bucket = str(s.get("aspect_bucket") or "portrait")
                    mode = str(s.get("mode") or "fill").lower()
                    zoom = max(0.3, min(3.0, float(s.get("zoom") or 1.0)))
                    ox = max(0.0, min(1.0, float(s.get("ox") if s.get("ox") is not None else 0.5)))
                    oy = max(0.0, min(1.0, float(s.get("oy") if s.get("oy") is not None else 0.5)))
                    rot_inc = 1 if int(s.get("rotation") or 0) != 0 else 0
                    conn.execute(
                        """
                        INSERT INTO polaroid_habits(
                            variant, aspect_bucket, sample_count, sum_zoom, fill_count, fit_count,
                            sum_ox, sum_oy, rot_adjust_count, updated_at
                        ) VALUES (?, ?, 1, ?, ?, ?, ?, ?, ?, ?)
                        ON CONFLICT(variant, aspect_bucket) DO UPDATE SET
                            sample_count = sample_count + 1,
                            sum_zoom = sum_zoom + excluded.sum_zoom,
                            fill_count = fill_count + excluded.fill_count,
                            fit_count = fit_count + excluded.fit_count,
                            sum_ox = sum_ox + excluded.sum_ox,
                            sum_oy = sum_oy + excluded.sum_oy,
                            rot_adjust_count = rot_adjust_count + excluded.rot_adjust_count,
                            updated_at = excluded.updated_at
                        """,
                        (
                            variant,
                            bucket,
                            zoom,
                            1 if mode == "fill" else 0,
                            1 if mode == "fit" else 0,
                            ox,
                            oy,
                            rot_inc,
                            now,
                        ),
                    )
            conn.commit()


def record_process_timing(
    module: str,
    label: str,
    duration_sec: float,
    folder: str = "",
    status: str = "done",
    summary: dict[str, Any] | None = None,
) -> None:
    """Zero-overhead async enqueue called when any workflow module completes."""
    try:
        _ensure_writer_thread()
        _WRITE_Q.put_nowait(
            (
                "timing",
                {
                    "module": module,
                    "label": label,
                    "duration_sec": round(float(duration_sec or 0.0), 2),
                    "folder": str(folder or ""),
                    "status": status,
                    "summary": summary or {},
                },
            )
        )
    except Exception:
        pass


def record_behavior_event(
    category: str,
    action: str,
    folder: str = "",
    detail: dict[str, Any] | None = None,
    polaroid_samples: list[dict[str, Any]] | None = None,
) -> None:
    """Enqueue an opt-in user behavior / Polaroid placement learning event cleanly."""
    try:
        _ensure_writer_thread()
        _WRITE_Q.put_nowait(
            (
                "move",
                {
                    "category": category,
                    "action": action,
                    "folder": folder,
                    "detail": detail or {},
                    "polaroid_samples": polaroid_samples or [],
                },
            )
        )
    except Exception:
        pass


def get_config() -> dict[str, str]:
    init_memory_db()
    with _MEM_LOCK:
        with _connect_mem() as conn:
            rows = conn.execute("SELECT key, value FROM copilot_config").fetchall()
            out = dict(_DEFAULT_CONFIG)
            for r in rows:
                out[r["key"]] = r["value"]
            return out


def update_config(updates: dict[str, Any]) -> dict[str, str]:
    init_memory_db()
    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    with _MEM_LOCK:
        with _connect_mem() as conn:
            for k, v in updates.items():
                if k not in _DEFAULT_CONFIG:
                    continue
                val = "1" if (isinstance(v, bool) and v) else ("0" if isinstance(v, bool) else str(v or ""))
                conn.execute(
                    """
                    INSERT INTO copilot_config(key, value, updated_at) VALUES (?, ?, ?)
                    ON CONFLICT(key) DO UPDATE SET value=excluded.value, updated_at=excluded.updated_at
                    """,
                    (k, val, now),
                )
            conn.commit()
    return get_config()


def _discover_app_modules_snapshot() -> dict[str, Any]:
    """Introspect Flask URL map & templates/index.html dynamically so Copilot always knows new modules/routes."""
    tabs: list[dict[str, str]] = []
    buttons: list[dict[str, str]] = []
    routes: list[dict[str, Any]] = []

    html_path = ROOT_DIR / "templates" / "index.html"
    if html_path.is_file():
        try:
            html_txt = html_path.read_text(encoding="utf-8", errors="replace")
            for tm in re.finditer(r'<button[^>]*class="[^"]*tab-btn[^"]*"[^>]*data-tab="([^"]+)"[^>]*>(.*?)</button>', html_txt, re.S):
                tid = tm.group(1).strip()
                tlabel = re.sub(r"<[^>]+>", " ", tm.group(2))
                tlabel = re.sub(r"\s+", " ", tlabel).strip()
                if tid:
                    tabs.append({"tab_id": tid, "label": tlabel or tid})
            seen_btns: set[str] = set()
            for bm in re.finditer(r'<button\b([^>]*)>(.*?)</button>', html_txt, re.S):
                attrs, inner = bm.group(1), bm.group(2)
                id_m = re.search(r'\bid="([^"]+)"', attrs)
                if not id_m:
                    continue
                bid = id_m.group(1).strip()
                if bid.startswith("copilot") or bid in seen_btns:
                    continue
                seen_btns.add(bid)
                txt = re.sub(r"<[^>]+>", " ", inner)
                txt = re.sub(r"&#?\w+;", " ", txt)
                txt = re.sub(r"\s+", " ", txt).strip()
                title_m = re.search(r'\btitle="([^"]+)"', attrs)
                if txt or title_m:
                    buttons.append({"id": bid, "label": txt[:60], "title": (title_m.group(1) if title_m else "")[:100]})
        except OSError:
            pass

    try:
        app_obj = current_app._get_current_object()
        for rule in sorted(app_obj.url_map.iter_rules(), key=lambda r: r.rule):
            if rule.endpoint == "static":
                continue
            methods = sorted(m for m in (rule.methods or set()) if m not in ("HEAD", "OPTIONS"))
            view_fn = app_obj.view_functions.get(rule.endpoint)
            doc = (getattr(view_fn, "__doc__", "") or "").strip().splitlines()[0][:100] if getattr(view_fn, "__doc__", None) else ""
            routes.append({"rule": rule.rule, "methods": methods, "endpoint": rule.endpoint, "doc": doc})
    except RuntimeError:
        pass

    return {"tabs": tabs, "buttons": buttons[:80], "routes": routes[:140]}


def tool_discover_capabilities() -> dict[str, Any]:
    """Return full live catalog of UI tabs, buttons, Flask routes, and executable Copilot workflow actions."""
    snap = _discover_app_modules_snapshot()
    return {
        "ok": True,
        "instructions_file": str(INSTRUCTIONS_PATH),
        "tabs": snap["tabs"],
        "buttons_count": len(snap["buttons"]),
        "routes_count": len(snap["routes"]),
        "actions": [
            {"action": k, "label": v}
            for k, v in _WORKFLOW_ACTIONS.items()
        ],
        "sample_routes": snap["routes"],
    }


def _load_master_instructions() -> str:
    cfg = get_config()
    base_doc = ""
    if INSTRUCTIONS_PATH.is_file():
        try:
            base_doc = INSTRUCTIONS_PATH.read_text(encoding="utf-8", errors="replace")
        except OSError:
            base_doc = ""
    # Auto-sync compact live app tab/action/route manifest so newly added modules are visible immediately
    snap = _discover_app_modules_snapshot()
    tab_str = ", ".join(f"{t['tab_id']} ({t['label']})" for t in snap.get("tabs") or [])
    route_paths = sorted({r["rule"] for r in (snap.get("routes") or []) if not r["rule"].startswith("/copilot/")})
    live_sync = (
        "\n\n## Auto-Synced Live App Registry\n"
        f"- **Active UI Tabs**: {tab_str or 'Polaroid, PDF Combine, PDF Handler, Shipping Labels, Order Preview, Amazon Download, Flipkart Orders, Reports, Customer Track'}\n"
        f"- **Available Workflow Actions**: {', '.join(_WORKFLOW_ACTIONS.keys())}\n"
        f"- **Discovered Live Backend Endpoints ({len(route_paths)})**: {', '.join(route_paths[:75])}"
    )
    custom = (cfg.get("custom_instructions") or "").strip()
    if custom:
        return f"{base_doc}{live_sync}\n\n## User Custom Additions\n{custom}"
    return (base_doc or "You are PixLuv PRO Copilot. Always inspect live workspace tools before answering.") + live_sync


# ── Base Folders & Workspace Discovery ────────────────────────────────────
def _resolve_base_folders(explicit_base: str = "") -> list[Path]:
    from db import get_setting

    candidates: list[str] = []
    if explicit_base:
        candidates.append(explicit_base.strip())
    for key in (
        "polaroid_base_folder",
        "m1_base_folder",
        "amazon_download_base_folder",
        "flipkart_orders_base_folder",
        "reports_base_folder",
        "m3_base_folder",
        "m6_base_folder",
    ):
        val = (get_setting(key, "") or "").strip()
        if val:
            candidates.append(val)

    seen: set[str] = set()
    out: list[Path] = []
    for raw in candidates:
        p = Path(raw)
        key = str(p).lower()
        if key not in seen and p.is_dir():
            seen.add(key)
            out.append(p)
    return out


def _detect_variant(folder_name: str) -> str:
    m = _VARIANT_SUFFIX_RE.search(folder_name or "")
    return m.group(1).lower() if m else "4x3"


def _extract_oid4(folder_name: str) -> str:
    m = _ORDER_4_RE.search(folder_name or "")
    return m.group(1) if m else ""


def _extract_buyer_part(folder_name: str) -> str:
    clean = re.sub(r"^flipkart[-_\s]*", "", folder_name or "", flags=re.IGNORECASE)
    m = _ORDER_4_RE.search(clean)
    if not m:
        return clean.strip("-_ ")
    return clean[: m.start()].replace("_", " ").strip("-_ ")


def _extract_expected_photos_from_name(folder_name: str) -> int | None:
    """Detect expected count in Amazon WA names like 'Name-7515-7848805378-4 X 3 - 54 PHOTOS'."""
    matches = _EXP_PHOTOS_RE.findall(folder_name or "")
    if not matches:
        return None
    # Wait: if seller component mentions e.g. '4 X 3 - 72 PHOTOS-54 Photos', prefer the trailing explicit Photos count
    for raw in reversed(matches):
        val = int(raw)
        if 1 <= val <= 500:
            return val
    return None


def _parse_pack_from_product(product_text: str, qty_str: str = "1") -> int | None:
    low = re.sub(r"\d+\s*[xX×]\s*\d+", " ", product_text or "").lower()
    m = re.search(r"\b(18|27|36|54|72|90|108|45|9)\b", low)
    if not m:
        return None
    try:
        qty = max(1, int(re.sub(r"\D", "", str(qty_str or "1")) or "1"))
    except ValueError:
        qty = 1
    return int(m.group(1)) * qty


def _scan_order_dir_contents(order_dir: Path) -> tuple[int, int, int, int]:
    """Return (real_files, image_files, zip_files, pdf_files) inside order_dir."""
    real = imgs = zips = pdfs = 0
    try:
        for p in order_dir.rglob("*"):
            if not p.is_file() or p.name.lower() in _IGNORED_FILES:
                continue
            real += 1
            ext = p.suffix.lower()
            if ext in _IMAGE_EXTS:
                imgs += 1
            elif ext == ".zip":
                zips += 1
            elif ext == ".pdf":
                pdfs += 1
    except OSError:
        pass
    return real, imgs, zips, pdfs


def _sibling_output_for(ship_dir: Path) -> Path:
    name = ship_dir.name
    if "image" in name.lower():
        idx = name.lower().rfind("image")
        return ship_dir.parent / (name[:idx] + "output" + name[idx + 5 :])
    return ship_dir.parent / f"{name}-output"


def _find_flipkart_order_csv_candidates(roots: list[Path] | None = None) -> list[Path]:
    """Find CSV files inside Base Folders that contain Flipkart Order CSV headers."""
    from db import get_setting

    search_dirs: list[Path] = []
    seen_dirs: set[str] = set()
    for d in (roots or _resolve_base_folders()):
        for cand in (d, d / "ship-1-1-image"):
            k = str(cand).lower()
            if cand.is_dir() and k not in seen_dirs:
                seen_dirs.add(k)
                search_dirs.append(cand)
    fko_dir = (get_setting("flipkart_orders_base_folder", "") or "").strip()
    if fko_dir:
        p = Path(fko_dir)
        for cand in (p, p.parent):
            k = str(cand).lower()
            if cand.is_dir() and k not in seen_dirs:
                seen_dirs.add(k)
                search_dirs.append(cand)

    hits: list[Path] = []
    seen_files: set[str] = set()
    for sd in search_dirs:
        try:
            for f in sd.iterdir():
                if not f.is_file() or f.suffix.lower() != ".csv" or f.name.startswith("~$"):
                    continue
                fk = str(f.resolve()).lower()
                if fk in seen_files:
                    continue
                try:
                    with f.open("r", encoding="utf-8-sig", errors="replace") as fh:
                        head = ""
                        for _ in range(5):
                            ln = fh.readline()
                            if ln and ln.strip():
                                head = ln
                                break
                except OSError:
                    continue
                low_head = head.lower()
                if "order id" in low_head and "buyer name" in low_head and "quantity" in low_head:
                    seen_files.add(fk)
                    hits.append(f)
        except OSError:
            pass
    hits.sort(key=lambda p: (
        0 if p.name.lower() == "order-csv.csv" else (1 if "order" in p.name.lower() else 2),
        -p.stat().st_mtime,
    ))
    return hits


def _load_fk_report_lookup(base: Path, ship_dir: Path) -> dict[str, list[dict]]:
    from flipkart_orders import REPORT_FILENAME as FK_RPT
    from flipkart_orders import read_report_entries

    idx: dict[str, list[dict]] = {}
    for cand in (ship_dir, base):
        if (cand / FK_RPT).is_file():
            for e in read_report_entries(cand):
                d = (e.get("digits") or "").strip()
                if d:
                    idx.setdefault(d, []).append(e)
            break
    return idx


def _match_fk_entry(lookup: dict[str, list[dict]], folder_name: str) -> dict | None:
    oid4 = _extract_oid4(folder_name)
    cands = lookup.get(oid4) or []
    if not cands:
        return None
    buyer_norm = re.sub(r"[^a-z0-9]", "", _extract_buyer_part(folder_name).lower())
    if buyer_norm:
        for c in cands:
            if re.sub(r"[^a-z0-9]", "", (c.get("buyer_name") or "").lower()) == buyer_norm:
                return c
    return cands[0] if len(cands) == 1 else None


# ── Tool 1: Live Workspace Audit & "Guide Me" ─────────────────────────────
def tool_audit_base_folder(base_folder: str = "", focus: str = "all") -> dict[str, Any]:
    """Scan active base folders for live Flipkart/Amazon counts, PDFs, empties, zips, labels & alerts."""
    from db import get_setting

    roots = _resolve_base_folders(base_folder)
    if not roots:
        return {
            "ok": False,
            "error": "No valid Base Folder found in settings. Save your Base Folder in Polaroid / PDF Combine / Reports tab first.",
            "configured": {
                k: get_setting(k, "")
                for k in ("polaroid_base_folder", "m1_base_folder", "flipkart_orders_base_folder", "amazon_download_base_folder")
            },
        }

    today_str = datetime.now().strftime("%Y-%m-%d")
    report: dict[str, Any] = {
        "ok": True,
        "today": today_str,
        "base_folders": [str(r) for r in roots],
        "flipkart": {
            "total_orders": 0,
            "ready_orders": 0,
            "empty_orders": 0,
            "unzip_pending_orders": 0,
            "leftover_zip_orders": 0,
            "estimated_pdfs_total": 0,
            "pdfs_already_generated": 0,
            "pdfs_remaining_orders": 0,
            "missing_empty_report": False,
            "has_ticket_raised": False,
            "folders": [],
        },
        "amazon": {
            "ship_folders": [],
            "total_orders": 0,
            "whatsapp_unextracted_pending": 0,
            "ready_orders": 0,
            "empty_orders": 0,
            "unzip_pending_orders": 0,
            "estimated_pdfs_total": 0,
            "pdfs_already_generated": 0,
        },
        "output_folders": [],
        "duplicate_order_ids": [],
        "excess_photo_orders": [],
        "short_photo_orders": [],
        "non_multiple_of_9": [],
        "excel_csv_today": [],
        "wetransfer_today": {"runs": 0, "folders": [], "pending_outputs": []},
        "guide_steps": [],
    }

    seen_dirs: set[str] = set()
    oid4_names: dict[str, set[str]] = {}
    oid4_locs: dict[str, list[str]] = {}
    wt_today_outputs = _get_wetransfer_today_outputs(today_str)

    for root in roots:
        # Check today's Excel/CSV files inside root & 1-2 levels deep
        _collect_today_spreadsheets(root, today_str, report["excel_csv_today"])

        try:
            subdirs = sorted([d for d in root.iterdir() if d.is_dir()], key=lambda p: p.name.lower())
        except OSError:
            subdirs = []

        for d in subdirs:
            low = d.name.lower()
            d_key = str(d).lower()
            if d_key in seen_dirs:
                continue
            seen_dirs.add(d_key)

            # Classify input ship/variant directories vs output directories
            if "output" in low:
                out_info = _audit_output_dir(d, wt_today_outputs, today_str)
                report["output_folders"].append(out_info)
                if out_info["combined_pdfs"] and not out_info["wetransfer_triggered_today"]:
                    report["wetransfer_today"]["pending_outputs"].append(out_info["name"])
                continue

            if not (re.search(r"ship.*image", low) or low in ("3x2", "magnet")):
                continue

            is_fk_ship = low == "ship-1-1-image"
            is_amz_wa = low == "ship-3-3-image"
            fk_lookup = _load_fk_report_lookup(root, d) if (is_fk_ship or low == "ship-4-6-image") else {}
            sib_out = _sibling_output_for(d)
            existing_out_stems: list[str] = []
            if sib_out.is_dir():
                try:
                    existing_out_stems = [f.stem.lower() for f in sib_out.iterdir() if f.is_file() and f.suffix.lower() == ".pdf"]
                except OSError:
                    pass

            # Check unmoved <ship>/WhatsApp folder (Amazon WA awaiting Extract)
            wa_sub = d / "WhatsApp"
            if wa_sub.is_dir():
                try:
                    wa_sub_cnt = sum(1 for x in wa_sub.iterdir() if x.is_dir())
                except OSError:
                    wa_sub_cnt = 0
                if wa_sub_cnt > 0:
                    report["amazon"]["whatsapp_unextracted_pending"] += wa_sub_cnt

            try:
                order_dirs = sorted([o for o in d.iterdir() if o.is_dir() and o.name.lower() != "whatsapp"], key=lambda p: p.name.lower())
            except OSError:
                order_dirs = []

            folder_stat = {
                "name": d.name,
                "path": str(d),
                "total": 0,
                "ready": 0,
                "empty": 0,
                "unzip_pending": 0,
                "est_pdfs": 0,
            }

            for od in order_dirs:
                oname = od.name
                olow = oname.lower()
                is_fk_entry = is_fk_ship or olow.startswith("flipkart_") or bool(_match_fk_entry(fk_lookup, oname))

                real, imgs, zips, pdfs = _scan_order_dir_contents(od)
                variant = _detect_variant(oname)
                ups = _UPS.get(variant, 18)
                oid4 = _extract_oid4(oname)
                buyer = _extract_buyer_part(oname)

                if oid4:
                    norm_b = re.sub(r"[^a-z0-9]", "", buyer.lower()) or oname.lower()
                    oid4_names.setdefault(oid4, set()).add(norm_b)
                    oid4_locs.setdefault(oid4, []).append(f"{d.name}/{oname}")

                est_pdf = math.ceil(imgs / ups) if imgs > 0 else 0
                already_pdf = any(oid4 and oid4 in st and (re.sub(r"[^a-z0-9]", "", buyer.lower())[:5] in st or not buyer) for st in existing_out_stems) if oid4 else any(oname.lower() in st for st in existing_out_stems)

                # Photo count vs expected mismatch detection
                exp_count = _extract_expected_photos_from_name(oname)
                fk_entry = _match_fk_entry(fk_lookup, oname) if is_fk_entry else None
                if exp_count is None and fk_entry:
                    exp_count = _parse_pack_from_product(fk_entry.get("product", ""), fk_entry.get("quantity", "1"))

                if exp_count and imgs > 0:
                    if imgs > exp_count:
                        report["excess_photo_orders"].append({
                            "folder": f"{d.name}/{oname}",
                            "expected": exp_count,
                            "actual": imgs,
                            "excess": imgs - exp_count,
                        })
                    elif imgs < exp_count:
                        report["short_photo_orders"].append({
                            "folder": f"{d.name}/{oname}",
                            "expected": exp_count,
                            "actual": imgs,
                            "short_by": exp_count - imgs,
                        })
                elif imgs > 0 and variant in ("4x3", "magnet", "3x2", "3x3") and imgs % 9 != 0:
                    report["non_multiple_of_9"].append({
                        "folder": f"{d.name}/{oname}",
                        "actual": imgs,
                        "short_by_9": 9 - (imgs % 9),
                    })

                folder_stat["total"] += 1
                if real == 0:
                    folder_stat["empty"] += 1
                elif zips > 0 and imgs == 0:
                    folder_stat["unzip_pending"] += 1
                elif imgs > 0:
                    folder_stat["ready"] += 1
                    folder_stat["est_pdfs"] += est_pdf

                if is_fk_entry:
                    fk = report["flipkart"]
                    fk["total_orders"] += 1
                    if real == 0:
                        fk["empty_orders"] += 1
                    elif zips > 0 and imgs == 0:
                        fk["unzip_pending_orders"] += 1
                    elif imgs > 0:
                        fk["ready_orders"] += 1
                        fk["estimated_pdfs_total"] += est_pdf
                        if already_pdf:
                            fk["pdfs_already_generated"] += est_pdf
                        else:
                            fk["pdfs_remaining_orders"] += 1
                    if zips > 0 and imgs > 0:
                        fk["leftover_zip_orders"] += 1
                else:
                    amz = report["amazon"]
                    amz["total_orders"] += 1
                    if real == 0:
                        amz["empty_orders"] += 1
                    elif zips > 0 and imgs == 0:
                        amz["unzip_pending_orders"] += 1
                    elif imgs > 0:
                        amz["ready_orders"] += 1
                        amz["estimated_pdfs_total"] += est_pdf
                        if already_pdf:
                            amz["pdfs_already_generated"] += est_pdf

            if is_fk_ship:
                report["flipkart"]["folders"].append(folder_stat)
                if folder_stat["empty"] > 0 and not (d / "flipkart_EmptyOrder.txt").is_file():
                    report["flipkart"]["missing_empty_report"] = True
                if (d / "ticketRaised.txt").is_file():
                    report["flipkart"]["has_ticket_raised"] = True
            else:
                folder_stat["type"] = "Amazon WhatsApp" if is_amz_wa else "Amazon / Variant"
                report["amazon"]["ship_folders"].append(folder_stat)

    # Duplicate 4-digit IDs across orders
    for oid4, names in sorted(oid4_names.items()):
        if len(names) > 1 or len(oid4_locs.get(oid4, [])) > 1:
            locs = oid4_locs.get(oid4, [])
            if len(locs) > 1:
                report["duplicate_order_ids"].append({"oid4": oid4, "folders": locs[:8]})

    fk_csvs = _find_flipkart_order_csv_candidates(roots)
    report["flipkart"]["order_csv_files"] = [
        {"name": p.name, "path": str(p)} for p in fk_csvs[:5]
    ]

    # Summarize WeTransfer today runs
    report["wetransfer_today"]["runs"] = len(wt_today_outputs)
    report["wetransfer_today"]["folders"] = sorted(wt_today_outputs)

    # Build prioritized actionable Guide Me steps
    steps: list[str] = []
    if fk_csvs and report["flipkart"]["total_orders"] == 0:
        steps.append(
            f"Run **Flipkart Process Orders CSV** on `{fk_csvs[0].name}` to create `ship-1-1-image` order folders."
        )
    if report["amazon"]["whatsapp_unextracted_pending"] > 0 or report["flipkart"]["unzip_pending_orders"] > 0 or report["amazon"]["unzip_pending_orders"] > 0:
        steps.append(
            f"Run **Extract Images** (Polaroid Tab): {report['flipkart']['unzip_pending_orders']} Flipkart zip(s), "
            f"{report['amazon']['unzip_pending_orders']} Amazon zip(s), and {report['amazon']['whatsapp_unextracted_pending']} unmoved WhatsApp folder(s) waiting."
        )
    if report["excess_photo_orders"]:
        ex0 = report["excess_photo_orders"][0]
        steps.append(
            f"Review **{len(report['excess_photo_orders'])} excess-photo order(s)** (e.g. `{ex0['folder']}` expects {ex0['expected']} photos, has {ex0['actual']} -> +{ex0['excess']} excess) via Gallery before generating PDFs."
        )
    if report["duplicate_order_ids"]:
        steps.append(
            f"Watch out for **{len(report['duplicate_order_ids'])} repeated 4-digit Order ID(s)** ({', '.join(d['oid4'] for d in report['duplicate_order_ids'][:5])}) — ensure distinct buyer names during stamping."
        )
    if report["flipkart"]["empty_orders"] > 0 and report["flipkart"]["missing_empty_report"]:
        steps.append(
            f"{report['flipkart']['empty_orders']} empty Flipkart order(s) found — run **Filter Empty Orders** before raising Flipkart tickets."
        )
    if report["flipkart"]["pdfs_remaining_orders"] > 0:
        steps.append(
            f"Run **Polaroid Placement** on `ship-1-1-image` ({report['flipkart']['pdfs_remaining_orders']} ready Flipkart order(s) need PDFs)."
        )
    for out in report["output_folders"]:
        if out.get("missing_label_warning"):
            steps.append(
                f"Upload missing `{out['expected_label']}` into `{out['name']}/label/` before clicking **PDF Combine**."
            )
    if report["wetransfer_today"]["pending_outputs"]:
        steps.append(
            f"**WeTransfer NOT triggered today** for combined PDFs in: {', '.join(report['wetransfer_today']['pending_outputs'])}."
        )
    if not steps:
        steps.append("Workspace looks clean! Ready for new CSV/Amazon downloads or Export Today in Reports.")
    report["guide_steps"] = steps
    return report


def _audit_output_dir(out_dir: Path, wt_today_outputs: set[str], today_str: str) -> dict[str, Any]:
    label_dir = out_dir / "label"
    try:
        root_pdfs = sum(1 for f in out_dir.iterdir() if f.is_file() and f.suffix.lower() == ".pdf" and "combined" not in f.stem.lower())
    except OSError:
        root_pdfs = 0

    has_opt = (label_dir / "optimized_shipping_labels.pdf").is_file()
    has_fk = (label_dir / "flipkart_shipping_labels.pdf").is_file()
    has_num_amz = (label_dir / "numbered_shipping_labels.pdf").is_file()
    has_num_fk = (label_dir / "numbered_flipkart_labels.pdf").is_file()
    try:
        combined = [f.name for f in label_dir.iterdir() if f.is_file() and re.match(r"^\d+-combined-", f.name, re.I)] if label_dir.is_dir() else []
    except OSError:
        combined = []

    is_fk = "1-1" in out_dir.name.lower()
    expected_label = "flipkart_shipping_labels.pdf" if is_fk else "optimized_shipping_labels.pdf"
    missing_label = False
    if root_pdfs > 0:
        if is_fk and not has_fk and not has_opt:
            missing_label = True
        elif not is_fk and not has_opt and not has_fk:
            missing_label = True

    wt_report = label_dir / "wetransfer_report.txt"
    wt_today = out_dir.name.lower() in wt_today_outputs or str(label_dir).lower() in wt_today_outputs
    if not wt_today and wt_report.is_file():
        try:
            txt = wt_report.read_text(encoding="utf-8", errors="replace")
            if today_str in txt:
                wt_today = True
        except OSError:
            pass

    return {
        "name": out_dir.name,
        "path": str(out_dir),
        "root_pdfs": root_pdfs,
        "has_optimized_label": has_opt,
        "has_flipkart_label": has_fk,
        "has_numbered_amz": has_num_amz,
        "has_numbered_fk": has_num_fk,
        "combined_pdfs": combined,
        "expected_label": expected_label,
        "missing_label_warning": missing_label,
        "wetransfer_triggered_today": wt_today,
    }


def _collect_today_spreadsheets(root: Path, today_str: str, out: list[dict[str, str]]) -> None:
    seen = {item["path"].lower() for item in out}
    try:
        for p in root.rglob("*"):
            if not p.is_file() or p.name.startswith("~$"):
                continue
            # limit depth cleanly
            if len(p.relative_to(root).parts) > 4:
                continue
            if p.suffix.lower() not in (".xlsx", ".xls", ".csv"):
                continue
            try:
                m_day = datetime.fromtimestamp(p.stat().st_mtime).strftime("%Y-%m-%d")
            except OSError:
                continue
            if m_day == today_str and str(p).lower() not in seen:
                seen.add(str(p).lower())
                out.append({"name": p.name, "rel": p.relative_to(root).as_posix(), "path": str(p)})
    except OSError:
        pass


def _get_wetransfer_today_outputs(today_str: str) -> set[str]:
    from db import _connect

    hits: set[str] = set()
    try:
        with _connect() as conn:
            rows = conn.execute(
                "SELECT detail FROM activity_log WHERE tool='wetransfer' AND action='upload' "
                "AND datetime(created_at, 'localtime') LIKE ?",
                (f"{today_str}%",),
            ).fetchall()
            for r in rows:
                try:
                    d = json.loads(r["detail"] or "{}")
                    ld = str(d.get("label_dir") or "").lower()
                    if ld:
                        hits.add(ld)
                        hits.add(Path(ld).parent.name.lower())
                except Exception:
                    pass
    except Exception:
        pass
    return hits


# ── Tool 2: Wholesome Reports & C:\PIXLUVREPORTS ──────────────────────────
def tool_query_wholesome_reports(
    mode: str = "month",
    month: str = "",
    date: str = "",
    start_date: str = "",
    end_date: str = "",
) -> dict[str, Any]:
    """Query C:\\PIXLUVREPORTS wholesome_daily_history.json for boards/orders/empty per day/month/range."""
    from wholesome_report import _load_history

    history = _load_history()
    if mode == "month" and not month:
        month = datetime.now().strftime("%Y-%m")
    rows = []
    for dk in sorted(history.keys(), reverse=True):
        if mode == "day" and date and dk != date:
            continue
        elif mode == "month" and month and not dk.startswith(month):
            continue
        elif mode == "range":
            if start_date and dk < start_date:
                continue
            if end_date and dk > end_date:
                continue
        rows.append(history[dk])

    totals = {
        "days": len(rows),
        "amazon_boards": sum(int(r.get("amazon_boards", 0) or 0) for r in rows),
        "flipkart_boards": sum(int(r.get("flipkart_boards", 0) or 0) for r in rows),
        "total_boards": sum(int(r.get("total_boards", 0) or 0) for r in rows),
        "amazon_orders": sum(int(r.get("amazon_orders", 0) or 0) for r in rows),
        "flipkart_orders": sum(int(r.get("flipkart_orders", 0) or 0) for r in rows),
        "total_orders": sum(int(r.get("total_orders", 0) or 0) for r in rows),
        "amazon_empty": sum(int(r.get("amazon_empty", 0) or 0) for r in rows),
        "flipkart_empty": sum(int(r.get("flipkart_empty", 0) or 0) for r in rows),
        "total_empty": sum(int(r.get("total_empty", 0) or 0) for r in rows),
    }
    return {"ok": True, "mode": mode, "month": month, "totals": totals, "rows": rows[:31]}


# ── Tool 3: Customer Tracking & Regular Buyers ────────────────────────────
def tool_query_customer_tracking(
    platform: str = "all",
    months_back: int = 0,
    regular_only: bool = False,
    search: str = "",
    limit: int = 25,
    date_field: str = "ship_date",
) -> dict[str, Any]:
    """Query C:\\PIXLUVREPORTS\\CUSTOMER TRACK SQLite database including regular customer clusters and courier SLAs."""
    import customer_tracking as ct

    args: dict[str, Any] = {
        "platform": platform or "all",
        "date_field": date_field or "ship_date",
        "q": search or "",
        "per_page": min(100, max(5, int(limit or 25))),
        "page": 1,
    }
    if months_back and int(months_back) > 0:
        end_dt = datetime.now()
        start_dt = end_dt - timedelta(days=int(months_back) * 30)
        args["date_mode"] = "range"
        args["start_date"] = start_dt.strftime("%Y-%m-%d")
        args["end_date"] = end_dt.strftime("%Y-%m-%d")
    else:
        args["date_mode"] = "all"

    if regular_only:
        res = ct.query_regular_customers(args)
        return {
            "ok": True,
            "regular_only": True,
            "platform": args["platform"],
            "months_back": months_back,
            "total_regular_customers": res.get("total", 0),
            "regulars": res.get("regulars", [])[:15],
        }
    res = ct.query_customers(args)
    return {
        "ok": True,
        "regular_only": False,
        "platform": args["platform"],
        "date_field": args["date_field"],
        "months_back": months_back,
        "kpis": res.get("kpis", {}),
        "rows": res.get("rows", [])[:15],
        "delivery_insights": ct.query_delivery_insights(args),
    }


def tool_get_delivery_insights(platform: str = "all", months_back: int = 0, state: str = "") -> dict[str, Any]:
    """Compute purchase->ship lead time, courier transit days, common delivery time, and slowest states."""
    import customer_tracking as ct

    args: dict[str, Any] = {"platform": platform or "all", "state": state or ""}
    if months_back and int(months_back) > 0:
        end_dt = datetime.now()
        start_dt = end_dt - timedelta(days=int(months_back) * 30)
        args["date_mode"] = "range"
        args["start_date"] = start_dt.strftime("%Y-%m-%d")
        args["end_date"] = end_dt.strftime("%Y-%m-%d")
    else:
        args["date_mode"] = "all"
    return {"ok": True, "platform": args["platform"], "months_back": months_back, **ct.query_delivery_insights(args)}


# ── Tool 4: Process Timings & Activity Log ────────────────────────────────
def _sync_basa_timings_into_memory(target_date: str) -> None:
    """One-shot backfill of timings recorded in basa.db activity_log (e.g. wetransfer) if missing."""
    from db import _connect

    try:
        with _connect() as bconn:
            brows = bconn.execute(
                "SELECT tool, action, detail, datetime(created_at, 'localtime') AS local_ts "
                "FROM activity_log WHERE datetime(created_at, 'localtime') LIKE ? ORDER BY id ASC LIMIT 120",
                (f"{target_date}%",),
            ).fetchall()
    except Exception:
        return

    with _MEM_LOCK:
        with _connect_mem() as mconn:
            existing = {
                (r["module"], r["created_at"])
                for r in mconn.execute(
                    "SELECT module, created_at FROM process_timings WHERE run_date=?",
                    (target_date,),
                ).fetchall()
            }
            for r in brows:
                det_raw = r["detail"] or ""
                dur = None
                folder = ""
                parsed: dict[str, Any] = {}
                try:
                    j = json.loads(det_raw)
                    if isinstance(j, dict):
                        parsed = j
                        if "elapsed" in j:
                            dur = float(j["elapsed"])
                        folder = str(j.get("ship_folder") or j.get("folder") or j.get("label_dir") or j.get("base") or "")
                except Exception:
                    pass
                if dur is None:
                    m_el = re.search(r"elapsed[^\d]{0,8}(\d+(?:\.\d+)?)\s*s", det_raw, re.I)
                    if m_el:
                        dur = float(m_el.group(1))
                local_ts = r["local_ts"] or target_date
                if dur is not None and (r["tool"], local_ts) not in existing:
                    short_f = Path(folder).name if folder else ""
                    tool_nm, act_nm = r["tool"], r["action"]
                    if tool_nm == "amazon_download":
                        label = f"Amazon Download ({parsed.get('ship_day') or short_f or 'Orders'})"
                    elif tool_nm == "polaroid" and act_nm == "extract_images":
                        label = f"Extract Images ({short_f or 'Ship'})"
                    elif tool_nm == "polaroid":
                        label = f"Polaroid Process ({short_f or 'Orders'})"
                    elif tool_nm == "flipkart_whatsapp":
                        mode_s = str(parsed.get("mode") or "flipkart").title()
                        label = f"{mode_s} WhatsApp Download"
                    elif tool_nm == "module1":
                        label = f"PDF Combine & Labels ({short_f or 'Output'})"
                    elif tool_nm == "wetransfer":
                        label = f"WeTransfer Upload ({short_f or 'Combined'})"
                    else:
                        label = f"{tool_nm} ({act_nm})"
                    mconn.execute(
                        """
                        INSERT INTO process_timings(module, label, folder, status, duration_sec, summary_json, run_date, created_at)
                        VALUES (?, ?, ?, 'done', ?, ?, ?, ?)
                        """,
                        (
                            tool_nm,
                            label,
                            folder,
                            dur,
                            json.dumps(parsed or {"raw_detail": det_raw[:250]}, ensure_ascii=False),
                            target_date,
                            local_ts,
                        ),
                    )
            mconn.commit()


def tool_get_process_timings(date: str = "") -> dict[str, Any]:
    """Return workflow processing durations + today's spreadsheet count for a given date."""
    init_memory_db()
    target = (date or datetime.now().strftime("%Y-%m-%d")).strip()
    _sync_basa_timings_into_memory(target)
    with _MEM_LOCK:
        with _connect_mem() as conn:
            rows = [
                dict(r)
                for r in conn.execute(
                    "SELECT module, label, folder, status, duration_sec, summary_json, created_at "
                    "FROM process_timings WHERE run_date=? ORDER BY id ASC",
                    (target,),
                ).fetchall()
            ]
    spreadsheets: list[dict[str, str]] = []
    for root in _resolve_base_folders():
        _collect_today_spreadsheets(root, target, spreadsheets)
    return {
        "ok": True,
        "date": target,
        "count": len(rows),
        "timings": rows,
        "excel_csv_files": spreadsheets,
    }


# ── Tool 5: Order Search & Learned Habits ─────────────────────────────────
def tool_search_order(query: str) -> dict[str, Any]:
    """Search for an order ID or buyer name across base folders & Customer Tracking DB."""
    import customer_tracking as ct

    q = (query or "").strip()
    folder_hits: list[dict[str, Any]] = []
    for root in _resolve_base_folders():
        try:
            for d in root.iterdir():
                if not d.is_dir():
                    continue
                if re.search(r"ship.*image", d.name, re.I) or d.name.lower() in ("3x2", "magnet"):
                    for od in d.iterdir():
                        if od.is_dir() and q.lower() in od.name.lower():
                            real, imgs, zips, pdfs = _scan_order_dir_contents(od)
                            folder_hits.append({
                                "folder": f"{d.name}/{od.name}",
                                "images": imgs,
                                "zips": zips,
                                "empty": real == 0,
                                "variant": _detect_variant(od.name),
                            })
        except OSError:
            pass
    ct_hits = ct.query_customers({"q": q, "per_page": 10, "page": 1}).get("rows", [])
    return {"ok": True, "query": q, "folder_hits": folder_hits[:20], "customer_db_hits": ct_hits[:10]}


def tool_get_learned_habits() -> dict[str, Any]:
    """Return learned Polaroid framing preferences and recent Track My Moves actions."""
    init_memory_db()
    with _MEM_LOCK:
        with _connect_mem() as conn:
            habits = [dict(r) for r in conn.execute("SELECT * FROM polaroid_habits ORDER BY sample_count DESC").fetchall()]
            recent_ev = [
                dict(r)
                for r in conn.execute("SELECT category, action, folder, created_at FROM behavior_events ORDER BY id DESC LIMIT 15").fetchall()
            ]
    summarized = []
    for h in habits:
        n = max(1, int(h["sample_count"]))
        summarized.append({
            "variant": h["variant"],
            "aspect_bucket": h["aspect_bucket"],
            "samples": n,
            "avg_zoom": round(h["sum_zoom"] / n, 2),
            "preferred_mode": "fit" if h["fit_count"] > h["fill_count"] else "fill",
            "avg_ox": round(h["sum_ox"] / n, 2),
            "avg_oy": round(h["sum_oy"] / n, 2),
            "rotations": h["rot_adjust_count"],
        })
    return {"ok": True, "polaroid_habits": summarized, "recent_events": recent_ev}


# ── Tool 6: Safe Workflow Trigger Planning ────────────────────────────────
def _resolve_target_folder_for_action(action: str, target_hint: str = "") -> str:
    roots = _resolve_base_folders()
    if not roots:
        return ""
    hint = (target_hint or "").lower()
    candidates: list[Path] = []
    for r in roots:
        try:
            for d in r.iterdir():
                if d.is_dir():
                    candidates.append(d)
        except OSError:
            pass

    if action in ("extract_images", "filter_empty_orders", "sort_variants", "polaroid_process", "open_gallery", "flipkart_ticket", "amazon_download_orders", "flipkart_whatsapp", "flipkart_wa_check"):
        def _has_nonempty_orders(dpath: Path) -> bool:
            try:
                for sub in dpath.iterdir():
                    if sub.is_dir() and sub.name.lower() != "whatsapp":
                        for f in sub.iterdir():
                            if f.is_file() and f.name.lower() not in _IGNORED_FILES:
                                return True
            except OSError:
                pass
            return False

        ship_dirs = [c for c in candidates if re.search(r"ship.*image", c.name, re.I) or c.name.lower() in ("3x2", "magnet")]
        # 1. Exact folder name match (e.g. ship-4-6-image, ship-19-12-image)
        for c in ship_dirs:
            if c.name.lower() in hint:
                return str(c)
        # 2. Dimension & pattern shorthands (4x6 -> ship-4-6-image, 3x3 -> ship-3-3-image, 1x1 -> ship-1-1-image, 3x2, magnet, DD-MM)
        if re.search(r"(?:^|\W)4\s*[x×*-]\s*6(?:\W|$)", hint):
            for c in ship_dirs:
                if "4-6" in c.name.lower() or "4x6" in c.name.lower():
                    return str(c)
        if re.search(r"(?:^|\W)3\s*[x×*-]\s*3(?:\W|$)", hint):
            for c in ship_dirs:
                if "3-3" in c.name.lower() or "3x3" in c.name.lower():
                    return str(c)
        if re.search(r"(?:^|\W)1\s*[x×*-]\s*1(?:\W|$)", hint):
            for c in ship_dirs:
                if "1-1" in c.name.lower():
                    return str(c)
        if re.search(r"(?:^|\W)3\s*[x×*-]\s*2(?:\W|$)", hint):
            for c in ship_dirs:
                if c.name.lower() in ("3x2", "ship-3-2-image") or "3-2" in c.name.lower():
                    return str(c)
        if "magnet" in hint:
            for c in ship_dirs:
                if c.name.lower() == "magnet" or "magnet" in c.name.lower():
                    return str(c)
        m_ddmm = re.search(r"\b(\d{1,2}[-/]\d{1,2})\b", hint)
        if m_ddmm:
            tok_dt = m_ddmm.group(1).replace("/", "-")
            for c in ship_dirs:
                if tok_dt in c.name.lower():
                    return str(c)
        if action in ("flipkart_whatsapp", "flipkart_wa_check"):
            is_amz_wa = (
                "amazon" in hint
                or "3-3" in hint
                or bool(re.search(r"\b3\s*[x×*-]\s*3\b", hint))
            )
            want_name = "ship-3-3-image" if is_amz_wa else "ship-1-1-image"
            for c in ship_dirs:
                if c.name.lower() == want_name:
                    return str(c)
            return str(roots[0] / want_name) if roots else ""
        if "amazon" in hint and ("wa" in hint or "whatsapp" in hint):
            for c in ship_dirs:
                if c.name.lower() == "ship-3-3-image":
                    return str(c)
        if "amazon" in hint or action in ("sort_variants", "amazon_download_orders"):
            amz = [c for c in ship_dirs if c.name.lower() not in ("ship-1-1-image", "ship-2-2-image", "ship-4-6-image", "3x2", "magnet") and "3-3" not in c.name]
            non_empty_amz = [c for c in amz if _has_nonempty_orders(c)]
            if non_empty_amz:
                return str(sorted(non_empty_amz, key=lambda p: p.stat().st_mtime, reverse=True)[0])
            if action == "amazon_download_orders" and amz:
                return str(sorted(amz, key=lambda p: p.stat().st_mtime, reverse=True)[0])
            if action != "sort_variants":
                for c in ship_dirs:
                    if c.name.lower() == "ship-3-3-image" and _has_nonempty_orders(c):
                        return str(c)
            if amz:
                return str(sorted(amz, key=lambda p: p.stat().st_mtime, reverse=True)[0])
            for c in ship_dirs:
                if c.name.lower() == "ship-3-3-image":
                    return str(c)
        if "whatsapp" in hint or "flipkart" in hint or "1-1" in hint or action in ("open_gallery", "flipkart_ticket", "filter_empty_orders"):
            for c in ship_dirs:
                if c.name.lower() == "ship-1-1-image":
                    return str(c)
        for c in ship_dirs:
            if c.name.lower() == "ship-1-1-image":
                return str(c)
        return str(ship_dirs[0]) if ship_dirs else ""

    if action in ("pdf_combine", "wetransfer_upload"):
        out_dirs = [c for c in candidates if re.search(r"ship.*output", c.name, re.I)]
        for c in out_dirs:
            if c.name.lower() in hint:
                return str(c)
        if re.search(r"(?:^|\W)4\s*[x×*-]\s*6(?:\W|$)", hint):
            for c in out_dirs:
                if "4-6" in c.name.lower() or "4x6" in c.name.lower():
                    return str(c)
        if re.search(r"(?:^|\W)3\s*[x×*-]\s*3(?:\W|$)", hint):
            for c in out_dirs:
                if "3-3" in c.name.lower():
                    return str(c)
        if "flipkart" in hint or re.search(r"(?:^|\W)1\s*[x×*-]\s*1(?:\W|$)", hint):
            for c in out_dirs:
                if "1-1" in c.name.lower():
                    return str(c)
        m_ddmm_o = re.search(r"\b(\d{1,2}[-/]\d{1,2})\b", hint)
        if m_ddmm_o:
            tok_o = m_ddmm_o.group(1).replace("/", "-")
            for c in out_dirs:
                if tok_o in c.name.lower():
                    return str(c)
        if "amazon" in hint:
            amz_out = [c for c in out_dirs if "1-1" not in c.name.lower()]
            if amz_out:
                return str(sorted(amz_out, key=lambda p: p.stat().st_mtime, reverse=True)[0])
        if action == "wetransfer_upload":
            for c in out_dirs:
                lbl = c / "label"
                if lbl.is_dir() and any(re.match(r"^\d+-combined-", f.name, re.I) for f in lbl.iterdir() if f.is_file()):
                    return str(c)
        return str(out_dirs[0]) if out_dirs else ""

    if action in ("order_pdf_preview", "order_search"):
        # Extract 4-digit code directly, or map full Amazon/Flipkart order IDs to 4-digit code
        m_full_amz = re.search(r"\b\d{3}-\d{7}-(\d{7})\b", target_hint or "")
        if m_full_amz:
            return m_full_amz.group(1)[-4:]
        m_full_fk = re.search(r"\bOD\d{4}(\d{4})\d+\b", target_hint or "", re.I)
        if m_full_fk:
            return m_full_fk.group(1)
        m4 = re.search(r"(?<!\d)(\d{4})(?!\d)", target_hint or "")
        return m4.group(1) if m4 else ""

    if action in ("pdf_split_variants", "pdf_split_half"):
        m_pdf = re.search(r'([A-Za-z]:\\[^\n"<>|]+\.pdf)', target_hint or "", re.I)
        if m_pdf:
            return m_pdf.group(1)
        out_dirs = [c for c in candidates if re.search(r"ship.*output", c.name, re.I)]
        for c in out_dirs:
            if c.name.lower() in hint or ("amazon" in hint and "1-1" not in c.name.lower()) or ("flipkart" in hint and "1-1" in c.name.lower()):
                lbl = c / "label"
                if lbl.is_dir():
                    cands = sorted(lbl.glob("*combined*.pdf"), key=lambda p: p.stat().st_mtime, reverse=True)
                    if cands:
                        return str(cands[0])
        for c in out_dirs:
            lbl = c / "label"
            if lbl.is_dir():
                cands = sorted(lbl.glob("*combined*.pdf"), key=lambda p: p.stat().st_mtime, reverse=True)
                if cands:
                    return str(cands[0])
        return ""

    if action == "flipkart_process_csv":
        m_csv = re.search(r'([A-Za-z]:\\[^\n"<>|]+\.csv)', target_hint or "", re.I)
        if m_csv and Path(m_csv.group(1)).is_file():
            return m_csv.group(1)
        csvs = _find_flipkart_order_csv_candidates(roots)
        return str(csvs[0]) if csvs else ""

    if action == "open_tab":
        tab_aliases = {
            "polaroid": "tab-m5", "gallery": "tab-m5", "extract": "tab-m5",
            "pdf combin": "tab-m1", "combination": "tab-m1", "combine": "tab-m1", "wetransfer": "tab-m1",
            "split": "tab-pdfhandler", "merge": "tab-pdfhandler", "handler": "tab-pdfhandler", "pdf handler": "tab-pdfhandler",
            "shipping label": "tab-m2", "label": "tab-m2",
            "preview": "tab-m3", "find pdf": "tab-m4", "image search": "tab-m4",
            "amazon": "tab-amz",
            "flipkart order": "tab-fk-orders", "whatsapp": "tab-fk-orders",
            "report": "tab-reports", "wholesome": "tab-reports",
            "customer": "tab-ct", "tracking": "tab-ct", "scraper": "tab-ct",
        }
        for kw, tid in tab_aliases.items():
            if kw in hint:
                return tid
        return "tab-m5"
    if action == "open_shipping_labels":
        return "tab-m2"
    if action == "open_find_pdf_by_image":
        return "tab-m4"
    if action == "move_wa_filled":
        ship_dirs = [c for c in candidates if re.search(r"ship.*image", c.name, re.I)]
        m_ddmm_w = re.search(r"\b(\d{1,2}[-/]\d{1,2})\b", hint)
        if m_ddmm_w:
            tok_w = m_ddmm_w.group(1).replace("/", "-")
            if tok_w != "3-3":
                for c in ship_dirs:
                    if tok_w in c.name.lower():
                        return str(c)
        amz_dest = [
            c for c in ship_dirs
            if c.name.lower() not in ("ship-1-1-image", "ship-2-2-image", "ship-3-3-image", "ship-4-6-image")
        ]
        if amz_dest:
            return str(sorted(amz_dest, key=lambda p: p.stat().st_mtime, reverse=True)[0])
        return ""

    if action == "move_4x6_pdfs":
        out_dirs = [c for c in candidates if re.search(r"ship.*output", c.name, re.I)]
        m_ddmm_4 = re.search(r"\b(\d{1,2}[-/]\d{1,2})\b", hint)
        if m_ddmm_4:
            tok_4 = m_ddmm_4.group(1).replace("/", "-")
            if tok_4 != "4-6":
                for c in out_dirs:
                    if tok_4 in c.name.lower():
                        return str(c)
        if "flipkart" in hint:
            for c in out_dirs:
                if "1-1" in c.name.lower():
                    return str(c)
        amz_outs = [
            c for c in out_dirs
            if c.name.lower() not in ("ship-1-1-output", "ship-2-2-output", "ship-3-3-output", "ship-4-6-output")
        ]
        if amz_outs:
            return str(sorted(amz_outs, key=lambda p: p.stat().st_mtime, reverse=True)[0])
        return ""

    if action == "close_gallery":
        return ""
    return str(roots[0])


# ── Base Folder Safe Explorer & Organizer Tools ───────────────────────────
def _safe_within_base(base: Path, rel_or_abs: str) -> Path | None:
    try:
        base_res = base.resolve()
        cand = Path(rel_or_abs) if os.path.isabs(rel_or_abs) else (base_res / rel_or_abs)
        cand_res = cand.resolve()
        if cand_res == base_res or cand_res.is_relative_to(base_res):
            return cand_res
    except Exception:
        pass
    return None


def tool_inspect_base_folder(subfolder: str = "") -> dict[str, Any]:
    """List every folder & root file inside active Base Folder with empty vs filled counts."""
    roots = _resolve_base_folders()
    if not roots:
        return {"ok": False, "error": "No valid Base Folder configured."}
    base = roots[0]
    target = _safe_within_base(base, subfolder) if subfolder else base
    if target is None or not target.is_dir():
        return {"ok": False, "error": f"Folder not found inside base: {subfolder}"}

    folders: list[dict[str, Any]] = []
    root_files: list[dict[str, Any]] = []
    try:
        for p in sorted(target.iterdir(), key=lambda x: x.name.lower()):
            if p.is_dir():
                sub_orders = 0
                nonempty_orders = 0
                empty_orders = 0
                root_pdfs = 0
                for sub in p.iterdir():
                    if sub.is_dir() and sub.name.lower() not in ("label", "whatsapp"):
                        sub_orders += 1
                        has_real = False
                        try:
                            for f in sub.rglob("*"):
                                if f.is_file() and f.name.lower() not in _IGNORED_FILES:
                                    has_real = True
                                    break
                        except OSError:
                            pass
                        if has_real:
                            nonempty_orders += 1
                        else:
                            empty_orders += 1
                    elif sub.is_file() and sub.suffix.lower() == ".pdf" and "combined" not in sub.stem.lower():
                        root_pdfs += 1
                folders.append({
                    "name": p.name,
                    "path": str(p),
                    "total_subfolders": sub_orders,
                    "with_files": nonempty_orders,
                    "empty_subfolders": empty_orders,
                    "root_pdfs": root_pdfs,
                })
            elif p.is_file():
                root_files.append({"name": p.name, "size_kb": round(p.stat().st_size / 1024, 1)})
    except OSError as exc:
        return {"ok": False, "error": str(exc)}

    return {
        "ok": True,
        "base_folder": str(base),
        "inspected": str(target),
        "folders": folders,
        "root_files": root_files,
    }


def tool_move_filled_wa_orders(src_folder: str = "", dest_folder: str = "", hint: str = "") -> dict[str, Any]:
    """Move ONLY non-empty (file/image containing) order folders from ship-3-3-image to Amazon ship folder, keeping empties."""
    import shutil

    roots = _resolve_base_folders()
    if not roots:
        return {"ok": False, "error": "No valid Base Folder configured."}
    base = roots[0]

    src = _safe_within_base(base, src_folder) if src_folder else _safe_within_base(base, "ship-3-3-image")
    if src is None or not src.is_dir():
        return {"ok": False, "error": "Source folder ship-3-3-image not found in Base Folder."}

    resolved_dest = dest_folder or _resolve_target_folder_for_action("move_wa_filled", hint)
    if not resolved_dest:
        return {"ok": False, "error": "Target Amazon ship-*-image folder not found in Base Folder."}
    dest = _safe_within_base(base, resolved_dest)
    if dest is None or not dest.is_dir() or dest == src:
        return {"ok": False, "error": f"Invalid destination folder: {resolved_dest}"}

    moved: list[str] = []
    empty_kept: list[str] = []
    skipped_collisions: list[str] = []

    for sub in sorted(src.iterdir(), key=lambda p: p.name.lower()):
        if not sub.is_dir() or sub.name.lower() == "whatsapp":
            continue
        has_real = False
        try:
            for f in sub.rglob("*"):
                if f.is_file() and f.name.lower() not in _IGNORED_FILES:
                    has_real = True
                    break
        except OSError:
            continue
        if not has_real:
            empty_kept.append(sub.name)
            continue
        target_path = dest / sub.name
        if target_path.exists():
            skipped_collisions.append(sub.name)
            continue
        shutil.move(str(sub), str(target_path))
        moved.append(sub.name)

    record_behavior_event(
        "file_ops",
        "move_wa_filled",
        str(dest),
        {"src": src.name, "dest": dest.name, "moved": len(moved), "empty_kept": len(empty_kept)},
    )
    return {
        "ok": True,
        "src": src.name,
        "dest": dest.name,
        "dest_path": str(dest),
        "moved_count": len(moved),
        "moved_names": moved[:20],
        "empty_kept_count": len(empty_kept),
        "skipped_collisions": skipped_collisions[:10],
    }


def tool_move_4x6_pdfs(src_folder: str = "", dest_folder: str = "", hint: str = "", include_all: bool = False) -> dict[str, Any]:
    """Cut/move per-order PDFs from ship-4-6-output into target Amazon output folder before PDF Combine."""
    import shutil

    roots = _resolve_base_folders()
    if not roots:
        return {"ok": False, "error": "No valid Base Folder configured."}
    base = roots[0]

    src = _safe_within_base(base, src_folder) if src_folder else _safe_within_base(base, "ship-4-6-output")
    if src is None or not src.is_dir():
        return {"ok": False, "error": "Source folder ship-4-6-output not found in Base Folder."}

    resolved_dest = dest_folder or _resolve_target_folder_for_action("move_4x6_pdfs", hint)
    if not resolved_dest:
        return {"ok": False, "error": "Target Amazon ship-*-output folder not found in Base Folder."}
    dest = _safe_within_base(base, resolved_dest)
    if dest is None or not dest.is_dir() or dest == src:
        return {"ok": False, "error": f"Invalid destination output folder: {resolved_dest}"}

    moved: list[str] = []
    skipped_flipkart: list[str] = []
    skipped_collisions: list[str] = []

    to_fk = "1-1" in dest.name.lower() or "flipkart" in (hint or "").lower()
    for f in sorted(src.iterdir(), key=lambda p: p.name.lower()):
        if not f.is_file() or f.suffix.lower() != ".pdf":
            continue
        low_stem = f.stem.lower()
        if "combined" in low_stem or low_stem.startswith("labels-"):
            continue
        if not include_all and not to_fk and low_stem.startswith("flipkart"):
            skipped_flipkart.append(f.name)
            continue
        target_file = dest / f.name
        if target_file.exists():
            skipped_collisions.append(f.name)
            continue
        shutil.move(str(f), str(target_file))
        moved.append(f.name)

    record_behavior_event(
        "file_ops",
        "move_4x6_pdfs",
        str(dest),
        {"src": src.name, "dest": dest.name, "moved": len(moved)},
    )
    return {
        "ok": True,
        "src": src.name,
        "dest": dest.name,
        "dest_path": str(dest),
        "moved_count": len(moved),
        "moved_files": moved[:25],
        "skipped_flipkart": skipped_flipkart[:10],
        "skipped_collisions": skipped_collisions[:10],
    }


def tool_move_base_items(items: list[str], dest_folder: str) -> dict[str, Any]:
    """Safely move specified files or folders within Base Folder without overwriting existing paths."""
    import shutil

    roots = _resolve_base_folders()
    if not roots:
        return {"ok": False, "error": "No valid Base Folder configured."}
    base = roots[0]
    dest = _safe_within_base(base, dest_folder)
    if dest is None or not dest.is_dir():
        return {"ok": False, "error": f"Destination folder not found inside base: {dest_folder}"}

    moved: list[str] = []
    errors: list[str] = []
    for raw in items or []:
        src = _safe_within_base(base, raw)
        if src is None or not src.exists() or src == base or src == dest:
            errors.append(f"Invalid source: {raw}")
            continue
        target = dest / src.name
        if target.exists():
            errors.append(f"Already exists in destination: {src.name}")
            continue
        shutil.move(str(src), str(target))
        moved.append(src.name)

    if errors and not moved:
        return {"ok": False, "error": "; ".join(errors), "dest": dest.name, "moved": moved, "errors": errors}
    return {"ok": True, "dest": dest.name, "moved": moved, "errors": errors}


def _find_base_label_pdfs(base: Path) -> tuple[list[Path], list[Path]]:
    """Classify original label PDFs placed in the Base Folder root into (amazon_pdfs, flipkart_pdfs).
    Amazon labels start with digits (e.g. 160882182130020806.pdf);
    Flipkart labels start with 'invoice' (e.g. invoice_labels_1797610119688.pdf)."""
    amazon_pdfs: list[Path] = []
    flipkart_pdfs: list[Path] = []
    try:
        entries = sorted(base.iterdir(), key=lambda p: p.name.lower())
    except OSError:
        return amazon_pdfs, flipkart_pdfs

    for f in entries:
        if not f.is_file() or f.suffix.lower() != ".pdf":
            continue
        stem = f.stem
        if re.match(r"^invoice", stem, re.IGNORECASE):
            flipkart_pdfs.append(f)
        elif re.match(r"^\d+", stem) and not re.match(r"^\d+[-_](?:combined|split)", stem, re.IGNORECASE):
            amazon_pdfs.append(f)
    return amazon_pdfs, flipkart_pdfs


def _resolve_label_output_dir(base: Path, platform: str, hint: str = "") -> Path | None:
    """Resolve <output> folder inside Base Folder for placing shipping labels."""
    low_hint = (hint or "").lower()
    if platform == "flipkart":
        return base / "ship-1-1-output"

    try:
        out_dirs = [d for d in base.iterdir() if d.is_dir() and re.search(r"^ship[-_].*[-_]output$", d.name, re.I)]
        img_dirs = [d for d in base.iterdir() if d.is_dir() and re.search(r"^ship[-_].*[-_]image$", d.name, re.I)]
    except OSError:
        return None

    for d in out_dirs:
        if d.name.lower() in low_hint:
            return d

    m_dt = re.search(r"\b(\d{1,2}[-/]\d{1,2})\b", low_hint)
    if m_dt:
        tok = m_dt.group(1).replace("/", "-")
        if tok not in ("1-1", "2-2", "4-6"):
            for d in out_dirs:
                if tok in d.name.lower():
                    return d
            return base / f"ship-{tok}-output"

    skip_names = {"ship-1-1-output", "ship-2-2-output", "ship-3-3-output", "ship-4-6-output"}
    amz_date_outs = [d for d in out_dirs if d.name.lower() not in skip_names]
    if amz_date_outs:
        def _rank_out(p: Path) -> tuple[int, float]:
            has_pdfs = 1 if any(x.is_file() and x.suffix.lower() == ".pdf" for x in p.iterdir()) else 0
            return (has_pdfs, p.stat().st_mtime)
        return sorted(amz_date_outs, key=_rank_out, reverse=True)[0]

    skip_imgs = {"ship-1-1-image", "ship-2-2-image", "ship-3-3-image", "ship-4-6-image"}
    amz_date_imgs = [d for d in img_dirs if d.name.lower() not in skip_imgs]
    if amz_date_imgs:
        newest_img = sorted(amz_date_imgs, key=lambda p: p.stat().st_mtime, reverse=True)[0]
        out_name = re.sub(r"image$", "output", newest_img.name, flags=re.IGNORECASE)
        return base / out_name

    for d in out_dirs:
        if d.name.lower() == "ship-3-3-output":
            return d
    if (base / "ship-3-3-image").is_dir():
        return base / "ship-3-3-output"
    return None


def tool_create_shipping_labels(platform: str = "all", hint: str = "") -> dict[str, Any]:
    """Detect Amazon (numeric *.pdf) and Flipkart (invoice*.pdf) label PDFs in Base Folder,
    run Amazon Label Generator (/shipping-labels) and/or Flipkart Shipping Labels (/flipkart-shipping-labels),
    and place the resulting optimized_shipping_labels.pdf and flipkart_shipping_labels.pdf
    inside each ship output folder's label/ subfolder."""
    import fitz

    roots = _resolve_base_folders()
    if not roots:
        return {"ok": False, "error": "No valid Base Folder configured."}
    base = roots[0]

    low_hint = (hint or "").lower()
    req_plat = (platform or "all").strip().lower()
    if req_plat == "all":
        has_amz_kw = "amazon" in low_hint
        has_fk_kw = "flipkart" in low_hint
        if has_amz_kw and not has_fk_kw:
            req_plat = "amazon"
        elif has_fk_kw and not has_amz_kw:
            req_plat = "flipkart"

    amazon_pdfs, flipkart_pdfs = _find_base_label_pdfs(base)
    if req_plat == "amazon":
        flipkart_pdfs = []
    elif req_plat == "flipkart":
        amazon_pdfs = []

    if not amazon_pdfs and not flipkart_pdfs:
        return {
            "ok": False,
            "base_folder": str(base),
            "error": (
                f"No original Amazon (numeric *.pdf) or Flipkart (invoice*.pdf) label PDFs found in `{base}`."
            ),
        }

    created: dict[str, Any] = {}
    skipped: dict[str, str] = {}
    errors: list[str] = []

    def _run_generator(endpoint: str, pdfs: list[Path], out_dir: Path, out_filename: str, label_tag: str, mod_key: str, mod_label: str) -> None:
        t0 = time.perf_counter()
        resp = current_app.test_client().post(
            endpoint,
            data={"pdfs": [(io.BytesIO(p.read_bytes()), p.name) for p in pdfs]},
            content_type="multipart/form-data",
        )
        if resp.status_code != 200:
            err_json = resp.get_json(silent=True) or {}
            raise RuntimeError(err_json.get("error") or f"{endpoint} returned HTTP {resp.status_code}")
        pdf_bytes = resp.data
        label_dir = out_dir / "label"
        label_dir.mkdir(parents=True, exist_ok=True)
        dest_path = label_dir / out_filename
        dest_path.write_bytes(pdf_bytes)

        doc = fitz.open(stream=pdf_bytes, filetype="pdf")
        out_pages = len(doc)
        doc.close()

        elapsed = round(time.perf_counter() - t0, 2)
        record_process_timing(
            mod_key,
            mod_label,
            elapsed,
            folder=str(out_dir),
            summary={"inputs": [p.name for p in pdfs], "pages": out_pages, "output": str(dest_path)},
        )
        created[label_tag] = {
            "inputs": [p.name for p in pdfs],
            "input_count": len(pdfs),
            "output_folder": out_dir.name,
            "output_path": str(dest_path),
            "filename": out_filename,
            "pages": out_pages,
            "size_kb": round(len(pdf_bytes) / 1024, 1),
            "elapsed": elapsed,
        }

    if amazon_pdfs:
        amz_out = _resolve_label_output_dir(base, "amazon", hint)
        if amz_out is None:
            errors.append("Amazon output folder (ship-DD-MM-output) not found in Base Folder.")
        else:
            try:
                _run_generator(
                    "/shipping-labels",
                    amazon_pdfs,
                    amz_out,
                    "optimized_shipping_labels.pdf",
                    "amazon",
                    "amazon_labels",
                    "Amazon Label Generator",
                )
            except Exception as exc:
                errors.append(f"Amazon labels failed: {exc}")
    elif req_plat == "all":
        skipped["amazon"] = "No numeric Amazon label PDFs found in Base Folder"

    if flipkart_pdfs:
        fk_out = _resolve_label_output_dir(base, "flipkart", hint)
        if fk_out is None:
            errors.append("Flipkart output folder (ship-1-1-output) not found in Base Folder.")
        else:
            try:
                _run_generator(
                    "/flipkart-shipping-labels",
                    flipkart_pdfs,
                    fk_out,
                    "flipkart_shipping_labels.pdf",
                    "flipkart",
                    "flipkart_labels",
                    "Flipkart Shipping Labels",
                )
            except Exception as exc:
                errors.append(f"Flipkart labels failed: {exc}")
    elif req_plat == "all":
        skipped["flipkart"] = "No invoice*.pdf Flipkart label PDFs found in Base Folder"

    ok = bool(created) and not errors
    if not created and errors:
        return {"ok": False, "base_folder": str(base), "error": "; ".join(errors), "errors": errors}
    return {
        "ok": ok if not errors else True,
        "partial_errors": errors,
        "base_folder": str(base),
        "created": created,
        "skipped": skipped,
    }


def tool_process_flipkart_local_csv(csv_path: str = "") -> dict[str, Any]:
    """Process a local Flipkart Order CSV through flipkart_orders.process_csv without altering its business logic."""
    from db import get_setting, set_setting

    roots = _resolve_base_folders()
    cand_path: Path | None = None
    if csv_path:
        p = Path(csv_path.strip().strip('"'))
        for base in (roots or [ROOT_DIR]):
            resolved = _safe_within_base(base, str(p))
            if resolved and resolved.is_file():
                cand_path = resolved
                break
        if cand_path is None and p.is_file():
            # Allow explicit path within known flipkart/download directories only
            fko_dir = (get_setting("flipkart_orders_base_folder", "") or "").strip()
            allowed_parents = list(roots) + ([Path(fko_dir), Path(fko_dir).parent] if fko_dir else [])
            for ap in allowed_parents:
                resolved = _safe_within_base(ap, str(p))
                if resolved and resolved.is_file():
                    cand_path = resolved
                    break
    if cand_path is None:
        cands = _find_flipkart_order_csv_candidates(roots)
        cand_path = cands[0] if cands else None
    if cand_path is None or not cand_path.is_file():
        return {"ok": False, "error": "No Flipkart Order CSV found in Base Folder (select a CSV file in Flipkart Orders tab or place Order-CSV.csv in Base Folder)."}

    fko_base = (get_setting("flipkart_orders_base_folder", "") or "").strip()
    if not fko_base or not Path(fko_base).is_dir() or (
        roots and not _safe_within_base(roots[0], fko_base) and _safe_within_base(roots[0], str(cand_path))
    ):
        for r in roots:
            fk_ship = r / "ship-1-1-image"
            if fk_ship.is_dir():
                set_setting("flipkart_orders_base_folder", str(fk_ship))
                fko_base = str(fk_ship)
                break
        if (not fko_base or not Path(fko_base).is_dir()) and roots:
            fk_ship = roots[0] / "ship-1-1-image"
            fk_ship.mkdir(parents=True, exist_ok=True)
            set_setting("flipkart_orders_base_folder", str(fk_ship))
            fko_base = str(fk_ship)
    if not fko_base:
        return {"ok": False, "error": "Flipkart Orders base folder (`ship-1-1-image`) is not saved yet."}

    t0 = time.perf_counter()
    raw = cand_path.read_bytes()
    resp = current_app.test_client().post(
        "/flipkart-orders/process-csv",
        data={"csv": (io.BytesIO(raw), cand_path.name)},
        content_type="multipart/form-data",
    )
    data = resp.get_json(silent=True) or {}
    if resp.status_code != 200 or data.get("error"):
        return {"ok": False, "error": data.get("error") or f"HTTP {resp.status_code}"}
    elapsed = round(time.perf_counter() - t0, 2)
    record_process_timing("flipkart_orders", "Flipkart Order CSV Folders", elapsed, folder=fko_base, summary={"created": data.get("created", 0), "skipped": data.get("skipped", 0)})
    return {**data, "ok": True, "csv_used": cand_path.name, "csv_path": str(cand_path), "ship_folder": fko_base, "elapsed": elapsed}


def tool_prepare_workflow_action(action: str, target_hint: str = "") -> dict[str, Any]:
    """Resolve safe action descriptor to return to frontend UI controller."""
    if action not in _WORKFLOW_ACTIONS:
        return {"ok": False, "error": f"Unknown action: {action}"}
    folder = _resolve_target_folder_for_action("polaroid_process" if action == "polaroid_auto_place" else action, target_hint)
    if action == "amazon_download_orders" and folder:
        try:
            from db import get_setting, set_setting
            amz_base = (get_setting("amazon_download_base_folder", "") or "").strip()
            folder_parent = str(Path(folder).parent)
            if not amz_base or not Path(amz_base).is_dir() or Path(amz_base).resolve() != Path(folder_parent).resolve():
                set_setting("amazon_download_base_folder", folder_parent)
        except Exception:
            pass
    if action in ("order_pdf_preview", "order_search"):
        short_target = folder
    elif action in ("open_tab", "open_shipping_labels", "open_find_pdf_by_image"):
        short_target = folder
    else:
        short_target = Path(folder).name if folder else ""
    no_suffix = (
        "flipkart_wa_report",
        "generate_final_flipkart_report", "export_wholesome", "scan_reports",
        "view_wholesome_report", "ct_refresh", "ct_export_csv", "ct_toggle_import",
        "ct_amz_launch_browser", "ct_amz_start_scrape", "ct_amz_stop_scrape",
        "amazon_launch_browser", "amazon_download_stop", "reset_base_modal",
        "open_shipping_labels", "open_find_pdf_by_image", "close_gallery",
    )
    action_title = _WORKFLOW_ACTIONS[action]
    if action == "flipkart_whatsapp" and ("3-3" in short_target.lower() or "amazon" in (target_hint or "").lower()):
        action_title = "Run Amazon WhatsApp Automation"
    label = f"{action_title} ({short_target})" if (short_target and action not in no_suffix) else action_title
    return {
        "ok": True,
        "action": action,
        "label": label,
        "target_folder": folder,
        "hint": target_hint,
    }


def _execute_tool_call(name: str, args: dict[str, Any]) -> dict[str, Any]:
    if name == "audit_workspace":
        return tool_audit_base_folder(args.get("base_folder", ""), args.get("focus", "all"))
    if name == "query_wholesome_reports":
        return tool_query_wholesome_reports(
            mode=args.get("mode", "month"),
            month=args.get("month", ""),
            date=args.get("date", ""),
            start_date=args.get("start_date", ""),
            end_date=args.get("end_date", ""),
        )
    if name == "query_customer_tracking":
        return tool_query_customer_tracking(
            platform=args.get("platform", "all"),
            months_back=int(args.get("months_back") or 0),
            regular_only=bool(args.get("regular_only")),
            search=args.get("search", ""),
            limit=int(args.get("limit") or 25),
            date_field=args.get("date_field", "ship_date"),
        )
    if name == "get_delivery_insights":
        return tool_get_delivery_insights(
            platform=args.get("platform", "all"),
            months_back=int(args.get("months_back") or 0),
            state=args.get("state", ""),
        )
    if name == "get_process_timings":
        return tool_get_process_timings(args.get("date", ""))
    if name == "search_order":
        return tool_search_order(args.get("query", ""))
    if name == "get_learned_habits":
        return tool_get_learned_habits()
    if name == "inspect_base_folder":
        return tool_inspect_base_folder(args.get("subfolder", ""))
    if name == "move_base_items":
        return tool_move_base_items(args.get("items") or [], args.get("dest_folder", ""))
    if name == "discover_capabilities":
        return tool_discover_capabilities()
    if name == "trigger_workflow":
        return tool_prepare_workflow_action(args.get("action", ""), args.get("target_hint", ""))
    return {"error": f"Unknown tool: {name}"}


# ── Gemini Function Calling REST Engine ───────────────────────────────────
_GEMINI_TOOL_DECLS = [
    {
        "name": "audit_workspace",
        "description": "Scan active Base Folder, ship-1-1-image, ship-3-3-image, ship-DD-MM-image, and output/label folders for pending Flipkart/Amazon orders, expected PDFs, un-unzipped zips, empty orders, excess/short photo counts vs folder/pack size, repeated 4-digit order IDs, missing labels, WeTransfer status, Excel/CSV files today, and Guide Me steps.",
        "parameters": {
            "type": "OBJECT",
            "properties": {
                "base_folder": {"type": "STRING", "description": "Optional base folder override"},
                "focus": {"type": "STRING", "description": "Focus area: all, flipkart, amazon, labels, wetransfer, guide"},
            },
        },
    },
    {
        "name": "query_wholesome_reports",
        "description": "Read C:\\PIXLUVREPORTS\\wholesome_daily_history.json for boards spent, orders, and empty counts by month, day, or date range.",
        "parameters": {
            "type": "OBJECT",
            "properties": {
                "mode": {"type": "STRING", "description": "month, day, range, or all"},
                "month": {"type": "STRING", "description": "YYYY-MM e.g. 2026-12"},
                "date": {"type": "STRING", "description": "YYYY-MM-DD"},
                "start_date": {"type": "STRING", "description": "YYYY-MM-DD"},
                "end_date": {"type": "STRING", "description": "YYYY-MM-DD"},
            },
        },
    },
    {
        "name": "query_customer_tracking",
        "description": "Query customer tracking DB for Amazon/Flipkart orders (with purchase_date, ship_by_date, deliver_by_date) and regular/repeat customers over past N months.",
        "parameters": {
            "type": "OBJECT",
            "properties": {
                "platform": {"type": "STRING", "description": "all, amazon, or flipkart"},
                "months_back": {"type": "INTEGER", "description": "Lookback months e.g. 2 for past two months"},
                "regular_only": {"type": "BOOLEAN", "description": "True to return repeat/regular buyer clusters"},
                "search": {"type": "STRING", "description": "Optional buyer name, mobile, city, pincode or order ID"},
                "date_field": {"type": "STRING", "description": "Optional date column to filter: ship_date, purchase_date, ship_by_date, deliver_by_date"},
            },
        },
    },
    {
        "name": "get_delivery_insights",
        "description": "Analyze Purchase-to-Ship dispatch lead time, Courier Transit time (Ship to Deliver by), common delivery days, and which states take the longest for courier delivery.",
        "parameters": {
            "type": "OBJECT",
            "properties": {
                "platform": {"type": "STRING", "description": "all, amazon, or flipkart"},
                "months_back": {"type": "INTEGER", "description": "Lookback months, 0 for all dates"},
                "state": {"type": "STRING", "description": "Optional specific Indian state"},
            },
        },
    },
    {
        "name": "get_process_timings",
        "description": "Get execution durations for today's workflows (Amazon download, Flipkart WhatsApp, Extract Images, Polaroid, PDF Combine, WeTransfer) and today's Excel/CSV files.",
        "parameters": {
            "type": "OBJECT",
            "properties": {
                "date": {"type": "STRING", "description": "YYYY-MM-DD, defaults to today"},
            },
        },
    },
    {
        "name": "search_order",
        "description": "Locate a specific order ID or buyer name across workspace folders and customer DB.",
        "parameters": {
            "type": "OBJECT",
            "properties": {"query": {"type": "STRING"}},
            "required": ["query"],
        },
    },
    {
        "name": "get_learned_habits",
        "description": "Read Polaroid framing preferences and user workflow history saved while Track My Moves was ON.",
        "parameters": {"type": "OBJECT", "properties": {}},
    },
    {
        "name": "inspect_base_folder",
        "description": "List all folders and root files inside the Base Folder (including filled vs empty counts in ship-3-3-image, ship-4-6-image, ship-4-6-output, 3x2, magnet, ship-DD-MM-image, and root PDFs/CSVs).",
        "parameters": {
            "type": "OBJECT",
            "properties": {"subfolder": {"type": "STRING", "description": "Optional relative subfolder e.g. 'ship-3-3-image' or 'ship-4-6-output'"}},
        },
    },
    {
        "name": "move_base_items",
        "description": "Safely move specific files or folders inside the Base Folder into a destination folder within Base Folder (never overwrites existing paths).",
        "parameters": {
            "type": "OBJECT",
            "properties": {
                "items": {"type": "ARRAY", "items": {"type": "STRING"}, "description": "Relative paths inside Base Folder to move"},
                "dest_folder": {"type": "STRING", "description": "Destination subfolder inside Base Folder"},
            },
            "required": ["items", "dest_folder"],
        },
    },
    {
        "name": "discover_capabilities",
        "description": "Introspect live Flask routes, UI tabs, buttons, and supported workflow actions so newly added modules/buttons are discovered accurately.",
        "parameters": {"type": "OBJECT", "properties": {}},
    },
    {
        "name": "trigger_workflow",
        "description": (
            "Execute or queue ANY PixLuv UI workflow or navigation action. "
            "Use 'polaroid_process' whenever the user asks to run, start, or do Polaroid Placement / Polaroid Image Placement / Polaroid Processing for Flipkart, Amazon, 4x6, or any ship folder (NEVER use 'open_tab' for this unless they explicitly ask to only switch/open the tab). "
            "Use 'polaroid_auto_place' when they ask for AI Auto-Place / face-safe auto placement / taking care of placement. "
            "Use 'flipkart_ticket' when the user asks to raise Flipkart tickets (it automatically runs Filter Empty Orders to generate flipkart_EmptyOrder.txt first, then runs Raise FK Tickets). "
            "Use 'create_shipping_labels' whenever the user asks to create/generate/make/prepare shipping labels from the Base Folder PDFs (automatically detects numeric Amazon PDFs and invoice* Flipkart PDFs, runs the generators, and places optimized_shipping_labels.pdf and flipkart_shipping_labels.pdf inside each output folder's label/ subfolder; use 'open_shipping_labels' ONLY if they ask to open the tab). "
            "Use 'flipkart_process_csv' whenever the user asks to create Flipkart orders, create order folders for Flipkart, or process Order-CSV.csv (automatically finds Order-CSV.csv in Base Folder and creates BuyerName-XXXX folders inside ship-1-1-image). "
            "Distinct preview tools: use 'order_pdf_preview' ONLY for PDF Preview in Order Preview tab (Tab 3, target_hint=4-digit order ID), "
            "use 'open_gallery' ONLY for viewing customer photos in Polaroid Photo Gallery overlay, "
            "and use 'order_search' for Tab 5 input/output folder search. "
            "Exact open_tab targets: tab-m5 (Polaroid Placement), tab-m1 (PDF Combine / PDF Combination / WeTransfer), "
            "tab-pdfhandler (PDF Handler / Split / Merge), tab-m2 (Shipping Labels), tab-m3 (Order PDF Preview), "
            "tab-m4 (Find PDF by Image), tab-amz (Amazon Download), tab-fk-orders (Flipkart Orders / WhatsApp), "
            "tab-reports (Reports), tab-ct (Customer Tracking). "
            "All valid actions: " + ", ".join(_WORKFLOW_ACTIONS.keys()) + "."
        ),
        "parameters": {
            "type": "OBJECT",
            "properties": {
                "action": {"type": "STRING"},
                "target_hint": {"type": "STRING", "description": "Folder, 4-digit order ID, CSV/PDF path, Amazon ship day (Mon..Sun), or tab hint"},
            },
            "required": ["action"],
        },
    },
]


def _resolve_numbered_followup(user_msg: str, history: list[dict] | None) -> tuple[str, bool]:
    """If user says '1', '2', 'run 1', 'option 2', resolve that numbered line from last assistant msg."""
    raw = (user_msg or "").strip()
    m = re.match(r"^(?:option|step|run|do|execute|start|number|#)?\s*(\d{1,2})\s*\.?$", raw, re.I)
    if not m or not history:
        return user_msg, False
    want_num = m.group(1)
    for h in reversed(history):
        if h.get("role") != "assistant":
            continue
        txt = str(h.get("content") or "")
        pat = re.compile(rf"(?:^|\n)\s*(?:[-*•]\s*)?(?:\*\*)?{re.escape(want_num)}[.)](?:\*\*)?\s+([^\n]+)")
        found = pat.search(txt)
        if found:
            clean = re.sub(r"[*_`]", "", found.group(1)).strip()
            return clean, True
    return user_msg, False


def _extract_oid4_from_text_or_history(text: str, history: list[dict] | None = None) -> str:
    """Extract 4-digit order ID from text (full Amazon/Flipkart/4-digit) or recent chat history."""
    sources = [text or ""] + [str(h.get("content") or "") for h in reversed(history or [])]
    for idx, src in enumerate(sources):
        m_amz = re.search(r"\b\d{3}-\d{7}-(\d{7})\b", src)
        if m_amz:
            return m_amz.group(1)[-4:]
        m_fk = re.search(r"\bOD\d{4}(\d{4})\d+\b", src, re.I)
        if m_fk:
            return m_fk.group(1)
        m_hyph = _ORDER_4_RE.search(src)
        if m_hyph:
            return m_hyph.group(1)
        # In current message accept any 4 digits; in history skip plausible years like 2026
        for m4 in re.finditer(r"(?<!\d)(\d{4})(?!\d)", src):
            cand = m4.group(1)
            if idx > 0 and cand.startswith(("19", "20")):
                continue
            return cand
    return ""


def _normalize_voice_command_text(text: str) -> str:
    """Normalize common voice-to-text misrecognitions (e.g. 'polaright' -> 'polaroid')."""
    out = re.sub(
        r"\b(?:polaright|polarite|poloroid|polarized|polaroyd|polaroide)\b",
        "polaroid",
        text or "",
        flags=re.IGNORECASE,
    )
    out = re.sub(r"\b(?:flip\s*cart|flipcard)\b", "flipkart", out, flags=re.IGNORECASE)
    out = re.sub(r"\b(?:rail|rays?|race)\s+(tickets?)\b", r"raise \1", out, flags=re.IGNORECASE)
    out = re.sub(r"\b(?:tckt|tkt)\b", "ticket", out, flags=re.IGNORECASE)
    out = re.sub(r"\bwhats\s*app\b", "whatsapp", out, flags=re.IGNORECASE)
    return out


def _match_command_action(text: str, from_step: bool = False, history: list[dict] | None = None) -> tuple[dict[str, Any] | None, str]:
    """Match an explicit command or resolved numbered step into a safe runnable workflow action."""
    norm_text = _normalize_voice_command_text(text)
    low = norm_text.lower().strip()
    is_question = (not from_step) and any(
        low.startswith(p) for p in ("how ", "what ", "why ", "when ", "where ", "is ", "are ", "did ")
    ) or (not from_step and any(q in low for q in ("how many", "count", "status", "any missing")))
    if is_question:
        return None, ""

    # Order Search (Tab 5) — check before generic "order <4-digit>" shortcut
    if any(k in low for k in ("order search", "search order folder", "find order folder")):
        oid4 = _extract_oid4_from_text_or_history(text, history)
        return tool_prepare_workflow_action("order_search", oid4 or text), "Order Folder Search"

    # Special command: "order 5601" / "order #5601" / "show order 5601" / "order preview 5601" -> auto-trigger Order PDF Preview (Tab 3)
    m_direct_ord = (
        re.match(
            r"^\s*(?:please\s+)?(?:show|open|get|preview|fetch|give(?:\s+me)?|check)?\s*(?:the\s+)?(?:order|ord)\s*(?:id|number|no|#)?\s*[:#-]?\s*(\d\s*\d\s*\d\s*\d)\b(?:\s*(?:pdf|preview))?[.!?,\s]*$",
            low,
        )
        or re.match(
            r"^\s*(?:preview|pdf)\s*(?:of\s+)?(?:order\s*)?#?\s*(\d\s*\d\s*\d\s*\d)\b[.!?,\s]*$",
            low,
        )
    )
    if m_direct_ord:
        oid4_cmd = re.sub(r"\s+", "", m_direct_ord.group(1))
        act_pv = tool_prepare_workflow_action("order_pdf_preview", oid4_cmd)
        act_pv["auto_execute"] = True
        return act_pv, "Order PDF Preview"

    # Order PDF Preview (Tab 3) — check BEFORE gallery/preview ambiguity
    if any(k in low for k in ("order preview", "pdf preview", "preview order", "preview pdf", "order pdf preview", "open preview for order", "show order pdf")):
        oid4 = _extract_oid4_from_text_or_history(text, history)
        act_pv = tool_prepare_workflow_action("order_pdf_preview", oid4 or text)
        if oid4:
            act_pv["auto_execute"] = True
        return act_pv, "Order PDF Preview"

    if any(k in low for k in ("take care of image placement", "take care of placement", "auto place", "auto-place", "ai place", "ai frame", "place the photo", "polaroid auto")):
        return tool_prepare_workflow_action("polaroid_auto_place", norm_text), "Face-Safe Polaroid Auto-Placement"

    # Flipkart Order CSV Folder Creation (Tab FK Orders -> Process Orders)
    if (
        any(k in low for k in (
            "process order csv", "process csv", "order csv", "order-csv",
            "create flipkart order", "create order folder", "make order folder",
            "make flipkart order", "generate flipkart order", "create flipkart folder",
            "flipkart process order", "flipkart order processing", "run process orders",
            "process flipkart order",
        ))
        or re.search(r"\b(?:create|make|generate|process|run)\b.*\b(?:orders?|order\s+folders?|folders?)\b.*\bflipkart\b", low)
        or (re.search(r"\bprocess\s+orders?\b", low) and "polaroid" not in low)
    ) and "polaroid" not in low:
        return tool_prepare_workflow_action("flipkart_process_csv", norm_text), "Flipkart Order CSV Folder Creation"

    wants_tab_only = "tab" in low and bool(re.search(r"\b(?:open|go\s+to|switch\s+to|show)\b", low))
    if not wants_tab_only and (
        any(k in low for k in (
            "generate remaining", "polaroid processing", "polaroid process",
            "run polaroid", "start polaroid", "process polaroid", "do polaroid",
            "polaroid placement", "polaroid image placement", "image placement",
            "run placement", "start placement", "do placement",
            "polaroid for ", "polaroid flipkart", "polaroid amazon",
            "process flipkart", "process amazon",
            "generate pdf", "generate flipkart pdf", "generate amazon pdf",
        ))
        or (re.search(r"\bpolaroid\b", low) and any(p in low for p in ("flipkart", "amazon", "4x6", "4×6", "3x3", "3-3", "3x2", "magnet", "whatsapp", "ship-")))
    ):
        return tool_prepare_workflow_action("polaroid_process", norm_text), "Polaroid Processing"

    if "gallery" in low:
        wants_close = any(k in low for k in ("close", "exit", "hide"))
        wants_open = any(k in low for k in ("open", "switch", "show", "review", "excess", "short"))
        if wants_close and not wants_open:
            return tool_prepare_workflow_action("close_gallery", ""), "Close Photo Gallery"
        if wants_open or wants_close:
            # If phrase says "close gallery for flipkart and open for amazon", pick target after "open"/"switch"
            gal_hint = text
            m_after = re.search(r"(?:and\s+(?:open|switch|show)|open\s+(?:gallery\s+)?(?:for|on)?)\s+(.+)$", low)
            if m_after:
                gal_hint = m_after.group(1)
            return tool_prepare_workflow_action("open_gallery", gal_hint), "Photo Gallery"

    if any(k in low for k in ("review excess", "review short", "excess/short photo")):
        return tool_prepare_workflow_action("open_gallery", text), "Photo Gallery"

    if any(k in low for k in ("extract image", "extract the image", "extract whatsapp", "unzip folder", "unzip whatsapp", "unzip now", "run extract", "start extract")) or low.startswith(("extract ", "unzip ")):
        return tool_prepare_workflow_action("extract_images", text), "Extract Images"

    if any(k in low for k in ("run wetransfer", "start wetransfer", "send wetransfer", "trigger wetransfer", "split package prep", "wetransfer")) and "not triggered" not in low:
        return tool_prepare_workflow_action("wetransfer_upload", text), "WeTransfer Upload"

    if any(k in low for k in ("pdf combine", "run combine", "combine pdf", "run module 1", "stamp label")):
        return tool_prepare_workflow_action("pdf_combine", text), "PDF Combine & Labels"

    # PDF Handler (Tab pdfhandler)
    if any(k in low for k in ("split pdf in half", "split half", "split in half", "split into half", "split into parts")):
        return tool_prepare_workflow_action("pdf_split_half", text), "Split PDF in Equal Parts"
    if any(k in low for k in ("split combined pdf", "split by variant", "split pdf")):
        return tool_prepare_workflow_action("pdf_split_variants", text), "Split Combined PDF by Variant"

    # Amazon Order Download (Tab amz)
    if any(k in low for k in ("stop amazon download", "stop downloading amazon")):
        return tool_prepare_workflow_action("amazon_download_stop", text), "Stop Amazon Download"
    if any(k in low for k in ("launch amazon browser", "open amazon browser", "amazon browser")):
        return tool_prepare_workflow_action("amazon_launch_browser", text), "Launch Amazon Browser"
    if (
        any(k in low for k in ("download amazon order", "amazon download order", "start amazon download", "run amazon download", "download orders"))
        or (
            re.search(r"\bdownload\b.*\b(?:amazon|orders?)\b", low)
            and not any(x in low for x in ("flipkart", "whatsapp", "csv", "report", "tracking"))
            and not re.search(r"\bwa\b", low)
        )
    ):
        return tool_prepare_workflow_action("amazon_download_orders", text), "Amazon Order Download"

    # Flipkart / Amazon WhatsApp (Tab fk-orders)
    if any(k in low for k in (
        "check flipkart whatsapp", "check amazon whatsapp",
        "process flipkart whatsapp chat", "process amazon whatsapp chat",
        "whatsapp qr", "check whatsapp chat",
    )):
        return tool_prepare_workflow_action("flipkart_wa_check", norm_text), "Check WhatsApp Chats"
    if any(k in low for k in ("view whatsapp report", "flipkart whatsapp report", "amazon whatsapp report", "whatsapp media report")):
        return tool_prepare_workflow_action("flipkart_wa_report", norm_text), "View WhatsApp Media Report"
    if (
        any(k in low for k in (
            "flipkart whatsapp", "amazon whatsapp",
            "run whatsapp", "start whatsapp", "download whatsapp",
            "whatsapp download", "whatsapp automation",
            "download amazon wa", "download flipkart wa",
            "amazon wa download", "flipkart wa download",
        ))
        or (
            ("whatsapp" in low or bool(re.search(r"\bwa\b", low)))
            and any(w in low for w in ("download", "run", "start", "automate", "automation", "fetch", "pull"))
            and not any(x in low for x in ("extract", "unzip", "move", "cut", "shift", "transfer", "report", "check", "qr", "polaroid"))
        )
    ):
        wa_lbl = "Amazon WhatsApp Automation" if ("amazon" in low or "3-3" in low or "3x3" in low) else "Flipkart WhatsApp Automation"
        return tool_prepare_workflow_action("flipkart_whatsapp", norm_text), wa_lbl

    if any(k in low for k in ("raise ticket", "raise tickets", "raise flipkart", "raise fk", "fk ticket", "flipkart ticket", "empty ticket", "tickets for flipkart", "ticket for flipkart")):
        return tool_prepare_workflow_action("flipkart_ticket", norm_text), "Filter Empty Orders & Raise Flipkart Tickets"

    # Base folder file organization rules (ship-3-3-image filled WA -> Amazon, ship-4-6-output PDFs -> Amazon output)
    if any(k in low for k in ("move", "cut", "shift", "transfer")) and (
        any(w in low for w in ("4x6", "4×6", "4*6", "4-6", "ship-4-6-output"))
        and "pdf" in low
    ):
        return tool_prepare_workflow_action("move_4x6_pdfs", text), "Move 4x6 Output PDFs to Amazon Output"

    if any(k in low for k in ("move", "cut", "shift", "transfer")) and (
        any(w in low for w in ("3-3", "3x3", "whatsapp", "wa", "image containing", "filled order", "non-empty", "non empty"))
    ):
        return tool_prepare_workflow_action("move_wa_filled", text), "Move Filled WA Orders to Amazon"

    if "filter empty" in low or "empty order report" in low:
        return tool_prepare_workflow_action("filter_empty_orders", text), "Filter Empty Orders"

    if "sort variant" in low:
        return tool_prepare_workflow_action("sort_variants", text), "Sort Variants"

    if "reset base" in low:
        return tool_prepare_workflow_action("reset_base_modal", text), "Open Reset Base Folder Confirmation"

    # Customer Tracking (Tab ct)
    if any(k in low for k in ("stop bulk scrape", "stop seller scrape", "stop scraper")):
        return tool_prepare_workflow_action("ct_amz_stop_scrape", text), "Stop Seller Central Scraper"
    if any(k in low for k in ("launch scraper browser", "customer scraper browser", "ct launch browser")):
        return tool_prepare_workflow_action("ct_amz_launch_browser", text), "Launch Seller Scraper Browser"
    if any(k in low for k in ("start bulk scrape", "scrape seller central", "run seller scraper", "start amazon scrape")):
        return tool_prepare_workflow_action("ct_amz_start_scrape", text), "Start Amazon Bulk Scraper"
    if any(k in low for k in ("export customer", "export tracking csv", "download customer csv")):
        return tool_prepare_workflow_action("ct_export_csv", text), "Export Customer Tracking CSV"
    if any(k in low for k in ("refresh customer", "reload customer tracking")):
        return tool_prepare_workflow_action("ct_refresh", text), "Refresh Customer Tracking"
    if any(k in low for k in ("bulk historical", "import historical", "import optimized")):
        return tool_prepare_workflow_action("ct_toggle_import", text), "Open Historical Feed Importer"

    # Reports (Tab reports)
    if "final flipkart report" in low:
        return tool_prepare_workflow_action("generate_final_flipkart_report", text), "Final Flipkart Report"

    if "export today" in low or "export wholesome" in low:
        return tool_prepare_workflow_action("export_wholesome", text), "Export Wholesome Report"

    if any(k in low for k in ("scan report", "refresh report")):
        return tool_prepare_workflow_action("scan_reports", text), "Scan Reports"

    if any(k in low for k in ("view wholesome", "open wholesome", "show wholesome")):
        return tool_prepare_workflow_action("view_wholesome_report", text), "View Wholesome Report"

    if (
        (
            re.search(r"\b(?:create|generate|make|prepare|process|run|build|place|auto)\b.*\b(?:shipping\s+labels?|labels?)\b", low)
            or any(k in low for k in ("create shipping label", "generate shipping label", "auto shipping label"))
        )
        and not any(x in low for x in ("label filter", "final label", "stamp label", "tab", "report"))
    ):
        return tool_prepare_workflow_action("create_shipping_labels", norm_text), "Create & Place Shipping Labels"

    if any(k in low for k in ("shipping label", "label generator")):
        return tool_prepare_workflow_action("open_shipping_labels", text), "Shipping Labels"

    if "find pdf" in low or "find by image" in low:
        return tool_prepare_workflow_action("open_find_pdf_by_image", text), "Find PDF by Image"

    m_tab = re.match(r"^(?:open|go to|switch to|show)\s+(.+)", low)
    if m_tab and any(w in low for w in ("tab", "customer", "tracking", "report", "scraper", "polaroid", "amazon", "combine", "combination", "preview", "flipkart", "handler", "label")):
        return tool_prepare_workflow_action("open_tab", m_tab.group(1)), "Navigation"

    return None, ""


def _call_gemini_rest(api_key: str, model: str, user_msg: str, history: list[dict], context: dict[str, Any]) -> tuple[str, list[dict], str]:
    """Call Gemini REST API with multi-turn function calling. Raises on HTTP/network failure."""
    sys_prompt = _load_master_instructions()
    ctx_note = (
        f"[LIVE UI CONTEXT] Active Tab: {context.get('active_tab', 'unknown')} | "
        f"Polaroid Preview Open: {bool(context.get('polaroid_preview_open'))} | "
        f"Track My Moves: {'ON' if context.get('track_moves') else 'OFF'} | "
        f"Auto-Assistant: {'ON' if context.get('auto_assistant') else 'OFF'} | "
        f"Local Date: {datetime.now().strftime('%Y-%m-%d %H:%M')}"
    )

    contents: list[dict[str, Any]] = []
    for h in history[-8:]:
        r = "model" if h.get("role") == "assistant" else "user"
        contents.append({"role": r, "parts": [{"text": str(h.get("content") or "")}]})
    contents.append({"role": "user", "parts": [{"text": f"{ctx_note}\n\nUser request: {user_msg}"}]})

    url = f"https://generativelanguage.googleapis.com/v1beta/models/{model}:generateContent?key={api_key}"
    actions_collected: list[dict] = []

    for _ in range(5):
        body = json.dumps({
            "systemInstruction": {"parts": [{"text": sys_prompt}]},
            "contents": contents,
            "tools": [{"functionDeclarations": _GEMINI_TOOL_DECLS}],
            "generationConfig": {"temperature": 0.25, "maxOutputTokens": 1800},
        }).encode("utf-8")

        req = urllib.request.Request(
            url,
            data=body,
            headers={"Content-Type": "application/json"},
            method="POST",
        )
        with urllib.request.urlopen(req, timeout=25) as resp:
            data = json.loads(resp.read().decode("utf-8"))

        cands = data.get("candidates") or []
        if not cands:
            raise RuntimeError("Empty candidates from Gemini API")
        parts = (cands[0].get("content") or {}).get("parts") or []
        contents.append({"role": "model", "parts": parts})

        fn_calls = [p["functionCall"] for p in parts if isinstance(p, dict) and "functionCall" in p]
        if not fn_calls:
            text_out = "\n".join(p.get("text", "") for p in parts if isinstance(p, dict) and "text" in p).strip()
            return text_out or "Done.", actions_collected, f"gemini:{model}"

        fn_responses = []
        for fc in fn_calls:
            fname = fc.get("name", "")
            fargs = fc.get("args") or {}
            res = _execute_tool_call(fname, fargs)
            if fname == "trigger_workflow" and res.get("ok"):
                actions_collected.append(res)
            fr: dict[str, Any] = {
                "name": fname,
                "response": {"result": res},
            }
            if fc.get("id"):
                fr["id"] = fc["id"]
            fn_responses.append({"functionResponse": fr})
        contents.append({"role": "user", "parts": fn_responses})

    return "Completed tool checks.", actions_collected, f"gemini:{model}"


# ── Deterministic Zero-Cost Local Smart Engine Fallback ───────────────────
_MONTH_MAP = {
    "jan": "01", "january": "01", "feb": "02", "february": "02", "mar": "03", "march": "03",
    "apr": "04", "april": "04", "may": "05", "jun": "06", "june": "06", "jul": "07", "july": "07",
    "aug": "08", "august": "08", "sep": "09", "september": "09", "oct": "10", "october": "10",
    "nov": "11", "november": "11", "dec": "12", "december": "12",
}


def _fmt_duration(sec: float) -> str:
    s = int(round(sec or 0))
    if s < 60:
        return f"{s}s"
    m, r = divmod(s, 60)
    return f"{m}m {r}s" if r else f"{m}m"


def _run_local_agent_engine(
    user_msg: str,
    context: dict[str, Any],
    history: list[dict] | None = None,
) -> tuple[str, list[dict], str]:
    """Deterministic zero-cost local Copilot routing directly to live workspace & DB tools."""
    resolved_msg, from_step = _resolve_numbered_followup(user_msg, history)
    low = (resolved_msg or "").lower()
    actions: list[dict] = []

    # 1. Explicit command or selected numbered step -> prepare / execute action
    matched_act, act_title = _match_command_action(resolved_msg, from_step=from_step, history=history)
    if matched_act and matched_act.get("ok"):
        actions.append(matched_act)
        auto_on = bool(context.get("auto_assistant"))
        target_nm = (
            matched_act.get("target_folder")
            if matched_act["action"] in ("order_pdf_preview", "order_search", "open_tab", "open_shipping_labels", "open_find_pdf_by_image")
            else (Path(matched_act["target_folder"]).name if matched_act.get("target_folder") else "")
        )
        loc_suffix = f" (`{target_nm}`)" if target_nm else ""
        if matched_act.get("auto_execute"):
            return f"Triggering **Order PDF Preview**{loc_suffix} and loading the PDF pages below.", actions, "local-engine"
        if auto_on:
            return f"Auto-Assistant is **ON** — running **{act_title}**{loc_suffix} now!", actions, "local-engine"
        return f"Prepared **{act_title}**{loc_suffix}. Click **Execute** below (or turn **Auto-Assist ON** for instant execution).", actions, "local-engine"

    if any(k in low for k in ("what capabilities", "all capabilities", "what can you do", "list tools", "list modules", "what modules")):
        cap = tool_discover_capabilities()
        tabs_md = ", ".join(f"**{t['label']}**" for t in cap["tabs"])
        return (
            f"### Live Discovered PixLuv Modules & Tools\n"
            f"- **UI Tabs ({len(cap['tabs'])})**: {tabs_md}\n"
            f"- **Discovered Endpoints**: **{cap['routes_count']}** Flask routes | **{len(cap['actions'])}** executable Copilot actions\n"
            f"- **Instructions Source**: `{cap['instructions_file']}` (dynamically reloaded with live routes/buttons on every prompt)",
            [],
            "local-engine",
        )

    # 2. Reports / Boards spent query (e.g. "boards spent in december")
    if any(k in low for k in ("board", "spent", "wholesome", "monthly report")):
        now = datetime.now()
        yr = now.year
        m_yr = re.search(r"\b(20\d{2})\b", low)
        if m_yr:
            yr = int(m_yr.group(1))
        month_code = ""
        for mname, mnum in _MONTH_MAP.items():
            if re.search(rf"\b{mname}\b", low):
                month_code = f"{yr}-{mnum}"
                break
        if not month_code:
            month_code = now.strftime("%Y-%m")
        rep = tool_query_wholesome_reports(mode="month", month=month_code)
        t = rep["totals"]
        if t["days"] == 0:
            # Also check live current base folder report if wholesome wasn't exported yet
            return (
                f"No exported daily snapshots found in `C:\\PIXLUVREPORTS` for **{month_code}** yet. Click **Export Today** in Reports tab (or run WeTransfer) to save daily board totals."
            ), [], "local-engine"
        lines = [
            f"### Boards & Production Summary ({month_code})",
            f"- **Total Boards Spent**: **{t['total_boards']}** (Amazon: **{t['amazon_boards']}** | Flipkart: **{t['flipkart_boards']}**)",
            f"- **Total Orders**: **{t['total_orders']}** (Amazon: {t['amazon_orders']} | Flipkart: {t['flipkart_orders']})",
            f"- **Empty / Cancelled**: **{t['total_empty']}** (AMZ {t['amazon_empty']} | FK {t['flipkart_empty']})",
            f"- **Active Exported Days**: **{t['days']}**",
        ]
        if rep["rows"]:
            top_d = max(rep["rows"], key=lambda r: int(r.get("total_boards", 0)))
            lines.append(f"- **Busiest Day**: `{top_d['date']}` with **{top_d['total_boards']}** boards")
        return "\n".join(lines), [], "local-engine"

    # 3. Regular Customers or Order/Customer lookup
    m_oid_q = re.search(r"\b(\d{3}-\d{7}-\d{7}|OD\d{14,22}|\d{10})\b", user_msg or "", re.I)
    if m_oid_q or ("order" in low and re.search(r"\b\d{4}\b", low) and "today" not in low and "board" not in low):
        tok = m_oid_q.group(1) if m_oid_q else re.search(r"\b(\d{4})\b", low).group(1)
        sres = tool_search_order(tok)
        lines = [f"### Search Results for `{tok}`"]
        if sres["folder_hits"]:
            lines.append("**Workspace Folders**:")
            for fh in sres["folder_hits"][:8]:
                lines.append(f"- `{fh['folder']}` — {fh['images']} image(s), {fh['zips']} zip(s), variant `{fh['variant']}`" + (" (**EMPTY**)" if fh["empty"] else ""))
        if sres["customer_db_hits"]:
            lines.append("**Customer Tracking Records**:")
            for ch in sres["customer_db_hits"][:8]:
                d_bits = [f"Ship: `{ch['ship_date'] or '—'}`"]
                if ch.get("purchase_date"):
                    d_bits.append(f"Purchase: `{ch['purchase_date']}`")
                if ch.get("ship_by_date"):
                    d_bits.append(f"Ship By: `{ch['ship_by_date']}`")
                if ch.get("deliver_by_date"):
                    d_bits.append(f"Deliver By: `{ch['deliver_by_date']}`")
                lines.append(f"- `{ch['order_id']}` ({ch['platform']}) | **{ch['buyer_name']}** | Mobile: `{ch['mobile']}` | {ch['city']}, {ch['state']} {ch['pincode']} | {' · '.join(d_bits)}")
        if not sres["folder_hits"] and not sres["customer_db_hits"]:
            lines.append("No matching order folders or Customer Tracking records found.")
        return "\n".join(lines), [], "local-engine"

    if any(k in low for k in ("deliver", "courier", "transit", "slowest state", "which state", "ship to deliver", "delivery time", "lead time")):
        plat = "amazon" if "amazon" in low else ("flipkart" if "flipkart" in low else "all")
        months = 2 if ("two month" in low or "2 month" in low) else (1 if "month" in low else 0)
        di = tool_get_delivery_insights(platform=plat, months_back=months)
        n_ord = di.get("orders_analyzed", 0)
        if not n_ord:
            return (
                "No orders with Purchase / Ship / Deliver-by date pairs found yet in Customer Tracking. "
                "Run **Amazon Download** or **Bulk Scrape Amazon** (use *Re-check Orders Missing Purchase/Deliver Dates*) to capture them.",
                [],
                "local-engine",
            )
        ov_d = di.get("dispatch") or {}
        ov_t = di.get("transit") or {}
        ov_a = di.get("total_delivery") or {}
        lines = [f"### Courier & Delivery Time Insights (**{plat.upper()}** · {n_ord} orders analyzed)"]
        if ov_d.get("count"):
            lines.append(f"- **Purchase → Ship Lead Time**: **{ov_d['common']}d** common (Avg `{ov_d['avg']}d`, Median `{ov_d['median']}d`)")
        if ov_t.get("count"):
            lines.append(f"- **Courier Transit (Ship → Deliver By)**: **{ov_t['common']}d** common (Avg `{ov_t['avg']}d`, Max `{ov_t['max']}d`)")
        if ov_a.get("count"):
            lines.append(f"- **Total Purchase → Delivery**: **{ov_a['common']}d** common (Avg `{ov_a['avg']}d`, Median `{ov_a['median']}d`)")
        slow = di.get("slowest_states") or []
        if slow:
            lines.append("- **Slowest States for Courier**:")
            for idx, st_row in enumerate(slow[:6], 1):
                t_avg = st_row.get("avg_transit_days")
                tot_avg = st_row.get("avg_total_days")
                lines.append(
                    f"  {idx}. **{st_row['state']}** — Avg transit `{t_avg}d` (max `{st_row.get('max_transit_days')}d`), "
                    f"Total avg `{tot_avg}d` across **{st_row['orders']}** order(s)"
                )
        return "\n".join(lines), [], "local-engine"

    if "regular" in low or "repeat" in low:
        plat = "amazon" if "amazon" in low else ("flipkart" if "flipkart" in low else "all")
        months = 2 if ("two month" in low or "2 month" in low) else (1 if "month" in low else 0)
        if "three" in low or "3 month" in low:
            months = 3
        elif "six" in low or "6 month" in low:
            months = 6
        data = tool_query_customer_tracking(platform=plat, months_back=months, regular_only=True)
        regs = data.get("regulars") or []
        scope = f"**{plat.upper()}**" + (f" (past {months} month(s))" if months else " (all dates)")
        if not regs:
            return f"No repeat/regular buyers detected yet for {scope} in `C:\\PIXLUVREPORTS\\CUSTOMER TRACK`.", [], "local-engine"
        lines = [f"### Regular / Repeat Buyers — {scope}", f"Found **{data['total_regular_customers']}** repeat customer cluster(s):"]
        for idx, r in enumerate(regs[:10], 1):
            mob_disp = ", ".join(r.get("mobiles") or []) or "-"
            lines.append(
                f"{idx}. **{r.get('display_name') or 'Buyer'}** — **{r.get('order_count', 0)} orders** | "
                f"Mobile: `{mob_disp}` | {r.get('city') or ''} {r.get('pincode') or ''}"
            )
        return "\n".join(lines), [], "local-engine"

    # 4. Process timings & today's Excel count (standalone if user didn't also ask for workspace/orders/labels)
    wants_timing = any(k in low for k in ("time", "duration", "how long", "took", "minute", "timing", "excel"))
    wants_audit = any(k in low for k in ("flipkart", "amazon", "1-1", "miss", "excess", "empty", "unzip", "guide", "label", "wetransfer", "pdf", "repeated", "duplicate"))
    if wants_timing and not wants_audit:
        tm = tool_get_process_timings()
        lines = [f"### Today's Processing Timings (`{tm['date']}`)"]
        if tm["timings"]:
            for idx, t in enumerate(tm["timings"][-15:], 1):
                lines.append(f"{idx}. **{t['label']}** — **{_fmt_duration(t['duration_sec'])}** (`{t['status']}`)")
        else:
            lines.append("- No workflow runtimes logged for today yet — timings start recording live automatically from your next run!")
        xls = tm.get("excel_csv_files") or []
        lines.append(f"- **Excel / CSV label or report files today**: **{len(xls)}**" + (f" ({', '.join(x['name'] for x in xls[:5])})" if xls else ""))
        return "\n".join(lines), [], "local-engine"

    # 5. Live Audit / Guide Me / Flipkart / Missing Labels / Excess Photos / WeTransfer
    audit = tool_audit_base_folder()
    if not audit.get("ok"):
        return f"⚠ {audit.get('error')}", [], "local-engine"

    fk = audit["flipkart"]
    amz = audit["amazon"]
    lines = [f"### Live PixLuv Workspace Status (`{audit['today']}`)"]

    if "flipkart" in low or "1-1" in low or "today" in low or "guide" in low or "all" in low or "miss" in low or "excess" in low:
        lines.extend([
            "**Flipkart (`ship-1-1-image` + 4x6)**:",
            f"- Orders found: **{fk['total_orders']}** (Ready with photos: **{fk['ready_orders']}** | Empty: **{fk['empty_orders']}** | Un-unzipped `.zip`: **{fk['unzip_pending_orders']}**)",
            f"- Output PDFs needed: **~{fk['estimated_pdfs_total']}** PDFs (`{fk['pdfs_already_generated']}` generated, **{fk['pdfs_remaining_orders']}** order(s) still awaiting Polaroid PDF)",
        ])
    lines.extend([
        "**Amazon Orders**:",
        f"- Total folders: **{amz['total_orders']}** (Ready: **{amz['ready_orders']}** | Empty: **{amz['empty_orders']}** | Un-unzipped: **{amz['unzip_pending_orders']}** | Unextracted WA folders: **{amz['whatsapp_unextracted_pending']}**)",
    ])

    if audit["excess_photo_orders"]:
        lines.append(f"- ⚠ **EXCESS Photos Detected ({len(audit['excess_photo_orders'])})**:")
        for ex in audit["excess_photo_orders"][:6]:
            lines.append(f"  - `{ex['folder']}`: folder expects **{ex['expected']}** photos, contains **{ex['actual']}** (**+{ex['excess']} excess**)")
    if audit["short_photo_orders"]:
        lines.append(f"- ⚠ **Short Photo Count ({len(audit['short_photo_orders'])})**: " + ", ".join(f"`{s['folder']}` ({s['actual']}/{s['expected']})" for s in audit["short_photo_orders"][:4]))
    if audit["duplicate_order_ids"]:
        lines.append(f"- ⚠ **Repeated 4-Digit Order IDs**: " + ", ".join(f"`{d['oid4']}` ({len(d['folders'])} folders)" for d in audit["duplicate_order_ids"][:5]))

    missing_lbls = [o for o in audit["output_folders"] if o.get("missing_label_warning")]
    if missing_lbls:
        lines.append("- ❌ **Missing Shipping Labels**: " + ", ".join(f"`{o['name']}/label/{o['expected_label']}`" for o in missing_lbls))
    if audit["wetransfer_today"]["pending_outputs"]:
        lines.append(f"- ⚠ **WeTransfer Not Triggered Today**: `{', '.join(audit['wetransfer_today']['pending_outputs'])}` (runs today: {audit['wetransfer_today']['runs']})")
    else:
        lines.append(f"- **WeTransfer Today**: {audit['wetransfer_today']['runs']} run(s) logged")
    lines.append(f"- **Excel / CSV files today**: {len(audit['excel_csv_today'])}")

    if wants_timing:
        tm = tool_get_process_timings()
        if tm["timings"]:
            lines.append("\n**Today's Process Timings**:")
            for t in tm["timings"][-8:]:
                lines.append(f"- {t['label']}: **{_fmt_duration(t['duration_sec'])}**")

    lines.append("\n**Recommended Next Steps (`Guide Me`)**:")
    for idx, st in enumerate(audit["guide_steps"], 1):
        lines.append(f"{idx}. {st}")

    return "\n".join(lines), actions, "local-engine"


# ── OpenCV Face-Safe & Habit-Aware Polaroid Auto-Framer ───────────────────
def _get_face_cascade():
    """Return a thread-local cv2.CascadeClassifier (OpenCV cascades are not thread-safe)."""
    global _FACE_XML_PATH
    clf = getattr(_FACE_LOCAL, "cascade", None)
    if clf is None:
        import cv2

        with _FACE_LOCK:
            try:
                cv2.ocl.setUseOpenCL(False)
            except Exception:
                pass
            if _FACE_XML_PATH is None:
                _FACE_XML_PATH = os.path.join(cv2.data.haarcascades, "haarcascade_frontalface_default.xml")
        clf = cv2.CascadeClassifier(_FACE_XML_PATH)
        _FACE_LOCAL.cascade = clf
    return clf


def _solve_crop_axis(span0: float, span1: float, center: float, vis_frac: float) -> tuple[float, bool]:
    """Solve offset anchor in [0..1] keeping [span0..span1] inside visible crop window [a*(1-v)..a*(1-v)+v]."""
    if vis_frac >= 0.998:
        return 0.5, True
    slack = 1.0 - vis_frac
    a_upper = span0 / slack
    a_lower = (span1 - vis_frac) / slack
    a_ideal = (center - 0.5 * vis_frac) / slack
    lo_clamped = max(0.0, a_lower)
    hi_clamped = min(1.0, a_upper)
    if lo_clamped <= hi_clamped + 1e-4:
        best_a = max(0.0, min(1.0, max(lo_clamped, min(hi_clamped, a_ideal))))
        return best_a, True
    # Subject spans wider than vis_frac; bias toward keeping top/start edge (e.g. forehead) intact
    head_bias = max(0.0, min(1.0, a_upper))
    return max(0.0, min(1.0, 0.72 * head_bias + 0.28 * a_ideal)), False


def _analyze_single_preview_slot(
    img_path: Path,
    cell_info: dict[str, Any],
    layout_rotate: bool,
    habits: dict[str, dict[str, Any]],
    variant: str,
) -> dict[str, Any]:
    """Compute exact, fast face-safe (mode, rotation, zoom, x, y) in post-rotation DOM coordinates."""
    import cv2
    import numpy as np

    idx = int(cell_info.get("index", 0))
    frame_w = max(1.0, float(cell_info.get("frameW") or 100.0))
    frame_h = max(1.0, float(cell_info.get("frameH") or 120.0))

    default_out = {
        "index": idx,
        "mode": "fill",
        "rotation": 0,
        "zoom": 1.0,
        "x": 0.65 if layout_rotate else 0.5,
        "y": 0.5 if layout_rotate else 0.35,
        "faces": 0,
        "reason": "Default balanced center-upper framing",
    }

    try:
        if not img_path.is_file():
            return default_out
        raw = np.fromfile(str(img_path), dtype=np.uint8)
        bgr = cv2.imdecode(raw, cv2.IMREAD_COLOR)
        if bgr is None or bgr.size == 0:
            return default_out
    except Exception:
        return default_out

    # Thumbnails for layout_rotate=True were saved pre-rotated -90 deg CW (.rotate(-90)),
    # so top-of-head sits at DOM +X. Un-rotate 90 deg CCW so face detection runs upright.
    if layout_rotate:
        work = cv2.rotate(bgr, cv2.ROTATE_90_COUNTERCLOCKWISE)
        upright_frm_w, upright_frm_h = frame_h, frame_w
    else:
        work = bgr
        upright_frm_w, upright_frm_h = frame_w, frame_h

    orig_h, orig_w = work.shape[:2]
    max_side = max(orig_h, orig_w)
    if max_side > 320:
        ds = 320.0 / float(max_side)
        small = cv2.resize(work, (max(32, round(orig_w * ds)), max(32, round(orig_h * ds))), interpolation=cv2.INTER_AREA)
    else:
        small = work

    gray0 = cv2.cvtColor(small, cv2.COLOR_BGR2GRAY)
    cascade = _get_face_cascade()

    best_rot = 0
    best_gray = gray0
    sh0, sw0 = gray0.shape[:2]
    min_f_0 = max(18, int(min(sh0, sw0) * 0.08))
    faces = cascade.detectMultiScale(gray0, scaleFactor=1.10, minNeighbors=5, minSize=(min_f_0, min_f_0))
    if len(faces) == 0:
        # Check rotated orientations only with stricter threshold so patterns don't trigger spurious flips
        best_area = 0.0
        for rot_deg, rot_code in (
            (90, cv2.ROTATE_90_CLOCKWISE),
            (270, cv2.ROTATE_90_COUNTERCLOCKWISE),
            (180, cv2.ROTATE_180),
        ):
            g_rot = cv2.rotate(gray0, rot_code)
            rh, rw = g_rot.shape[:2]
            min_f_r = max(20, int(min(rh, rw) * 0.12))
            f_rot = cascade.detectMultiScale(g_rot, scaleFactor=1.10, minNeighbors=6, minSize=(min_f_r, min_f_r))
            if len(f_rot) > 0:
                area = sum(float(fw * fh) for (_, _, fw, fh) in f_rot) / float(max(1, rw * rh))
                if area > best_area:
                    best_area = area
                    best_rot = rot_deg
                    faces = f_rot
                    best_gray = g_rot

    if best_rot in (90, 270):
        w, h = orig_h, orig_w
    else:
        w, h = orig_w, orig_h
    gw, gh = best_gray.shape[1], best_gray.shape[0]

    aspect_bucket = "square" if abs(w - h) / max(1, max(w, h)) < 0.12 else ("landscape" if w > h else "portrait")
    habit = habits.get(f"{variant}:{aspect_bucket}") or habits.get(f"4x3:{aspect_bucket}") or {}
    learned_zoom = float(habit.get("avg_zoom") or 1.0)
    learned_fit = bool(habit.get("prefer_fit"))

    img_ar = float(w) / max(1.0, float(h))
    frm_ar = float(upright_frm_w) / max(1.0, float(upright_frm_h))
    ar_ratio = max(img_ar / frm_ar, frm_ar / img_ar)

    upright_fill_scale = max(upright_frm_w / max(1.0, float(w)), upright_frm_h / max(1.0, float(h)))
    upright_fit_scale = min(upright_frm_w / max(1.0, float(w)), upright_frm_h / max(1.0, float(h)))
    true_min_zoom = round(max(0.25, min(1.0, upright_fit_scale / max(1e-5, upright_fill_scale))), 2)

    def _vis_window(z: float) -> tuple[float, float]:
        z_eff = max(1.0, z)
        sc_w = float(w) * upright_fill_scale * z_eff
        sc_h = float(h) * upright_fill_scale * z_eff
        return min(1.0, upright_frm_w / max(1.0, sc_w)), min(1.0, upright_frm_h / max(1.0, sc_h))

    mode = "fill"
    zoom = 1.0
    ux = 0.5
    uy = 0.36
    reason = "Center-upper fill"

    if len(faces) > 0:
        fx0 = min(x for (x, y, fw, fh) in faces) / float(gw)
        fy0 = min(y for (x, y, fw, fh) in faces) / float(gh)
        fx1 = max(x + fw for (x, y, fw, fh) in faces) / float(gw)
        fy1 = max(y + fh for (x, y, fw, fh) in faces) / float(gh)
        face_span_x = fx1 - fx0
        face_span_y = fy1 - fy0

        head_top = max(0.0, fy0 - face_span_y * 0.30)
        chin_bot = min(1.0, fy1 + face_span_y * 0.14)
        left_pad = max(0.0, fx0 - face_span_x * 0.14)
        right_pad = min(1.0, fx1 + face_span_x * 0.14)
        fcx = 0.5 * (left_pad + right_pad)
        fcy = 0.5 * (head_top + chin_bot)

        pref_z = 1.0
        if learned_zoom > 1.03:
            pref_z = min(1.22, learned_zoom)
        elif max(face_span_x, face_span_y) < 0.22 and len(faces) == 1:
            pref_z = 1.12

        chosen_z = None
        chosen_ux, chosen_uy = 0.5, 0.36
        for cand_z in ([pref_z, 1.0] if pref_z > 1.01 else [1.0]):
            vx, vy = _vis_window(cand_z)
            ax, ok_x = _solve_crop_axis(left_pad, right_pad, fcx, vx)
            ay, ok_y = _solve_crop_axis(head_top, chin_bot, fcy, vy)
            if ok_x and ok_y:
                chosen_z = round(cand_z, 2)
                chosen_ux, chosen_uy = ax, ay
                break

        if chosen_z is not None and not (ar_ratio >= 1.55 and learned_fit):
            mode = "fill"
            zoom = chosen_z
            ux, uy = chosen_ux, chosen_uy
            reason = f"Face-safe FILL ({len(faces)} face(s), headroom protected)"
        else:
            # Check even with tight face box whether Fill crops any face itself
            vx1, vy1 = _vis_window(1.0)
            ax_t, ok_xt = _solve_crop_axis(fx0, fx1, 0.5 * (fx0 + fx1), vx1)
            ay_t, ok_yt = _solve_crop_axis(max(0.0, fy0 - face_span_y * 0.12), fy1, 0.5 * (fy0 + fy1), vy1)
            if (not ok_xt or not ok_yt) or (ar_ratio >= 1.55 and learned_fit):
                mode = "fit"
                zoom = true_min_zoom
                ux, uy = 0.5, 0.5
                reason = f"Switch to FIT so {len(faces)} face(s) are never cropped"
            else:
                mode = "fill"
                zoom = 1.0
                ux, uy = ax_t, ay_t
                reason = f"Headroom-clamped FILL ({len(faces)} face(s))"
    else:
        edges = np.abs(cv2.Laplacian(best_gray, cv2.CV_32F))
        col_w = edges.sum(axis=0)
        row_w = edges.sum(axis=1)
        tot_w = float(col_w.sum())
        if tot_w > 0:
            ux = float(np.sum(np.arange(gw) * col_w) / tot_w / gw)
            uy = float(np.sum(np.arange(gh) * row_w) / tot_w / gh)
        vx1, vy1 = _vis_window(1.0)
        border_clip_x = 0.0
        border_clip_y = 0.0
        if tot_w > 0:
            if vx1 < 0.85:
                k = max(1, int(gw * ((1.0 - vx1) * 0.45)))
                border_clip_x = float(col_w[:k].sum() + col_w[-k:].sum()) / tot_w
            if vy1 < 0.85:
                k = max(1, int(gh * ((1.0 - vy1) * 0.45)))
                border_clip_y = float(row_w[:k].sum() + row_w[-k:].sum()) / tot_w
        if (ar_ratio >= 1.48 and max(border_clip_x, border_clip_y) >= 0.24) or (ar_ratio >= 1.65 and learned_fit):
            mode = "fit"
            zoom = true_min_zoom
            ux, uy = 0.5, 0.5
            reason = "Wide ratio/edge content -> Fit without border clip"
        else:
            mode = "fill"
            zoom = round(max(1.0, min(1.15, learned_zoom)), 2)
            vx_z, vy_z = _vis_window(zoom)
            ux, _ = _solve_crop_axis(max(0.0, ux - 0.15), min(1.0, ux + 0.15), ux, vx_z)
            uy, _ = _solve_crop_axis(max(0.0, uy - 0.15), min(1.0, uy + 0.15), uy, vy_z)
            reason = "Saliency-centered Fill" + (f" ({best_rot} deg)" if best_rot else "")

    ux = max(0.0, min(1.0, ux))
    uy = max(0.0, min(1.0, uy))
    # Map upright coordinates (ux, uy) back to post-rotation sheet cell coordinates (dom_x, dom_y)
    if layout_rotate:
        dom_x = round(1.0 - uy, 3)
        dom_y = round(ux, 3)
    else:
        dom_x = round(ux, 3)
        dom_y = round(uy, 3)

    return {
        "index": idx,
        "mode": mode,
        "rotation": best_rot,
        "zoom": zoom,
        "x": dom_x,
        "y": dom_y,
        "faces": int(len(faces)),
        "reason": reason,
    }


def _load_habit_lookup() -> dict[str, dict[str, Any]]:
    data = tool_get_learned_habits()
    out: dict[str, dict[str, Any]] = {}
    for h in data.get("polaroid_habits", []):
        if h.get("samples", 0) >= 2:
            out[f"{h['variant']}:{h['aspect_bucket']}"] = {
                "avg_zoom": h["avg_zoom"],
                "prefer_fit": h["preferred_mode"] == "fit",
            }
    return out


def _mask_secret(secret: str) -> str:
    s = (secret or "").strip()
    if len(s) > 12:
        return s[:6] + "..." + s[-4:]
    return "Set" if s else ""


def _config_public_payload(cfg: dict[str, str], include_instructions: bool = False) -> dict[str, Any]:
    key = cfg.get("gemini_api_key") or ""
    tg_tok = cfg.get("telegram_bot_token") or ""
    out: dict[str, Any] = {
        "ok": True,
        "has_api_key": bool(key),
        "api_key_masked": _mask_secret(key),
        "gemini_model": _normalize_gemini_model(cfg.get("gemini_model", "gemini-3.5-flash-lite")),
        "track_moves": cfg.get("track_moves") == "1",
        "auto_assistant": cfg.get("auto_assistant") == "1",
        "wake_word": cfg.get("wake_word") == "1",
        "voice_reply": cfg.get("voice_reply") == "1",
        "custom_instructions": cfg.get("custom_instructions", ""),
        "telegram_enabled": cfg.get("telegram_enabled") == "1",
        "has_telegram_token": bool(tg_tok),
        "telegram_token_masked": _mask_secret(tg_tok),
        "telegram_allowed_chat_ids": cfg.get("telegram_allowed_chat_ids", ""),
        "telegram_notify_all": cfg.get("telegram_notify_all") == "1",
    }
    if include_instructions:
        out["master_instructions"] = _load_master_instructions()
    return out


# ── Flask Blueprint Routes ────────────────────────────────────────────────
@copilot_bp.route("/config", methods=["GET", "POST"])
def route_config():
    if request.method == "GET":
        return jsonify(_config_public_payload(get_config(), include_instructions=True))
    data = request.get_json(silent=True) or {}
    updates: dict[str, Any] = {}
    for k in (
        "gemini_api_key", "gemini_model", "track_moves", "auto_assistant",
        "wake_word", "voice_reply", "custom_instructions",
        "telegram_enabled", "telegram_bot_token", "telegram_allowed_chat_ids", "telegram_notify_all",
    ):
        if k in data:
            val = data[k]
            if k == "gemini_model":
                val = _normalize_gemini_model(str(val or ""))
            updates[k] = val
    cfg = update_config(updates)
    try:
        import telegram_remote
        telegram_remote.sync_worker_state()
    except Exception:
        pass
    return jsonify(_config_public_payload(cfg, include_instructions=False))


@copilot_bp.route("/test-key", methods=["POST"])
def route_test_key():
    """Verify a Gemini API key & model live against generativelanguage.googleapis.com."""
    init_memory_db()
    data = request.get_json(silent=True) or {}
    cfg = get_config()
    api_key = (data.get("gemini_api_key") or cfg.get("gemini_api_key") or "").strip()
    model = _normalize_gemini_model(data.get("gemini_model") or cfg.get("gemini_model") or "gemini-3.5-flash-lite")
    if not api_key:
        return jsonify({"ok": False, "error": "Enter a Gemini API key first."}), 400
    url = f"https://generativelanguage.googleapis.com/v1beta/models/{model}:generateContent?key={api_key}"
    body = json.dumps({"contents": [{"role": "user", "parts": [{"text": "Reply OK"}]}]}).encode("utf-8")
    req = urllib.request.Request(url, data=body, headers={"Content-Type": "application/json"}, method="POST")
    try:
        with urllib.request.urlopen(req, timeout=20) as resp:
            d = json.loads(resp.read().decode("utf-8"))
        txt = ((d.get("candidates") or [{}])[0].get("content") or {}).get("parts", [{}])[0].get("text", "OK")
        return jsonify({"ok": True, "model": model, "reply": txt.strip()[:80]})
    except urllib.error.HTTPError as he:
        err_body = he.read().decode("utf-8", errors="replace")
        return jsonify({"ok": False, "status": he.code, "error": err_body[:300]}), 400
    except Exception as exc:
        return jsonify({"ok": False, "error": str(exc)}), 400


def process_copilot_chat(msg: str, context: dict[str, Any] | None = None, prefix_tag: str = "") -> dict[str, Any]:
    """Shared chat entrypoint for Desktop Copilot, Telegram Bot, and /remote UI."""
    init_memory_db()
    ctx = dict(context or {})
    cfg = get_config()
    ctx.setdefault("track_moves", cfg.get("track_moves") == "1")
    ctx.setdefault("auto_assistant", cfg.get("auto_assistant") == "1")

    with _MEM_LOCK:
        with _connect_mem() as conn:
            hist = [
                dict(r)
                for r in conn.execute(
                    "SELECT role, content FROM chat_history ORDER BY id DESC LIMIT 8"
                ).fetchall()
            ][::-1]

    api_key = (cfg.get("gemini_api_key") or "").strip()
    model = _normalize_gemini_model(cfg.get("gemini_model") or "gemini-3.5-flash-lite")
    reply_text = ""
    actions: list[dict] = []
    engine = "local-engine"
    gemini_note = ""

    resolved_msg, from_step = _resolve_numbered_followup(msg, hist)
    effective_msg = (
        f"User selected step {msg.strip()}: {resolved_msg}. Call trigger_workflow to execute it."
        if from_step else msg
    )
    direct_act, _ = _match_command_action(resolved_msg, from_step=from_step, history=hist)

    if api_key and direct_act is None:
        failover_models = [model] + [
            m for m in ("gemini-3.5-flash-lite", "gemini-3.1-flash-lite-preview", "gemini-flash-latest") if m != model
        ]
        last_err = ""
        for idx, cand_m in enumerate(failover_models):
            try:
                reply_text, actions, engine = _call_gemini_rest(api_key, cand_m, effective_msg, hist, ctx)
                break
            except urllib.error.HTTPError as he:
                last_err = f"HTTP {he.code}"
                log.warning("Gemini (%s) %s", cand_m, last_err)
                if he.code in (404, 429, 500, 503) and idx + 1 < len(failover_models):
                    time.sleep(0.35)
                    continue
                break
            except Exception as exc:
                last_err = str(exc)
                log.warning("Gemini (%s) error: %s", cand_m, last_err)
                if idx + 1 < len(failover_models):
                    time.sleep(0.35)
                    continue
                break
        if not reply_text and last_err:
            gemini_note = f"Gemini {last_err} across fallback models — used Local Engine fallback."

    if not reply_text:
        reply_text, actions, engine = _run_local_agent_engine(msg, ctx, history=hist)
        if gemini_note:
            reply_text = f"> *{gemini_note}*\n\n{reply_text}"

    stored_user = f"{prefix_tag} {msg}".strip() if prefix_tag else msg
    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    with _MEM_LOCK:
        with _connect_mem() as conn:
            conn.execute(
                "INSERT INTO chat_history(role, content, engine, actions_json, created_at) VALUES ('user', ?, '', '[]', ?)",
                (stored_user, now),
            )
            conn.execute(
                "INSERT INTO chat_history(role, content, engine, actions_json, created_at) VALUES ('assistant', ?, ?, ?, ?)",
                (reply_text, engine, json.dumps(actions, ensure_ascii=False), now),
            )
            conn.commit()

    return {
        "ok": True,
        "reply": reply_text,
        "engine": engine,
        "actions": actions,
        "auto_assistant": cfg.get("auto_assistant") == "1",
    }


@copilot_bp.route("/chat", methods=["POST"])
def route_chat():
    data = request.get_json(silent=True) or {}
    msg = (data.get("message") or "").strip()
    if not msg:
        return jsonify({"error": "Message is required."}), 400
    return jsonify(process_copilot_chat(msg, context=data.get("context") or {}))


@copilot_bp.route("/history", methods=["GET", "DELETE"])
def route_history():
    init_memory_db()
    with _MEM_LOCK:
        with _connect_mem() as conn:
            if request.method == "DELETE":
                conn.execute("DELETE FROM chat_history")
                conn.commit()
                return jsonify({"ok": True})
            rows = [
                dict(r)
                for r in conn.execute("SELECT id, role, content, engine, actions_json, created_at FROM chat_history ORDER BY id DESC LIMIT 40").fetchall()
            ][::-1]
    return jsonify({"ok": True, "messages": rows})


@copilot_bp.route("/audit", methods=["GET"])
def route_audit():
    return jsonify(tool_audit_base_folder(request.args.get("base_folder", "")))


@copilot_bp.route("/timings", methods=["GET"])
def route_timings():
    return jsonify(tool_get_process_timings(request.args.get("date", "")))


@copilot_bp.route("/habits", methods=["GET", "DELETE"])
def route_habits():
    init_memory_db()
    if request.method == "DELETE":
        with _MEM_LOCK:
            with _connect_mem() as conn:
                conn.execute("DELETE FROM polaroid_habits")
                conn.execute("DELETE FROM behavior_events")
                conn.commit()
        return jsonify({"ok": True})
    return jsonify(tool_get_learned_habits())


@copilot_bp.route("/track-move", methods=["POST"])
def route_track_move():
    data = request.get_json(silent=True) or {}
    cfg = get_config()
    if cfg.get("track_moves") != "1":
        return jsonify({"ok": True, "tracked": False})
    record_behavior_event(
        category=str(data.get("category") or "ui"),
        action=str(data.get("action") or "action"),
        folder=str(data.get("folder") or ""),
        detail=data.get("detail") or {},
        polaroid_samples=data.get("polaroid_samples") or [],
    )
    return jsonify({"ok": True, "tracked": True})


@copilot_bp.route("/polaroid-analyze", methods=["POST"])
def route_polaroid_analyze():
    """Analyze current Polaroid preview board thumbnails in parallel for face-safe placement."""
    import polaroid_tool

    data = request.get_json(silent=True) or {}
    task_id = str(data.get("task_id") or "")
    layout_name = str(data.get("layout") or "")
    cells = data.get("cells") or []

    with polaroid_tool._preview_lock:
        pv_entry = dict(polaroid_tool._preview_data.get(task_id) or {})
        tmp_dir = polaroid_tool._preview_tmp_dirs.get(task_id)

    pv_layout = pv_entry.get("layout") if isinstance(pv_entry.get("layout"), dict) else {}
    if not layout_name:
        layout_name = str(pv_entry.get("layout_key") or "4x3_polaroid_18")
    if "rotate" in pv_layout:
        layout_rotate = bool(pv_layout["rotate"])
    elif "rotate" in data and data.get("rotate") is not None:
        layout_rotate = bool(data.get("rotate"))
    else:
        layout_rotate = layout_name.split("_")[0].lower() in ("4x3", "3x2", "magnet")

    variant = str(data.get("variant") or (layout_name.split("_")[0].lower() if "_" in layout_name else "4x3")).lower()
    habits = _load_habit_lookup()
    if not tmp_dir or not Path(tmp_dir).is_dir():
        return jsonify({"ok": False, "error": "Active Polaroid preview thumbnails not found."}), 404

    tmp_path = Path(tmp_dir)
    t0 = time.perf_counter()
    results: list[dict[str, Any]] = [{} for _ in cells]

    def _job(pos: int, c: dict[str, Any]) -> None:
        tname = Path(str(c.get("thumb_name") or "")).name
        p = tmp_path / tname
        try:
            results[pos] = _analyze_single_preview_slot(p, c, layout_rotate, habits, variant)
        except Exception as exc:
            log.warning("Polaroid analyze slot %s failed: %s", pos, exc)
            results[pos] = {
                "index": int(c.get("index", pos)),
                "mode": "fill",
                "rotation": 0,
                "zoom": 1.0,
                "x": 0.65 if layout_rotate else 0.5,
                "y": 0.5 if layout_rotate else 0.35,
                "faces": 0,
                "reason": "Fallback balanced framing",
            }

    with ThreadPoolExecutor(max_workers=min(8, max(1, len(cells)))) as pool:
        futures = [pool.submit(_job, i, c) for i, c in enumerate(cells)]
        for f in futures:
            f.result()

    return jsonify({
        "ok": True,
        "layout_rotate": layout_rotate,
        "elapsed_ms": round((time.perf_counter() - t0) * 1000, 1),
        "placements": results,
    })


@copilot_bp.route("/fs/inspect", methods=["GET"])
def route_fs_inspect():
    return jsonify(tool_inspect_base_folder(request.args.get("subfolder", "")))


@copilot_bp.route("/fs/move-wa-filled", methods=["POST"])
def route_move_wa_filled():
    data = request.get_json(silent=True) or {}
    res = tool_move_filled_wa_orders(
        src_folder=str(data.get("src_folder") or ""),
        dest_folder=str(data.get("dest_folder") or ""),
        hint=str(data.get("hint") or ""),
    )
    return jsonify(res), (200 if res.get("ok") else 400)


@copilot_bp.route("/fs/move-4x6-pdfs", methods=["POST"])
def route_move_4x6_pdfs():
    data = request.get_json(silent=True) or {}
    hint = str(data.get("hint") or "")
    include_all = bool(data.get("include_all")) or (" all " in f" {hint.lower()} ")
    res = tool_move_4x6_pdfs(
        src_folder=str(data.get("src_folder") or ""),
        dest_folder=str(data.get("dest_folder") or ""),
        hint=hint,
        include_all=include_all,
    )
    return jsonify(res), (200 if res.get("ok") else 400)


@copilot_bp.route("/capabilities", methods=["GET"])
def route_capabilities():
    return jsonify(tool_discover_capabilities())


@copilot_bp.route("/flipkart/process-local-csv", methods=["POST"])
def route_process_local_fk_csv():
    data = request.get_json(silent=True) or {}
    res = tool_process_flipkart_local_csv(str(data.get("csv_path") or ""))
    return jsonify(res), (200 if res.get("ok") else 400)


@copilot_bp.route("/create-shipping-labels", methods=["POST"])
def route_create_shipping_labels():
    data = request.get_json(silent=True) or {}
    res = tool_create_shipping_labels(
        platform=str(data.get("platform") or "all"),
        hint=str(data.get("hint") or ""),
    )
    return jsonify(res), (200 if res.get("ok") else 400)
