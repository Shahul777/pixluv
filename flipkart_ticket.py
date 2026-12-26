import json
import logging
import math
import os
import queue
import re
import sqlite3
import threading
import time
from pathlib import Path

from flask import Blueprint, Response, jsonify, request

from db import log_activity

flipkart_ticket_bp = Blueprint("flipkart_ticket", __name__)
log = logging.getLogger("flipkart_ticket")
log.setLevel(logging.INFO)
if not log.handlers:
    _h = logging.StreamHandler()
    _h.setFormatter(logging.Formatter("%(asctime)s %(name)s %(message)s"))
    log.addHandler(_h)

BROWSER_DATA_DIR = Path(__file__).parent / ".flipkart_browser_data"
TICKET_NODE = "I_WANT_TO_VERIFY_MY_CUSTOMIZED_ORDER_S_DETAILS"
TICKET_PAGE_URL = ("https://seller.flipkart.com/index.html"
                   f"#dashboard/assistance/node/{TICKET_NODE}")

EMPTY_ORDER_FILENAME = "flipkart_EmptyOrder.txt"
RAISED_FILENAME = "ticketRaised.txt"

TICKET_BATCH_SIZE = 5
TICKET_DESCRIPTION_SUFFIX = (
    "without customer details I cant make the product ..please make MP cancellation soon .."
    "I might travelling to Abroad and may be unable to pic the calls..if I am not reachable "
    "via phone call please cancel the orders immediately.to not to get affect my metrics"
)

TICKET_DB_DIR = Path(os.environ.get("FLIPKART_TICKETS_DIR", r"C:\flipkartTickets"))
TICKET_DB_PATH = TICKET_DB_DIR / "flipkart_tickets.db"
_db_lock = threading.Lock()

LOGIN_TIMEOUT_SEC = 300
DELAY_BETWEEN_TICKETS_SEC = 2

_ORDER_ID_RE = re.compile(r"^OD\d{6,}$", re.IGNORECASE)
_TICKET_ID_RE = re.compile(r"\bIN\d{15,}\b")

# ── Progress infrastructure ─────────────────────────────────────────
_pq: dict[str, queue.Queue] = {}
_pq_lock = threading.Lock()
_stop_flags: dict[str, bool] = {}
_active_task: str | None = None

# ── Single Playwright worker thread ─────────────────────────────────
_jobs: queue.Queue = queue.Queue()
_worker_lock = threading.Lock()
_worker_thread: threading.Thread | None = None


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


# ── flipkart_EmptyOrder.txt / ticketRaised.txt ───────────────────────────────

def read_empty_order_ids(ship: Path) -> list[str]:
    """Unique Flipkart order IDs (OD…) from flipkart_EmptyOrder.txt, in file order."""
    path = ship / EMPTY_ORDER_FILENAME
    ids: list[str] = []
    seen: set[str] = set()
    for line in path.read_text(encoding="utf-8", errors="replace").splitlines():
        line = line.strip()
        if not line or line.startswith("#"):
            continue
        oid = line.split("|", 1)[0].strip().strip("'").upper()
        if _ORDER_ID_RE.match(oid) and oid not in seen:
            seen.add(oid)
            ids.append(oid)
    return ids


def _read_raised_ids(ship: Path) -> set[str]:
    path = ship / RAISED_FILENAME
    if not path.is_file():
        return set()
    raised = set()
    for line in path.read_text(encoding="utf-8", errors="replace").splitlines():
        line = line.strip()
        if line and not line.startswith("#"):
            raised.add(line.split("|", 1)[0].strip().upper())
    return raised


def _append_raised(ship: Path, order_id: str, ticket_id: str):
    path = ship / RAISED_FILENAME
    is_new = not path.exists() or path.stat().st_size == 0
    with open(path, "a", encoding="utf-8") as f:
        if is_new:
            f.write("# Flipkart tickets raised for empty orders\n")
            f.write("# Format: OrderID | TicketID | RaisedAt\n")
        f.write(f"{order_id} | {ticket_id or '-'} | "
                f"{time.strftime('%Y-%m-%d %H:%M:%S')}\n")


# ── Common Ticket DB (C:\flipkartTickets\flipkart_tickets.db) ───────

def _connect_ticket_db() -> sqlite3.Connection:
    TICKET_DB_DIR.mkdir(parents=True, exist_ok=True)
    conn = sqlite3.connect(str(TICKET_DB_PATH), timeout=15, check_same_thread=False)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA journal_mode=WAL")
    conn.execute("PRAGMA synchronous=NORMAL")
    return conn


def init_ticket_db() -> None:
    """Create C:\\flipkartTickets\\flipkart_tickets.db schema if not present."""
    with _db_lock:
        with _connect_ticket_db() as conn:
            conn.execute(
                """
                CREATE TABLE IF NOT EXISTS flipkart_tickets (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    order_id TEXT NOT NULL,
                    order_id_4 TEXT NOT NULL DEFAULT '',
                    ticket_id TEXT NOT NULL DEFAULT '',
                    buyer_name TEXT NOT NULL DEFAULT '',
                    quantity TEXT NOT NULL DEFAULT '',
                    product TEXT NOT NULL DEFAULT '',
                    batch_order_ids TEXT NOT NULL DEFAULT '',
                    batch_size INTEGER NOT NULL DEFAULT 1,
                    ship_folder TEXT NOT NULL DEFAULT '',
                    description TEXT NOT NULL DEFAULT '',
                    raised_at TEXT NOT NULL,
                    UNIQUE(order_id, ticket_id)
                )
                """
            )
            conn.execute("CREATE INDEX IF NOT EXISTS idx_ft_order_id ON flipkart_tickets(order_id)")
            conn.execute("CREATE INDEX IF NOT EXISTS idx_ft_order_id_4 ON flipkart_tickets(order_id_4)")
            conn.execute("CREATE INDEX IF NOT EXISTS idx_ft_ticket_id ON flipkart_tickets(ticket_id)")
            conn.execute("CREATE INDEX IF NOT EXISTS idx_ft_raised_at ON flipkart_tickets(raised_at DESC)")
            conn.commit()


def _extract_order_id_4(order_id: str, folder_hint: str = "") -> str:
    """Extract 4-digit identifier (from folder_key if available, else last 4 digits of OD ID)."""
    m_f = re.search(r"-(\d{4})(?:[-_]|$)", folder_hint or "")
    if m_f:
        return m_f.group(1)
    digits = re.sub(r"\D", "", order_id or "")
    return digits[-4:] if len(digits) >= 4 else digits


def read_empty_order_details(ship: Path) -> dict[str, dict]:
    """Parse optional Buyer / Qty / Product / Folder metadata for each OD... ID in flipkart_EmptyOrder.txt."""
    details: dict[str, dict] = {}
    path = ship / EMPTY_ORDER_FILENAME
    if path.is_file():
        for line in path.read_text(encoding="utf-8", errors="replace").splitlines():
            line = line.strip()
            if not line or line.startswith("#"):
                continue
            parts = [p.strip() for p in line.split("|")]
            oid = parts[0].strip("'").upper()
            if not _ORDER_ID_RE.match(oid):
                continue
            buyer = parts[1] if len(parts) > 1 else ""
            qty = parts[2] if len(parts) > 2 else ""
            product = parts[3] if len(parts) > 3 else ""
            folder_key = parts[4] if len(parts) > 4 else ""
            details[oid] = {
                "order_id": oid,
                "order_id_4": _extract_order_id_4(oid, folder_key),
                "buyer_name": buyer,
                "quantity": qty,
                "product": product,
                "folder_key": folder_key,
            }

    # Enrich from Flipkart_Orders_Report.txt if present and any fields are missing
    try:
        from flipkart_orders import read_report_entries
        for cand_dir in (ship, ship.parent):
            entries = read_report_entries(cand_dir)
            if not entries:
                continue
            for e in entries:
                oid = str(e.get("order_id") or "").strip().strip("'").upper()
                if oid in details:
                    d = details[oid]
                    if not d["buyer_name"]:
                        d["buyer_name"] = str(e.get("buyer_name") or "").strip()
                    if not d["quantity"]:
                        d["quantity"] = str(e.get("quantity") or "").strip()
                    if not d["product"]:
                        d["product"] = str(e.get("product") or "").strip()
                    if not d["folder_key"]:
                        d["folder_key"] = str(e.get("folder_key") or "").strip()
                    if e.get("digits"):
                        d["order_id_4"] = str(e["digits"]).strip()
            break
    except Exception:
        pass

    return details


def _save_ticket_batch_to_db(
    batch: list[str],
    ticket_id: str,
    ship: Path,
    details_map: dict[str, dict],
    description: str,
) -> None:
    """Persist all order IDs in a raised batch along with their ticket number into C:\\flipkartTickets\\flipkart_tickets.db."""
    try:
        init_ticket_db()
        raised_at = time.strftime("%Y-%m-%d %H:%M:%S")
        batch_str = ", ".join(batch)
        tid = (ticket_id or "").strip()
        ship_str = str(ship)
        with _db_lock:
            with _connect_ticket_db() as conn:
                for oid in batch:
                    meta = details_map.get(oid) or {}
                    conn.execute(
                        """
                        INSERT INTO flipkart_tickets (
                            order_id, order_id_4, ticket_id, buyer_name, quantity, product,
                            batch_order_ids, batch_size, ship_folder, description, raised_at
                        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                        ON CONFLICT(order_id, ticket_id) DO UPDATE SET
                            buyer_name = CASE WHEN excluded.buyer_name != '' THEN excluded.buyer_name ELSE flipkart_tickets.buyer_name END,
                            quantity = CASE WHEN excluded.quantity != '' THEN excluded.quantity ELSE flipkart_tickets.quantity END,
                            product = CASE WHEN excluded.product != '' THEN excluded.product ELSE flipkart_tickets.product END,
                            batch_order_ids = excluded.batch_order_ids,
                            batch_size = excluded.batch_size,
                            ship_folder = excluded.ship_folder,
                            description = excluded.description,
                            raised_at = excluded.raised_at
                        """,
                        (
                            oid,
                            meta.get("order_id_4") or _extract_order_id_4(oid),
                            tid,
                            meta.get("buyer_name", ""),
                            meta.get("quantity", ""),
                            meta.get("product", ""),
                            batch_str,
                            len(batch),
                            ship_str,
                            description,
                            raised_at,
                        ),
                    )
                conn.commit()
    except Exception as exc:
        log.error("Failed to save ticket batch %s (ticket %s) to %s: %s",
                  batch, ticket_id, TICKET_DB_PATH, exc)


def search_ticket_db(query: str = "", limit: int = 50) -> dict:
    """Search raised tickets by Order ID (full OD..., partial digits, or 4-digit), Ticket ID (IN...), or Buyer Name."""
    init_ticket_db()
    q = (query or "").strip()
    lim = max(1, min(200, int(limit or 50)))
    with _db_lock:
        with _connect_ticket_db() as conn:
            stats = conn.execute(
                "SELECT COUNT(*) AS total_orders, COUNT(DISTINCT NULLIF(ticket_id, '')) AS total_tickets FROM flipkart_tickets"
            ).fetchone()
            if q:
                like = f"%{q}%"
                rows = [
                    dict(r)
                    for r in conn.execute(
                        """
                        SELECT id, order_id, order_id_4, ticket_id, buyer_name, quantity, product,
                               batch_order_ids, batch_size, ship_folder, description, raised_at
                        FROM flipkart_tickets
                        WHERE order_id LIKE ? COLLATE NOCASE
                           OR order_id_4 = ?
                           OR ticket_id LIKE ? COLLATE NOCASE
                           OR buyer_name LIKE ? COLLATE NOCASE
                        ORDER BY id DESC
                        LIMIT ?
                        """,
                        (like, q, like, like, lim),
                    ).fetchall()
                ]
            else:
                rows = [
                    dict(r)
                    for r in conn.execute(
                        """
                        SELECT id, order_id, order_id_4, ticket_id, buyer_name, quantity, product,
                               batch_order_ids, batch_size, ship_folder, description, raised_at
                        FROM flipkart_tickets
                        ORDER BY id DESC
                        LIMIT ?
                        """,
                        (lim,),
                    ).fetchall()
                ]
    return {
        "ok": True,
        "query": q,
        "db_path": str(TICKET_DB_PATH),
        "total_orders": int(stats["total_orders"] or 0) if stats else 0,
        "total_tickets": int(stats["total_tickets"] or 0) if stats else 0,
        "count": len(rows),
        "results": rows,
    }


# ── Browser helpers (only called on the worker thread) ──────────────


class PersistentBrowser:

    def __init__(self, data_dir: Path = BROWSER_DATA_DIR, extra_args=()):
        self.data_dir = Path(data_dir)
        self.extra_args = list(extra_args)
        self.pw = None
        self.context = None

    def page(self):
        """Return a usable page, relaunching the browser if it was closed."""
        if self.context is not None:
            try:
                pages = [p for p in self.context.pages if not p.is_closed()]
                return pages[0] if pages else self.context.new_page()
            except Exception:
                self.close()

        from playwright.sync_api import sync_playwright

        self.data_dir.mkdir(parents=True, exist_ok=True)

        self.pw = sync_playwright().start()
        last_exc = None
        # Fall back to the installed Edge when Playwright's Chromium is missing
        for channel in ("chromium", "msedge"):
            try:
                self.context = self.pw.chromium.launch_persistent_context(
                    user_data_dir=str(self.data_dir),
                    headless=False,
                    viewport={"width": 1400, "height": 900},
                    args=[
                        "--disable-blink-features=AutomationControlled",
                        "--no-first-run",
                        "--no-default-browser-check",
                        *self.extra_args
                    ],
                    ignore_default_args=["--enable-automation"],
                    channel=channel,
                )
                break
            except Exception as exc:
                last_exc = exc
                log.warning("Could not launch %s: %s", channel,
                            str(exc).splitlines()[0])
        else:
            self.close()
            raise last_exc
        log.info("Flipkart browser launched (profile %s)", self.data_dir)
        pages = self.context.pages
        return pages[0] if pages else self.context.new_page()

    def new_page(self):
        self.page()
        return self.context.new_page()

    def close(self):
        for obj, fn in ((self.context, "close"), (self.pw, "stop")):
            if obj is not None:
                try:
                    getattr(obj, fn)()
                except Exception:
                    pass
        self.context = None
        self.pw = None


def _raise_ticket_btn(page):
    return page.locator("button:has-text('Raise Ticket'), "
                        "[role='button']:has-text('Raise Ticket')").first


def _proceed_btn(page):
    return page.locator("button:has-text('Proceed')").first


def _ticket_ids(page) -> set[str]:
    try:
        return set(_TICKET_ID_RE.findall(page.inner_text("body")))
    except Exception:
        return set()


def _poll_new_ticket_id(page, known_ids: set[str], timeout: float = 10.0) -> str:
    """Poll the page body until a new IN... ticket ID appears."""
    deadline = time.time() + timeout
    while time.time() < deadline:
        new_ids = _ticket_ids(page) - known_ids
        if new_ids:
            return sorted(new_ids)[-1]
        time.sleep(0.5)
    return ""


def _open_ticket_page(page, q, task_id) -> bool:
    """Open the ticket help page, waiting for the user to log in if needed."""
    try:
        page.goto(TICKET_PAGE_URL, wait_until="domcontentloaded", timeout=30000)
    except Exception as exc:
        log.warning("Navigation issue: %s", exc)

    asked_login = False
    deadline = time.time() + LOGIN_TIMEOUT_SEC
    while time.time() < deadline:
        if _is_stopped(task_id):
            return False
        try:
            _raise_ticket_btn(page).wait_for(state="visible", timeout=6000)
            return True
        except Exception:
            pass
        try:
            # Logged in but landed elsewhere in the dashboard (e.g. after login)
            if "#dashboard" in page.url and TICKET_NODE not in page.url:
                page.goto(TICKET_PAGE_URL, wait_until="domcontentloaded",
                          timeout=30000)
        except Exception:
            pass
        if not asked_login:
            asked_login = True
            _emit(q, stage="login", pct=0, done=False, needs_login=True,
                  detail="Please log in to Flipkart Seller Hub in the browser window...")
    return False


def _ticket_form(page):
    """The 'Fill Details' drawer (innermost element holding title + Proceed)."""
    form = page.locator(
        "xpath=//*[.//*[text()[contains(., 'Fill Details')]]"
        " and .//button[contains(., 'Proceed')]]").last
    try:
        form.wait_for(state="visible", timeout=3000)
        return form
    except Exception:
        return page


def _find_field(scope, label: str, tags: tuple[str, ...]):
    """First input-like element that follows the given form label, or None."""
    label_xp = f"xpath=.//*[text()[starts-with(normalize-space(), '{label}')]]"
    for tag in tags:
        field = scope.locator(f"{label_xp}/following::{tag}[1]").first
        try:
            field.wait_for(state="visible", timeout=3000)
            return field
        except Exception:
            continue
    return None


def _field_value(field) -> str:
    try:
        return field.evaluate(
            "el => ('value' in el ? el.value : el.innerText) || ''").strip()
    except Exception:
        return ""


def _blur(field):
    """Commit the value the way a user leaving the field would."""
    try:
        field.dispatch_event("change")
        field.evaluate("el => el.blur()")
    except Exception:
        pass


def _fill_field(scope, label: str, tags: tuple[str, ...], value: str,
                type_keys: bool = False) -> bool:
    field = _find_field(scope, label, tags)
    if field is None:
        return False
    field.click()
    field.fill("")
    if type_keys:
        field.press_sequentially(value, delay=40)
    else:
        field.fill(value)
    _blur(field)
    actual = re.sub(r"\s+", " ", _field_value(field)).strip()
    expected = re.sub(r"\s+", " ", value).strip()
    return actual == expected


def _click_blank(form):
    """Click an empty spot of the form (its title) so Flipkart validates the
    fields and enables Proceed - same as the user clicking on blank space."""
    title = form.locator(
        "xpath=.//*[text()[normalize-space()='Fill Details']]").first
    try:
        title.click(timeout=2000)
    except Exception:
        pass


def _is_enabled(btn) -> bool:
    try:
        return (btn.is_enabled()
                and (btn.get_attribute("aria-disabled") or "").lower() != "true")
    except Exception:
        return False


def _wait_enabled(form, btn, timeout: float) -> bool:
    deadline = time.time() + timeout
    while time.time() < deadline:
        _click_blank(form)
        time.sleep(0.6)
        if _is_enabled(btn):
            return True
    return False


def _visible_error_text(page) -> str:
    loc = page.locator("[class*='error' i]:visible, [role='alert']:visible")
    try:
        for i in range(min(loc.count(), 5)):
            txt = (loc.nth(i).inner_text(timeout=1000) or "").strip()
            if txt:
                return txt[:200]
    except Exception:
        pass
    return ""


def _close_form(page):
    try:
        cancel = page.locator("button:has-text('Cancel')").first
        if cancel.is_visible():
            cancel.click()
            time.sleep(0.5)
    except Exception:
        pass


def _build_batch_payload(batch: list[str]) -> tuple[str, str]:
    """Return (order_id_field_value, description_field_value) for up to 5 orders."""
    order_ids_str = ", ".join(batch)
    desc_str = f"{order_ids_str}\n{TICKET_DESCRIPTION_SUFFIX}"
    return order_ids_str, desc_str


def _raise_one(
    page,
    order_ids: list[str] | str,
    seen_ticket_ids: set[str] | None = None,
) -> tuple[bool, str, str]:
    """Raise one ticket for a batch of up to 5 order IDs. Returns (ok, ticket_id, error)."""
    batch = [order_ids] if isinstance(order_ids, str) else list(order_ids)
    order_ids_str, desc_str = _build_batch_payload(batch)

    btn = _raise_ticket_btn(page)
    try:
        btn.wait_for(state="visible", timeout=8000)
    except Exception:
        page.goto(TICKET_PAGE_URL, wait_until="domcontentloaded", timeout=30000)
        page.reload(wait_until="domcontentloaded", timeout=30000)
        btn.wait_for(state="visible", timeout=20000)

    before = _ticket_ids(page)
    if seen_ticket_ids:
        before |= seen_ticket_ids

    btn.scroll_into_view_if_needed()
    btn.click()

    proceed = _proceed_btn(page)
    try:
        proceed.wait_for(state="visible", timeout=15000)
    except Exception:
        return False, "", "Ticket form did not open"

    form = _ticket_form(page)

    desc_tags = ("textarea", "*[@contenteditable='true']")
    oid_tags = ("input", "textarea")
    if not _fill_field(form, "Description", desc_tags, desc_str):
        _close_form(page)
        return False, "", "Could not fill the Description field"
    if not _fill_field(form, "Order ID", oid_tags, order_ids_str):
        _close_form(page)
        return False, "", "Could not fill the Order ID field"

    # Proceed stays disabled until the form is validated by clicking blank space
    if not _wait_enabled(form, proceed, 8):
        # Some validators only react to real keystrokes – type both fields again
        _fill_field(form, "Description", desc_tags, desc_str, type_keys=True)
        _fill_field(form, "Order ID", oid_tags, order_ids_str, type_keys=True)
        if not _wait_enabled(form, proceed, 12):
            err = _visible_error_text(page) or "Proceed button stayed disabled"
            _close_form(page)
            return False, "", err

    # Primary capture: sniff the create-ticket network response for an IN... ID
    captured_ids: list[str] = []

    def _on_response(resp):
        try:
            if resp.request.method not in ("POST", "PUT"):
                return
            if resp.status < 200 or resp.status >= 300:
                return
            ctype = (resp.headers.get("content-type") or "").lower()
            if "json" not in ctype and "text" not in ctype:
                return
            body = resp.text()
            for tid in _TICKET_ID_RE.findall(body):
                if tid not in before and tid not in captured_ids:
                    captured_ids.append(tid)
        except Exception:
            pass

    page.on("response", _on_response)
    try:
        proceed.click()
        try:
            proceed.wait_for(state="hidden", timeout=30000)
        except Exception:
            err = _visible_error_text(page) or "Form was not submitted after Proceed"
            _close_form(page)
            return False, "", err

        if not captured_ids:
            time.sleep(1.0)
    finally:
        page.remove_listener("response", _on_response)

    ticket_id = captured_ids[-1] if captured_ids else ""

    # Fallback 1: poll the current page DOM (catches toast or auto-refreshed list)
    if not ticket_id:
        ticket_id = _poll_new_ticket_id(page, before, timeout=6.0)

    # Fallback 2: reload and poll until the async ticket list finishes rendering
    if not ticket_id:
        try:
            page.reload(wait_until="domcontentloaded", timeout=30000)
            _raise_ticket_btn(page).wait_for(state="visible", timeout=20000)
            ticket_id = _poll_new_ticket_id(page, before, timeout=10.0)
        except Exception:
            pass

    if ticket_id and seen_ticket_ids is not None:
        seen_ticket_ids.add(ticket_id)

    return True, ticket_id, ""


# ── Task runner (worker thread) ────────────────────────────────────

def _run_tickets(browser: PersistentBrowser, ship: Path, task_id: str):
    q = _get_q(task_id)
    if q is None:
        return
    t0 = time.perf_counter()

    order_ids = read_empty_order_ids(ship)
    details_map = read_empty_order_details(ship)
    already = _read_raised_ids(ship)
    pending = [o for o in order_ids if o not in already]
    skipped = len(order_ids) - len(pending)

    results = [{"order_id": o, "status": "skipped",
                "reason": f"Already in {RAISED_FILENAME}"}
               for o in order_ids if o in already]

    if not pending:
        _emit(q, stage="done", pct=100, done=True,
              detail="No new orders to raise tickets for.",
              result={"total": len(order_ids), "raised": 0, "failed": 0,
                      "skipped": skipped, "orders": results})
        return

    _emit(q, stage="browser", pct=1, done=False, detail="Opening browser...")
    try:
        page = browser.page()
    except Exception as exc:
        _emit(q, stage="error", pct=0, done=True,
              error=f"Failed to launch browser: {exc}")
        return

    _emit(q, stage="login", pct=3, done=False,
          detail="Opening Flipkart Seller Hub ticket page...")
    if not _open_ticket_page(page, q, task_id):
        if _is_stopped(task_id):
            _emit(q, stage="stopped", pct=0, done=True, detail="Stopped by user.")
        else:
            _emit(q, stage="error", pct=0, done=True,
                  error="Could not reach the ticket page (login timeout?).")
        return

    raised = failed = 0
    tickets_raised = tickets_failed = 0
    batches = [pending[i:i + TICKET_BATCH_SIZE] for i in range(0, len(pending), TICKET_BATCH_SIZE)]
    total_tickets = len(batches)
    seen_ticket_ids: set[str] = set()

    for bi, batch in enumerate(batches):
        if _is_stopped(task_id):
            break
        batch_label = ", ".join(batch)
        _emit(q, stage="raise", pct=5 + int(bi / total_tickets * 93), done=False,
              detail=f"Raising ticket {bi + 1}/{total_tickets} ({len(batch)} orders): {batch_label}")
        try:
            ok, ticket_id, err = _raise_one(page, batch, seen_ticket_ids=seen_ticket_ids)
        except Exception as exc:
            ok, ticket_id, err = False, "", str(exc).splitlines()[0][:200]
            try:
                _close_form(page)
            except Exception:
                pass

        if ok:
            tickets_raised += 1
            raised += len(batch)
            _, batch_desc = _build_batch_payload(batch)
            _save_ticket_batch_to_db(batch, ticket_id, ship, details_map, batch_desc)
            for oid in batch:
                _append_raised(ship, oid, ticket_id)
                results.append({"order_id": oid, "status": "raised", "ticket_id": ticket_id})
            ui_entry = {
                "order_id": batch_label,
                "count": len(batch),
                "ticket_num": bi + 1,
                "ticket_total": total_tickets,
                "status": "raised",
                "ticket_id": ticket_id,
            }
        else:
            tickets_failed += 1
            failed += len(batch)
            for oid in batch:
                results.append({"order_id": oid, "status": "failed", "reason": err})
            ui_entry = {
                "order_id": batch_label,
                "count": len(batch),
                "ticket_num": bi + 1,
                "ticket_total": total_tickets,
                "status": "failed",
                "reason": err,
            }
        log.info("Ticket %d/%d (%d orders: %s) → %s", bi + 1, total_tickets, len(batch), batch_label, ui_entry)
        _emit(q, stage="raise", pct=5 + int((bi + 1) / total_tickets * 93), done=False,
              detail=f"Ticket {bi + 1}/{total_tickets}: {ui_entry['status']}", order=ui_entry)
        time.sleep(DELAY_BETWEEN_TICKETS_SEC)

    elapsed = round(time.perf_counter() - t0, 1)
    log_activity("flipkart_ticket", "raise_tickets", json.dumps({
        "ship_folder": str(ship), "raised": raised, "failed": failed,
        "tickets_raised": tickets_raised, "tickets_failed": tickets_failed,
        "skipped": skipped, "elapsed": elapsed,
    }))
    result = {"total": len(order_ids), "raised": raised, "failed": failed,
              "tickets_raised": tickets_raised, "tickets_failed": tickets_failed,
              "ticket_batches": total_tickets,
              "skipped": skipped, "elapsed": elapsed, "orders": results,
              "file": str(ship / RAISED_FILENAME),
              "db_path": str(TICKET_DB_PATH)}
    if _is_stopped(task_id):
        _emit(q, stage="stopped", pct=0, done=True,
              detail="Stopped by user.", result=result)
    else:
        _emit(q, stage="done", pct=100, done=True,
              detail=f"Completed in {elapsed}s", result=result)


def _worker_loop():
    global _active_task
    browser = PersistentBrowser()
    while True:
        ship, task_id = _jobs.get()
        try:
            _run_tickets(browser, ship, task_id)
        except Exception as exc:
            log.exception("Flipkart ticket task failed")
            q = _get_q(task_id)
            if q is not None:
                _emit(q, stage="error", pct=0, done=True, error=str(exc))
        finally:
            with _pq_lock:
                if _active_task == task_id:
                    _active_task = None


def _ensure_worker():
    global _worker_thread
    with _worker_lock:
        if _worker_thread is None or not _worker_thread.is_alive():
            _worker_thread = threading.Thread(target=_worker_loop, daemon=True,
                                              name="flipkart-ticket")
            _worker_thread.start()


# ── Routes ──────────────────────────────────────────────────────────

@flipkart_ticket_bp.route("/flipkart-ticket/start", methods=["POST"])
def ft_start():
    """Body JSON: {"ship_folder": "<path>"}"""
    global _active_task
    data = request.get_json(silent=True) or {}
    ship_folder = (data.get("ship_folder") or "").strip()
    if not ship_folder:
        return jsonify({"error": "Select a ship folder."}), 400

    ship = Path(os.path.normpath(ship_folder))
    if not ship.is_dir():
        return jsonify({"error": f"Folder not found: {ship_folder}"}), 400
    if not (ship / EMPTY_ORDER_FILENAME).is_file():
        return jsonify({"error": f"{EMPTY_ORDER_FILENAME} not found in the ship "
                        "folder. Run 'Filter Empty Orders' first."}), 400

    try:
        order_ids = read_empty_order_ids(ship)
    except OSError as exc:
        return jsonify({"error": f"Cannot read {EMPTY_ORDER_FILENAME}: {exc}"}), 400
    if not order_ids:
        return jsonify({"error": f"No Flipkart order IDs found in {EMPTY_ORDER_FILENAME}."}), 400

    task_id = f"fkt_{int(time.time() * 1000)}"
    with _pq_lock:
        if _active_task is not None:
            return jsonify({"error": "A ticket task is already running."}), 409
        _active_task = task_id
    _new_q(task_id)
    _ensure_worker()
    _jobs.put((ship, task_id))

    already = _read_raised_ids(ship)
    pending_count = sum(1 for o in order_ids if o not in already)
    ticket_count = math.ceil(pending_count / TICKET_BATCH_SIZE) if pending_count else 0
    return jsonify({"task_id": task_id, "ship_folder": str(ship),
                    "order_count": len(order_ids),
                    "pending": pending_count,
                    "ticket_count": ticket_count,
                    "batch_size": TICKET_BATCH_SIZE})


@flipkart_ticket_bp.route("/flipkart-ticket/progress/<task_id>")
def ft_progress(task_id: str):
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


@flipkart_ticket_bp.route("/flipkart-ticket/stop/<task_id>", methods=["POST"])
def ft_stop(task_id: str):
    with _pq_lock:
        if task_id in _stop_flags:
            _stop_flags[task_id] = True
            return jsonify({"ok": True, "message": "Stop signal sent."})
    return jsonify({"error": "Task not found."}), 404


@flipkart_ticket_bp.route("/flipkart-ticket/search", methods=["GET", "POST"])
def ft_search():
    """Search C:\\flipkartTickets\\flipkart_tickets.db by Order ID, Ticket ID, or Buyer Name."""
    if request.method == "POST":
        data = request.get_json(silent=True) or {}
        query = (data.get("query") or data.get("order_id") or "").strip()
        limit = data.get("limit", 50)
    else:
        query = (request.args.get("q") or request.args.get("order_id") or "").strip()
        limit = request.args.get("limit", 50)
    try:
        return jsonify(search_ticket_db(query=query, limit=limit))
    except Exception as exc:
        log.exception("Ticket DB search failed")
        return jsonify({"ok": False, "error": str(exc)}), 500
