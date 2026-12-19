import json
import logging
import math
import os
import queue
import re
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
    "didn't receive any customisation information from customer ..please cancel these above orders immediately "
    "without any delay ..we cant process the order without customization informations"
)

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


# ── Browser helpers (only called on the worker thread) ──────────────



class PersistentBrowser:

    def __init__(self, data_dir: Path = BROWSER_DATA_DIR , extra_args =()):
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
    fields and enables Proceed â€“ same as the user clicking on blank space."""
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


def _raise_one(page, order_ids: list[str] | str) -> tuple[bool, str, str]:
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
        _fill_field(form, "Description", desc_tags, desc_str,
                    type_keys=True)
        _fill_field(form, "Order ID", oid_tags, order_ids_str, type_keys=True)
        if not _wait_enabled(form, proceed, 12):
            err = _visible_error_text(page) or "Proceed button stayed disabled"
            _close_form(page)
            return False, "", err
  
    proceed.click()

    try:
        proceed.wait_for(state="hidden", timeout=30000)
    except Exception:
        err = _visible_error_text(page) or "Form was not submitted after Proceed"
        _close_form(page)
        return False, "", err

    # Pick up the new ticket number (shown in the tickets list) if possible
    time.sleep(2)
    new_ids = _ticket_ids(page) - before
    if not new_ids:
        try:
            page.reload(wait_until="domcontentloaded", timeout=30000)
            _raise_ticket_btn(page).wait_for(state="visible", timeout=20000)
            new_ids = _ticket_ids(page) - before
        except Exception:
            pass
    return True, (sorted(new_ids)[-1] if new_ids else ""), ""


# ── Task runner (worker thread) ────────────────────────────────────

def _run_tickets(browser: PersistentBrowser, ship: Path, task_id: str):
    q = _get_q(task_id)
    if q is None:
        return
    t0 = time.perf_counter()

    order_ids = read_empty_order_ids(ship)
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
    for bi, batch in enumerate(batches):
        if _is_stopped(task_id):
            break
        batch_label = ", ".join(batch)
        _emit(q, stage="raise", pct=5 + int(bi / total_tickets * 93), done=False,
              detail=f"Raising ticket {bi + 1}/{total_tickets} ({len(batch)} orders): {batch_label}")
        try:
            ok, ticket_id, err = _raise_one(page, batch)
        except Exception as exc:
            ok, ticket_id, err = False, "", str(exc).splitlines()[0][:200]
            try:
                _close_form(page)
            except Exception:
                pass

        if ok:
            tickets_raised += 1
            raised += len(batch)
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
              "file": str(ship / RAISED_FILENAME)}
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