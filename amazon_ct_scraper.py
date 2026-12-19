"""
Amazon Seller Central Bulk Customer Scraper (Customer Tracking)
=================================================================
Clones the Playwright multi-browser-window persistent-session architecture of
``amazon_download.py`` into a separate standalone module (leaving the original
order downloader untouched).

Targets paginated Seller Central Sent -> Shipped pages (default:
``https://sellercentral.amazon.in/orders-v3/mfn/shipped/easyship/handover-done?page=1``),
streams order lists page-by-page into a parallel multi-browser queue, skips
already-stored unique ``order_id`` records if requested, visits order details
across parallel browser windows to capture ``buyer_name``, ``order_id``,
``mobile`` (WhatsApp / Customisations when present, else ``'-'``), ``ship_date``,
``city``, ``state``, ``pincode``, and ``full_address``, and stores them in
``C:\\PIXLUVREPORTS\\CUSTOMER TRACK``.
"""

from __future__ import annotations

import json
import logging
import math
import os
import queue
import re
import threading
import time
from pathlib import Path
from typing import Any

from flask import Blueprint, Response, jsonify, request

import customer_tracking as ct


amazon_ct_bp = Blueprint("amazon_ct_scraper", __name__, url_prefix="/customer-track/amz-scraper")
log = logging.getLogger("amazon_ct_scraper")
log.setLevel(logging.INFO)
if not log.handlers:
    _h = logging.StreamHandler()
    _h.setFormatter(logging.Formatter("%(asctime)s %(name)s %(message)s"))
    log.addHandler(_h)

SELLER_CENTRAL_URL = "https://sellercentral.amazon.in"
SECTION_URLS = {
    "handover-done": f"{SELLER_CENTRAL_URL}/orders-v3/mfn/shipped/easyship/handover-done",
    "shipped": f"{SELLER_CENTRAL_URL}/orders-v3/mfn/shipped",
}
# Dedicated persistent browser profile so it never collides with amazon_download.py
BROWSER_DATA_DIR = Path(__file__).parent / ".amazon_ct_browser_data"

_pq: dict[str, queue.Queue] = {}
_pq_lock = threading.Lock()
_stop_flags: dict[str, bool] = {}

_browser_context = None
_playwright_instance = None
_browser_lock = threading.Lock()

_DEFAULT_TABS = max(1, min(8, int(os.environ.get("AMAZON_CT_TABS", "6") or 6)))
_TAB_LAUNCH_STAGGER_SEC = 0.5


# ── Queue & Progress Helpers ──────────────────────────────────────────────
def _new_q(task_id: str) -> queue.Queue:
    q: queue.Queue = queue.Queue()
    with _pq_lock:
        _pq[task_id] = q
        _stop_flags[task_id] = False
    return q


def _get_q(task_id: str) -> queue.Queue | None:
    with _pq_lock:
        return _pq.get(task_id)


def _del_q(task_id: str) -> None:
    with _pq_lock:
        _pq.pop(task_id, None)
        _stop_flags.pop(task_id, None)


def _is_stopped(task_id: str) -> bool:
    with _pq_lock:
        return _stop_flags.get(task_id, False)


def _emit(q: queue.Queue, **kw: Any) -> None:
    q.put(kw)


# ── Browser Session Management ────────────────────────────────────────────
def _close_browser() -> None:
    global _playwright_instance, _browser_context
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


def _is_logged_in(page) -> bool:
    try:
        url = page.url or ""
        if "sellercentral.amazon.in" in url and "/ap/" not in url:
            return True
        try:
            content = page.content()
            if "Sign in" in content and "sellercentral" not in url:
                return False
        except Exception:
            pass
        return False
    except Exception:
        return False


def _wait_for_login(page, target_url: str, q: queue.Queue, task_id: str, timeout: int = 300) -> bool:
    try:
        page.goto(target_url, wait_until="domcontentloaded", timeout=25000)
        time.sleep(1.0)
        try:
            page.wait_for_load_state("networkidle", timeout=6000)
        except Exception:
            pass
    except Exception as exc:
        log.warning("Initial Seller Central navigation warning: %s", exc)

    if _is_logged_in(page):
        return True

    _emit(
        q, stage="login", pct=2,
        detail="Please log in to Amazon Seller Central in the browser window...",
        done=False, needs_login=True,
    )
    deadline = time.time() + timeout
    while time.time() < deadline and not _is_stopped(task_id):
        time.sleep(2.0)
        if _is_logged_in(page):
            _emit(q, stage="login", pct=5, detail="Login verified! Proceeding...", done=False)
            return True
    return False


# ── Text & DOM Parsers (Testable Independently of Browser) ────────────────
def detect_pagination_info(body_text: str, page_btn_texts: list[str] | None = None) -> dict[str, int]:
    """Extract total_orders, per_page, and total_pages from Seller Central pagination footer."""
    total_orders = 0
    per_page = 15
    m = re.search(
        r"Showing\s+orders\s+(\d+)\s*[-–]\s*(\d+)\s+of\s+([\d,]+)\s+total\s+orders",
        body_text or "",
        re.IGNORECASE,
    )
    if m:
        start_i = int(m.group(1))
        end_i = int(m.group(2))
        total_orders = int(m.group(3).replace(",", ""))
        span = max(1, end_i - start_i + 1)
        per_page = span

    max_btn_page = 1
    for txt in (page_btn_texts or []):
        for num in re.findall(r"\b(\d+)\b", str(txt)):
            val = int(num)
            if 1 <= val <= 5000 and val > max_btn_page:
                max_btn_page = val

    calc_pages = math.ceil(total_orders / per_page) if (total_orders and per_page) else 1
    total_pages = max(1, calc_pages, max_btn_page)
    return {
        "total_orders": total_orders,
        "per_page": per_page,
        "total_pages": total_pages,
    }


def parse_list_row_text(order_id: str, row_text: str) -> dict[str, str]:
    """Extract fallback buyer_name, ship_date_hint, and deliver_by_hint from one Seller Central order list row."""
    buyer_name = ""
    ship_date_hint = ""
    deliver_by_hint = ""
    text = row_text or ""

    m_buyer = re.search(
        r"Buyer\s*name\s*:\s*([^\n]+)",
        text,
        re.IGNORECASE,
    )
    if m_buyer:
        cand = ct.clean_buyer_name(m_buyer.group(1))
        if cand and "fulfilment" not in cand.lower():
            buyer_name = cand

    m_ship = re.search(
        r"(?:Ship\s*by\s*date|Ship\s*by)\s*:\s*([^\n]+)",
        text,
        re.IGNORECASE,
    )
    if m_ship:
        ship_date_hint = ct.normalize_ship_date(m_ship.group(1))

    m_deliv = re.search(
        r"(?:Deliver\s*by\s*date|Deliver\s*by)\s*:\s*([^\n]+)",
        text,
        re.IGNORECASE,
    )
    if m_deliv:
        deliver_by_hint = ct.normalize_ship_date(m_deliv.group(1))

    return {
        "order_id": ct.normalize_order_id("amazon", order_id),
        "buyer_name": buyer_name,
        "ship_date_hint": ship_date_hint,
        "deliver_by_hint": deliver_by_hint,
    }


_STOP_SHIP_TO_LINES = (
    "contact buyer",
    "more details",
    "see all",
    "phone",
    "address type",
    "instructions",
    "tax invoice",
)


def parse_seller_central_order_detail(
    order_id: str,
    ship_to_text: str,
    body_text: str,
    list_hint: dict[str, str] | None = None,
) -> dict[str, str]:
    """Parse complete customer tracking fields from a Seller Central order detail page."""
    hint = list_hint or {}
    norm_oid = ct.normalize_order_id("amazon", order_id)

    # 1. Ship to section (Name + Address + City/State/Pincode)
    buyer_name = ""
    addr_lines: list[str] = []
    if ship_to_text:
        lines = [ln.strip() for ln in ship_to_text.splitlines() if ln.strip()]
        start_idx = 0
        for i, ln in enumerate(lines):
            if "ship to" in ln.lower():
                start_idx = i + 1
                break
        rem = lines[start_idx:] if start_idx < len(lines) else []
        cleaned_rem: list[str] = []
        for ln in rem:
            low = ln.lower()
            if any(k in low for k in _STOP_SHIP_TO_LINES):
                break
            cleaned_rem.append(ln)
        if cleaned_rem:
            first = cleaned_rem[0]
            if not re.match(r"^\d", first) and not first.startswith("#") and len(first) < 60:
                buyer_name = ct.clean_buyer_name(first)
                addr_lines = cleaned_rem[1:]
            else:
                addr_lines = cleaned_rem

    if not buyer_name:
        buyer_name = ct.clean_buyer_name(hint.get("buyer_name") or "")

    # Fallback scan in full body_text for "Ship to" block if dedicated locator returned empty
    if not addr_lines and body_text:
        m_st = re.search(
            r"\bShip\s+to\b[\s:\r\n]+([^\n]+)(?:\n([^\n]+(?:\n[^\n]+){0,5}))?",
            body_text,
            re.IGNORECASE,
        )
        if m_st:
            cand_name = ct.clean_buyer_name(m_st.group(1) or "")
            if cand_name and not buyer_name and not re.match(r"^\d", cand_name):
                buyer_name = cand_name
            if m_st.group(2):
                for ln in m_st.group(2).splitlines():
                    s = ln.strip()
                    if not s or any(k in s.lower() for k in _STOP_SHIP_TO_LINES + ("order contents", "status", "image")):
                        break
                    addr_lines.append(s)

    joined_addr = " ".join(addr_lines)
    pincode = ct.normalize_pincode(joined_addr)
    state = ct.normalize_indian_state(joined_addr)

    # Merge wrapped multi-word state breaks like ["Chennai, TAMIL", "NADU 600087"]
    merged_lines: list[str] = []
    for ln in addr_lines:
        if merged_lines and state:
            comb = f"{merged_lines[-1]} {ln}"
            if ct.normalize_indian_state(comb) == state and not ct.normalize_indian_state(merged_lines[-1]):
                merged_lines[-1] = comb
                continue
        merged_lines.append(ln)

    # Extract city by stripping trailing pincode and detected state words
    raw_city = ""
    if merged_lines:
        last_parts = ", ".join(merged_lines)
        rem_city = re.sub(r"\b[1-8]\d{5}\b", "", last_parts).strip(" ,-")
        if state:
            for tok in reversed(state.split()):
                rem_city = re.sub(rf"(?:[\s,]+|\b){re.escape(tok)}\s*$", "", rem_city, flags=re.IGNORECASE).strip(" ,-")
        chunks = [c.strip() for c in rem_city.split(",") if c.strip()]
        if chunks:
            raw_city = chunks[-1]

    city, state, pincode = ct.enrich_location_fields(raw_city, state, pincode)
    full_address = ct.clean_full_address(", ".join(merged_lines))
    if not full_address and any((city, state, pincode)):
        full_address = ct.clean_full_address(", ".join(p for p in (city, pincode, state) if p))

    # 2. Order Summary & Package Dates (Purchase date, Ship by, Deliver by, Ship date)
    ext_dates = ct.extract_amazon_order_dates(body_text or "")
    purchase_date = ext_dates["purchase_date"]
    ship_by_date = ext_dates["ship_by_date"]
    deliver_by_date = ext_dates["deliver_by_date"] or ct.normalize_ship_date(hint.get("deliver_by_hint") or "")
    ship_date = ext_dates["ship_date"]
    if not ship_date or (ship_date == purchase_date and hint.get("ship_date_hint")):
        hint_sd = ct.normalize_ship_date(hint.get("ship_date_hint") or "")
        if hint_sd:
            ship_date = hint_sd

    # 3. Mobile / WhatsApp phone if present
    mobile = "-"
    wa_m = re.search(
        r"(?:SEND\s+PHOTOS\s+WITHIN\s+1\s+HOUR|we\s+can\s+contact\s+you\s+easily)[^0-9\n]{0,40}(\+?91[\s-]*)?(0?[6-9]\d{9}|\d{10,12})",
        body_text or "",
        re.IGNORECASE,
    )
    if wa_m:
        mobile = ct.normalize_mobile(wa_m.group(2))
    if mobile == "-":
        mobile = ct.extract_amazon_custom_phone(body_text or "")

    return {
        "platform": "amazon",
        "order_id": norm_oid,
        "oid4": ct.compute_oid4("amazon", norm_oid),
        "buyer_name": buyer_name,
        "mobile": mobile,
        "ship_date": ship_date,
        "purchase_date": purchase_date,
        "ship_by_date": ship_by_date,
        "deliver_by_date": deliver_by_date,
        "city": city,
        "state": state,
        "pincode": pincode,
        "full_address": full_address,
        "source": "amazon_seller_bulk",
    }


# ── Page Scraping Actions ─────────────────────────────────────────────────
def _try_set_100_per_page(page) -> None:
    """Attempt to select 100 results per page in Seller Central pagination dropdown."""
    try:
        selects = page.locator("select")
        for i in range(min(selects.count(), 8)):
            sel = selects.nth(i)
            opts_data = sel.evaluate(
                """el => Array.from(el.options || []).map(o => ({
                    val: (o.value || '').trim(),
                    txt: (o.textContent || '').trim()
                }))"""
            )
            target_val = None
            for od in (opts_data or []):
                if od["val"] == "100" or re.search(r"\b100\b", od["txt"]):
                    if any(o["val"] in ("15", "25", "50") or re.search(r"\b(?:15|25|50)\b", o["txt"]) for o in opts_data):
                        target_val = od["val"] or od["txt"]
                        break
            if target_val is not None:
                cur_val = str(sel.input_value() or "").strip()
                if cur_val != target_val:
                    sel.select_option(target_val)
                    time.sleep(1.5)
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


def _extract_orders_from_list_page(page) -> tuple[list[dict[str, str]], dict[str, int]]:
    """Read all order links and summary metadata from the currently loaded list page."""
    try:
        page.wait_for_load_state("networkidle", timeout=5000)
    except Exception:
        pass
    try:
        page.wait_for_selector("a[href*='orders-v3/order/']", timeout=10000)
        time.sleep(0.5)
    except Exception:
        pass

    # Single fast DOM evaluation beats hundreds of sequential IPC locator calls
    raw_items = page.evaluate(
        """() => {
            const links = Array.from(document.querySelectorAll("a[href*='orders-v3/order/']"));
            const seen = new Set();
            const out = [];
            for (const a of links) {
                const href = a.getAttribute('href') || '';
                const m = href.match(/(\\d{3}-\\d{7}-\\d{7})/);
                if (!m) continue;
                const oid = m[1];
                if (seen.has(oid)) continue;
                seen.add(oid);
                const tr = a.closest('tr') || a.parentElement;
                out.push({ order_id: oid, row_text: tr ? tr.innerText : '' });
            }
            const btnTexts = Array.from(document.querySelectorAll('ul.a-pagination li, .a-pagination a, [class*="pagination"] button, [class*="pagination"] a'))
                .map(el => (el.innerText || '').trim())
                .filter(Boolean);
            return { items: out, body_text: document.body ? document.body.innerText : '', btn_texts: btnTexts };
        }"""
    )

    orders: list[dict[str, str]] = []
    for it in (raw_items.get("items") or []):
        orders.append(parse_list_row_text(it["order_id"], it.get("row_text") or ""))
    pg_info = detect_pagination_info(raw_items.get("body_text") or "", raw_items.get("btn_texts") or [])
    return orders, pg_info


def _fetch_one_order_detail(page, order_hint: dict[str, str]) -> dict[str, str] | None:
    """Navigate to /orders-v3/order/<oid>, expand Customisations if present, and parse fields."""
    oid = order_hint["order_id"]
    detail_url = f"{SELLER_CENTRAL_URL}/orders-v3/order/{oid}"
    page.goto(detail_url, wait_until="domcontentloaded", timeout=20000)

    # Wait briefly for key blocks ("Ship to" or "Order Summary") matching amazon_download.py reliability
    try:
        page.wait_for_selector("text=/Ship\\s+to|Order\\s+Summary/i", timeout=8000)
    except Exception:
        try:
            page.wait_for_load_state("networkidle", timeout=5000)
        except Exception:
            time.sleep(0.8)

    # Expand Customisations ("Show more") if collapsed so WhatsApp numbers render
    try:
        show_more = page.locator(
            "button:has-text('Show more'), a:has-text('Show more'), span:has-text('Show more')"
        )
        cnt = show_more.count()
        if cnt > 0:
            for i in range(min(cnt, 4)):
                try:
                    show_more.nth(i).click(timeout=1500)
                except Exception:
                    pass
            time.sleep(0.35)
    except Exception:
        pass

    # Fast single DOM read for ship_to block + body_text
    dom_data = page.evaluate(
        """() => {
            let shipText = '';
            const headers = Array.from(document.querySelectorAll('h2, h3, h4, h5, span, div, strong'));
            for (const h of headers) {
                if ((h.innerText || '').trim().toLowerCase() === 'ship to') {
                    let cur = h.parentElement;
                    for (let depth = 0; depth < 4 && cur; depth++) {
                        const txt = (cur.innerText || '').trim();
                        if (txt.split(/\\r?\\n/).length >= 3 && txt.length < 750) {
                            shipText = txt;
                            break;
                        }
                        cur = cur.parentElement;
                    }
                    if (!shipText) {
                        const card = h.closest('.a-box, .a-section, div[class*="ship"]');
                        if (card && (card.innerText || '').length < 750) {
                            shipText = card.innerText;
                        }
                    }
                    if (shipText) break;
                }
            }
            return {
                ship_to: shipText,
                body_text: document.body ? document.body.innerText : ''
            };
        }"""
    )

    if "/ap/signin" in (page.url or ""):
        raise RuntimeError("Session redirected to login")

    return parse_seller_central_order_detail(
        oid,
        dom_data.get("ship_to") or "",
        dom_data.get("body_text") or "",
        list_hint=order_hint,
    )


# ── Parallel Multi-Browser Scraper Job ────────────────────────────────────
def _run_bulk_scrape(
    task_id: str,
    section: str,
    start_page: int,
    end_page: int,
    n_tabs: int,
    skip_mode: str,
) -> None:
    q = _get_q(task_id)
    if q is None:
        return

    t0 = time.perf_counter()
    base_url = SECTION_URLS.get(section, SECTION_URLS["handover-done"])
    first_page_url = f"{base_url}?page={start_page}"

    try:
        _emit(q, stage="browser", pct=0, detail="Launching Chromium browser...", done=False)
        _close_browser()

        from playwright.sync_api import sync_playwright

        BROWSER_DATA_DIR.mkdir(parents=True, exist_ok=True)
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
        with _browser_lock:
            global _playwright_instance, _browser_context
            _playwright_instance = pw
            _browser_context = context

        page = context.pages[0] if context.pages else context.new_page()

        _emit(q, stage="login", pct=2, detail="Checking Seller Central session...", done=False)
        if not _wait_for_login(page, first_page_url, q, task_id, timeout=300):
            _emit(q, stage="error", pct=0, detail="", done=True, error="Login timeout or stopped.")
            return
        if _is_stopped(task_id):
            _emit(q, stage="stopped", pct=0, detail="Stopped by user.", done=True)
            return

        _emit(q, stage="navigate", pct=5, detail=f"Opening Sent → Shipped page {start_page}...", done=False)
        if base_url not in (page.url or ""):
            page.goto(first_page_url, wait_until="domcontentloaded", timeout=25000)
        try:
            page.wait_for_selector("a[href*='orders-v3/order/']", timeout=10000)
        except Exception:
            try:
                page.wait_for_load_state("networkidle", timeout=6000)
            except Exception:
                pass
        _try_set_100_per_page(page)

        # Known order IDs for deduplication / skip-already-scraped speedup
        known_oids: set[str] = set()
        if skip_mode == "any":
            known_oids = ct.get_known_amazon_order_ids(include_incomplete=True)
        elif skip_mode == "complete":
            known_oids = ct.get_known_amazon_order_ids(include_incomplete=False)
        elif skip_mode == "missing_dates":
            known_oids = ct.get_known_amazon_order_ids(skip_mode="missing_dates")

        orders_p1, pg_info = _extract_orders_from_list_page(page)
        detected_total_pages = pg_info["total_pages"]
        target_end_page = min(end_page, detected_total_pages) if end_page > 0 else detected_total_pages
        target_end_page = max(start_page, target_end_page)

        total_est = pg_info["total_orders"] or (len(orders_p1) * target_end_page)
        _emit(
            q, stage="scan", pct=8,
            detail=(
                f"Page {start_page}/{target_end_page} loaded "
                f"(~{total_est:,} total orders, {len(known_oids):,} already in DB) — starting {n_tabs} browser windows..."
            ),
            done=False,
        )

        # Shared queue + synchronization across parallel browser workers
        order_q: queue.Queue = queue.Queue()
        retry_q: queue.Queue = queue.Queue()
        scan_done = threading.Event()
        abort = threading.Event()
        stats_lock = threading.Lock()

        stats = {
            "pages_scanned": 0,
            "total_pages": target_end_page - start_page + 1,
            "found_orders": 0,
            "skipped_existing": 0,
            "queued_orders": 0,
            "scraped": 0,
            "inserted": 0,
            "updated": 0,
            "skipped_dups": 0,
            "errors": 0,
        }
        buf_records: list[dict[str, Any]] = []
        all_touched_dates: set[str] = set()
        seen_session_oids: set[str] = set()

        def _flush_buffer(sync_csv: bool = False) -> None:
            with stats_lock:
                if not buf_records:
                    chunk = []
                else:
                    chunk = buf_records[:]
                    buf_records.clear()
            if chunk:
                res = ct.upsert_orders(chunk, source="amazon_seller_bulk", sync_daily=False)
                with stats_lock:
                    stats["inserted"] += res["inserted"]
                    stats["updated"] += res["updated"]
                    stats["skipped_dups"] += res["skipped_duplicates"]
                    all_touched_dates.update(res["touched_dates"])
            if sync_csv and all_touched_dates:
                ct.sync_daily_csvs(sorted(all_touched_dates))

        def _enqueue_page_orders(page_orders: list[dict[str, str]]) -> None:
            added = 0
            skipped_here = 0
            for o in page_orders:
                oid = o["order_id"]
                if oid in seen_session_oids:
                    continue
                seen_session_oids.add(oid)
                if oid in known_oids:
                    skipped_here += 1
                    continue
                order_q.put(o)
                added += 1
            with stats_lock:
                stats["pages_scanned"] += 1
                stats["found_orders"] += len(page_orders)
                stats["skipped_existing"] += skipped_here
                stats["queued_orders"] += added

        _enqueue_page_orders(orders_p1)

        try:
            storage_state = context.storage_state()
        except Exception:
            storage_state = None

        def _record_scraped(rec: dict[str, Any], worker_label: str) -> None:
            should_flush = False
            with stats_lock:
                stats["scraped"] += 1
                buf_records.append(rec)
                if len(buf_records) >= 25:
                    should_flush = True
                sc = stats["scraped"]
                queued = max(1, stats["queued_orders"])
                skp = stats["skipped_existing"]
                pg_done = stats["pages_scanned"]
                pg_tot = stats["total_pages"]
                ins = stats["inserted"]
                upd = stats["updated"]
            if should_flush:
                _flush_buffer(sync_csv=False)

            elapsed = max(0.1, time.perf_counter() - t0)
            rate = sc / elapsed
            rem_q = order_q.qsize()
            eta = int(rem_q / rate) if rate > 0 else 0
            pct = 12 + min(83, int((sc / queued) * 80)) if scan_done.is_set() else 12 + min(40, int((pg_done / max(1, pg_tot)) * 40))
            _emit(
                q,
                stage="scrape",
                pct=pct,
                detail=(
                    f"[{worker_label}] Scraped {sc:,} orders (New {ins:,}, Enriched {upd:,}, "
                    f"Skipped DB {skp:,}) • Pages {pg_done}/{pg_tot} • {rate:.1f} ord/s"
                ),
                eta=eta,
                stats=dict(stats),
                order={
                    "order_id": rec["order_id"],
                    "name": rec["buyer_name"],
                    "mobile": rec["mobile"],
                    "ship_date": rec["ship_date"],
                    "purchase_date": rec.get("purchase_date", ""),
                    "ship_by_date": rec.get("ship_by_date", ""),
                    "deliver_by_date": rec.get("deliver_by_date", ""),
                    "city": rec["city"],
                    "state": rec["state"],
                    "pincode": rec["pincode"],
                    "status": "scraped",
                },
                done=False,
            )

        def _worker_loop(idx: int, wpage, allow_retry_queue: bool) -> None:
            label = f"W{idx}" if idx > 0 else "Main"
            consecutive_err = 0
            while not abort.is_set() and not _is_stopped(task_id):
                job = None
                if allow_retry_queue:
                    try:
                        job = retry_q.get_nowait()
                    except queue.Empty:
                        pass
                if job is None:
                    try:
                        job = order_q.get(timeout=0.35)
                    except queue.Empty:
                        if scan_done.is_set() and order_q.empty() and (not allow_retry_queue or retry_q.empty()):
                            return
                        continue

                try:
                    rec = _fetch_one_order_detail(wpage, job)
                    if rec:
                        consecutive_err = 0
                        _record_scraped(rec, label)
                except Exception as exc:
                    consecutive_err += 1
                    log.warning("[%s] Error on %s: %s", label, job["order_id"], exc)
                    if idx > 0:
                        retry_q.put(job)
                        if consecutive_err >= 4:
                            log.warning("[%s] Too many errors, retiring worker window.", label)
                            return
                    else:
                        with stats_lock:
                            stats["errors"] += 1

        def _extra_browser_thread(idx: int) -> None:
            wpw = wbrowser = None
            try:
                time.sleep(idx * _TAB_LAUNCH_STAGGER_SEC)
                if abort.is_set() or _is_stopped(task_id):
                    return
                from playwright.sync_api import sync_playwright
                wpw = sync_playwright().start()
                wbrowser = wpw.chromium.launch(
                    headless=False,
                    args=[
                        "--disable-blink-features=AutomationControlled",
                        "--no-first-run",
                        "--no-default-browser-check",
                        "--blink-settings=imagesEnabled=false",
                    ],
                    ignore_default_args=["--enable-automation"],
                    channel="chromium",
                )
                wctx = wbrowser.new_context(
                    storage_state=storage_state,
                    viewport={"width": 1350, "height": 860},
                )
                wpage = wctx.new_page()
                try:
                    wpage.goto(f"{base_url}?page={start_page}", wait_until="domcontentloaded", timeout=20000)
                except Exception:
                    pass
                if not _is_logged_in(wpage):
                    log.warning("Worker window %d did not stay logged in (%s)", idx, wpage.url)
                    return
                log.info("Parallel window W%d started", idx)
                _worker_loop(idx, wpage, allow_retry_queue=False)
            except Exception as exc:
                log.warning("Worker window W%d stopped: %s", idx, exc)
            finally:
                if wbrowser is not None:
                    try:
                        wbrowser.close()
                    except Exception:
                        pass
                if wpw is not None:
                    try:
                        wpw.stop()
                    except Exception:
                        pass

        # Launch parallel browser windows immediately so they scrape orders live while pagination runs
        extra_threads: list[threading.Thread] = []
        if storage_state is not None and n_tabs > 1:
            for idx in range(1, n_tabs):
                t = threading.Thread(
                    target=_extra_browser_thread, args=(idx,),
                    daemon=True, name=f"amz-ct-win-{idx}",
                )
                t.start()
                extra_threads.append(t)

        # Main window scans remaining pages ?page=start_page+1 .. target_end_page
        for pno in range(start_page + 1, target_end_page + 1):
            if _is_stopped(task_id):
                break
            try:
                page.goto(f"{base_url}?page={pno}", wait_until="domcontentloaded", timeout=25000)
                page_orders, _ = _extract_orders_from_list_page(page)
                if not page_orders:
                    log.info("Page %d returned 0 orders; stopping pagination.", pno)
                    break
                _enqueue_page_orders(page_orders)
                with stats_lock:
                    pg_done = stats["pages_scanned"]
                    pg_tot = stats["total_pages"]
                    f_cnt = stats["found_orders"]
                    sk_cnt = stats["skipped_existing"]
                _emit(
                    q, stage="scan",
                    pct=10 + min(30, int((pg_done / max(1, pg_tot)) * 30)),
                    detail=f"Scanned page {pno}/{target_end_page} ({f_cnt:,} orders found, {sk_cnt:,} already in DB skipped)",
                    stats=dict(stats),
                    done=False,
                )
            except Exception as exc:
                log.warning("List page %d error: %s", pno, exc)

        scan_done.set()

        # Main tab also joins detail-scraping + handles any retries cleanly
        if not _is_stopped(task_id):
            _worker_loop(0, page, allow_retry_queue=True)

        for t in extra_threads:
            t.join()

        _flush_buffer(sync_csv=True)
        elapsed = round(time.perf_counter() - t0, 1)

        if _is_stopped(task_id):
            _emit(
                q, stage="stopped", pct=100, done=True,
                detail=(
                    f"Stopped at {stats['scraped']:,} scraped — Saved {stats['inserted']:,} new, "
                    f"{stats['updated']:,} enriched, {stats['skipped_existing'] + stats['skipped_dups']:,} skipped."
                ),
                result={**stats, "elapsed": elapsed},
            )
            return

        _emit(
            q, stage="done", pct=100, done=True,
            detail=(
                f"Done in {elapsed}s! Scraped {stats['scraped']:,} orders across {n_tabs} browser windows — "
                f"{stats['inserted']:,} new, {stats['updated']:,} enriched, "
                f"{stats['skipped_existing'] + stats['skipped_dups']:,} duplicates skipped."
            ),
            result={**stats, "elapsed": elapsed},
        )
    except Exception as exc:
        log.exception("Amazon Customer Track bulk scrape failed")
        _emit(q, stage="error", pct=0, detail="", done=True, error=str(exc))


# ── Flask Endpoints (Cloned from amazon_download.py) ──────────────────────
@amazon_ct_bp.route("/browser-status", methods=["GET"])
def act_browser_status():
    with _browser_lock:
        if _browser_context is None:
            return jsonify({"status": "not_running", "logged_in": False})
        try:
            pages = _browser_context.pages
            if not pages:
                return jsonify({"status": "running", "logged_in": False})
            page = pages[0]
            return jsonify({
                "status": "running",
                "logged_in": _is_logged_in(page),
                "url": page.url,
            })
        except Exception:
            return jsonify({"status": "error", "logged_in": False})


@amazon_ct_bp.route("/launch-browser", methods=["POST"])
def act_launch_browser():
    try:
        data = request.get_json(silent=True) or {}
        section = (data.get("section") or "handover-done").strip()
        if section not in SECTION_URLS:
            section = "handover-done"
        _close_browser()
        from playwright.sync_api import sync_playwright

        BROWSER_DATA_DIR.mkdir(parents=True, exist_ok=True)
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
        page = context.pages[0] if context.pages else context.new_page()
        try:
            page.goto(f"{SECTION_URLS[section]}?page=1", wait_until="domcontentloaded", timeout=20000)
        except Exception:
            pass
        with _browser_lock:
            global _playwright_instance, _browser_context
            _playwright_instance = pw
            _browser_context = context
        return jsonify({"status": "ok", "message": "Browser launched. Log in to Seller Central if needed."})
    except Exception as exc:
        return jsonify({"error": f"Failed to launch browser: {exc}"}), 500


@amazon_ct_bp.route("/close-browser", methods=["POST"])
def act_close_browser():
    _close_browser()
    return jsonify({"ok": True})


@amazon_ct_bp.route("/start", methods=["POST"])
def act_start():
    data = request.get_json(silent=True) or {}
    section = (data.get("section") or "handover-done").strip()
    if section not in SECTION_URLS:
        section = "handover-done"

    try:
        start_page = max(1, int(data.get("start_page") or 1))
    except (TypeError, ValueError):
        start_page = 1
    try:
        end_page = max(0, int(data.get("end_page") or 0))
    except (TypeError, ValueError):
        end_page = 0
    try:
        workers = max(1, min(10, int(data.get("workers") or _DEFAULT_TABS)))
    except (TypeError, ValueError):
        workers = _DEFAULT_TABS

    skip_mode = (data.get("skip_mode") or "any").strip().lower()
    if skip_mode not in ("any", "complete", "missing_dates", "none"):
        skip_mode = "any"

    task_id = f"amzct_{int(time.time() * 1000)}"
    _new_q(task_id)

    th = threading.Thread(
        target=_run_bulk_scrape,
        args=(task_id, section, start_page, end_page, workers, skip_mode),
        daemon=True,
    )
    th.start()
    return jsonify({
        "task_id": task_id,
        "section": section,
        "start_page": start_page,
        "end_page": end_page,
        "workers": workers,
        "skip_mode": skip_mode,
    })


@amazon_ct_bp.route("/progress/<task_id>", methods=["GET"])
def act_progress(task_id: str):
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

    return Response(
        generate(),
        mimetype="text/event-stream",
        headers={"Cache-Control": "no-cache", "X-Accel-Buffering": "no"},
    )


@amazon_ct_bp.route("/stop/<task_id>", methods=["POST"])
def act_stop(task_id: str):
    with _pq_lock:
        if task_id in _stop_flags:
            _stop_flags[task_id] = True
            return jsonify({"ok": True, "message": "Stop signal sent."})
        return jsonify({"error": "Task not found."}), 404
