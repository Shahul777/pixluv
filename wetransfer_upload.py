# (Lines 1–18 not shown in screenshots)

import json
import logging
import math
import queue
import re
import threading
import time
from pathlib import Path

import fitz  # PyMuPDF
from flask import Blueprint, Response, jsonify, request

from db import log_activity
from flipkart_ticket import PersistentBrowser

wetransfer_bp = Blueprint("wetransfer", __name__)
log = logging.getLogger("wetransfer")
log.setLevel(logging.INFO)
if not log.handlers:
    _h = logging.StreamHandler()
    _h.setFormatter(logging.Formatter("%(asctime)s %(name)s %(message)s"))
    log.addHandler(_h)

WT_URL = "https://wetransfer.com/"
RECIPIENT_EMAIL = "penprintstk@gmail.com"
BROWSER_DATA_DIR = Path(__file__).parent / ".wetransfer_browser_data"

# (Line 46 cropped in screenshot)
# and every written part is checked against MAX_PART_BYTES.
MAX_PART_BYTES = int(2.8 * 1000 ** 3)
TARGET_PART_BYTES = int(2.4 * 1000 ** 3)
MIN_PARTS = 2

AMAZON_LABEL_PDF = "optimized_shipping_labels.pdf"
FLIPKART_LABEL_PDF = "flipkart_shipping_labels.pdf"
MIRROR_PREFIX = "MIRROR-4x6"
REPORT_FILENAME = "wetransfer_report.txt"

COMBINED_RE = re.compile(r"^(\d+)-combined-(.+)\.pdf$", re.IGNORECASE)
SPLIT_RE = re.compile(r"^(amazon|flipkart|MIRROR-4x6)-split-(\d+)-part(\d+)\.pdf$",
                      re.IGNORECASE)

LOGIN_TIMEOUT_SEC = 300

# Keep uploads running at full speed in windows that are in the background
_BROWSER_ARGS = (
    "--disable-background-timer-throttling",
    "--disable-renderer-backgrounding",
    "--disable-backgrounding-occluded-windows",
)

# — Progress infrastructure ——————————————————————————————————————————————————
_pq: dict[str, queue.Queue] = {}
_pq_lock = threading.Lock()
_stop_flags: dict[str, bool] = {}
_active_task: str | None = None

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


def _fmt_size(n: int) -> str:
    return f"{n / 1000 ** 3:.2f} GB" if n >= 1000 ** 3 else f"{n / 1000 ** 2:.1f} MB"


# ==================== PLANNING / SPLITTING ====================

def resolve_label_dir(folder: Path) -> Path:
    """The output folder's 'label' sub-folder (or the folder itself)."""
    if folder.name.lower() == "label":
        return folder
    label = folder / "label"
    return label if label.is_dir() else folder


def detect_source(label_dir: Path) -> str | None:
    """'amazon' / 'flipkart' from the shipping-label PDF the combine run used."""
    found = {}
    for root in (label_dir, label_dir.parent):
        for name, src in ((AMAZON_LABEL_PDF, "amazon"), (FLIPKART_LABEL_PDF, "flipkart")):
            p = root / name
            if p.is_file():
                found[src] = max(found.get(src, 0), p.stat().st_mtime)
    if not found:
        return None
    # Both present: the label file of the most recent run decides
    return max(found, key=found.get)


def find_combined_pdfs(label_dir: Path) -> list[tuple[Path, bool]]:
    """[(combined pdf, is_4x6)] in the label folder, main PDF first."""
    items = []
    for f in label_dir.iterdir():
        m = COMBINED_RE.match(f.name)
        if f.is_file() and m:
            items.append((f, m.group(2).lower() == "4x6"))
    return sorted(items, key=lambda t: (t[1], t[0].name.lower()))


def _existing_parts(label_dir: Path, prefix: str) -> list[Path]:
    parts = []
    for f in label_dir.iterdir():
        m = SPLIT_RE.match(f.name)
        if f.is_file() and m and m.group(1).lower() == prefix.lower():
            parts.append((int(m.group(3)), f))
    return [f for _, f in sorted(parts)]


def _stream_length(doc, xref: int) -> int:
    try:
        typ, val = doc.xref_get_key(xref, "Length")
        if typ == "int":
            return int(val)
        if typ == "xref":
            return int(doc.xref_object(int(val.split()[0])).strip())
    except Exception:
        pass
    return 0


def _page_weights(doc) -> list[int]:
    """Approximate bytes each page contributes (content + images + forms),
    read from the stream /Length keys so nothing is decompressed."""
    weights = []
    for page in doc:
        xrefs = set(page.get_contents())
        try:
            for img in page.get_images(full=True):
                xrefs.add(img[0])
                if img[1]:
                    xrefs.add(img[1])  # soft mask
        except Exception:
            pass
        try:
            xrefs.update(x[0] for x in page.get_xobjects())
        except Exception:
            pass
        weights.append(max(1, sum(_stream_length(doc, x) for x in xrefs if x)))
    return weights


def _partition(weights: list[int], n: int) -> list[tuple[int, int]]:
    """Split pages into n contiguous (first, last) ranges of ~equal weight."""
    n = max(1, min(n, len(weights)))
    total = sum(weights)
    ranges = []
    start, acc, k = 0, 0, 1
    for i, w in enumerate(weights):
        acc += w
        pages_left = len(weights) - (i + 1)
        parts_left = n - k
        if k < n and pages_left >= parts_left and (
                acc >= total * k / n or pages_left == parts_left):
            ranges.append((start, i))
            start, k = i + 1, k + 1
    ranges.append((start, len(weights) - 1))
    return ranges


def _write_parts(doc, ranges, label_dir: Path, prefix: str,
                 q, task_id: str, label: str) -> list[Path]:
    out_paths = []
    for idx, (a, b) in enumerate(ranges, start=1):
        if _is_stopped(task_id):
            break
        path = label_dir / f"{prefix}-split-{b - a + 1}-part{idx}.pdf"
        _emit(q, stage="split", done=False,
              detail=f"{label}: writing {path.name} (pages {a + 1}–{b + 1})...")
        out = fitz.open()
        try:
            out.insert_pdf(doc, from_page=a, to_page=b)
            out.save(str(path), garbage=0, deflate=False)
        finally:
            out.close()
        out_paths.append(path)
    return out_paths


def split_combined(src: Path, prefix: str, q, task_id: str) -> list[Path]:
    """Split one combined PDF into >= 2 parts, each below MAX_PART_BYTES."""
    label_dir = src.parent
    size = src.stat().st_size
    doc = fitz.open(str(src))
    try:
        n_pages = doc.page_count
        if n_pages == 0:
            raise ValueError(f"{src.name} has no pages")

        # Re-use parts from an earlier run when they still match this PDF
        existing = _existing_parts(label_dir, prefix)
        if existing and len(existing) >= min(MIN_PARTS, n_pages):
            src_mtime = src.stat().st_mtime
            pages_in_parts = sum(int(SPLIT_RE.match(p.name).group(2)) for p in existing)
            if (pages_in_parts == n_pages
                    and all(p.stat().st_mtime >= src_mtime
                            and p.stat().st_size <= MAX_PART_BYTES for p in existing)):
                _emit(q, stage="split", done=False,
                      detail=f"{src.name}: re-using {len(existing)} existing parts")
                return existing

        _emit(q, stage="split", done=False,
              detail=f"{src.name}: {_fmt_size(size)}, {n_pages} pages — planning split...")
        weights = _page_weights(doc)
        n = min(n_pages, max(MIN_PARTS, math.ceil(size / TARGET_PART_BYTES)))

        while True:
            for old in _existing_parts(label_dir, prefix):
                old.unlink(missing_ok=True)
            ranges = _partition(weights, n)
            parts = _write_parts(doc, ranges, label_dir, prefix, q, task_id, src.name)
            if _is_stopped(task_id):
                return parts
            biggest = max(p.stat().st_size for p in parts)
            if biggest <= MAX_PART_BYTES:
                return parts
            if n >= n_pages:
                raise ValueError(f"{src.name}: a single page is larger than "
                                 f"{_fmt_size(MAX_PART_BYTES)}, cannot split below the limit")
            new_n = min(n_pages, max(n + 1, math.ceil(n * biggest / TARGET_PART_BYTES)))
            _emit(q, stage="split", done=False,
                  detail=f"{src.name}: a part was {_fmt_size(biggest)}, "
                         f"re-splitting into {new_n} parts...")
            n = new_n
    finally:
        doc.close()


# ==================== WETRANSFER BROWSER ====================

def _any_visible(locator, limit: int = 5) -> bool:
    try:
        for i in range(min(locator.count(), limit)):
            if locator.nth(i).is_visible():
                return True
    except Exception:
        pass
    return False
_FORGOT_OVERLAY_RE = re.compile(r"you forgot something", re.IGNORECASE)


def _close_forgot_overlay(page) -> bool:
    """Close WeTransfer's 'You forgot something last time!' panel (its X
    button, top right).  It covers the upload panel and blocks Transfer.
    Returns True when the overlay was found."""
    heading = page.get_by_text(_FORGOT_OVERLAY_RE)
    target = None
    try:
        for i in range(min(heading.count(), 3)):
            if heading.nth(i).is_visible():
                target = heading.nth(i)
                break
    except Exception:
        return False
    if target is None:
        return False

    # The X lives in the overlay's header: walk up until a container holds a
    # close-labelled button, or else an icon-only (text-less) button.
    for level in range(1, 6):
        box = target.locator(f"xpath=ancestor::*[.//button][{level}]")
        try:
            labelled = box.locator(
                "button[aria-label*='close' i], button[title*='close' i], "
                "button[aria-label*='dismiss' i], button[data-testid*='close' i]")
            buttons = [labelled.nth(i) for i in range(labelled.count())]
            if not buttons:
                allb = box.locator("button")
                buttons = [allb.nth(i) for i in range(allb.count())
                           if not (allb.nth(i).inner_text(timeout=1000) or "").strip()
                           or (allb.nth(i).inner_text(timeout=1000) or "").strip() in ("×", "✕", "X", "x")]
            for b in buttons:
                if b.is_visible():
                    try:
                        b.click(timeout=3000)
                    except Exception:
                        b.evaluate("el => el.click()")
                    break
            else:
                continue
            break
        except Exception:
            continue

    try:
        target.wait_for(state="hidden", timeout=3000)
    except Exception:
        page.keyboard.press("Escape")
        time.sleep(0.5)
    log.info("Closed 'You forgot something last time!' overlay")
    return True


_COOKIE_BTN_RE = re.compile(
    r"^\s*(accept all( cookies)?|allow all|i agree|agree|got it|accept)\s*$",
    re.IGNORECASE)

# One quick in-page check instead of many Playwright queries per call
_POPUP_STATE_JS = r"""() => {
  const vis = e => !!(e.offsetWidth || e.offsetHeight || e.getClientRects().length);
  const cookieRe = /^(accept all( cookies)?|allow all|i agree|agree|got it|accept)$/i;
  const cookie = [...document.querySelectorAll('button')]
    .some(b => vis(b) && cookieRe.test((b.innerText || '').trim()));
  const forgot = /you forgot something/i.test(document.body ? document.body.innerText : '');
  return {cookie, forgot};
}"""


def _popup_state(page) -> dict:
    try:
        return page.evaluate(_POPUP_STATE_JS) or {}
    except Exception:
        return {}

def _dismiss_popups(page):
    """Cookie / terms banners and overlays that block the upload panel."""
    state = _popup_state(page)
    if state.get("cookie"):
        btns = page.locator("button").filter(has_text=_COOKIE_BTN_RE)
        try:
            for i in range(min(btns.count(), 3)):
                if btns.nth(i).is_visible():
                    btns.nth(i).click(timeout=2000)
                    time.sleep(0.3)
        except Exception:
            pass
    if state.get("forgot"):
        try:
            _close_forgot_overlay(page)
        except Exception as exc:
            log.info("Overlay check failed: %s", exc)

def _is_logged_out(page) -> bool:
    login = page.locator("a, button").filter(
        has_text=re.compile(r"^\s*(log ?in|sign ?in)\s*$", re.IGNORECASE))
    return _any_visible(login)


def _ensure_logged_in(page, q, task_id: str) -> bool:
    """Wait for the user to log in to WeTransfer (needed for the 3 GB limit)."""
    time.sleep(2)
    _dismiss_popups(page)
    if not _is_logged_out(page):
        return True
    _emit(q, stage="login", done=False, needs_login=True,
          detail="Please log in to WeTransfer in the browser window "
                 "(free account allows 3 GB per transfer)...")
    deadline = time.time() + LOGIN_TIMEOUT_SEC
    while time.time() < deadline:
        if _is_stopped(task_id):
            return False
        time.sleep(3)
        try:
            if not _is_logged_out(page):
                page.goto(WT_URL, wait_until="domcontentloaded", timeout=60000)
                time.sleep(2)
                _dismiss_popups(page)
                return True
        except Exception:
            pass
    return False


def _open_window(browser: PersistentBrowser, reuse_first: bool):
    """A fresh browser window (falls back to a tab) for one transfer."""
    first = browser.page()
    if reuse_first and first.url in ("about:blank", ""):
        return first
    try:
        session = browser.context.new_cdp_session(first)
        with browser.context.expect_page(timeout=15000) as info:
            session.send("Target.createTarget", {"url": "about:blank", "newWindow": True})
        session.detach()
        return info.value
    except Exception as exc:
        log.info("New window not available (%s), opening a tab", exc)
        return browser.new_page()


def _add_file(page, path: Path):
    inp = page.locator("input[type='file']:not([webkitdirectory]):not([directory])").first
    try:
        inp.wait_for(state="attached", timeout=20000)
        inp.set_input_files(str(path))
        return
    except Exception as exc:
        log.info("Direct file input failed (%s), using the upload button", exc)
    trigger = page.get_by_text(
        re.compile(r"upload files|add files|select files|add more", re.IGNORECASE)).first
    with page.expect_file_chooser(timeout=20000) as fc:
        trigger.click()
    fc.value.set_files(str(path))


def _recipient_input(page):
    candidates = (
        page.get_by_placeholder(re.compile(r"email to", re.IGNORECASE)),
        page.get_by_label(re.compile(r"^\s*email to", re.IGNORECASE)),
        page.locator("xpath=//*[text()[starts-with(normalize-space(), 'Email to')]]"
                     "/following::input[1]"),
        page.locator("input[type='email']"),
    )
    for loc in candidates:
        try:
            el = loc.first
            el.wait_for(state="visible", timeout=4000)
            return el
        except Exception:
            continue
    return None


def _field_value(field) -> str:
    try:
        return (field.input_value() or "").strip()
    except Exception:
        return ""


def _add_recipient(page, email: str) -> bool:
    """Type the recipient into 'Email to'.

    The field sits right above the panel's sticky footer (expiry + Transfer),
    which covers it, so a mouse click is intercepted and Playwright only keeps
    scrolling the panel.  Focus it directly and type with the keyboard instead.
    """
    field = _recipient_input(page)
    if field is None:
        return False

    def chip_shown() -> bool:
        return _any_visible(page.get_by_text(email, exact=True))

    if chip_shown():
        return True

    try:
        field.evaluate("el => { el.scrollIntoView({block: 'center'}); el.focus(); }")
        page.keyboard.press("Control+A")
        page.keyboard.press("Backspace")
        page.keyboard.type(email, delay=8)
    except Exception as exc:
        log.info("Keyboard entry failed (%s), filling directly", exc)

    if _field_value(field) != email and not chip_shown():
        try:
            field.fill(email, force=True)
        except Exception as exc:
            log.info("Direct fill failed: %s", exc)
            return False

    def wait_chip(timeout: float) -> bool:
        end = time.time() + timeout
        while time.time() < end:
            if chip_shown():
                return True
            time.sleep(0.15)
        return False

    # Enter turns the address into a chip; Tab (blur) does it on some layouts
    try:
        field.press("Enter")
    except Exception:
        page.keyboard.press("Enter")
    if wait_chip(1.2):
        return True
    if _field_value(field) == email:
        try:
            field.press("Tab")
        except Exception:
            page.keyboard.press("Tab")
        if wait_chip(0.8):
            return True
    return _field_value(field) == email


def _click_transfer(page, btn):
    """Click Transfer at once; only on interception close overlays and retry."""
    try:
        btn.click(timeout=2500)
        return
    except Exception as exc:
        log.info("Transfer click intercepted (%s), closing overlays and retrying", exc)
        _dismiss_popups(page)
        try:
            btn.click(timeout=2500)
        except Exception:
            btn.evaluate("el => { el.scrollIntoView({block: 'center'}); el.click(); }")


def _transfer_button(page):
    return page.locator("button").filter(
        has_text=re.compile(r"^\s*transfer\s*$", re.IGNORECASE)).first


def _upload_part(page, path: Path) -> tuple[str, str]:
    """Upload one part and click Transfer.  Returns (status, note)."""
    page.goto(WT_URL, wait_until="domcontentloaded", timeout=60000)
    time.sleep(2)
    _dismiss_popups(page)

    _add_file(page, path)
    try:
        page.get_by_text(path.name).first.wait_for(state="visible", timeout=60000)
    except Exception:
        log.info("File name %s not shown yet, continuing", path.name)
    _dismiss_popups(page)

    if not _add_recipient(page, RECIPIENT_EMAIL):
        _dismiss_popups(page)
        if not _add_recipient(page, RECIPIENT_EMAIL):
            return "failed", "Could not find / fill the 'Email to' field"

    btn = _transfer_button(page)
    deadline = time.time() + 60
    while time.time() < deadline:
        try:
            if btn.is_visible() and btn.is_enabled():
                break
        except Exception:
            pass
        _dismiss_popups(page)
        time.sleep(0.3)
    else:
        return "failed", "Transfer button did not become clickable"
    if _popup_state(page).get("forgot"):
        _close_forgot_overlay(page)
    _click_transfer(page, btn)

    # Free accounts that are not logged in must verify their e-mail first
    deadline = time.time() + 10
    while time.time() < deadline:
        time.sleep(1)
        # The overlay can pop up right as Transfer is clicked - close and retry
        if _popup_state(page).get("forgot") and _close_forgot_overlay(page):
            try:
                if btn.is_visible() and btn.is_enabled():
                    _click_transfer(page, btn)
            except Exception:
                pass
            continue
        if _any_visible(page.get_by_text(
                re.compile(r"verify your email|verification code|enter the code",
                           re.IGNORECASE))):
            return "needs_action", "WeTransfer asks for an e-mail verification code — enter it in the window"
        if _any_visible(page.get_by_text(
                re.compile(r"transferring|uploading|\d{1,3}\s*%", re.IGNORECASE))):
            return "uploading", "Upload started"
    return "uploading", "Transfer clicked — check the window for progress"

def _append_report(label_dir: Path, rows: list[dict]):
    path = label_dir / REPORT_FILENAME
    with open(path, "a", encoding="utf-8") as f:
        f.write(f"# WeTransfer run {time.strftime('%Y-%m-%d %H:%M:%S')} → {RECIPIENT_EMAIL}\n")
        for r in rows:
            f.write(f"{r['file']} | {r.get('size', '')} | {r['status']} | {r.get('note', '')}\n")
        f.write("\n")


# ==================== TASK RUNNER ====================

def _run(browser: PersistentBrowser, label_dir: Path, task_id: str):
    q = _get_q(task_id)
    if q is None:
        return
    t0 = time.perf_counter()

    combined = find_combined_pdfs(label_dir)
    source = detect_source(label_dir)
    _emit(q, stage="plan", pct=1, done=False,
          detail=f"Found {len(combined)} combined PDF(s); order source: "
                 f"{source or 'unknown'}")

    # — Split ————————————————————————————————————————————————————————————————
    parts: list[Path] = []
    warnings: list[str] = []
    for i, (pdf, is_4x6) in enumerate(combined):
        if _is_stopped(task_id):
            break
        if is_4x6:
            prefix = MIRROR_PREFIX
        elif source:
            prefix = source
        else:
            msg = (f"Skipped {pdf.name}: neither {AMAZON_LABEL_PDF} nor "
                   f"{FLIPKART_LABEL_PDF} found, cannot tell Amazon or Flipkart")
            warnings.append(msg)
            _emit(q, stage="split", done=False, detail=msg, warning=msg)
            continue
        _emit(q, stage="split", pct=2 + int(i / max(1, len(combined)) * 40), done=False,
              detail=f"Splitting {pdf.name}...")
        try:
            new_parts = split_combined(pdf, prefix, q, task_id)
        except Exception as exc:
            msg = f"Split failed for {pdf.name}: {exc}"
            warnings.append(msg)
            _emit(q, stage="split", done=False, detail=msg, warning=msg)
            continue
        for p in new_parts:
            _emit(q, stage="split", done=False,
                  detail=f"{p.name} ({_fmt_size(p.stat().st_size)})",
                  part={"file": p.name, "size": _fmt_size(p.stat().st_size),
                        "status": "split"})
        parts.extend(new_parts)

    if _is_stopped(task_id):
        _emit(q, stage="stopped", pct=0, done=True, detail="Stopped by user.")
        return
    if not parts:
        _emit(q, stage="error", pct=0, done=True,
              error="No split parts to upload. " + " ".join(warnings))
        return

    # — Upload ———————————————————————————————————————————————————————————————
    _emit(q, stage="browser", pct=45, done=False, detail="Opening WeTransfer...")
    try:
        page = _open_window(browser, reuse_first=True)
        page.goto(WT_URL, wait_until="domcontentloaded", timeout=60000)
    except Exception as exc:
        _emit(q, stage="error", pct=0, done=True,
              error=f"Failed to open WeTransfer: {exc}")
        return
    if not _ensure_logged_in(page, q, task_id):
        if _is_stopped(task_id):
            _emit(q, stage="stopped", pct=0, done=True, detail="Stopped by user.")
        else:
            _emit(q, stage="error", pct=0, done=True,
                  error="WeTransfer login timed out. Log in and run again.")
        return

    rows: list[dict] = []
    total = len(parts)
    for i, path in enumerate(parts):
        if _is_stopped(task_id):
            break
        size = _fmt_size(path.stat().st_size)
        _emit(q, stage="upload", pct=50 + int(i / total * 48), done=False,
              detail=f"Uploading {i + 1}/{total}: {path.name} ({size}) → {RECIPIENT_EMAIL}")
        try:
            if i > 0:
                page = _open_window(browser, reuse_first=False)
            status, note = _upload_part(page, path)
        except Exception as exc:
            status, note = "failed", str(exc).splitlines()[0][:200]
        row = {"file": path.name, "size": size, "status": status, "note": note}
        rows.append(row)
        log.info("%s → %s (%s)", path.name, status, note)
        _emit(q, stage="upload", pct=50 + int((i + 1) / total * 48), done=False,
              detail=f"{path.name}: {note}", part=row)

    try:
        _append_report(label_dir, rows)
    except OSError as exc:
        log.warning("Could not write %s: %s", REPORT_FILENAME, exc)

    # Auto-generate Final_FLIPKART_PROCESSED_REPORT.txt for ship-1-1-output
    out_folder = label_dir.parent if label_dir.name.lower() == "label" else label_dir
    if out_folder.name.lower() == "ship-1-1-output":
        try:
            from flipkart_final_report import generate_final_flipkart_report
            generate_final_flipkart_report(out_folder.parent)
        except Exception as exc:
            log.warning("Could not generate Final_FLIPKART_PROCESSED_REPORT.txt: %s", exc)



    # Auto-generate Final_FLIPKART_PROCESSED_REPORT.txt for ship-1-1-output
    out_folder = label_dir.parent if label_dir.name.lower() == "label" else label_dir
    if out_folder.name.lower() == "ship-1-1-output":
        try:
            from flipkart_final_report import generate_final_flipkart_report
            generate_final_flipkart_report(out_folder.parent)
        except Exception as exc:
            log.warning("Could not generate Final_FLIPKART_PROCESSED_REPORT.txt: %s", exc)
    else:
        try:
            from amazon_empty_report import is_amazon_output_folder, generate_amazon_empty_report
            if is_amazon_output_folder(out_folder):
                generate_amazon_empty_report(
                    out_folder.parent,
                    triggered_by=f"WeTransfer ({out_folder.name})",
                )
        except Exception as exc:
            log.warning("Could not update amazon_EmptyOrder.txt: %s", exc)


    # Auto-update today's Wholesome Report in C:\PIXLUVREPORTS (replaces today's entry)
    try:
        from wholesome_report import export_wholesome_daily_report
        export_wholesome_daily_report(
            out_folder.parent,
            triggered_by=f"WeTransfer ({out_folder.name})",
        )
    except Exception as exc:
        log.warning("Could not update Wholesome Report: %s", exc)

    elapsed = round(time.perf_counter() - t0, 1)
    sent = sum(1 for r in rows if r["status"] != "failed")
    log_activity("wetransfer", "upload", json.dumps({
        "label_dir": str(label_dir), "parts": total, "sent": sent,
        "failed": total - sent if rows else 0, "elapsed": elapsed,
    }))
    result = {"parts": rows, "sent": sent, "failed": len(rows) - sent,
              "warnings": warnings, "elapsed": elapsed,
              "recipient": RECIPIENT_EMAIL, "label_dir": str(label_dir)}
    if _is_stopped(task_id):
        _emit(q, stage="stopped", pct=0, done=True, detail="Stopped by user.",
              result=result)
    else:
        _emit(q, stage="done", pct=100, done=True, result=result,
              detail=f"{sent}/{total} transfer(s) started in {elapsed}s — "
                     "keep the WeTransfer windows open until uploads finish.")
def _worker_loop():
    global _active_task
    browser = PersistentBrowser(BROWSER_DATA_DIR, extra_args=_BROWSER_ARGS)
    while True:
        label_dir, task_id = _jobs.get()
        try:
            _run(browser, label_dir, task_id)
        except Exception as exc:
            log.exception("WeTransfer task failed")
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
                                              name="wetransfer")
            _worker_thread.start()


def start_job(folder) -> str:
    """Queue a split + upload job for an output (or label) folder.
    Returns the task id; raises ValueError when there is nothing to do."""
    global _active_task
    folder = Path(folder)
    if not folder.is_dir():
        raise ValueError(f"Folder not found: {folder}")
    label_dir = resolve_label_dir(folder)
    if not find_combined_pdfs(label_dir):
        raise ValueError(f"No combined PDFs (NNN-combined-*.pdf) found in {label_dir}")

    task_id = f"wt_{int(time.time() * 1000)}"
    with _pq_lock:
        if _active_task is not None:
            raise ValueError("A WeTransfer task is already running.")
        _active_task = task_id
    _new_q(task_id)
    _ensure_worker()
    _jobs.put((label_dir, task_id))
    return task_id


# ==================== ROUTES ====================

@wetransfer_bp.route("/wetransfer/start", methods=["POST"])
def wt_start():
    """Body JSON: {"folder_path": "<output folder>"}"""
    data = request.get_json(silent=True) or {}
    folder = (data.get("folder_path") or "").strip()
    if not folder:
        return jsonify({"error": "Select an output folder."}), 400
    try:
        task_id = start_job(Path(folder))
    except ValueError as exc:
        return jsonify({"error": str(exc)}), 400
    return jsonify({"task_id": task_id})


@wetransfer_bp.route("/wetransfer/progress/<task_id>")
def wt_progress(task_id: str):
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


@wetransfer_bp.route("/wetransfer/stop/<task_id>", methods=["POST"])
def wt_stop(task_id: str):
    with _pq_lock:
        if task_id in _stop_flags:
            _stop_flags[task_id] = True
            return jsonify({"ok": True, "message": "Stop signal sent."})
    return jsonify({"error": "Task not found."}), 404