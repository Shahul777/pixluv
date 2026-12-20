"""
Telegram Bot Bridge & Remote Status Feed for PixLuv.
Connects Telegram mobile commands directly to copilot_ai.process_copilot_chat(),
executes multi-step PixLuv workflows server-side (without requiring an open
desktop browser tab), and publishes live status + logs to both Telegram and
the /remote mobile web dashboard backed by copilot_memory.db.
"""

from __future__ import annotations

import json
import logging
import mimetypes
import os
import re
import threading
import time
import urllib.error
import urllib.parse
import urllib.request
import uuid
from datetime import datetime
from pathlib import Path
from typing import Any, Callable

from flask import Blueprint, Response, current_app, jsonify, request

log = logging.getLogger("telegram_remote")
if not log.handlers:
    _h = logging.StreamHandler()
    _h.setFormatter(logging.Formatter("%(asctime)s %(name)s %(message)s"))
    log.addHandler(_h)
log.setLevel(logging.INFO)

telegram_bp = Blueprint("telegram_remote", __name__)

_APP_REF = None
_STATE_LOCK = threading.Lock()
_POLLER_THREAD: threading.Thread | None = None
_POLLER_STOP = threading.Event()
_BOT_STATE: dict[str, Any] = {
    "running": False,
    "bot_username": "",
    "bot_id": None,
    "last_poll_ok": "",
    "last_error": "",
    "token_hash": "",
}
_ACTIVE_TASK_THREADS: dict[str, threading.Thread] = {}

_UI_ONLY_ACTIONS = {
    "open_tab",
    "open_gallery",
    "close_gallery",
    "open_shipping_labels",
    "open_find_pdf_by_image",
    "reset_base_modal",
    "ct_toggle_import",
}


# ── Database Helpers (copilot_memory.db) ───────────────────────────────────
def _now_str() -> str:
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def create_remote_run(
    source: str,
    action: str,
    label: str,
    target_folder: str = "",
    chat_id: str = "",
    hint: str = "",
    status: str = "queued",
    detail: str = "",
) -> str:
    import copilot_ai

    copilot_ai.init_memory_db()
    run_uid = f"run_{int(time.time() * 1000)}_{uuid.uuid4().hex[:6]}"
    now = _now_str()
    with copilot_ai._MEM_LOCK:
        with copilot_ai._connect_mem() as conn:
            conn.execute(
                """
                INSERT INTO remote_runs(
                    run_uid, source, chat_id, action, label, target_folder, hint,
                    status, pct, stage, detail, summary_json, error,
                    started_at, finished_at, updated_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, 0, ?, ?, '{}', '', ?, '', ?)
                """,
                (
                    run_uid, source, str(chat_id or ""), action, label,
                    target_folder, hint, status, status, detail, now, now,
                ),
            )
            conn.commit()
    return run_uid


def update_remote_run(run_uid: str, **fields: Any) -> None:
    import copilot_ai

    if not run_uid or not fields:
        return
    copilot_ai.init_memory_db()
    allowed = {"status", "pct", "stage", "detail", "summary_json", "error", "finished_at"}
    cols = []
    vals: list[Any] = []
    for k, v in fields.items():
        if k not in allowed:
            continue
        if k == "summary_json" and not isinstance(v, str):
            v = json.dumps(v, ensure_ascii=False, default=str)
        cols.append(f"{k}=?")
        vals.append(v)
    if not cols:
        return
    cols.append("updated_at=?")
    vals.append(_now_str())
    vals.append(run_uid)
    with copilot_ai._MEM_LOCK:
        with copilot_ai._connect_mem() as conn:
            conn.execute(f"UPDATE remote_runs SET {', '.join(cols)} WHERE run_uid=?", vals)
            conn.commit()


def append_remote_log(run_uid: str, message: str, level: str = "info") -> None:
    import copilot_ai

    if not run_uid or not message:
        return
    copilot_ai.init_memory_db()
    now = _now_str()
    with copilot_ai._MEM_LOCK:
        with copilot_ai._connect_mem() as conn:
            conn.execute(
                "INSERT INTO remote_logs(run_uid, level, message, created_at) VALUES (?, ?, ?, ?)",
                (run_uid, level, str(message)[:1500], now),
            )
            conn.commit()


def get_remote_runs(limit: int = 30) -> list[dict[str, Any]]:
    import copilot_ai

    copilot_ai.init_memory_db()
    lim = max(1, min(100, int(limit or 30)))
    with copilot_ai._MEM_LOCK:
        with copilot_ai._connect_mem() as conn:
            rows = conn.execute(
                "SELECT * FROM remote_runs ORDER BY id DESC LIMIT ?", (lim,)
            ).fetchall()
    out = []
    for r in rows:
        d = dict(r)
        try:
            d["summary"] = json.loads(d.get("summary_json") or "{}")
        except Exception:
            d["summary"] = {}
        out.append(d)
    return out


def get_remote_run_detail(run_uid: str, log_limit: int = 120) -> dict[str, Any] | None:
    import copilot_ai

    copilot_ai.init_memory_db()
    with copilot_ai._MEM_LOCK:
        with copilot_ai._connect_mem() as conn:
            row = conn.execute(
                "SELECT * FROM remote_runs WHERE run_uid=?", (run_uid,)
            ).fetchone()
            if not row:
                return None
            logs = [
                dict(l)
                for l in conn.execute(
                    "SELECT id, level, message, created_at FROM remote_logs WHERE run_uid=? ORDER BY id DESC LIMIT ?",
                    (run_uid, max(1, int(log_limit))),
                ).fetchall()
            ][::-1]
    d = dict(row)
    try:
        d["summary"] = json.loads(d.get("summary_json") or "{}")
    except Exception:
        d["summary"] = {}
    d["logs"] = logs
    return d


# ── Telegram Bot API Helpers (stdlib urllib only) ──────────────────────────
def _parse_allowed_chat_ids(raw: str) -> set[str]:
    out: set[str] = set()
    for part in re.split(r"[\s,;]+", raw or ""):
        p = part.strip()
        if p:
            out.add(p)
    return out


def _tg_call(token: str, method: str, payload: dict[str, Any] | None = None, timeout: int = 20) -> dict[str, Any]:
    url = f"https://api.telegram.org/bot{token}/{method}"
    data = json.dumps(payload or {}).encode("utf-8") if payload is not None else None
    headers = {"Content-Type": "application/json"} if data is not None else {}
    req = urllib.request.Request(url, data=data, headers=headers, method=("POST" if data is not None else "GET"))
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        return json.loads(resp.read().decode("utf-8"))


def _clean_md_for_tg(text: str) -> str:
    """Keep text readable on Telegram plain/MarkdownV1 without HTML tags."""
    s = str(text or "").strip()
    s = re.sub(r"<br\s*/?>", "\n", s, flags=re.I)
    s = re.sub(r"<[^>]+>", "", s)
    s = s.replace("&rarr;", "->").replace("&times;", "x").replace("&middot;", "·").replace("&amp;", "&")
    return s


def send_telegram_message(chat_id: str | int, text: str, parse_mode: str = "") -> bool:
    import copilot_ai

    cfg = copilot_ai.get_config()
    token = (cfg.get("telegram_bot_token") or "").strip()
    if not token or not chat_id:
        return False
    clean = _clean_md_for_tg(text)
    if not clean:
        return False

    # Chunk cleanly under Telegram's 4096-char ceiling
    chunks: list[str] = []
    cur = clean
    while len(cur) > 3800:
        cut = cur.rfind("\n", 0, 3800)
        if cut < 1000:
            cut = 3800
        chunks.append(cur[:cut])
        cur = cur[cut:].lstrip()
    if cur:
        chunks.append(cur)

    ok_all = True
    for ch in chunks:
        body: dict[str, Any] = {"chat_id": str(chat_id), "text": ch, "disable_web_page_preview": True}
        if parse_mode:
            body["parse_mode"] = parse_mode
        try:
            res = _tg_call(token, "sendMessage", body, timeout=15)
            if not res.get("ok"):
                ok_all = False
        except urllib.error.HTTPError as he:
            if parse_mode and he.code == 400:
                try:
                    body.pop("parse_mode", None)
                    _tg_call(token, "sendMessage", body, timeout=15)
                except Exception:
                    ok_all = False
            else:
                ok_all = False
        except Exception as exc:
            log.warning("Telegram sendMessage failed: %s", exc)
            ok_all = False
    return ok_all


def send_telegram_photo(chat_id: str | int, image_bytes: bytes, filename: str = "preview.jpg", caption: str = "") -> bool:
    import copilot_ai

    cfg = copilot_ai.get_config()
    token = (cfg.get("telegram_bot_token") or "").strip()
    if not token or not chat_id or not image_bytes:
        return False

    boundary = f"----PixLuvBoundary{uuid.uuid4().hex}"
    mime = mimetypes.guess_type(filename)[0] or "image/jpeg"
    parts: list[bytes] = []

    def _add_field(name: str, val: str) -> None:
        parts.append(
            f"--{boundary}\r\nContent-Disposition: form-data; name=\"{name}\"\r\n\r\n{val}\r\n".encode("utf-8")
        )

    _add_field("chat_id", str(chat_id))
    if caption:
        _add_field("caption", caption[:1000])
    parts.append(
        (
            f"--{boundary}\r\nContent-Disposition: form-data; name=\"photo\"; filename=\"{filename}\"\r\n"
            f"Content-Type: {mime}\r\n\r\n"
        ).encode("utf-8")
        + image_bytes
        + b"\r\n"
    )
    parts.append(f"--{boundary}--\r\n".encode("utf-8"))
    body = b"".join(parts)

    url = f"https://api.telegram.org/bot{token}/sendPhoto"
    req = urllib.request.Request(
        url,
        data=body,
        headers={"Content-Type": f"multipart/form-data; boundary={boundary}"},
        method="POST",
    )
    try:
        with urllib.request.urlopen(req, timeout=25) as resp:
            d = json.loads(resp.read().decode("utf-8"))
            return bool(d.get("ok"))
    except Exception as exc:
        log.warning("Telegram sendPhoto failed: %s", exc)
        return False


def send_telegram_document(chat_id: str | int, file_bytes: bytes, filename: str = "file.csv", caption: str = "") -> bool:
    import copilot_ai

    cfg = copilot_ai.get_config()
    token = (cfg.get("telegram_bot_token") or "").strip()
    if not token or not chat_id or not file_bytes:
        return False

    boundary = f"----PixLuvDocBoundary{uuid.uuid4().hex}"
    mime = mimetypes.guess_type(filename)[0] or "application/octet-stream"
    parts: list[bytes] = []

    def _add_field(name: str, val: str) -> None:
        parts.append(
            f"--{boundary}\r\nContent-Disposition: form-data; name=\"{name}\"\r\n\r\n{val}\r\n".encode("utf-8")
        )

    _add_field("chat_id", str(chat_id))
    if caption:
        _add_field("caption", caption[:1000])
    parts.append(
        (
            f"--{boundary}\r\nContent-Disposition: form-data; name=\"document\"; filename=\"{filename}\"\r\n"
            f"Content-Type: {mime}\r\n\r\n"
        ).encode("utf-8")
        + file_bytes
        + b"\r\n"
    )
    parts.append(f"--{boundary}--\r\n".encode("utf-8"))
    body = b"".join(parts)

    url = f"https://api.telegram.org/bot{token}/sendDocument"
    req = urllib.request.Request(
        url,
        data=body,
        headers={"Content-Type": f"multipart/form-data; boundary={boundary}"},
        method="POST",
    )
    try:
        with urllib.request.urlopen(req, timeout=30) as resp:
            d = json.loads(resp.read().decode("utf-8"))
            return bool(d.get("ok"))
    except Exception as exc:
        log.warning("Telegram sendDocument failed: %s", exc)
        return False


def broadcast_telegram(text: str, exclude_chat_id: str = "") -> int:
    import copilot_ai

    cfg = copilot_ai.get_config()
    if cfg.get("telegram_enabled") != "1" or not (cfg.get("telegram_bot_token") or "").strip():
        return 0
    ids = _parse_allowed_chat_ids(cfg.get("telegram_allowed_chat_ids") or "")
    sent = 0
    for cid in sorted(ids):
        if exclude_chat_id and cid == str(exclude_chat_id):
            continue
        if send_telegram_message(cid, text):
            sent += 1
    return sent


# ── Server-Side Workflow Executor ──────────────────────────────────────────
def _consume_sse(app_obj, progress_url: str, on_event: Callable[[dict[str, Any]], None]) -> dict[str, Any]:
    """Stream an internal Flask SSE progress endpoint using test_client(buffered=False)."""
    last_msg: dict[str, Any] = {}
    client = app_obj.test_client()
    resp = client.get(progress_url, buffered=False)
    buf = ""
    try:
        for chunk in resp.iter_encoded():
            if not chunk:
                continue
            buf += chunk.decode("utf-8", errors="replace")
            while "\n" in buf:
                line, buf = buf.split("\n", 1)
                line = line.strip()
                if not line.startswith("data:"):
                    continue
                raw_json = line[5:].strip()
                if not raw_json:
                    continue
                try:
                    msg = json.loads(raw_json)
                except Exception:
                    continue
                last_msg = msg
                on_event(msg)
                if msg.get("done"):
                    return last_msg
    finally:
        try:
            resp.close()
        except Exception:
            pass
    return last_msg


def _extract_ship_day(hint: str) -> str:
    hlow = (hint or "").lower()
    day_map = {
        "sun": "Sun", "sunday": "Sun",
        "mon": "Mon", "monday": "Mon",
        "tue": "Tue", "tuesday": "Tue",
        "wed": "Wed", "wednesday": "Wed",
        "thu": "Thu", "thursday": "Thu",
        "fri": "Fri", "friday": "Fri",
        "sat": "Sat", "saturday": "Sat",
    }
    for k, abbr in day_map.items():
        if re.search(rf"\b{k}\b", hlow):
            return abbr
    abbrevs = ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"]
    wd = datetime.now().weekday()
    if re.search(r"\btoday\b", hlow):
        return abbrevs[wd]
    if re.search(r"\btomorrow\b", hlow):
        return abbrevs[(wd + 1) % 7]
    return abbrevs[wd]


def _auto_confirm_polaroid_preview(app_obj, task_id: str, preview: dict[str, Any]) -> None:
    """Resolve face-safe framing via /copilot/polaroid-analyze and confirm preview headlessly."""
    client = app_obj.test_client()
    imgs = preview.get("images") or []
    cells = []
    for idx, img_url in enumerate(imgs):
        thumb_name = str(img_url).rstrip("/").split("/")[-1]
        cells.append({"index": idx, "thumb_name": thumb_name})

    offsets = None
    try:
        ar = client.post(
            "/copilot/polaroid-analyze",
            json={
                "task_id": task_id,
                "layout": preview.get("layout") or "",
                "variant": preview.get("variant") or "",
                "rotate": bool(preview.get("rotate")),
                "cells": cells,
            },
        )
        ad = ar.get_json(silent=True) or {}
        if ar.status_code == 200 and ad.get("ok") and isinstance(ad.get("placements"), list):
            offsets = ad["placements"]
            for p in offsets:
                if isinstance(p, dict) and (
                    p.get("mode") == "fit" or float(p.get("zoom", 1.0) or 1.0) < 1.0
                ):
                    p["blur"] = True
    except Exception as exc:
        log.warning("Headless polaroid analyze failed for %s: %s", task_id, exc)

    client.post(f"/polaroid/preview-confirm/{task_id}", json={"offsets": offsets})


def _notify_telegram_progress(chat_id: str, run_uid: str, text: str, force: bool = False) -> None:
    if chat_id:
        send_telegram_message(chat_id, text)
    elif force:
        import copilot_ai
        cfg = copilot_ai.get_config()
        if cfg.get("telegram_notify_all") == "1":
            broadcast_telegram(text)


def execute_action_server_side(
    app_obj,
    act: dict[str, Any],
    source: str = "telegram",
    chat_id: str = "",
) -> str:
    """Launch a Copilot workflow action on a background worker thread and track it in remote_runs."""
    import copilot_ai

    action = str(act.get("action") or "").strip()
    label = str(act.get("label") or action)
    target = str(act.get("target_folder") or "").strip()
    hint = str(act.get("hint") or "").strip()

    run_uid = create_remote_run(
        source=source,
        action=action,
        label=label,
        target_folder=target,
        chat_id=chat_id,
        hint=hint,
        status="running",
        detail="Starting...",
    )
    append_remote_log(run_uid, f"Started {label} (source={source}, target={target or '-'})")

    def _worker() -> None:
        t0 = time.perf_counter()
        last_tg_push = [0.0]
        last_tg_pct = [-10]
        client = app_obj.test_client()

        def _push(stage: str, pct: int, detail: str, force_tg: bool = False) -> None:
            update_remote_run(run_uid, status="running", stage=stage, pct=int(pct or 0), detail=detail)
            if detail:
                append_remote_log(run_uid, f"[{pct}% {stage}] {detail}")
            now_m = time.monotonic()
            if chat_id and (force_tg or (now_m - last_tg_push[0] >= 8.0 and abs(int(pct or 0) - last_tg_pct[0]) >= 10)):
                last_tg_push[0] = now_m
                last_tg_pct[0] = int(pct or 0)
                send_telegram_message(chat_id, f"[{pct}%] {label}\n{detail}")

        def _follow_task(start_url: str, start_body: dict[str, Any], progress_prefix: str, extra_handler: Callable[[str, dict[str, Any]], None] | None = None) -> dict[str, Any]:
            r = client.post(start_url, json=start_body)
            d = r.get_json(silent=True) or {}
            if r.status_code != 200 or d.get("error") or not d.get("task_id"):
                raise RuntimeError(d.get("error") or f"{start_url} failed (HTTP {r.status_code})")
            tid = d["task_id"]
            append_remote_log(run_uid, f"Task ID {tid} started via {start_url}")

            def _on_ev(ev: dict[str, Any]) -> None:
                if extra_handler:
                    extra_handler(tid, ev)
                if ev.get("error"):
                    append_remote_log(run_uid, f"Error: {ev.get('error')}", level="error")
                elif ev.get("detail") and not ev.get("done"):
                    _push(str(ev.get("stage") or "running"), int(ev.get("pct") or 0), str(ev.get("detail")))

            final = _consume_sse(app_obj, f"{progress_prefix}{tid}", _on_ev)
            if final.get("error"):
                raise RuntimeError(str(final["error"]))
            return final

        app_ctx = app_obj.app_context()
        app_ctx.push()
        try:
            summary: dict[str, Any] = {}
            final_msg = f"Completed {label}"

            if action == "extract_images":
                if not target:
                    raise RuntimeError("Target ship folder not found for extract_images.")
                fin = _follow_task("/polaroid/extract-start", {"ship_folder": target}, "/polaroid/extract-progress/")
                summary = fin.get("result") or {}
                final_msg = (
                    f"Extracted {summary.get('zips_extracted', 0)} zip order(s), "
                    f"OCR removed {summary.get('ocr_removed', 0)}, "
                    f"total images: {summary.get('total_images', 0)}"
                )

            elif action in ("polaroid_process", "polaroid_auto_place"):
                if not target:
                    raise RuntimeError("Target ship folder not found for Polaroid processing.")

                def _pol_handler(tid: str, ev: dict[str, Any]) -> None:
                    if ev.get("stage") == "preview" and isinstance(ev.get("preview"), dict):
                        lbl = ev["preview"].get("label") or ev.get("order_name") or ""
                        append_remote_log(run_uid, f"Auto-framing Polaroid preview: {lbl}")
                        _auto_confirm_polaroid_preview(app_obj, tid, ev["preview"])

                fin = _follow_task("/polaroid/start", {"ship_folder": target}, "/polaroid/progress/", extra_handler=_pol_handler)
                summary = fin.get("result") or {}
                final_msg = fin.get("detail") or f"Polaroid PDFs processed: {summary.get('total_pdfs', summary.get('orders_processed', 0))}"

            elif action == "pdf_combine":
                if not target:
                    raise RuntimeError("Target output folder not found for PDF Combine.")
                fin = _follow_task("/module1/start", {"folder_path": target, "run_wetransfer": False}, "/module1/progress/")
                summary = fin.get("result") or {}
                final_msg = fin.get("detail") or "PDF Combine & Labels completed."

            elif action == "wetransfer_upload":
                if not target:
                    raise RuntimeError("Target output folder not found for WeTransfer Upload.")
                fin = _follow_task("/wetransfer/start", {"folder_path": target}, "/wetransfer/progress/")
                summary = fin.get("result") or {}
                final_msg = fin.get("detail") or "WeTransfer upload completed."

            elif action == "flipkart_ticket":
                if not target:
                    raise RuntimeError("Target ship folder not found for Flipkart tickets.")
                _push("filter", 15, f"Filtering empty orders in {Path(target).name}...", force_tg=True)
                fr = client.post("/polaroid/filter-empty-orders", json={"ship_folder": target})
                fd = fr.get_json(silent=True) or {}
                if fr.status_code != 200 or fd.get("error"):
                    raise RuntimeError(fd.get("error") or "Filter Empty Orders failed.")
                empty_cnt = fd.get("empty_count", fd.get("empty_orders", 0))
                append_remote_log(run_uid, f"Filter empty completed: {empty_cnt} empty order(s)")
                _push("tickets", 35, f"Raising Flipkart tickets ({empty_cnt} empty orders)...", force_tg=True)
                fin = _follow_task("/flipkart-ticket/start", {"ship_folder": target}, "/flipkart-ticket/progress/")
                summary = fin.get("result") or fd
                final_msg = fin.get("detail") or "Flipkart tickets raised."

            elif action == "amazon_launch_browser":
                r = client.post("/amazon-download/launch-browser")
                d = r.get_json(silent=True) or {}
                if r.status_code != 200 or d.get("status") not in ("ok", "already_running"):
                    raise RuntimeError(d.get("error") or "Failed to launch Amazon browser.")
                summary = d
                final_msg = f"Amazon browser ready ({d.get('message') or 'connected'})."

            elif action == "amazon_download_orders":
                if not target:
                    raise RuntimeError("Target Amazon ship folder not found.")
                day = _extract_ship_day(hint)
                _push("browser", 10, f"Launching Amazon Seller Central browser (Ship By: {day})...", force_tg=True)
                br = client.post("/amazon-download/launch-browser")
                bd = br.get_json(silent=True) or {}
                if br.status_code != 200 or bd.get("status") not in ("ok", "already_running"):
                    raise RuntimeError(bd.get("error") or "Launch browser failed.")
                append_remote_log(run_uid, "Browser connected; closing initial window cleanly")
                time.sleep(0.6)
                client.post("/amazon-download/close-browser")
                time.sleep(0.4)
                _push("download", 20, f"Downloading Amazon orders ({day}) into {Path(target).name}...", force_tg=True)
                fin = _follow_task("/amazon-download/start", {"ship_folder": target, "ship_day": day}, "/amazon-download/progress/")
                summary = fin.get("result") or {}
                final_msg = fin.get("detail") or f"Amazon download finished ({day})."

            elif action == "amazon_download_stop":
                import amazon_download
                tid = getattr(amazon_download, "_active_task", None)
                if tid:
                    client.post(f"/amazon-download/stop/{tid}")
                    final_msg = f"Sent Stop signal to Amazon Download ({tid})."
                else:
                    final_msg = "No active Amazon Download task to stop."

            elif action == "flipkart_wa_check":
                if not target:
                    raise RuntimeError("Target WhatsApp folder not resolved.")
                sr = client.post("/flipkart-orders/base-folder", json={"folder": target})
                sd = sr.get_json(silent=True) or {}
                if sr.status_code != 200 or sd.get("error"):
                    raise RuntimeError(sd.get("error") or "Failed to save WhatsApp base folder.")
                fin = _follow_task("/flipkart-whatsapp/check", {"base_folder": target, "browsers": 3}, "/flipkart-whatsapp/progress/")
                summary = fin.get("result") or {}
                final_msg = (
                    f"WhatsApp synced ({summary.get('browsers_ready', 1)}/{summary.get('browsers_total', 1)} browsers): "
                    f"{summary.get('archived', 0)} archived chats, {summary.get('folders', 0)} folders."
                )

            elif action == "flipkart_whatsapp":
                if not target:
                    raise RuntimeError("Target WhatsApp folder not resolved.")
                _push("setup", 5, f"Setting WhatsApp folder -> {Path(target).name} & syncing...", force_tg=True)
                sr = client.post("/flipkart-orders/base-folder", json={"folder": target})
                sd = sr.get_json(silent=True) or {}
                if sr.status_code != 200 or sd.get("error"):
                    raise RuntimeError(sd.get("error") or "Failed to save WhatsApp base folder.")
                chk_fin = _follow_task("/flipkart-whatsapp/check", {"base_folder": target, "browsers": 3}, "/flipkart-whatsapp/progress/")
                chk_res = chk_fin.get("result") or {}
                append_remote_log(run_uid, f"WhatsApp synced ({chk_res.get('browsers_ready', 1)}/{chk_res.get('browsers_total', 1)} ready). Closing check browsers...")
                time.sleep(0.8)
                client.post("/flipkart-whatsapp/close-browsers")
                time.sleep(1.4)

                max_attempts = 4
                fin = {}
                for attempt in range(1, max_attempts + 1):
                    _push("whatsapp", 15, f"Starting Run WhatsApp Automation (attempt {attempt}/{max_attempts})...", force_tg=(attempt == 1))
                    try:
                        fin = _follow_task(
                            "/flipkart-whatsapp/run",
                            {"base_folder": target, "dry_run": False, "reprocess": False, "limit": 0, "browsers": 3, "method": "ui", "fallback": True},
                            "/flipkart-whatsapp/progress/",
                        )
                        break
                    except Exception as exc:
                        emsg = str(exc)
                        retryable = bool(re.search(r"did not become ready|already running|window closed|still syncing", emsg, re.I))
                        if retryable and attempt < max_attempts:
                            append_remote_log(run_uid, f"Attempt {attempt} hit '{emsg}' — closing browsers and retrying...")
                            time.sleep(0.9)
                            client.post("/flipkart-whatsapp/close-browsers")
                            time.sleep(1.5)
                            continue
                        raise
                summary = fin.get("result") or {}
                final_msg = (
                    f"WhatsApp automation completed on {Path(target).name}: "
                    f"processed {summary.get('processed', 0)}/{summary.get('total', 0)}, "
                    f"saved media={summary.get('media_saved', 0)} ({summary.get('elapsed', 0)}s)."
                )

            elif action == "create_shipping_labels":
                plat = "amazon" if "amazon" in hint.lower() else ("flipkart" if "flipkart" in hint.lower() else "all")
                summary = copilot_ai.tool_create_shipping_labels(platform=plat, hint=hint)
                if not summary.get("ok"):
                    raise RuntimeError(summary.get("error") or "Create shipping labels failed.")
                parts_msg = []
                created_map = summary.get("created") or {}
                for plat_k in ("amazon", "flipkart"):
                    info = created_map.get(plat_k)
                    if info:
                        parts_msg.append(
                            f"{plat_k.title()}: {info.get('output_folder')}/label/{info.get('filename')} "
                            f"({info.get('pages', 0)}p, {info.get('size_kb', 0)} KB)"
                        )
                final_msg = " | ".join(parts_msg) if parts_msg else (summary.get("message") or "Shipping labels created and placed.")

            elif action == "flipkart_process_csv":
                summary = copilot_ai.tool_process_flipkart_local_csv(target)
                if not summary.get("ok"):
                    raise RuntimeError(summary.get("error") or "Flipkart Order CSV failed.")
                final_msg = (
                    f"Processed {summary.get('csv_used', 'Order-CSV.csv')}: "
                    f"Created {summary.get('created', 0)}, Skipped {summary.get('skipped', 0)}."
                )

            elif action == "sort_variants":
                r = client.post("/polaroid/sort-variants", json={"ship_folder": target})
                summary = r.get_json(silent=True) or {}
                if r.status_code != 200 or summary.get("error"):
                    raise RuntimeError(summary.get("error") or "Sort Variants failed.")
                final_msg = summary.get("message") or "Sorted variants."

            elif action == "filter_empty_orders":
                r = client.post("/polaroid/filter-empty-orders", json={"ship_folder": target})
                summary = r.get_json(silent=True) or {}
                if r.status_code != 200 or summary.get("error"):
                    raise RuntimeError(summary.get("error") or "Filter Empty Orders failed.")
                final_msg = summary.get("message") or f"Filtered empty orders ({summary.get('empty_count', 0)})."

            elif action == "scan_reports":
                r = client.get("/reports/scan")
                summary = r.get_json(silent=True) or {}
                if r.status_code != 200 or summary.get("error"):
                    raise RuntimeError(summary.get("error") or "Report scan failed.")
                final_msg = f"Scanned {len(summary.get('reports') or [])} report(s)."

            elif action == "generate_final_flipkart_report":
                r = client.post("/reports/generate-flipkart-final", json={})
                summary = r.get_json(silent=True) or {}
                if r.status_code != 200 or summary.get("error"):
                    raise RuntimeError(summary.get("error") or "Final Flipkart report failed.")
                final_msg = summary.get("message") or "Generated Final Flipkart Report."

            elif action == "export_wholesome":
                r = client.post("/reports/wholesome/export", json={"triggered_by": source})
                summary = r.get_json(silent=True) or {}
                if r.status_code != 200 or summary.get("error"):
                    raise RuntimeError(summary.get("error") or "Wholesome export failed.")
                final_msg = summary.get("message") or "Exported Wholesome Daily Report."

            elif action == "move_wa_filled":
                summary = copilot_ai.tool_move_filled_wa_orders(dest_folder=target, hint=hint)
                if not summary.get("ok"):
                    raise RuntimeError(summary.get("error") or "Move WA filled failed.")
                final_msg = f"Moved {summary.get('moved_count', 0)} WA order folder(s) -> {Path(summary.get('dest', '')).name}."

            elif action == "move_4x6_pdfs":
                summary = copilot_ai.tool_move_4x6_pdfs(dest_folder=target, hint=hint)
                if not summary.get("ok"):
                    raise RuntimeError(summary.get("error") or "Move 4x6 PDFs failed.")
                final_msg = f"Moved {summary.get('moved_count', 0)} 4x6 PDF(s) -> {Path(summary.get('dest', '')).name}."

            elif action == "pdf_split_variants":
                r = client.post("/pdf-handler/split", json={"pdf_path": target})
                summary = r.get_json(silent=True) or {}
                if r.status_code != 200 or summary.get("error"):
                    raise RuntimeError(summary.get("error") or "Split PDF failed.")
                final_msg = summary.get("message") or "PDF split by variant completed."

            elif action == "pdf_split_half":
                mp = re.search(r"\b(\d+)\s*(?:parts?|halves|half)\b", hint, re.I)
                parts = int(mp.group(1)) if mp else 2
                r = client.post("/pdf-handler/split-parts", json={"pdf_path": target, "parts": parts})
                summary = r.get_json(silent=True) or {}
                if r.status_code != 200 or summary.get("error"):
                    raise RuntimeError(summary.get("error") or "Split PDF parts failed.")
                final_msg = summary.get("message") or f"Split PDF into {parts} parts."

            elif action == "order_search":
                summary = copilot_ai.tool_search_order(target or hint)
                final_msg = f"Order lookup '{target or hint}': {summary.get('total_matches', 0)} match(es)."

            elif action == "order_pdf_preview":
                oid4 = re.sub(r"\D", "", target or hint)[-4:]
                sr = client.post("/module3/search", json={"order_id": oid4})
                sd = sr.get_json(silent=True) or {}
                if sr.status_code != 200 or sd.get("error") or not sd.get("matches"):
                    raise RuntimeError(sd.get("error") or f"No PDFs found for order {oid4}.")
                sid = sd["search_id"]
                matches = sd["matches"]
                final_msg = f"Found {len(matches)} PDF(s) for order #{oid4}."
                summary = {"order_id": oid4, "matches": [m.get("filename") for m in matches]}
                if chat_id:
                    for idx, m in enumerate(matches[:3]):
                        pr = client.get(f"/module3/page/{sid}/{idx}/0")
                        if pr.status_code == 200:
                            send_telegram_photo(
                                chat_id,
                                pr.data,
                                filename=f"{oid4}_{idx}_p1.jpg",
                                caption=f"Order #{oid4}: {m.get('filename')} ({m.get('pages', 1)} page(s))",
                            )
            elif action == "view_wholesome_report":
                wlow = hint.lower()
                mode = "all" if "all time" in wlow else ("day" if ("today" in wlow or "single day" in wlow) else "month")
                now_d = datetime.now()
                qs = f"mode={mode}&date={now_d.strftime('%Y-%m-%d')}&month={now_d.strftime('%Y-%m')}"
                r = client.get(f"/reports/wholesome/query?{qs}")
                summary = r.get_json(silent=True) or {}
                if r.status_code != 200 or summary.get("error"):
                    raise RuntimeError(summary.get("error") or "Wholesome report query failed.")
                tot = summary.get("totals") or {}
                final_msg = (
                    f"Wholesome Report ({mode}): {tot.get('days', 0)} day(s) | "
                    f"Boards={tot.get('total_boards', 0)} (Amz {tot.get('amazon_boards', 0)}, FK {tot.get('flipkart_boards', 0)}) | "
                    f"Orders={tot.get('total_orders', 0)} | Empty={tot.get('total_empty', 0)}"
                )

            elif action == "ct_refresh":
                r1 = client.get("/customer-track/delivery-insights")
                r2 = client.get("/customer-track/query?limit=5")
                d1 = r1.get_json(silent=True) or {}
                d2 = r2.get_json(silent=True) or {}
                if r2.status_code != 200:
                    raise RuntimeError(d2.get("error") or "Customer tracking query failed.")
                summary = {"insights": d1, "total": d2.get("total", 0)}
                final_msg = f"Customer Tracking refreshed: {d2.get('total', 0)} order record(s) in DB."

            elif action == "ct_export_csv":
                r = client.get("/customer-track/export-csv")
                if r.status_code != 200:
                    raise RuntimeError("Customer Tracking CSV export failed.")
                fname = f"customer_track_{datetime.now().strftime('%Y%m%d_%H%M%S')}.csv"
                summary = {"filename": fname, "bytes": len(r.data)}
                final_msg = f"Exported Customer Tracking CSV ({round(len(r.data) / 1024, 1)} KB)."
                if chat_id:
                    send_telegram_document(chat_id, r.data, filename=fname, caption="PixLuv Customer Tracking Export")

            elif action == "flipkart_wa_report":
                roots = copilot_ai._resolve_base_folders()
                rep_file = None
                for base_r in roots:
                    for cand in (base_r / "ship-1-1-image" / "WhatsAppMediaReport.csv", base_r / "WhatsAppMediaReport.csv"):
                        if cand.is_file():
                            rep_file = cand
                            break
                    if rep_file:
                        break
                if not rep_file:
                    raise RuntimeError("WhatsAppMediaReport.csv not found in Base Folder.")
                raw_csv = rep_file.read_bytes()
                summary = {"file": str(rep_file), "bytes": len(raw_csv)}
                lines_cnt = max(0, len(raw_csv.decode("utf-8", errors="replace").splitlines()) - 1)
                final_msg = f"WhatsAppMediaReport.csv: {lines_cnt} chat row(s)."
                if chat_id:
                    send_telegram_document(chat_id, raw_csv, filename=rep_file.name, caption=final_msg)

            elif action == "ct_amz_launch_browser":
                r = client.post("/customer-track/amz-scraper/launch-browser")
                summary = r.get_json(silent=True) or {}
                if r.status_code != 200 or not summary.get("ok"):
                    raise RuntimeError(summary.get("error") or "Failed to launch Customer Tracking scraper browser.")
                final_msg = summary.get("message") or "Customer Tracking scraper browser launched."

            elif action == "ct_amz_start_scrape":
                slow = hint.lower()
                sec = "shipped" if re.search(r"pickup|mfn/shipped", slow) else "handover-done"
                skip_m = "missing_dates" if re.search(r"missing.?date", slow) else ("complete" if re.search(r"missing.?mobile", slow) else ("none" if re.search(r"re.?scrape\s+all", slow) else "any"))
                fin = _follow_task(
                    "/customer-track/amz-scraper/start",
                    {"section": sec, "skip_mode": skip_m},
                    "/customer-track/amz-scraper/progress/",
                )
                summary = fin.get("result") or {}
                final_msg = fin.get("detail") or f"Amazon Customer Tracking bulk scrape finished ({sec})."

            elif action == "ct_amz_stop_scrape":
                import amazon_ct_scraper
                tid = getattr(amazon_ct_scraper, "_active_task", None)
                if tid:
                    client.post(f"/customer-track/amz-scraper/stop/{tid}")
                    final_msg = f"Sent Stop signal to Customer Tracking scraper ({tid})."
                else:
                    final_msg = "No active Customer Tracking scrape task to stop."

            else:
                final_msg = f"Action '{action}' is UI-only or not runnable headlessly."

            elapsed = round(time.perf_counter() - t0, 1)
            update_remote_run(
                run_uid,
                status="done",
                pct=100,
                stage="done",
                detail=final_msg,
                summary_json=summary,
                finished_at=_now_str(),
            )
            append_remote_log(run_uid, f"DONE ({elapsed}s): {final_msg}")
            copilot_ai.record_process_timing(action, label, elapsed, folder=target, status="done", summary=summary)
            _notify_telegram_progress(chat_id, run_uid, f"[DONE in {elapsed}s] {label}\n{final_msg}", force=True)

        except Exception as exc:
            elapsed = round(time.perf_counter() - t0, 1)
            err_str = str(exc)
            update_remote_run(
                run_uid,
                status="error",
                stage="error",
                error=err_str,
                detail=err_str,
                finished_at=_now_str(),
            )
            append_remote_log(run_uid, f"FAILED ({elapsed}s): {err_str}", level="error")
            copilot_ai.record_process_timing(action, label, elapsed, folder=target, status="error", summary={"error": err_str})
            _notify_telegram_progress(chat_id, run_uid, f"[ERROR after {elapsed}s] {label}\n{err_str}", force=True)
        finally:
            try:
                app_ctx.pop()
            except Exception:
                pass

    t = threading.Thread(target=_worker, daemon=True, name=f"remote-{run_uid}")
    _ACTIVE_TASK_THREADS[run_uid] = t
    t.start()
    return run_uid


# ── Telegram Command & Message Handling ────────────────────────────────────
def _format_status_text(limit: int = 6) -> str:
    runs = get_remote_runs(limit=limit)
    if not runs:
        return "No remote/background runs logged yet."
    lines = ["PixLuv Remote Status Feed:"]
    icons = {"running": "[RUNNING]", "done": "[DONE]", "error": "[ERROR]", "queued": "[QUEUED]", "stopped": "[STOPPED]"}
    for r in runs:
        ic = icons.get(r["status"], f"[{r['status'].upper()}]")
        pct = f" {r['pct']}%" if r["status"] == "running" else ""
        lines.append(f"{ic}{pct} {r['label']} ({r['source']})\n  -> {r['detail'] or r['error'] or r['stage']} [{r['run_uid']}]")
    return "\n".join(lines)


def _format_audit_text() -> str:
    import copilot_ai

    d = copilot_ai.tool_audit_base_folder()
    if not d.get("ok"):
        return f"Audit failed: {d.get('error', 'Base folder not set')}"
    bases = ", ".join(d.get("base_folders") or []) or "-"
    fk = d.get("flipkart") or {}
    amz = d.get("amazon") or {}
    parts = [f"Base Folder: {bases}"]
    parts.append(
        f"Flipkart (ship-1-1-image): {fk.get('total_orders', 0)} total | "
        f"{fk.get('ready_orders', 0)} ready | {fk.get('empty_orders', 0)} empty | "
        f"{fk.get('unzip_pending_orders', 0)} unzip-pending | PDFs {fk.get('pdfs_already_generated', 0)}/{fk.get('estimated_pdfs_total', 0)}"
    )
    parts.append(
        f"Amazon: {amz.get('total_orders', 0)} total | "
        f"{amz.get('ready_orders', 0)} ready | {amz.get('empty_orders', 0)} empty | "
        f"{amz.get('unzip_pending_orders', 0)} unzip-pending | PDFs {amz.get('pdfs_already_generated', 0)}/{amz.get('estimated_pdfs_total', 0)}"
    )
    for of in (d.get("output_folders") or [])[:4]:
        lbl = "Label OK" if of.get("has_shipping_label") else "Label MISSING"
        parts.append(f"- {of.get('name', 'output')}: {of.get('pdfs', 0)} PDF(s) | {lbl}")
    return "\n".join(parts)


def _save_telegram_upload_to_base(token: str, file_id: str, orig_name: str) -> dict[str, Any]:
    """Download a Telegram document/zip/csv/pdf/photo directly into the active Base Folder."""
    import copilot_ai

    roots = copilot_ai._resolve_base_folders()
    if not roots:
        return {"ok": False, "error": "Base Folder is not configured yet in PixLuv."}
    base_dir = Path(roots[0])
    base_dir.mkdir(parents=True, exist_ok=True)

    meta = _tg_call(token, "getFile", {"file_id": file_id}, timeout=20)
    if not meta.get("ok") or not (meta.get("result") or {}).get("file_path"):
        return {"ok": False, "error": str(meta.get("description") or "Telegram getFile failed")}

    tg_rel_path = meta["result"]["file_path"]
    dl_url = f"https://api.telegram.org/file/bot{token}/{urllib.parse.quote(tg_rel_path)}"
    with urllib.request.urlopen(dl_url, timeout=90) as resp:
        raw_bytes = resp.read()

    raw_leaf = Path(orig_name or Path(tg_rel_path).name or f"upload_{int(time.time())}").name
    safe_name = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", raw_leaf).strip() or f"upload_{int(time.time())}"
    dest = base_dir / safe_name
    replaced = dest.exists()
    dest.write_bytes(raw_bytes)
    log.info("Saved Telegram file upload -> %s (%d bytes)", dest, len(raw_bytes))
    return {
        "ok": True,
        "path": str(dest),
        "filename": safe_name,
        "base_folder": str(base_dir),
        "size_kb": round(len(raw_bytes) / 1024, 1),
        "replaced": replaced,
    }


def handle_telegram_message(msg_obj: dict[str, Any]) -> None:
    import copilot_ai

    chat = msg_obj.get("chat") or {}
    chat_id = str(chat.get("id") or "").strip()
    text = (msg_obj.get("text") or msg_obj.get("caption") or "").strip()
    doc_obj = msg_obj.get("document") if isinstance(msg_obj.get("document"), dict) else None
    photos = msg_obj.get("photo") if isinstance(msg_obj.get("photo"), list) else None
    has_file = bool(doc_obj or photos)
    if not chat_id or (not text and not has_file):
        return

    low = text.lower().strip()
    if low.startswith("/myid") or low in ("myid", "chat id"):
        send_telegram_message(chat_id, f"Your Telegram Chat ID is:\n{chat_id}\n\nPaste this into PixLuv Copilot Settings -> Authorized Chat IDs.")
        return

    cfg = copilot_ai.get_config()
    allowed = _parse_allowed_chat_ids(cfg.get("telegram_allowed_chat_ids") or "")
    if chat_id not in allowed:
        send_telegram_message(
            chat_id,
            f"Unauthorized chat ({chat_id}).\nAdd {chat_id} to Copilot Settings -> Authorized Chat IDs in PixLuv first.",
        )
        return

    if has_file:
        token = (cfg.get("telegram_bot_token") or "").strip()
        if not token:
            send_telegram_message(chat_id, "Telegram bot token missing.")
            return
        try:
            if doc_obj:
                fid = str(doc_obj.get("file_id") or "")
                fname = str(doc_obj.get("file_name") or f"file_{int(time.time())}")
            else:
                best_p = photos[-1]
                fid = str(best_p.get("file_id") or "")
                fname = f"telegram_photo_{int(time.time())}.jpg"
            saved = _save_telegram_upload_to_base(token, fid, fname)
            if not saved.get("ok"):
                send_telegram_message(chat_id, f"Could not save uploaded file: {saved.get('error')}")
                return
            note = " (updated existing file)" if saved.get("replaced") else ""
            send_telegram_message(
                chat_id,
                f"Saved file to Base Folder{note}:\n{saved['path']}\n({saved['size_kb']} KB)",
            )
            try:
                from db import log_activity
                log_activity("telegram", "file_upload", f"{saved['filename']} -> {saved['base_folder']}")
            except Exception:
                pass
        except Exception as exc:
            send_telegram_message(chat_id, f"Failed saving uploaded file: {exc}")
            return
        if not text:
            return

    if low.startswith("/start") or low.startswith("/help"):
        send_telegram_message(
            chat_id,
            "PixLuv Remote AI Agent Ready!\n\n"
            "Slash commands:\n"
            "/status - Live task status & feed\n"
            "/audit - Workspace folder audit\n"
            "/timings - Today's run timings\n"
            "/logs [run_uid] - Detailed task logs\n"
            "/myid - Show your Chat ID\n\n"
            "Upload any CSV, PDF, ZIP, or image here to save it directly into your Base Folder (with optional caption command).\n\n"
            "Or send any command in plain English:\n"
            "- download amazon orders for Tuesday\n"
            "- extract images for flipkart\n"
            "- download flipkart whatsapp\n"
            "- download amazon whatsapp\n"
            "- create shipping labels\n"
            "- raise flipkart tickets\n"
            "- order 5601",
        )
        return

    if low.startswith("/status"):
        send_telegram_message(chat_id, _format_status_text(limit=8))
        return

    if low.startswith("/audit"):
        send_telegram_message(chat_id, _format_audit_text())
        return

    if low.startswith("/timings"):
        td = copilot_ai.tool_get_process_timings()
        items = td.get("timings") or []
        if not items:
            send_telegram_message(chat_id, f"No timings recorded for {td.get('date')}.")
        else:
            lines = [f"Timings ({td.get('date')}):"]
            for it in items[:10]:
                lines.append(f"- {it['label']}: {it['duration_sec']}s ({it['status']})")
            send_telegram_message(chat_id, "\n".join(lines))
        return

    if low.startswith("/logs"):
        arg = text[5:].strip()
        runs = get_remote_runs(limit=1) if not arg else []
        uid = arg or (runs[0]["run_uid"] if runs else "")
        if not uid:
            send_telegram_message(chat_id, "No runs found yet.")
            return
        det = get_remote_run_detail(uid, log_limit=20)
        if not det:
            send_telegram_message(chat_id, f"Run '{uid}' not found.")
            return
        lines = [f"{det['label']} [{det['status'].upper()} {det['pct']}%]"]
        for l in det["logs"]:
            lines.append(f"[{l['created_at'][11:]}] {l['message']}")
        send_telegram_message(chat_id, "\n".join(lines))
        return

    # Natural language -> shared Copilot AI brain (Gemini + Local Engine) inside Flask app_context
    if _APP_REF is not None:
        with _APP_REF.app_context():
            res = copilot_ai.process_copilot_chat(
                text,
                context={"active_tab": "telegram", "auto_assistant": True},
                prefix_tag="[Telegram]",
            )
    else:
        res = copilot_ai.process_copilot_chat(
            text,
            context={"active_tab": "telegram", "auto_assistant": True},
            prefix_tag="[Telegram]",
        )
    reply = res.get("reply") or "Done."
    actions = res.get("actions") or []
    runnable = [a for a in actions if a and a.get("action") and a.get("action") not in _UI_ONLY_ACTIONS]

    send_telegram_message(chat_id, reply)

    if runnable and _APP_REF is not None:
        for act in runnable:
            uid = execute_action_server_side(_APP_REF, act, source="telegram", chat_id=chat_id)
            send_telegram_message(chat_id, f"Queued server-side: {act.get('label') or act.get('action')}\nTrack ID: {uid}")


def _poller_loop() -> None:
    import copilot_ai

    offset = 0
    log.info("Telegram bot poller started.")
    while not _POLLER_STOP.is_set():
        cfg = copilot_ai.get_config()
        token = (cfg.get("telegram_bot_token") or "").strip()
        enabled = cfg.get("telegram_enabled") == "1"
        if not enabled or not token:
            break
        try:
            res = _tg_call(
                token,
                "getUpdates",
                {"offset": offset, "timeout": 25, "allowed_updates": ["message"]},
                timeout=35,
            )
            if not res.get("ok"):
                _BOT_STATE["last_error"] = str(res.get("description") or "Telegram API error")
                _POLLER_STOP.wait(3.0)
                continue
            _BOT_STATE["last_error"] = ""
            _BOT_STATE["last_poll_ok"] = _now_str()
            for upd in res.get("result") or []:
                uid = int(upd.get("update_id") or 0)
                if uid >= offset:
                    offset = uid + 1
                msg_obj = upd.get("message")
                if isinstance(msg_obj, dict):
                    try:
                        handle_telegram_message(msg_obj)
                    except Exception as exc:
                        log.exception("Telegram message handler error: %s", exc)
        except Exception as exc:
            _BOT_STATE["last_error"] = str(exc)
            log.warning("Telegram poll retry after error: %s", exc)
            _POLLER_STOP.wait(4.0)

    _BOT_STATE["running"] = False
    log.info("Telegram bot poller stopped.")


def sync_worker_state() -> dict[str, Any]:
    """Start, keep alive, or stop the Telegram poller thread based on current saved config."""
    global _POLLER_THREAD
    import copilot_ai

    cfg = copilot_ai.get_config()
    enabled = cfg.get("telegram_enabled") == "1"
    token = (cfg.get("telegram_bot_token") or "").strip()
    token_key = f"{enabled}:{hash(token) if token else ''}"

    with _STATE_LOCK:
        alive = _POLLER_THREAD is not None and _POLLER_THREAD.is_alive()
        if (not enabled or not token) and alive:
            _POLLER_STOP.set()
            _BOT_STATE["running"] = False
            _BOT_STATE["token_hash"] = ""
            return dict(_BOT_STATE)

        if enabled and token:
            if alive and _BOT_STATE.get("token_hash") != token_key:
                _POLLER_STOP.set()
                _POLLER_THREAD.join(timeout=2.0)
                alive = False
            if not alive:
                try:
                    me = _tg_call(token, "getMe", timeout=10)
                    if me.get("ok"):
                        u = me.get("result") or {}
                        _BOT_STATE["bot_username"] = u.get("username") or ""
                        _BOT_STATE["bot_id"] = u.get("id")
                        _BOT_STATE["last_error"] = ""
                except Exception as exc:
                    _BOT_STATE["last_error"] = str(exc)
                _POLLER_STOP.clear()
                _BOT_STATE["running"] = True
                _BOT_STATE["token_hash"] = token_key
                _POLLER_THREAD = threading.Thread(target=_poller_loop, daemon=True, name="telegram-bot-poller")
                _POLLER_THREAD.start()

    return dict(_BOT_STATE)


def init_app(app_obj) -> None:
    global _APP_REF
    _APP_REF = app_obj
    sync_worker_state()


# ── Flask Routes (Telegram Control + Remote Status Feed) ───────────────────
@telegram_bp.route("/telegram/status", methods=["GET"])
def route_telegram_status():
    import copilot_ai

    cfg = copilot_ai.get_config()
    runs = get_remote_runs(limit=15)
    active_cnt = sum(1 for r in runs if r["status"] in ("running", "queued"))
    return jsonify({
        "ok": True,
        "enabled": cfg.get("telegram_enabled") == "1",
        "has_token": bool((cfg.get("telegram_bot_token") or "").strip()),
        "allowed_chat_ids": sorted(_parse_allowed_chat_ids(cfg.get("telegram_allowed_chat_ids") or "")),
        "notify_all": cfg.get("telegram_notify_all") == "1",
        "running": bool(_BOT_STATE.get("running")),
        "bot_username": _BOT_STATE.get("bot_username") or "",
        "last_poll_ok": _BOT_STATE.get("last_poll_ok") or "",
        "last_error": _BOT_STATE.get("last_error") or "",
        "active_runs": active_cnt,
    })


@telegram_bp.route("/telegram/test", methods=["POST"])
def route_telegram_test():
    import copilot_ai

    data = request.get_json(silent=True) or {}
    cfg = copilot_ai.get_config()
    token = (data.get("telegram_bot_token") or cfg.get("telegram_bot_token") or "").strip()
    if not token:
        return jsonify({"ok": False, "error": "Enter a Telegram Bot Token from @BotFather first."}), 400
    try:
        me = _tg_call(token, "getMe", timeout=12)
        if not me.get("ok"):
            return jsonify({"ok": False, "error": me.get("description") or "Bot verification failed"}), 400
        user = me.get("result") or {}
        uname = user.get("username") or ""
        _BOT_STATE["bot_username"] = uname
        _BOT_STATE["bot_id"] = user.get("id")
        _BOT_STATE["last_error"] = ""
    except Exception as exc:
        return jsonify({"ok": False, "error": str(exc)}), 400

    pinged = 0
    if cfg.get("telegram_enabled") == "1" and (data.get("telegram_bot_token") is None):
        pinged = broadcast_telegram(f"PixLuv Bot connected (@{uname}) and listening for commands!")
    sync_worker_state()
    return jsonify({"ok": True, "username": uname, "pinged_chats": pinged, "running": bool(_BOT_STATE.get("running"))})


@telegram_bp.route("/telegram/feed", methods=["GET"])
def route_telegram_feed():
    import copilot_ai
    from db import _connect as _db_connect

    runs = get_remote_runs(limit=30)
    timings = copilot_ai.tool_get_process_timings().get("timings") or []
    activity = []
    try:
        with _db_connect() as conn:
            activity = [
                dict(r)
                for r in conn.execute(
                    "SELECT id, tool, action, detail, created_at FROM activity_log ORDER BY id DESC LIMIT 20"
                ).fetchall()
            ]
    except Exception:
        pass
    return jsonify({
        "ok": True,
        "runs": runs,
        "timings": timings[:15],
        "activity": activity,
        "bot": {
            "running": bool(_BOT_STATE.get("running")),
            "username": _BOT_STATE.get("bot_username") or "",
            "last_poll_ok": _BOT_STATE.get("last_poll_ok") or "",
            "last_error": _BOT_STATE.get("last_error") or "",
        },
    })


@telegram_bp.route("/telegram/run/<run_uid>", methods=["GET"])
def route_telegram_run_detail(run_uid: str):
    det = get_remote_run_detail(run_uid)
    if not det:
        return jsonify({"ok": False, "error": "Run not found."}), 404
    return jsonify({"ok": True, "run": det})


@telegram_bp.route("/telegram/notify-desktop", methods=["POST"])
def route_telegram_notify_desktop():
    """Allow desktop UI workflows to record runs into Remote Status Feed & notify Telegram."""
    import copilot_ai

    data = request.get_json(silent=True) or {}
    action = str(data.get("action") or "desktop_task")
    label = str(data.get("label") or action)
    status = str(data.get("status") or "done")
    detail = str(data.get("detail") or "")
    target = str(data.get("target_folder") or "")
    run_uid = create_remote_run(
        source="desktop",
        action=action,
        label=label,
        target_folder=target,
        status=status,
        detail=detail,
    )
    update_remote_run(run_uid, pct=(100 if status == "done" else 0), finished_at=(_now_str() if status in ("done", "error") else ""))
    append_remote_log(run_uid, detail or f"{label}: {status}")
    cfg = copilot_ai.get_config()
    if cfg.get("telegram_notify_all") == "1" and status in ("done", "error"):
        tag = "DONE" if status == "done" else "ERROR"
        broadcast_telegram(f"[Desktop {tag}] {label}\n{detail}")
    return jsonify({"ok": True, "run_uid": run_uid})


@telegram_bp.route("/remote/command", methods=["POST"])
def route_remote_command():
    import copilot_ai

    data = request.get_json(silent=True) or {}
    msg = (data.get("message") or "").strip()
    if not msg:
        return jsonify({"ok": False, "error": "Message is required."}), 400
    res = copilot_ai.process_copilot_chat(
        msg,
        context={"active_tab": "remote", "auto_assistant": True},
        prefix_tag="[Remote]",
    )
    launched: list[dict[str, str]] = []
    app_obj = _APP_REF or current_app._get_current_object()
    for act in res.get("actions") or []:
        if act and act.get("action") and act.get("action") not in _UI_ONLY_ACTIONS:
            uid = execute_action_server_side(app_obj, act, source="remote")
            launched.append({"run_uid": uid, "label": str(act.get("label") or act.get("action"))})
    return jsonify({**res, "launched": launched})


@telegram_bp.route("/remote", methods=["GET"])
def route_remote_page():
    html = """<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>PixLuv Remote Status Feed &amp; AI Agent</title>
<style>
  :root{--bg:#090d16;--card:rgba(17,24,39,.88);--border:rgba(148,163,184,.18);--txt:#e2e8f0;--muted:#94a3b8;--accent:#8b5cf6;--ok:#34d399;--err:#f87171;--warn:#fbbf24;}
  *{box-sizing:border-box}
  body{margin:0;background:radial-gradient(circle at top,#1e1b4b 0%,var(--bg) 52%);color:var(--txt);font-family:system-ui,-apple-system,Segoe UI,Roboto,sans-serif;min-height:100vh}
  .wrap{max-width:960px;margin:0 auto;padding:14px 14px 42px}
  header{display:flex;justify-content:space-between;align-items:center;gap:10px;flex-wrap:wrap;padding:10px 14px;background:var(--card);border:1px solid var(--border);border-radius:14px;margin-bottom:14px}
  .title{font-weight:800;font-size:1.05rem;display:flex;align-items:center;gap:8px}
  .pill{font-size:.74rem;padding:4px 10px;border-radius:999px;font-weight:700;background:rgba(148,163,184,.16);color:var(--muted)}
  .pill.on{background:rgba(52,211,153,.18);color:var(--ok)}
  .pill.err{background:rgba(248,113,113,.18);color:var(--err)}
  .card{background:var(--card);border:1px solid var(--border);border-radius:14px;padding:14px;margin-bottom:14px}
  .cmd-row{display:flex;gap:8px}
  input[type=text]{flex:1;background:#0f172a;color:#f8fafc;border:1px solid var(--border);border-radius:10px;padding:10px 12px;font-size:.92rem;outline:none}
  button{background:linear-gradient(135deg,#7c3aed,#4f46e5);color:#fff;border:none;border-radius:10px;padding:10px 16px;font-weight:700;cursor:pointer}
  button.sec{background:rgba(148,163,184,.14);color:var(--txt);padding:6px 10px;font-size:.78rem}
  .chips{display:flex;gap:6px;flex-wrap:wrap;margin-top:9px}
  .chip{background:rgba(139,92,246,.16);color:#ddd6fe;border:1px solid rgba(139,92,246,.3);border-radius:999px;padding:5px 10px;font-size:.75rem;cursor:pointer}
  #cmdReply{margin-top:10px;font-size:.86rem;line-height:1.45;white-space:pre-wrap;background:rgba(15,23,42,.85);border:1px solid var(--border);border-radius:10px;padding:10px;display:none}
  .run{border:1px solid var(--border);border-radius:11px;padding:11px;margin-bottom:9px;background:rgba(15,23,42,.7)}
  .run-top{display:flex;justify-content:space-between;align-items:center;gap:8px;flex-wrap:wrap}
  .st{font-size:.72rem;font-weight:800;text-transform:uppercase;padding:3px 8px;border-radius:6px}
  .st-running,.st-queued{background:rgba(251,191,36,.18);color:var(--warn)}
  .st-done{background:rgba(52,211,153,.18);color:var(--ok)}
  .st-error{background:rgba(248,113,113,.18);color:var(--err)}
  .bar{height:5px;border-radius:99px;background:rgba(148,163,184,.18);overflow:hidden;margin:8px 0 6px}
  .bar>div{height:100%;background:linear-gradient(90deg,#8b5cf6,#34d399)}
  .meta{font-size:.75rem;color:var(--muted)}
  .logs{margin-top:8px;padding:8px;border-radius:8px;background:#060911;font-family:ui-monospace,monospace;font-size:.74rem;max-height:180px;overflow:auto;white-space:pre-wrap;display:none}
  h3{margin:0 0 10px;font-size:.92rem;color:#cbd5e1}
  table{width:100%;border-collapse:collapse;font-size:.78rem}
  td,th{text-align:left;padding:6px;border-bottom:1px solid var(--border)}
</style>
</head>
<body>
<div class="wrap">
  <header>
    <div class="title">PixLuv Remote Status Feed <span id="botPill" class="pill">Checking Bot...</span></div>
    <div style="display:flex;gap:8px;align-items:center;">
      <a href="/" style="color:#c4b5fd;font-size:.82rem;text-decoration:none;font-weight:700;">&larr; Desktop App</a>
      <button class="sec" onclick="refreshFeed()">Refresh</button>
    </div>
  </header>

  <div class="card">
    <h3>Send Command to PixLuv Gemini Agent</h3>
    <div class="cmd-row">
      <input id="cmdInput" type="text" placeholder="e.g. download flipkart whatsapp, extract images for flipkart, order 5601...">
      <button onclick="sendCmd()">Run</button>
    </div>
    <div class="chips">
      <span class="chip" onclick="quickCmd('audit workspace')">Audit Workspace</span>
      <span class="chip" onclick="quickCmd('extract images for flipkart')">Extract Flipkart</span>
      <span class="chip" onclick="quickCmd('download flipkart whatsapp')">Flipkart WA</span>
      <span class="chip" onclick="quickCmd('download amazon whatsapp')">Amazon WA</span>
      <span class="chip" onclick="quickCmd('create shipping labels')">Create Labels</span>
      <span class="chip" onclick="quickCmd('raise flipkart tickets')">Raise FK Tickets</span>
    </div>
    <div id="cmdReply"></div>
  </div>

  <div class="card">
    <h3>Live &amp; Recent Remote Runs</h3>
    <div id="runsBox"><div class="meta">Loading...</div></div>
  </div>

  <div class="card">
    <h3>Recent Desktop Activity &amp; Timings</h3>
    <div style="overflow:auto;"><table><thead><tr><th>Time</th><th>Module / Tool</th><th>Action / Detail</th></tr></thead><tbody id="actBody"></tbody></table></div>
  </div>
</div>
<script>
var openLogs = {};
function esc(s){return String(s==null?'':s).replace(/[&<>"']/g,function(c){return({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'})[c];});}
function quickCmd(t){document.getElementById('cmdInput').value=t;sendCmd();}
function sendCmd(){
  var inp=document.getElementById('cmdInput'), box=document.getElementById('cmdReply'), msg=inp.value.trim();
  if(!msg) return;
  box.style.display='block'; box.textContent='Thinking & queuing...';
  fetch('/remote/command',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({message:msg})})
    .then(function(r){return r.json();})
    .then(function(d){
      if(!d.ok){box.textContent='Error: '+(d.error||'Failed');return;}
      var launched=(d.launched||[]).map(function(x){return 'Queued: '+x.label+' ('+x.run_uid+')';}).join('\\n');
      box.textContent=(d.reply||'')+(launched?'\\n\\n'+launched:'');
      inp.value='';
      refreshFeed();
    })
    .catch(function(e){box.textContent='Error: '+e.message;});
}
function loadLogs(uid){
  var el=document.getElementById('log_'+uid);
  if(!el) return;
  fetch('/telegram/run/'+encodeURIComponent(uid)).then(function(r){return r.json();}).then(function(d){
    if(!d.ok) return;
    el.textContent=(d.run.logs||[]).map(function(l){return '['+l.created_at+'] '+l.message;}).join('\\n')||'No logs yet.';
  });
}
function toggleLogs(uid){
  var el=document.getElementById('log_'+uid);
  if(!el) return;
  if(el.style.display==='block'){el.style.display='none';delete openLogs[uid];return;}
  openLogs[uid]=true;
  el.style.display='block';
  loadLogs(uid);
}
function refreshFeed(){
  fetch('/telegram/feed').then(function(r){return r.json();}).then(function(d){
    if(!d.ok) return;
    var bp=document.getElementById('botPill'), bot=d.bot||{};
    if(bot.running){bp.className='pill on';bp.textContent='Telegram @'+(bot.username||'Bot')+' Live';}
    else if(bot.last_error){bp.className='pill err';bp.textContent='Bot Error';}
    else{bp.className='pill';bp.textContent='Telegram Bot Off';}

    var rb=document.getElementById('runsBox');
    if(!d.runs||!d.runs.length){rb.innerHTML='<div class="meta">No remote runs recorded yet.</div>';}
    else{
      rb.innerHTML=d.runs.map(function(r){
        var stCls='st-'+esc(r.status);
        return '<div class="run"><div class="run-top"><div><strong>'+esc(r.label)+'</strong> <span class="meta">('+esc(r.source)+' &bull; '+esc(r.started_at)+')</span></div><div style="display:flex;gap:6px;align-items:center;"><span class="st '+stCls+'">'+esc(r.status)+' '+esc(r.pct)+'%</span><button class="sec" onclick="toggleLogs(\\''+esc(r.run_uid)+'\\')">Logs</button></div></div>'+
          '<div class="bar"><div style="width:'+Math.max(0,Math.min(100,Number(r.pct||0)))+'%"></div></div>'+
          '<div class="meta">'+esc(r.detail||r.error||r.stage)+'</div>'+
          '<div id="log_'+esc(r.run_uid)+'" class="logs"></div></div>';
      }).join('');
      Object.keys(openLogs).forEach(function(uid){
        var el=document.getElementById('log_'+uid);
        if(el){el.style.display='block';loadLogs(uid);}
      });
    }
    var ab=document.getElementById('actBody');
    ab.innerHTML=(d.activity||[]).slice(0,12).map(function(a){
      return '<tr><td class="meta">'+esc(a.created_at||'')+'</td><td>'+esc(a.tool||'')+'</td><td>'+esc(a.action||'')+': '+esc((a.detail||'').slice(0,120))+'</td></tr>';
    }).join('');
  }).catch(function(){});
}
document.getElementById('cmdInput').addEventListener('keydown',function(e){if(e.key==='Enter')sendCmd();});
refreshFeed();
setInterval(refreshFeed, 3500);
</script>
</body>
</html>"""
    return Response(html, mimetype="text/html")
