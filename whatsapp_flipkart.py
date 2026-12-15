import base64
import csv
import ctypes
import hashlib
import io
import json
import logging
import mimetypes
import os
import queue
import re
import shutil
import tempfile
import threading
import time
import zipfile
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime
from pathlib import Path

from flask import Blueprint, Response, jsonify, request

from db import log_activity
from flipkart_orders import REPORT_FILENAME, read_report_entries

flipkart_whatsapp_bp = Blueprint("flipkart_whatsapp", __name__)
log = logging.getLogger("flipkart_whatsapp")
log.setLevel(logging.INFO)
if not log.handlers:
    _h = logging.StreamHandler()
    _h.setFormatter(logging.Formatter("%(asctime)s %(name)s %(message)s"))
    log.addHandler(_h)

WA_URL = "https://web.whatsapp.com/"
BROWSER_DATA_DIR = Path(__file__).parent / ".whatsapp_browser_data"
WA_JS_PATH = (Path(__file__).parent / "whatsapp-order-media-extension"
              / "lib" / "wppconnect-wa.js")
CHAT_REPORT_FILENAME = "WhatsAppMediaReport.csv"
# Unarchive a chat after its files were saved into the order folder.
# Off while testing: matched chats are saved but stay archived (failed chats
# are still marked unread).  Set to True to unarchive them again.
UNARCHIVE_ON_SUCCESS = False
# Screenshots of media-panel problems, to fix selectors after WhatsApp updates.
UI_DEBUG_DIR = Path(__file__).parent / "whatsapp_debug"
UI_DEBUG_MAX_PER_RUN = 15
# Chats with one of these results in the report are skipped on the next run.
PROCESSED_STATUSES = {"done", "partial", "failed", "skipped"}
UI_SELECT_TIMEOUT_SEC = 240
LOGIN_TIMEOUT_SEC = 300
SYNC_TIMEOUT_SEC = 240
DOWNLOAD_BATCH = 8          # files transferred from the page per round trip
DOWNLOAD_CONCURRENCY = 4    # parallel WhatsApp downloads inside the page
PANEL_COUNT_TIMEOUT_SEC = 3.0
MAX_MEDIA_PER_CHAT = 1500
OCR_MAX_WIDTH = 900         # screenshots are OCR'd at this width (fast + readable)
OCR_TILE_HEIGHT = 2000      # very tall (scrolling) screenshots are OCR'd in tiles
OCR_WORKERS = max(4, min(6, (os.cpu_count() or 8) // 2))
MAX_BROWSER_WORKERS = 3
DEFAULT_BROWSER_WORKERS = 2
# Proactively replace the WhatsApp Web tab to flush leaked Blob/ZIP & Store RAM
RECYCLE_AFTER_CHATS = 10
RECYCLE_AFTER_FILES = 200
MAX_CRASH_RETRIES = 2


# Read once by WA-JS when it loads (same settings as the Chrome extension).
WPP_CONFIG_JS = """
window.WPPConfig = Object.assign({}, window.WPPConfig, {
  disableGoogleAnalytics: true,
  deviceName: false,
  syncAllStatus: false,
});
"""

STATUS_JS = """() => {
  const W = window.WPP;
  // A proxy / security interstitial can be served on the WhatsApp URL.
  const isWhatsApp = /whatsapp/i.test(document.title || '') || !!document.querySelector('#app');
  if (!W || !W.conn || !W.chat) return { wpp: false, isWhatsApp, title: document.title || '' };
  try {
    if (!W.isReady) return { wpp: true, stage: 'loading' };
    if (!W.conn.isAuthenticated()) return { wpp: true, stage: 'login' };
    if (!W.conn.isMainReady()) return { wpp: true, stage: 'syncing' };
    let me = '';
    try { const u = W.conn.getMyUserId(); me = (u && u.user) || ''; } catch (_) {}
    return { wpp: true, stage: 'ready', me };
  } catch (e) {
    return { wpp: true, stage: 'loading', error: String(e) };
  }
}"""

# Helper API installed into the page once WA-JS is ready (window.__fkwa).
HELPER_JS = r"""() => {
  if (window.__fkwa && window.__fkwa.v === 4) return true;
  const WPP = window.WPP;
  const str = (v) => (typeof v === 'string' ? v : '');
  const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
  const msgId = (m) => (m && m.id ? m.id._serialized || String(m.id) : '');
  const isFromMe = (m) => !!(m && m.id && m.id.fromMe);
  // Types shown in WhatsApp's "Media" (image, video, GIF) and "Docs" tabs.
  const SAVE_TYPES = new Set(['image', 'video', 'document']);
  const URL_RE = /(https?:\/\/|www\.)\S+/i;

  function errText(e) {
    if (!e) return 'Unknown error';
    if (typeof e === 'string') return e;
    return e.message || e.code || e.name || JSON.stringify(e);
  }

  function withTimeout(p, ms, what) {
    let timer;
    return Promise.race([
      p,
      new Promise((_, rej) => { timer = setTimeout(() => rej(new Error(what + ' timed out')), ms); }),
    ]).finally(() => clearTimeout(timer));
  }

  async function resolvePhone(wid) {
    try {
      if (wid.server === 'c.us') return wid.user;
      if (typeof wid.isLid === 'function' && wid.isLid()) {
        const entry = await withTimeout(WPP.contact.getPnLidEntry(wid), 5000, 'Phone lookup');
        return (entry && entry.phoneNumber && entry.phoneNumber.user) ||
               (entry && entry.phoneNumber && entry.phoneNumber.id) || '';
      }
    } catch (_) { /* number unknown */ }
    return '';
  }

  async function archivedModels() {
    return withTimeout(WPP.chat.list({ onlyArchived: true, ignoreGroupMetadata: true }), 30000, 'Reading archived chats');
  }

  async function listArchived() {
    const out = [];
    for (const c of await archivedModels()) {
      const wid = c.id;
      const id = wid._serialized || String(wid);
      out.push({
        id,
        t: Number(c.t) || 0,
        isGroup: !!c.isGroup || /@(g\.us|newsletter|broadcast)$/.test(id),
        title: str(c.formattedTitle) || str(c.name),
        pushname: (c.contact && str(c.contact.pushname)) || '',
        phone: await resolvePhone(wid),
      });
    }
    // Oldest activity first = bottom of WhatsApp's archived list first.
    out.sort((a, b) => a.t - b.t);
    return out;
  }

  async function messages(chatId, media) {
    const opts = media ? { count: -1, media } : { count: -1 };
    const list = await withTimeout(WPP.chat.getMessages(chatId, opts), 60000, 'Reading messages');
    return Array.isArray(list) ? list : [];
  }

  function uniq(list) {
    const seen = new Set();
    const out = [];
    for (const m of list || []) {
      const id = msgId(m);
      if (!id || seen.has(id)) continue;
      seen.add(id);
      out.push(m);
    }
    return out;
  }

const remoteOf = (m) => {
  const r = m && m.id && m.id.remote;
  return r ? r._serialized || String(r) : '';
};

// Every id this chat's messages can be stored under (phone number and
// privacy @lid form of the same contact).
async function chatIds(chatId) {
  const ids = new Set([chatId]);
  try {
    const c = WPP.chat.get(chatId);
    if (c && c.id) ids.add(c.id._serialized || String(c.id));
  } catch (_) {}
  try {
    const e = await withTimeout(WPP.contact.getPnLidEntry(chatId), 5000, 'Phone lookup');
    for (const w of [e && e.lid, e && e.phoneNumber]) {
      if (w) ids.add(w._serialized || String(w));
    }
  } catch (_) {}
  return ids;
}
 function toItems(list) {
  const items = [];
  const seen = new Set();
    for (const m of list) {
      if (!SAVE_TYPES.has(m.type)) continue;
      const id = msgId(m);
      if (!id || seen.has(id)) continue;
      seen.add(id);
      items.push({
        id,
        kind: m.type,
        gif: !!m.isGif,
        fromMe: isFromMe(m),
        t: Number(m.t) || 0,
        mimetype: str(m.mimetype),
        filename: str(m.filename),
        size: Number(m.size) || 0,
        viewOnce: !!m.isViewOnce,
      });
    }
    return items.sort((a, b) => a.t - b.t);
}

async function scan(chatId) {
  const ids = await chatIds(chatId);
  // WA-JS's media queries are NOT limited to one chat (they returned media
  // of every chat), so every list is filtered to this chat's messages.
  const mine = (list) => (list || []).filter((m) => ids.has(remoteOf(m)));
  const rawAll = uniq(await messages(chatId));
  let all = mine(rawAll);
  // ids did not match but the list is clearly one chat: use it
  if (!all.length && new Set(rawAll.map(remoteOf)).size === 1) all = rawAll;
  let mediaTab = [], docsTab = [], linksTab = [];
  try { mediaTab = mine(uniq(await messages(chatId, 'all'))); } catch (_) {}
  try { docsTab = mine(uniq(await messages(chatId, 'document'))); } catch (_) {}
  try { linksTab = mine(uniq(await messages(chatId, 'url'))); } catch (_) {}

  // Two candidate lists: WhatsApp's media index (what the Media / Docs tabs
  // use) and the full chat history.  Python picks the one matching the
  // "Media, links and docs" count.
  const itemsIndex = toItems([...mediaTab, ...docsTab]);
  const itemsFull = toItems(all);
    const texts = [];
    const linkIds = new Set();
    for (const m of all) {
      const t = Number(m.t) || 0;
      const me = isFromMe(m);
      if (m.type === 'chat') {
        const body = str(m.body);
        if (body) texts.push({ fromMe: me, t, text: body });
        if (URL_RE.test(body)) linkIds.add(msgId(m));
      } else {
        // never m.body here: for media it holds the base64 thumbnail
        if (str(m.caption)) texts.push({ fromMe: me, t, text: m.caption });
        if (m.type === 'document' && str(m.filename)) texts.push({ fromMe: me, t, text: m.filename });
      }
    }
 for (const m of linksTab) linkIds.add(msgId(m));

  return {
    itemsIndex,
    itemsFull,
    texts,
    totalMsgs: all.length,
    chatIds: [...ids],
    counts: { links: linkIds.size },
  };
}

  function toBlob(data, mimetype) {
    if (data instanceof Blob) return data;
    if (data && typeof data.forceToBlob === 'function') {
      const b = data.forceToBlob();
      if (b instanceof Blob) return b;
    }
    if (data instanceof ArrayBuffer || ArrayBuffer.isView(data)) {
      return new Blob([data], { type: mimetype || 'application/octet-stream' });
    }
    throw new Error('WhatsApp returned no file data');
  }

  function blobToB64(blob) {
    return new Promise((resolve, reject) => {
      const fr = new FileReader();
      fr.onload = () => {
        const s = String(fr.result || '');
        resolve(s.slice(s.indexOf(',') + 1));
      };
      fr.onerror = () => reject(fr.error || new Error('read failed'));
      fr.readAsDataURL(blob);
    });
  }

  async function fetchOne(id) {
    let msg = null;
    try { msg = await withTimeout(WPP.chat.getMessageById(id), 15000, 'Message lookup'); } catch (_) {}
    if (msg && msg.isViewOnce) {
      return { id, ok: false, error: 'View-once media cannot be downloaded on WhatsApp Web' };
    }
    const mime = (msg && str(msg.mimetype)) || '';
    let last = null;
    for (let attempt = 0; attempt < 3; attempt++) {
      try {
        const blob = toBlob(await withTimeout(WPP.chat.downloadMedia(id), 120000, 'Download'), mime);
        if (!blob.size) throw new Error('Downloaded file is empty');
        return { id, ok: true, b64: await blobToB64(blob), mime: blob.type || mime, size: blob.size };
      } catch (e) {
        last = e;
        await sleep(1200 * (attempt + 1));
      }
    }
    return { id, ok: false, error: errText(last) };
  }

  async function fetchMany(ids, concurrency) {
    const out = new Array(ids.length);
    let next = 0;
    async function worker() {
      while (next < ids.length) {
        const k = next++;
        out[k] = await fetchOne(ids[k]);
      }
    }
    const n = Math.max(1, Math.min(concurrency || 1, ids.length));
    await Promise.all(Array.from({ length: n }, worker));
    return out;
  }

function activeId() {
    try {
      const a = WPP.chat.getActiveChat();
      return a && a.id ? a.id._serialized || String(a.id) : '';
    } catch (_) {
      return '';
    }
  }

  // Opens the chat; never waits forever.  WhatsApp sometimes shows the chat
  // but its open() promise never resolves, so we watch which chat is open
  // instead of waiting for the promise.  ok = the chat really is the open one.
  async function open(chatId) {
    let error = '', settled = false;
    try {
      Promise.resolve(WPP.chat.openChatBottom(chatId)).then(
        () => { settled = true; },
        (e) => { settled = true; error = errText(e); });
    } catch (e) {
      settled = true;
      error = errText(e);
    }
    let ids;
    try { ids = await withTimeout(chatIds(chatId), 5000, 'Chat ids'); } catch (_) { ids = new Set([chatId]); }
    const end = Date.now() + 15000;
    while (Date.now() < end) {
      if (ids.has(activeId())) {
        await sleep(400);                  // let the conversation render
        return { ok: true, error };
      }
      if (settled && error) break;
      await sleep(250);
    }
    return { ok: ids.has(activeId()), error: error || 'the chat did not open within 15 s', active: activeId() };
  }

  async function close(chatId) {
    try { await withTimeout(WPP.chat.closeChat(chatId), 10000, 'Closing the chat'); } catch (_) {}
  }

  async function unarchive(chatId) {
    await close(chatId);
    await withTimeout(WPP.chat.unarchive(chatId), 20000, 'Unarchive');
    await sleep(300);
    const c = WPP.chat.get(chatId);
    return !(c && c.archive);
  }
  async function markUnread(chatId) {
    // An open chat would immediately be marked as read again.
    await close(chatId);
    await withTimeout(WPP.chat.markIsUnread(chatId), 20000, 'Marking as unread');
    return true;
  }

  async function archivedCount() {
    return (await archivedModels()).length;
  }

  window.__fkwa = {v:4, listArchived, archivedCount, scan, fetchMany, open, close, unarchive, markUnread };
  return true;
}"""

# Reads the number next to "Media, links and docs" in the contact info panel.
PANEL_COUNT_JS = r"""() => {
  const label = /^media,?\s+links,?\s+and\s+docs$/i;
  const ownText = (el) => {
    let s = '';
    for (const n of el.childNodes) if (n.nodeType === 3) s += n.nodeValue;
    s = s.trim();
    return s || (el.childElementCount ? '' : (el.textContent || '').trim());
  };
  for (const el of document.querySelectorAll('#app span, #app div, #app button, #app li')) {
    if (!label.test(ownText(el))) continue;
    let n = el;
    for (let i = 0; i < 6 && n; i++) {
      n = n.parentElement;
      if (!n) break;
      const m = (n.innerText || '').replace(/\s+/g, ' ').match(/media,?\s+links,?\s+and\s+docs\s*([\d,]+)/i);
      if (m) return parseInt(m[1].replace(/,/g, ''), 10);
    }
  }
  return null;
}"""
# Screen helpers for driving WhatsApp's own UI like a person does
# (window.__fkui): scroll the chat to the top, open the media panel, find the
# tiles / document rows and their tick boxes, the "N selected" counter and the
# download button.  Pure DOM, no class names (they change with every release).
UI_JS = r"""() => {
  if (window.__fkui && window.__fkui.v === 4) return true;
  const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
  const rectOf = (el) => el.getBoundingClientRect();
  const visible = (el) => {
    const r = rectOf(el);
    return r.width > 0 && r.height > 0 && r.bottom > 0 && r.top < innerHeight && r.right > 0 && r.left < innerWidth;
  };
  const onRight = (el) => rectOf(el).left >= innerWidth * 0.45;
  const center = (el) => { const r = rectOf(el); return { x: r.left + r.width / 2, y: r.top + r.height / 2 }; };
  const CHECKBOX = '[role="checkbox"], input[type="checkbox"], [aria-checked]';

const rendered = (el) => { const r = rectOf(el); return r.width > 0 && r.height > 0; };
  // Text of the element itself (its own text nodes), or of a leaf element.
  const ownText = (el) => {
    let s = '';
    for (const n of el.childNodes) if (n.nodeType === 3) s += n.nodeValue;
    s = s.trim();
    return s || (el.childElementCount ? '' : (el.textContent || '').trim());
  };
  const TEXT_SEL = '#app span, #app div, #app button, #app h1, #app h2, #app li, #app [role="tab"]';

  // First element whose own text matches; inView=false also finds elements
  // scrolled out of view inside a panel.
  function findText(re, rightOnly, inView = true) {
    for (const el of document.querySelectorAll(TEXT_SEL)) {
      const t = ownText(el);
      if (!t || t.length > 60 || !re.test(t)) continue;
      if (!(inView ? visible(el) : rendered(el)) || (rightOnly && !onRight(el))) continue;
      return el;
    }
    return null;
  }
  const leafText = (re, rightOnly) => findText(re, rightOnly, true);
  function selectedCount() {
    const el = leafText(/^\d+\s+selected$/i, true);
    return el ? parseInt(el.textContent, 10) : 0;
  }
  function tab(name) {
    const el = leafText(new RegExp('^' + name + '$', 'i'), true);
    return el ? center(el) : null;
  }
  function mediaLinksDocsEl() {
    return findText(/^media,?\s+links,?\s+and\s+docs$/i, true, false);
  }
  function mediaLinksDocs() {
    const el = mediaLinksDocsEl();
    if (!el) return null;
    const btn = el.closest('button, [role="button"]') || el;
    const r = rectOf(btn);
    if (r.top < 110 || r.bottom > innerHeight - 40) {
      btn.scrollIntoView({ block: 'center', behavior: 'instant' });
    }
    return center(btn);
  }
  function clickMediaLinksDocs() {
    const el = mediaLinksDocsEl();
    if (!el) return false;
    const btn = el.closest('button, [role="button"]') || el;
    btn.scrollIntoView({ block: 'center', behavior: 'instant' });
    btn.click();
    return true;
  }
  // Contact / business info drawer is open
  function infoOpen() {
    return !!(findText(/^(contact|business|group) info$/i, true) || mediaLinksDocs());
  }
  // Media / Docs / Links panel is open
  function galleryOpen() {
    return !!(leafText(/^docs$/i, true) && leafText(/^links$/i, true));
  }
  // Click points in the chat header: name/number, profile picture, menu (⋮)
  function headerTargets() {
    const header = document.querySelector('#main header');
    if (!header) return null;
    const hr = rectOf(header);
    const title = [...header.querySelectorAll('span[dir="auto"], span[title], div[title]')]
      .find((e) => visible(e) && (e.textContent || '').trim());
    const avatar = [...header.querySelectorAll('img, [data-icon*="default-user"], [data-icon*="avatar"]')]
      .find(visible);
    let menu = [...header.querySelectorAll('[data-icon="menu"], [data-icon*="more"], [aria-label="Menu"], [aria-label*="options" i]')]
      .find(visible);
    if (menu) menu = menu.closest('button, [role="button"]') || menu;
    return {
      title: title ? center(title) : null,
      avatar: avatar ? center(avatar) : null,
      menu: menu ? center(menu) : null,
      left: { x: hr.left + 90, y: hr.top + hr.height / 2 },
    };
  }
  function menuItem(re) {
    for (const el of document.querySelectorAll('#app li, #app [role="menuitem"], #app [role="button"], #app span, #app div')) {
      const t = ownText(el);
      if (t && t.length < 40 && re.test(t) && visible(el)) return center(el);
    }
    return null;
  }
  // What is on the right side of the screen (for the debug file).
  function dumpRight() {
    const texts = new Set(), icons = new Set(), labels = new Set();
    for (const el of document.querySelectorAll('#app *')) {
      if (!visible(el) || !onRight(el)) continue;
      const t = ownText(el);
      if (t && t.length < 80) texts.add(t);
      const di = el.getAttribute('data-icon'); if (di) icons.add(di);
      const al = el.getAttribute('aria-label'); if (al) labels.add(al);
      if (texts.size > 200) break;
    }
    const header = document.querySelector('#main header');
    return { width: innerWidth, height: innerHeight, texts: [...texts], icons: [...icons],
             labels: [...labels], header: header ? header.innerText.slice(0, 200) : '(no #main header)' };
  }

  function galleryOnTop() {
    const t = leafText(/^docs$/i, true) || leafText(/^media$/i, true);
    if (!t) return false;
    const c = center(t);
    const e = document.elementFromPoint(c.x, c.y);
    const root = galleryRoot();
    return !!e && (t.contains(e) || e.contains(t) || (!!root && root.contains(e)));
  }

  function galleryRoot() {
    const t = leafText(/^docs$/i, true) || leafText(/^media$/i, true);
    let n = t;
    while (n && n !== document.body) {
      if (rectOf(n).height >= innerHeight * 0.6) return n;
      n = n.parentElement;
    }
    return null;
  }
  function scroller(root) {
    let best = null, area = 0;
    for (const el of root.querySelectorAll('div')) {
      if (el.scrollHeight <= el.clientHeight + 4 || el.clientHeight < 120) continue;
      const oy = getComputedStyle(el).overflowY;
      if (oy !== 'auto' && oy !== 'scroll') continue;
      const r = rectOf(el);
      if (r.width * r.height > area) { area = r.width * r.height; best = el; }
    }
    return best;
  }
  const isChecked = (el) => !!el.querySelector('[aria-checked="true"], input[type="checkbox"]:checked');

  // Fully visible media tiles ('media') or document rows ('docs').
  function items(kind) {
    const root = galleryRoot();
    if (!root) return null;
    const sc = scroller(root);
    const area = rectOf(sc || root);
    const tabEl = leafText(/^media$/i, true);
    const minTop = Math.max(area.top, tabEl ? rectOf(tabEl).bottom + 4 : area.top);
    const scrollTop = sc ? sc.scrollTop : 0;
    const cands = [];
    for (const el of (sc || root).querySelectorAll('div, button, a, li')) {
      const r = rectOf(el);
      if (r.width < 40 || r.height < 30) continue;
      if (r.top < minTop - 2 || r.bottom > area.bottom + 2) continue;
      if (kind === 'media') {
        const big = Math.max(r.width, r.height);
        if (big > 420 || Math.abs(r.width - r.height) > 0.2 * big) continue;
        if (!el.querySelector('img, video, canvas, [style*="background-image"]') &&
            !/url\(/.test(el.style.backgroundImage || '')) continue;
      } else {
        if (r.width < area.width * 0.6 || r.height < 36 || r.height > 240) continue;
        if (!(el.innerText || '').trim()) continue;
        if (!el.querySelector('[data-icon], img, ' + CHECKBOX)) continue;
      }
      cands.push(el);
    }
    const outer = cands.filter((el) => !cands.some((o) => o !== el && o.contains(el)));
    return outer.map((el) => {
      const r = rectOf(el);
      const top = Math.round((r.top - area.top + scrollTop) / 12);
      return {
        // position inside the list: stable while scrolling (rows are recycled)
        key: kind === 'media' ? top + ':' + Math.round((r.left - area.left) / 12) : 'r' + top,
        x: r.left + r.width / 2, y: r.top + r.height / 2,
        left: r.left, top: r.top, w: r.width, h: r.height,
        checked: isChecked(el),
      };
    }).sort((a, b) => a.top - b.top || a.left - b.left);
  }

  function checkboxIn(left, top, w, h) {
    for (const el of document.querySelectorAll(CHECKBOX)) {
      if (!visible(el)) continue;
      const c = center(el);
      if (c.x >= left - 4 && c.x <= left + w + 4 && c.y >= top - 4 && c.y <= top + h + 4) {
        return { x: c.x, y: c.y, checked: el.getAttribute('aria-checked') === 'true' || el.checked === true };
      }
    }
    return null;
  }

  function scroll(mode) {
    const root = galleryRoot();
    const sc = root && scroller(root);
    if (!sc) return { atBottom: true, scrollable: false, scrollHeight: 0 };
    if (mode === 'top') sc.scrollTop = 0;
    else if (mode === 'down') sc.scrollTop = sc.scrollTop + Math.max(120, Math.floor(sc.clientHeight * 0.6));
    return {
      atBottom: sc.scrollTop + sc.clientHeight >= sc.scrollHeight - 4,
      scrollable: true,
      scrollHeight: sc.scrollHeight,
    };
  }

  // Download icon in the selection bar at the top of the media panel.
  function downloadButton() {
    const near = (e) => visible(e) && onRight(e) && rectOf(e).top < 160;
    let el = [...document.querySelectorAll('[data-icon*="download" i]')].find(near);
    if (!el) {
      el = [...document.querySelectorAll('[aria-label], [title]')].find((e) => near(e) &&
        /download/i.test(e.getAttribute('aria-label') || e.getAttribute('title') || ''));
    }
    if (!el) return null;
    return center(el.closest('button, [role="button"]') || el);
  }

  async function scrollChatTop(maxMs) {
    const main = document.querySelector('#main');
    if (!main) return { ok: false };
    let sc = null, best = 0;
    for (const el of main.querySelectorAll('div')) {
      if (el.scrollHeight <= el.clientHeight + 20 || el.clientHeight < 150) continue;
      const oy = getComputedStyle(el).overflowY;
      if (oy !== 'auto' && oy !== 'scroll') continue;
      if (el.clientHeight > best) { best = el.clientHeight; sc = el; }
    }
    if (!sc) return { ok: true, scrolled: false };
    const end = Date.now() + (maxMs || 20000);
    let last = -1, stable = 0;
    while (Date.now() < end && stable < 3) {
      sc.scrollTop = 0;
      const older = leafText(/older messages/i, false);
      if (older) (older.closest('button, [role="button"]') || older).click();
      await sleep(450);
      if (sc.scrollHeight === last && sc.scrollTop <= 2) stable++;
      else { stable = 0; last = sc.scrollHeight; }
    }
    return { ok: true, scrolled: true, reachedTop: stable >= 3 };
  }

  window.__fkui = {v:4, selectedCount, tab, mediaLinksDocs, clickMediaLinksDocs, infoOpen,
                   galleryOpen, headerTargets, menuItem, dumpRight, galleryOnTop, items,
                   checkboxIn, scroll, downloadButton, scrollChatTop };
  return true;
}"""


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


# ── Order id extraction & matching ──────────────────────────────────

# "OD" (OCR may read O as 0/Q, D as 0/O) + a run of digits / digit look-alikes.
_OD_RE = re.compile(r"[O0Q]\s?[D0O]\s?[:#.\-]?\s?([0-9OQDILSBZ|]{14,24})", re.I)
_TEXT_OD_RE = re.compile(r"(?<![A-Z0-9])OD\s?[:#.\-]?\s?(\d{14,24})", re.I)
_BARE18_RE = re.compile(r"(?<!\d)(\d{18})(?!\d)")
_DIGIT_GAP_RE = re.compile(r"(?<=\d)[ \-](?=\d)")
_CONFUSABLES = str.maketrans({"O": "0", "Q": "0", "D": "0", "I": "1", "L": "1",
                              "|": "1", "S": "5", "B": "8", "Z": "2"})


def _edit_distance(a: str, b: str, cap: int = 3) -> int:
    """Levenshtein distance, early-exiting once it exceeds `cap`."""
    if abs(len(a) - len(b)) > cap:
        return cap + 1
    prev = list(range(len(b) + 1))
    for i, ca in enumerate(a, 1):
        cur = [i] + [0] * len(b)
        for j, cb in enumerate(b, 1):
            cur[j] = min(prev[j] + 1, cur[j - 1] + 1, prev[j - 1] + (ca != cb))
        if min(cur) > cap:
            return cap + 1
        prev = cur
    return prev[-1]


def _od_digit_runs(text: str) -> list[str]:
    """Digit strings that follow an 'OD' marker (OCR look-alikes normalised)."""
    text = _DIGIT_GAP_RE.sub("", text or "")
    return [m.group(1).upper().translate(_CONFUSABLES) for m in _OD_RE.finditer(text)]


def _text_od_digit_runs(text: str) -> list[str]:
    """Digit strings starting with 'OD' in typed chat text (no OCR confusables)."""
    text = _DIGIT_GAP_RE.sub("", text or "")
    return [m.group(1) for m in _TEXT_OD_RE.finditer(text)]


_SHIPPED_RE = re.compile(r"\bshipped\b", re.I)
_MONTH_PAT = r"(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Sept|Oct|Nov|Dec)[a-z]*"
_SHIP_DATE_RE = re.compile(
    rf"\b(?:(?:Mon|Tue|Wed|Thu|Fri|Sat|Sun)[a-z]*[,\s]+)?"
    rf"(?:{_MONTH_PAT}\s+\d{{1,2}}(?:st|nd|rd|th)?(?:\s*,?\s*\d{{2,4}})?"
    rf"|\d{{1,2}}(?:st|nd|rd|th)?\s+{_MONTH_PAT}(?:\s*,?\s*\d{{2,4}})?"
    rf"|Today|Tomorrow|Yesterday)\b",
    re.I,
)


def _extract_shipped_from_boxes(boxes: list[dict]) -> str:
    """Find the date directly below (or right of) the 'Shipped' label using OCR box geometry."""
    shipped_boxes = [b for b in boxes if _SHIPPED_RE.search(b["text"]) and len(b["text"]) <= 35]
    for s in shipped_boxes:
        m = _SHIPPED_RE.search(s["text"])
        # 1. Date inside the same box, e.g. "Shipped Dec 17"
        dm = _SHIP_DATE_RE.search(s["text"][m.end():])
        if dm:
            return " ".join(dm.group(0).split())

        # 2. Date directly below "Shipped" in the same column (Flipkart 3-column timeline)
        below: list[tuple[float, str]] = []
        for b in boxes:
            if b is s or len(b["text"]) > 35 or "cancel" in b["text"].lower():
                continue
            dm = _SHIP_DATE_RE.search(b["text"])
            if not dm:
                continue
            dy = b["y0"] - s["y1"]
            if b["cy"] <= s["cy"] or not (-s["h"] * 0.3 <= dy <= max(s["h"] * 4.5, 95)):
                continue
            dx = abs(b["cx"] - s["cx"])
            h_overlap = min(b["x1"], s["x1"]) >= max(b["x0"], s["x0"]) - 20
            if dx <= max(s["w"] * 1.6, 110) or h_overlap:
                below.append((max(0.0, dy) + dx * 0.8, " ".join(dm.group(0).split())))
        if below:
            below.sort(key=lambda t: t[0])
            return below[0][1]

        # 3. Date directly to the right on the same row (vertical timeline fallback)
        right: list[tuple[float, str]] = []
        for b in boxes:
            if b is s or len(b["text"]) > 35 or "cancel" in b["text"].lower():
                continue
            dm = _SHIP_DATE_RE.search(b["text"])
            if not dm:
                continue
            if abs(b["cy"] - s["cy"]) <= max(s["h"] * 0.9, 18):
                dx = b["x0"] - s["x1"]
                if 0 <= dx <= max(s["w"] * 3.0, 200):
                    right.append((dx, " ".join(dm.group(0).split())))
        if right:
            right.sort(key=lambda t: t[0])
            return right[0][1]
    return ""


def _extract_shipped_from_lines(lines: list[str]) -> str:
    """Text-only fallback when OCR bounding boxes are unavailable (e.g. selectable PDF text)."""
    for i, line in enumerate(lines):
        m = _SHIPPED_RE.search(line)
        if not m:
            continue
        dm = _SHIP_DATE_RE.search(line[m.end():])
        if dm:
            return " ".join(dm.group(0).split())
        # Flipkart 3-column order: Shipped, Delivery, <Order Confirmed date>, <Shipped date>
        if i + 3 < len(lines) and re.search(r"\bdelivery\b", lines[i + 1], re.I):
            for offset in (3, 2):
                if i + offset < len(lines) and len(lines[i + offset]) <= 35:
                    dm = _SHIP_DATE_RE.search(lines[i + offset])
                    if dm:
                        return " ".join(dm.group(0).split())
        if i + 1 < len(lines) and len(lines[i + 1]) <= 35 and "cancel" not in lines[i + 1].lower():
            dm = _SHIP_DATE_RE.search(lines[i + 1])
            if dm:
                return " ".join(dm.group(0).split())
    return ""


class OrderIndex:
    """FlipkartReport.txt + order folders of one ship image folder."""

    def __init__(self, base: Path):
        self.base = base
        self.entries = read_report_entries(base)
        self.by_digits: dict[str, dict] = {}
        for e in self.entries:
            oid = e["order_id"].strip().strip("'").upper()
            if oid.startswith("OD") and oid[2:].isdigit():
                self.by_digits.setdefault(oid[2:], e)
        self.folders = sorted(p for p in base.iterdir() if p.is_dir())

    def match(self, digits: str, fuzzy: bool) -> tuple[str, str] | None:
        """Classify an extracted digit string.

        Returns ("exact" | "fuzzy" | "unknown", 18-digit id) or None for noise.
        Fuzzy matching (OCR misread one digit) only accepts a single clear
        winner, so two near-identical order ids can never be confused.
        """
        variants = [digits] + ([digits[:18]] if len(digits) > 18 else [])
        for v in variants:
            if v in self.by_digits:
                return "exact", v
        if fuzzy:
            for v in variants:
                if not 17 <= len(v) <= 19:
                    continue
                dists = sorted((_edit_distance(v, r), r) for r in self.by_digits)
                if dists and dists[0][0] <= 1 and (len(dists) == 1 or dists[1][0] >= 3):
                    return "fuzzy", dists[0][1]
        for v in variants:
            if len(v) == 18:
                return "unknown", v
        return None

    def folder_for(self, digits: str) -> Path | None:
        entry = self.by_digits[digits]
        folder = self.base / entry["folder_key"]
        if folder.is_dir():
            return folder
        same_digits = [f for f in self.folders if f.name.endswith("-" + entry["digits"])]
        return same_digits[0] if len(same_digits) == 1 else None


class OrderIdFinder:
    """Collects order id evidence for one chat."""

    def __init__(self, index: OrderIndex):
        self.index = index
        self.found: dict[str, dict] = {}  # 18 digits -> {"known": bool, "sources": set}

    def _add(self, kind_digits, source: str) -> str | None:
        if not kind_digits:
            return None
        kind, digits = kind_digits
        rec = self.found.setdefault(digits, {"known": kind != "unknown", "sources": set()})
        rec["sources"].add(source)
        return digits

    def add_text(self, text: str, source: str = "chat text", od_only: bool = False) -> None:
        runs = _text_od_digit_runs(text) if od_only else _od_digit_runs(text)
        for run in runs:
            self._add(self.index.match(run, fuzzy=False), source)
        if od_only:
            return
        # Bare 18-digit numbers only count when they are a known order.
        for d in _BARE18_RE.findall(_DIGIT_GAP_RE.sub("", text or "")):
            if d in self.index.by_digits:
                self._add(("exact", d), source)

    def add_ocr(self, lines: list[str], source: str) -> list[str]:
        hits: list[str] = []
        for line in lines:
            for run in _od_digit_runs(line):
                d = self._add(self.index.match(run, fuzzy=True), source)
                if d:
                    hits.append(d)
        if not hits:
            # The id may be split over two OCR lines.
            for run in _od_digit_runs(" ".join(lines)):
                d = self._add(self.index.match(run, fuzzy=True), source)
                if d:
                    hits.append(d)
        return hits

    def ids(self) -> list[str]:
        return sorted(self.found)

    def sources(self, digits: str) -> str:
        return ", ".join(sorted(self.found[digits]["sources"]))[:300]


# ── OCR (thread pool; onnxruntime releases the GIL) ───────────────────

_ocr_local = threading.local()
_ocr_init_lock = threading.Lock()
_ocr_pool: ThreadPoolExecutor | None = None


def _ocr_engine():
    eng = getattr(_ocr_local, "engine", None)
    if eng is not None:
        return eng, _ocr_local.np
    with _ocr_init_lock:
        import numpy as np
        import rapidocr_onnxruntime.utils as ort_utils
        from rapidocr_onnxruntime import RapidOCR

        # Two onnxruntime threads per engine so several engines share the CPU.
        # The patch is restored right away so no other OCR user is affected.
        base_options = ort_utils.SessionOptions

        def _limited():
            opts = base_options()
            opts.intra_op_num_threads = 2
            opts.inter_op_num_threads = 1
            return opts

        ort_utils.SessionOptions = _limited
        try:
            eng = RapidOCR()
        finally:
            ort_utils.SessionOptions = base_options
        eng.use_angle_cls = False   # screenshots are upright; saves time
        # Detect text boxes on a <=960px copy (fast); recognition still reads
        # the boxes from the full-resolution image (accurate).
        det_resize = eng.text_detector.preprocess_op[0]
        det_resize.limit_type, det_resize.limit_side_len = "max", 960
    _ocr_local.engine, _ocr_local.np = eng, np
    return eng, np


def _ocr_pil(img) -> tuple[list[str], str]:
    from PIL import Image, ImageOps

    eng, np = _ocr_engine()
    img = ImageOps.exif_transpose(img).convert("RGB")
    w, h = img.size
    if w > OCR_MAX_WIDTH:
        img = img.resize((OCR_MAX_WIDTH, max(1, round(h * OCR_MAX_WIDTH / w))),
                         Image.BILINEAR)
        w, h = img.size
    if h <= OCR_TILE_HEIGHT * 1.25:
        tiles = [(0, img)]
    else:
        step = OCR_TILE_HEIGHT - 150
        tiles = [(y, img.crop((0, y, w, min(h, y + OCR_TILE_HEIGHT)))) for y in range(0, h, step)]
    lines: list[str] = []
    boxes: list[dict] = []
    for y_off, tile in tiles:
        res, _ = eng(np.asarray(tile))
        if res:
            for r in res:
                txt = str(r[1]).strip()
                if not txt:
                    continue
                lines.append(txt)
                pts = r[0]
                xs = [float(p[0]) for p in pts]
                ys = [float(p[1]) + y_off for p in pts]
                x0, x1 = min(xs), max(xs)
                y0, y1 = min(ys), max(ys)
                boxes.append({
                    "text": txt,
                    "x0": x0, "x1": x1, "y0": y0, "y1": y1,
                    "cx": (x0 + x1) / 2.0, "cy": (y0 + y1) / 2.0,
                    "w": max(1.0, x1 - x0), "h": max(1.0, y1 - y0),
                })
    shipped = _extract_shipped_from_boxes(boxes) or _extract_shipped_from_lines(lines)
    return lines, shipped


def _ocr_file(path: str, mime: str) -> tuple[list[str], str]:
    """Text lines and Shipped date of an image or of the first pages of a PDF."""
    if mime == "application/pdf" or path.lower().endswith(".pdf"):
        import fitz
        from PIL import Image

        lines: list[str] = []
        shipped = ""
        with fitz.open(path) as doc:
            for page in list(doc)[:3]:
                text = page.get_text("text") or ""
                if _od_digit_runs(text):
                    page_lines = text.splitlines()
                    lines.extend(page_lines)
                    if not shipped:
                        shipped = _extract_shipped_from_lines(page_lines)
                    continue
                pix = page.get_pixmap(matrix=fitz.Matrix(2, 2))
                p_lines, p_ship = _ocr_pil(Image.open(io.BytesIO(pix.tobytes("png"))))
                lines.extend(p_lines)
                if not shipped and p_ship:
                    shipped = p_ship
        return lines, shipped

    from PIL import Image
    try:
        import pillow_heif  # noqa: F401
        pillow_heif.register_heif_opener()
    except Exception:
        pass
    with Image.open(path) as img:
        if img.format == "JPEG" and img.width > OCR_MAX_WIDTH:
            # Decode big photos at reduced scale (much faster than full decode + resize).
            img.draft("RGB", (OCR_MAX_WIDTH, max(1, img.height * OCR_MAX_WIDTH // img.width)))
        if getattr(img, "is_animated", False):
            img.seek(0)
        return _ocr_pil(img)


def _get_ocr_pool() -> ThreadPoolExecutor:
    global _ocr_pool
    if _ocr_pool is None:
        _ocr_pool = ThreadPoolExecutor(max_workers=OCR_WORKERS, thread_name_prefix="fkwa-ocr")
    return _ocr_pool


# ── Files ───────────────────────────────────────────────────────────

_EXT_BY_MIME = {
    "image/jpeg": ".jpeg", "image/jpg": ".jpeg", "image/png": ".png",
    "image/webp": ".webp", "image/gif": ".gif", "image/heic": ".heic",
    "video/mp4": ".mp4", "video/3gpp": ".3gp", "video/quicktime": ".mov",
    "application/pdf": ".pdf",
}


def _ext_for(mime: str) -> str:
    mime = (mime or "").split(";")[0].strip().lower()
    return _EXT_BY_MIME.get(mime) or mimetypes.guess_extension(mime) or ".bin"


def _safe_filename(name: str) -> str:
    name = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", name).strip().strip(".")
    return name[:180] or "file"


def _target_name(item: dict, mime: str) -> str:
    """WhatsApp-style file names: 'WhatsApp Image 2026-12-12 at 21.52.10.jpeg'."""
    if item["kind"] == "document" and item.get("filename"):
        name = _safe_filename(item["filename"])
        return name if os.path.splitext(name)[1] else name + _ext_for(mime)
    ts = datetime.fromtimestamp(item["t"] or time.time())
    label = {"image": "Image", "video": "GIF" if item.get("gif") else "Video"}.get(
        item["kind"], "Document")
    return f"WhatsApp {label} {ts:%Y-%m-%d} at {ts:%H.%M.%S}{_ext_for(mime)}"


def _sha1(path: Path) -> str:
    h = hashlib.sha1()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def _clear_folder(folder: Path) -> int:
    """Remove all existing files and subfolders inside an order folder."""
    removed = 0
    for p in list(folder.iterdir()):
        if p.is_dir() and not p.is_symlink():
            shutil.rmtree(p)
        else:
            p.unlink()
        removed += 1
    return removed


class FolderSaver:
    """Clears an order folder first and moves every downloaded file into it
    with unique filenames (never skips existing or duplicate files)."""

    def __init__(self, folder: Path, clear: bool = True):
        self.folder = folder
        self.cleared = _clear_folder(folder) if clear else 0

    def save(self, src: Path, name: str, sha: str = "") -> str:
        stem, ext = os.path.splitext(name)
        target = self.folder / name
        n = 1
        while target.exists():
            target = self.folder / f"{stem} ({n}){ext}"
            n += 1
        shutil.move(str(src), str(target))
        return "saved"


# ── Report (CSV in the ship folder) ─────────────────────────────────

REPORT_COLUMNS = [
    ("time", "Processed At"), ("phone", "Mobile Number"), ("name", "Chat Name"),
    ("status", "Result"), ("action", "WhatsApp Action"), ("order_id", "Order ID"),
    ("folder", "Order Folder"), ("buyer", "Buyer"), ("quantity", "Qty"),
    ("product", "Product"), ("id_source", "Order ID Found In"),
    ("panel_count", "WhatsApp Media/Links/Docs Count"),
    ("photos", "Photos"), ("videos", "Videos"), ("docs", "Documents"),
    ("saved", "Saved"), ("already", "Already In Folder"), ("failed", "Failed Downloads"),
    ("own", "Sent By You"), ("method", "Download Method"), ("reason", "Reason / Notes"),
    ("chat_id", "Chat ID"),
]
_REPORT_HEADER = [title for _, title in REPORT_COLUMNS]
_CSV_TO_KEY = {title: key for key, title in REPORT_COLUMNS}
_INT_FIELDS = {"panel_count", "photos", "videos", "docs", "saved", "already", "failed", "own"}


def _lookup_qty_product(order_id_str: str, index: OrderIndex | None) -> tuple[str, str]:
    """Match one or more OD... order IDs against FlipkartReport.txt."""
    if not order_id_str or index is None:
        return "", ""
    qtys, prods = [], []
    for m in re.finditer(r"OD(\d{14,24})", order_id_str, re.I):
        digits = m.group(1)
        entry = index.by_digits.get(digits) or index.by_digits.get(digits[:18])
        if entry:
            qtys.append(str(entry.get("quantity") or "").strip())
            prods.append(str(entry.get("product") or "").strip())
    return (
        " / ".join(q for q in qtys if q),
        " / ".join(p for p in prods if p),
    )


def _report_header_ok(path: Path) -> bool:
    try:
        with open(path, newline="", encoding="utf-8-sig") as f:
            return next(csv.reader(f), None) == _REPORT_HEADER
    except OSError:
        return False


def _append_report(base: Path, rows: list[dict]) -> Path:
    path = base / CHAT_REPORT_FILENAME
    if path.exists() and path.stat().st_size and not _report_header_ok(path):
        # Written by an older version with other columns: keep it aside once.
        try:
            path.rename(base / f"WhatsAppMediaReport_old_{datetime.now():%Y%m%d_%H%M%S}.csv")
        except OSError:
            path = base / "WhatsAppMediaReport_v2.csv"
    for attempt in range(2):
        try:
            is_new = not path.exists() or path.stat().st_size == 0
            with open(path, "a", newline="", encoding="utf-8-sig" if is_new else "utf-8") as f:
                w = csv.writer(f)
                if is_new:
                    w.writerow(_REPORT_HEADER)
                for r in rows:
                    w.writerow([r.get(k, "") for k, _ in REPORT_COLUMNS])
            return path
        except PermissionError:
            # Report is open in Excel: write next to it instead of losing rows.
            path = base / f"WhatsAppMediaReport_{datetime.now():%Y%m%d}_while_open.csv"
    raise PermissionError(f"Cannot write {CHAT_REPORT_FILENAME}")


def _chat_keys(chat: dict) -> set[str]:
    keys = {"c:" + chat["id"]}
    digits = re.sub(r"\D", "", chat.get("phone") or "")
    if digits:
        keys.add("p:" + digits)
    return keys


def _processed_chats(base: Path) -> set[str]:
    """Chats (by mobile number and chat id) already handled in this ship
    folder's report(s).  Dry-run rows and errors do not count."""
    keys: set[str] = set()
    for path in sorted(base.glob("WhatsAppMediaReport*.csv")):
        try:
            with open(path, newline="", encoding="utf-8-sig") as f:
                for r in csv.DictReader(f):
                    status = (r.get("Result") or "").strip().lower()
                    if status not in PROCESSED_STATUSES or "dry run" in (r.get("WhatsApp Action") or ""):
                        continue
                    digits = re.sub(r"\D", "", r.get("Mobile Number") or "")
                    if len(digits) >= 8:
                        keys.add("p:" + digits)
                    if (r.get("Chat ID") or "").strip():
                        keys.add("c:" + r["Chat ID"].strip())
        except (OSError, csv.Error) as exc:
            log.warning("Cannot read %s: %s", path.name, exc)
    return keys


# ── Browser & Parallel Browser Slots ────────────────────────────────

def _browser_data_dir(slot: int) -> Path:
    if slot <= 1:
        return BROWSER_DATA_DIR
    return Path(__file__).parent / f".whatsapp_browser_data_{slot}"


def _screen_size() -> tuple[int, int]:
    try:
        u32 = ctypes.windll.user32
        sw, sh = int(u32.GetSystemMetrics(0)), int(u32.GetSystemMetrics(1))
        if sw >= 800 and sh >= 600:
            return sw, sh
    except Exception:
        pass
    return 1920, 1080


def _window_rect(slot: int, total: int) -> tuple[int, int, int, int] | None:
    """Side-by-side desktop window layout for parallel runs so WhatsApp keeps
    its multi-pane layout and Media Panel fully rendered."""
    if total <= 1:
        return None
    sw, sh = _screen_size()
    # Keep at least 860px width so WhatsApp Web stays in desktop layout
    w = max(860, sw // total)
    h = max(700, sh - 48)
    step = sw // total
    x = min((slot - 1) * step, max(0, sw - w))
    return (x, 0, w, h)


def _allow_multiple_downloads(data_dir: Path) -> None:
    """Pre-allow 'download multiple files' in the profile (browser not running),
    otherwise the browser blocks every file after the first one."""
    pref = data_dir / "Default" / "Preferences"
    try:
        data = json.loads(pref.read_text(encoding="utf-8")) if pref.is_file() else {}
        values = data.setdefault("profile", {}).setdefault("default_content_setting_values", {})
        download = data.setdefault("download", {})
        if values.get("automatic_downloads") == 1 and download.get("prompt_for_download") is False:
            return
        values["automatic_downloads"] = 1
        download["prompt_for_download"] = False
        pref.parent.mkdir(parents=True, exist_ok=True)
        pref.write_text(json.dumps(data), encoding="utf-8")
    except Exception as exc:
        log.warning("Could not update browser preferences: %s", exc)


class WhatsAppBrowser:
    """Headed Chromium (or Chrome / Edge) with a persistent profile so the
    WhatsApp Web login is kept.  Bound to a single slot thread."""

    def __init__(self, data_dir: Path = BROWSER_DATA_DIR, slot: int = 1):
        self.data_dir = Path(data_dir)
        self.slot = slot
        self.pw = None
        self.context = None
        self._last_window_rect: tuple[int, int, int, int] | None = None

    def page(self, window_rect: tuple[int, int, int, int] | None = None):
        if window_rect is not None:
            self._last_window_rect = window_rect
        if self.context is not None:
            try:
                pages = [p for p in self.context.pages if not p.is_closed()]
                return pages[0] if pages else self.context.new_page()
            except Exception:
                self.close()

        from playwright.sync_api import sync_playwright

        self.data_dir.mkdir(parents=True, exist_ok=True)
        _allow_multiple_downloads(self.data_dir)
        self.pw = sync_playwright().start()
        args = [
            "--disable-blink-features=AutomationControlled",
            "--no-first-run",
            "--no-default-browser-check",
            "--disable-background-timer-throttling",
            "--disable-renderer-backgrounding",
            "--disable-backgrounding-occluded-windows",
            "--disable-dev-shm-usage",
            "--disable-gpu-shader-disk-cache",
            "--disk-cache-size=104857600",
            "--js-flags=--max-old-space-size=4096",
        ]
        rect = window_rect if window_rect is not None else self._last_window_rect
        if rect is not None:
            x, y, w, h = rect
            args.extend([f"--window-position={x},{y}", f"--window-size={w},{h}"])
        else:
            args.append("--start-maximized")

        last_exc = None
        for channel in ("chromium", "chrome", "msedge"):
            try:
                self.context = self.pw.chromium.launch_persistent_context(
                    user_data_dir=str(self.data_dir),
                    headless=False,
                    no_viewport=True,
                    bypass_csp=True,    # lets WA-JS be injected as a script tag
                    args=args,
                    ignore_default_args=["--enable-automation"],
                    channel=channel,
                )
                break
            except Exception as exc:
                last_exc = exc
                log.warning("[B%d] Could not launch %s: %s",
                            self.slot, channel, str(exc).splitlines()[0])
        else:
            self.close()
            raise last_exc
        self.context.add_init_script(script=WPP_CONFIG_JS)
        log.info("[B%d] Browser launched (profile %s)", self.slot, self.data_dir)
        pages = self.context.pages
        return pages[0] if pages else self.context.new_page()

    def reset_page(self, old_page=None, window_rect: tuple[int, int, int, int] | None = None):
        """Open a fresh renderer tab first, then close the old/crashed tab to
        immediately release 100% of WhatsApp Web's leaked memory."""
        rect = window_rect if window_rect is not None else self._last_window_rect
        if self.context is None:
            return self.page(window_rect=rect)
        try:
            new_p = self.context.new_page()
            for p in list(self.context.pages):
                if p is not new_p:
                    try:
                        if not p.is_closed():
                            p.close()
                    except Exception:
                        pass
            return new_p
        except Exception:
            self.close()
            return self.page(window_rect=rect)

    def close(self):
        for obj, fn in ((self.context, "close"), (self.pw, "stop")):
            if obj is not None:
                try:
                    getattr(obj, fn)()
                except Exception:
                    pass
        self.context = None
        self.pw = None


class _BrowserSlot:
    """Dedicated thread owning one Playwright WhatsAppBrowser instance so sync
    Playwright objects never cross threads and stay reusable across runs."""

    def __init__(self, slot: int):
        self.slot = slot
        self.browser = WhatsAppBrowser(_browser_data_dir(slot), slot=slot)
        self._q: queue.Queue = queue.Queue()
        self._thread = threading.Thread(
            target=self._loop, daemon=True, name=f"fkwa-browser-{slot}")
        self._thread.start()

    def _loop(self):
        while True:
            fn, done_evt, box = self._q.get()
            try:
                box["value"] = fn(self.browser)
            except Exception as exc:
                box["error"] = exc
            finally:
                done_evt.set()

    def submit(self, fn):
        done_evt = threading.Event()
        box: dict = {}
        self._q.put((fn, done_evt, box))
        return done_evt, box


_slot_lock = threading.Lock()
_browser_slots: dict[int, _BrowserSlot] = {}


def _get_browser_slot(slot: int) -> _BrowserSlot:
    with _slot_lock:
        if slot not in _browser_slots:
            _browser_slots[slot] = _BrowserSlot(slot)
        return _browser_slots[slot]


def _gc_page(browser: WhatsAppBrowser, page) -> None:
    """Trigger V8 garbage collection between chats to free ZIP/Blob buffers."""
    if browser.context is None or page is None or page.is_closed():
        return
    try:
        cdp = browser.context.new_cdp_session(page)
        try:
            cdp.send("HeapProfiler.collectGarbage")
        finally:
            cdp.detach()
    except Exception:
        pass


def _is_crashed_error(exc: Exception) -> bool:
    msg = str(exc).lower()
    return any(k in msg for k in (
        "target crashed", "page crashed", "out of memory",
        "target closed", "session closed", "execution context was destroyed",
    ))


def _click_use_here(page) -> None:
    """WhatsApp open in another window -> take over the session."""
    try:
        btn = page.get_by_role("button", name=re.compile(r"^\s*use here\s*$", re.I))
        if btn.count() and btn.first.is_visible():
            btn.first.click(timeout=2000)
    except Exception:
        pass


def _goto_whatsapp(page) -> None:
    try:
        if not page.url.startswith(WA_URL):
            page.goto(WA_URL, wait_until="domcontentloaded", timeout=60000)
    except Exception as exc:
        log.warning("Navigation issue: %s", str(exc).splitlines()[0])


def _ensure_whatsapp(browser, page, q, task_id, label: str = ""):
    """Open WhatsApp Web, inject WA-JS and wait for login + sync.
    Returns (page, status) — page may be a new tab if the old one crashed —
    or (page, None) on timeout / stop."""
    prefix = f"[{label}] " if label else ""
    _goto_whatsapp(page)
    asked_login = False
    last_note = None
    login_deadline = time.time() + LOGIN_TIMEOUT_SEC
    deadline = login_deadline + SYNC_TIMEOUT_SEC
    while time.time() < deadline:
        if _is_stopped(task_id):
            return page, None
        if page.is_closed():
            log.info("%sWhatsApp tab was closed", prefix)
            return page, None
        try:
            st = page.evaluate(STATUS_JS)
        except Exception as exc:
            if _is_crashed_error(exc):
                log.warning("%sTab crashed while loading WhatsApp — opening fresh tab", prefix)
                page = browser.reset_page(page)
                _goto_whatsapp(page)
            time.sleep(1)       # page is navigating / reloading
            continue

        if not st.get("wpp"):
            if not st.get("isWhatsApp"):
                note = (f"{prefix}The browser shows '{st.get('title') or 'another page'}' instead of "
                        "WhatsApp Web — complete it in the browser window (network / proxy "
                        "warning, etc.)…")
                if note != last_note:
                    _emit(q, stage="whatsapp", pct=0, done=False, detail=note)
                    last_note = note
                if not page.url.startswith(WA_URL):
                    _goto_whatsapp(page)
                time.sleep(2)
                continue
            try:
                if page.evaluate("document.readyState") != "loading":
                    page.add_script_tag(path=str(WA_JS_PATH))
            except Exception as exc:
                if _is_crashed_error(exc):
                    log.warning("%sTab crashed during WA-JS inject — opening fresh tab", prefix)
                    page = browser.reset_page(page)
                    _goto_whatsapp(page)
                else:
                    log.warning("%sWA-JS injection retry: %s", prefix, str(exc).splitlines()[0])
            time.sleep(1)
            continue

        stage = st.get("stage")
        if stage == "ready":
            page.evaluate(HELPER_JS)
            return page, st
        if stage == "login":
            if not asked_login:
                asked_login = True
                _emit(q, stage="login", pct=0, done=False, needs_login=True,
                      detail=f"{prefix}Scan the QR code in the browser window with WhatsApp on your "
                             "phone (Linked devices → Link a device)...")
            if time.time() > login_deadline:
                return page, None
        else:
            note = f"{prefix}Loading WhatsApp…" if stage == "loading" else f"{prefix}WhatsApp is syncing chats…"
            if note != last_note:
                _emit(q, stage="whatsapp", pct=0, done=False, detail=note)
                last_note = note
        _click_use_here(page)
        time.sleep(1)
    return page, None


def _ensure_helper(browser, page, q, task_id, label: str = "",
                   force_reset: bool = False,
                   window_rect: tuple[int, int, int, int] | None = None):
    """Returns a healthy page with WhatsApp + helper ready, replacing the tab
    if the renderer crashed (Aw, Snap! / Out of Memory) or recycling was requested."""
    if not force_reset:
        try:
            if not page.is_closed() and page.evaluate(
                    "() => !!(window.__fkwa && window.__fkwa.v === 4 && window.WPP && window.WPP.isReady)"):
                return page
        except Exception as exc:
            if _is_crashed_error(exc):
                force_reset = True

    if force_reset or page is None or page.is_closed():
        page = browser.reset_page(page, window_rect=window_rect)
    page, st = _ensure_whatsapp(browser, page, q, task_id, label=label)
    return page if st is not None else None


def _wait_chat_list_stable(page, task_id, max_wait: float = 25.0) -> int:
    """WhatsApp keeps processing offline messages right after start-up;
    wait until the archived chat count stops changing."""
    deadline = time.time() + max_wait
    last, stable = -1, 0
    while time.time() < deadline and not _is_stopped(task_id):
        try:
            n = page.evaluate("() => window.__fkwa.archivedCount()")
        except Exception:
            n = -1
        stable = stable + 1 if n == last and n >= 0 else 0
        if stable >= 2:
            return n
        last = n
        time.sleep(1.5)
    return max(last, 0)


def _ui_wait(page, ms: int) -> None:
    # page.wait_for_timeout (not time.sleep) keeps Playwright events such as
    # downloads flowing while we wait.
    page.wait_for_timeout(ms)


def _open_contact_info(page) -> bool:
    """Open 'Contact info' like by hand: click the name / number in the chat
    header; if that does not work the profile picture, then ⋮ → Contact info."""
    is_open = "() => window.__fkui.infoOpen() || window.__fkui.galleryOpen()"
    if page.evaluate(is_open):
        return True
    for how in ("title", "avatar", "left", "menu"):
        try:
            pts = page.evaluate("() => window.__fkui.headerTargets()")
        except Exception:
            pts = None
        if not pts or not pts.get(how):
            continue
        page.mouse.click(pts[how]["x"], pts[how]["y"])
        if how == "menu":
            item = None
            for _ in range(8):
                _ui_wait(page, 200)
                item = page.evaluate("(s) => window.__fkui.menuItem(new RegExp(s, 'i'))",
                                     r"^(contact|business) info$")
                if item:
                    break
            if not item:
                page.keyboard.press("Escape")
                continue
            page.mouse.click(item["x"], item["y"])
        for _ in range(10):
            _ui_wait(page, 250)
            if page.evaluate(is_open):
                return True
        log.info("Contact info did not open via the header %s", how)
    return False


def _read_panel_count(page) -> int | None:
    """The number next to 'Media, links and docs' in the open contact info."""
    for _ in range(6):            # the row can appear a moment after the drawer
        if page.evaluate("() => !!window.__fkui.mediaLinksDocs()"):
            break
        _ui_wait(page, 250)
    else:
        return None
    value = prev = None
    deadline = time.time() + PANEL_COUNT_TIMEOUT_SEC
    while time.time() < deadline:
        try:
            cur = page.evaluate(PANEL_COUNT_JS)
        except Exception:
            cur = None
        if cur is not None and cur == prev:
            return cur
        prev = cur
        _ui_wait(page, 250)
    return value if value is not None else prev


def _close_side_panels(page) -> None:
    for _ in range(3):
        try:
            if not page.evaluate("() => !!(window.__fkui && (window.__fkui.infoOpen() || "
                                 "window.__fkui.galleryOpen() || window.__fkui.selectedCount()))"):
                return
            page.keyboard.press("Escape")
            _ui_wait(page, 200)
        except Exception:
            return


def _ui_selected(page) -> int:
    return int(page.evaluate("() => window.__fkui.selectedCount()") or 0)


def _ui_wait_count(page, before: int, timeout_ms: int = 1200) -> int:
    waited = 0
    while waited < timeout_ms:
        _ui_wait(page, 35)
        waited += 35
        n = _ui_selected(page)
        if n != before:
            return n
    return before


def _ui_open_gallery(page) -> str:
    """Contact info → 'Media, links and docs' (the Media / Docs / Links panel).
    Returns '' when open, otherwise what went wrong."""
    for attempt in range(3):
        if page.evaluate("() => window.__fkui.galleryOpen()"):
            if page.evaluate("() => window.__fkui.galleryOnTop()"):
                return ""
            page.keyboard.press("Escape")      # something (photo viewer) covers it
            _ui_wait(page, 400)
            continue
        if not _open_contact_info(page):
            return "contact info did not open when clicking the chat header"
        pos = None
        for _ in range(10):
            pos = page.evaluate("() => window.__fkui.mediaLinksDocs()")
            if pos:
                break
            _ui_wait(page, 250)
        if not pos:
            return "no 'Media, links and docs' row in contact info"
        _ui_wait(page, 300)                    # let drawer animation & scroll settle
        if attempt == 0:
            pos = page.evaluate("() => window.__fkui.mediaLinksDocs()") or pos
            page.mouse.click(pos["x"], pos["y"])
        else:
            # Fallback: direct DOM click bypasses sticky headers / overlays
            page.evaluate("() => window.__fkui.clickMediaLinksDocs()")
        for _ in range(20):
            _ui_wait(page, 250)
            if page.evaluate("() => window.__fkui.galleryOpen() && window.__fkui.galleryOnTop()"):
                return ""
    if page.evaluate("() => window.__fkui.galleryOpen() && window.__fkui.galleryOnTop()"):
        return ""
    return "Media / Docs / Links tabs did not appear after clicking 'Media, links and docs'"


def _ui_click_tab(page, name: str) -> bool:
    pos = page.evaluate("(n) => window.__fkui.tab(n)", name)
    if not pos:
        return False
    page.mouse.click(pos["x"], pos["y"])
    _ui_wait(page, 500)
    return True


def _ui_toggle(page, kind: str, it: dict) -> str:
    """Tick one tile / document row.  Returns an error text or ''."""
    before = _ui_selected(page)

    # Fast path: once selection mode is already active, clicking the tile/row
    # directly toggles it without needing hover + checkbox DOM polling.
    if before > 0:
        page.mouse.click(it["x"], it["y"])
        after = _ui_wait_count(page, before, timeout_ms=700)
        if after == before + 1:
            return ""
        if after == before - 1:                 # already ticked — restore tick
            page.mouse.click(it["x"], it["y"])
            _ui_wait_count(page, after, timeout_ms=700)
            return ""
        if not page.evaluate("() => window.__fkui.galleryOnTop()"):
            page.keyboard.press("Escape")       # photo / document viewer opened
            _ui_wait(page, 400)
            if not page.evaluate("() => window.__fkui.galleryOnTop()"):
                return "the media panel was closed by a click"
            if _ui_selected(page) != before:
                return "the selection was lost"

    # Initial selection (before == 0) or fallback if direct click did not toggle
    page.mouse.move(it["x"], it["y"])           # the tick box appears on hover
    cb = None
    polls = 6 if before == 0 else 3
    for _ in range(polls):
        _ui_wait(page, 85)
        cb = page.evaluate("(r) => window.__fkui.checkboxIn(r[0], r[1], r[2], r[3])",
                           [it["left"], it["top"], it["w"], it["h"]])
        if cb:
            break
    if cb and cb.get("checked"):
        return ""
    spots = []
    if cb:
        spots.append((cb["x"], cb["y"]))
    elif kind == "media" and before == 0:
        spots.append((it["left"] + 16, it["top"] + 16))  # top-left tick box of a tile
    if before > 0:
        spots.append((it["x"], it["y"]))
    for x, y in spots:
        page.mouse.click(x, y)
        after = _ui_wait_count(page, before)
        if after == before + 1:
            return ""
        if after == before - 1:                 # it was ticked already - tick it again
            page.mouse.click(x, y)
            _ui_wait_count(page, after)
            return ""
        if not page.evaluate("() => window.__fkui.galleryOnTop()"):
            page.keyboard.press("Escape")       # a photo / document viewer opened
            _ui_wait(page, 400)
            if not page.evaluate("() => window.__fkui.galleryOnTop()"):
                return "the media panel was closed by a click"
            if before > 0 and _ui_selected(page) != before:
                return "the selection was lost"
    return "could not tick an item"


def _ui_select_all(page, kind: str, ctx: dict, tab: str) -> tuple[int, str]:
    """Scroll through the tab from the top, ticking every item (manual way)."""
    page.evaluate("() => window.__fkui.scroll('top')")
    _ui_wait(page, 350)
    done: set[str] = set()
    at_bottom = False
    bottom_checks = 0
    last_height = 0
    deadline = time.time() + UI_SELECT_TIMEOUT_SEC
    for _ in range(2000):
        if _is_stopped(ctx["task_id"]):
            return -1, "stopped"
        if time.time() > deadline:
            return -1, f"timed out after {UI_SELECT_TIMEOUT_SEC}s"
        its = page.evaluate("(k) => window.__fkui.items(k)", kind)
        if its is None:
            return -1, "the media panel was closed"
        new = 0
        for it in its:
            if it["key"] in done:
                continue
            done.add(it["key"])
            new += 1
            if it["checked"]:
                continue
            err = _ui_toggle(page, kind, it)
            if err:
                return -1, err
        if at_bottom and not new:
            # Wait briefly in case WhatsApp is lazy-loading older rows
            _ui_wait(page, 450)
            chk = page.evaluate("() => window.__fkui.scroll('check')")
            h = chk.get("scrollHeight", 0)
            if h > last_height and not chk.get("atBottom"):
                last_height = h
                at_bottom = False
                bottom_checks = 0
                continue
            bottom_checks += 1
            if bottom_checks >= 2:
                break
            continue
        bottom_checks = 0
        st = page.evaluate("() => window.__fkui.scroll('down')")
        _ui_wait(page, 220)
        at_bottom = bool(st.get("atBottom"))
        last_height = st.get("scrollHeight", last_height)
        ctx["progress"](f"{tab} tab: {_ui_selected(page)} ticked")
    return _ui_selected(page), ""


def _unique_path(folder: Path, name: str) -> Path:
    stem, ext = os.path.splitext(name)
    target, n = folder / name, 1
    while target.exists():
        target = folder / f"{stem} ({n}){ext}"
        n += 1
    return target


def _extract_zip(zip_path: Path, dest: Path) -> list[Path]:
    out = []
    with zipfile.ZipFile(zip_path) as zf:
        for info in zf.infolist():
            if info.is_dir():
                continue
            target = _unique_path(dest, _safe_filename(Path(info.filename).name))
            with zf.open(info) as src, open(target, "wb") as dst:
                shutil.copyfileobj(src, dst)
            out.append(target)
    return out


def _ui_download_selected(page, n: int, dest: Path) -> tuple[list[Path], str]:
    """Click the download button of the selection bar and collect the files."""
    got = []

    def handler(download):
        got.append(download)

    page.on("download", handler)
    try:
        btn = page.evaluate("() => window.__fkui.downloadButton()")
        if not btn:
            return [], "download button not found"
        page.mouse.click(btn["x"], btn["y"])
        start = last = time.time()
        seen = 0
        first_wait = max(45, min(180, 2 * n))   # WhatsApp zips large selections before triggering download
        while time.time() - start < first_wait + 3 * n:
            _ui_wait(page, 250)
            if len(got) != seen:
                seen, last = len(got), time.time()
            if seen >= n or (seen == 1 and got[0].suggested_filename.lower().endswith(".zip")):
                _ui_wait(page, 1200)            # catch any extra file
                break
            idle_limit = first_wait if seen == 0 else 20
            if time.time() - last > idle_limit:
                break
    finally:
        page.remove_listener("download", handler)

    dest.mkdir(parents=True, exist_ok=True)
    files: list[Path] = []
    for d in got:
        err = d.failure()
        if err:
            return files, f"a download failed ({err})"
        target = _unique_path(dest, _safe_filename(d.suggested_filename or "file"))
        d.save_as(str(target))
        if target.suffix.lower() == ".zip" and n > 1 and len(got) == 1:
            files.extend(_extract_zip(target, dest))   # WhatsApp zipped the selection
            target.unlink(missing_ok=True)
        else:
            files.append(target)
    return files, ""


def _ui_download_all(page, dest: Path, ctx: dict, panel: int | None = None,
                     links: int = 0, exp_docs: int | None = None) -> dict:
    """Media tab then Docs tab: tick everything, click download."""
    res = {"ok": False, "files": [], "media": 0, "docs": 0, "error": ""}
    for tab, kind in (("Media", "media"), ("Docs", "docs")):
        # Skip Docs tab when Media + Links already match WhatsApp's total and WA-JS found 0 docs
        if kind == "docs" and exp_docs == 0 and panel is not None and res["media"] + links >= panel:
            continue
        err = _ui_open_gallery(page)
        if err:
            res["error"] = err
            return res
        if not _ui_click_tab(page, tab):
            res["error"] = f"'{tab}' tab not found"
            return res
        if _ui_selected(page):                  # leftover selection
            page.keyboard.press("Escape")
            _ui_wait(page, 350)
            if _ui_open_gallery(page) or not _ui_click_tab(page, tab) or _ui_selected(page):
                res["error"] = "could not clear the previous selection"
                return res
        if not page.evaluate("() => window.__fkui.galleryOpen()"):
            err = _ui_open_gallery(page)
            if err or not _ui_click_tab(page, tab):
                res["error"] = f"{tab} tab: {err or 'tab disappeared'}"
                return res
        ctx["progress"](f"ticking all items in the {tab} tab")
        n, err = _ui_select_all(page, kind, ctx, tab)
        if err:
            res["error"] = f"{tab} tab: {err}"
            return res
        res[kind] = n
        if not n:
            continue
        ctx["progress"](f"downloading {n} file(s) from the {tab} tab")
        files, err = _ui_download_selected(page, n, dest / kind)
        res["files"].extend(files)
        # Wait for WhatsApp to clear selection automatically; pressing Escape
        # when nothing is selected closes the entire media panel.
        for _ in range(5):
            if not _ui_selected(page):
                break
            _ui_wait(page, 200)
        if _ui_selected(page):
            page.keyboard.press("Escape")
            _ui_wait(page, 350)
        if err:
            res["error"] = f"{tab} tab: {err}"
            return res
        if len(files) != n:
            res["error"] = f"{tab} tab: {n} ticked but {len(files)} downloaded"
            return res
    res["ok"] = True
    return res


def _ui_debug(page, ctx: dict, phone: str, error: str = "") -> str:
    """Screenshot when the media panel could not be used (max a few per run)."""
    state = ctx["run_state"]
    lock = state.get("lock")
    if lock:
        with lock:
            if state["debug_left"] <= 0:
                return ""
            state["debug_left"] -= 1
    else:
        if state["debug_left"] <= 0:
            return ""
        state["debug_left"] -= 1
    try:
        UI_DEBUG_DIR.mkdir(exist_ok=True)
        digits = re.sub(r"\D", "", phone)[-10:] or "chat"
        slot_tag = f"_B{ctx.get('slot', 1)}"
        path = UI_DEBUG_DIR / f"{datetime.now():%Y%m%d_%H%M%S}_{digits}{slot_tag}.png"
        page.screenshot(path=str(path))
        try:
            dump = page.evaluate("() => window.__fkui.dumpRight()")
        except Exception as exc:
            dump = {"dump_error": str(exc)}
        path.with_suffix(".json").write_text(
            json.dumps({"error": error, "url": page.url, **dump}, indent=1, ensure_ascii=False),
            encoding="utf-8")
        return str(path)
    except Exception:
        return ""


# ── Per-chat Stage 1 (Browser download) & Stage 2 (OCR + Save) ─────

_WA_NAME_TS_RE = re.compile(r"(\d{4})-(\d{2})-(\d{2}) at (\d{1,2})\.(\d{2})\.(\d{2})")


def _fmt_phone(chat: dict) -> str:
    p = chat.get("phone") or ""
    return f"+{p}" if p and not p.startswith("+") else (p or chat.get("title") or chat["id"])


def _sent_by_me(name: str, items: list[dict]) -> bool:
    """WhatsApp names downloads 'WhatsApp Image 2026-12-12 at 21.52.10…' —
    match the time with the chat's messages to see who sent the file."""
    m = _WA_NAME_TS_RE.search(name)
    if not m:
        return False
    try:
        ts = datetime(*map(int, m.groups())).timestamp()
    except ValueError:
        return False
    near = [it for it in items if abs(it["t"] - ts) <= 1]
    return bool(near) and all(it["fromMe"] for it in near)


def _is_ocr_file(f: dict) -> bool:
    mime = (f.get("mime") or "").lower()
    return mime.startswith("image/") or mime == "application/pdf" or str(f["path"]).lower().endswith(".pdf")


def _download(page, items, dest: Path, ctx) -> dict:
    """WA-JS download (fallback) into `dest`.  Returns id -> result."""
    dest.mkdir(parents=True, exist_ok=True)
    results: dict[str, dict] = {}
    for start in range(0, len(items), DOWNLOAD_BATCH):
        if _is_stopped(ctx["task_id"]):
            break
        batch = items[start:start + DOWNLOAD_BATCH]
        res = page.evaluate("([ids, c]) => window.__fkwa.fetchMany(ids, c)",
                            [[it["id"] for it in batch], DOWNLOAD_CONCURRENCY])
        for it, r in zip(batch, res):
            if not r or not r.get("ok"):
                results[it["id"]] = {"error": (r or {}).get("error") or "Download failed"}
                continue
            data = base64.b64decode(r["b64"])
            mime = r.get("mime") or it.get("mimetype") or ""
            path = dest / f"{hashlib.sha1(it['id'].encode()).hexdigest()[:20]}{_ext_for(mime)}"
            path.write_bytes(data)
            results[it["id"]] = {"path": path, "mime": mime,
                                 "sha": hashlib.sha1(data).hexdigest()}
        ctx["progress"](f"downloaded {min(start + DOWNLOAD_BATCH, len(items))}/{len(items)}")
    return results


def _wpp_files(page, items, dest: Path, ctx) -> tuple[list[dict], list[str]]:
    downloads = _download(page, items, dest, ctx)
    files, failed = [], []
    for it in items:
        d = downloads.get(it["id"])
        if not d or "error" in d:
            ts = datetime.fromtimestamp(it["t"]).strftime("%d-%m %H:%M")
            failed.append(f"{it['kind']} {ts}: {(d or {}).get('error', 'not downloaded')}")
            continue
        files.append({"path": d["path"], "name": _target_name(it, d["mime"]), "mime": d["mime"],
                      "own": it["fromMe"], "sha": d["sha"]})
    return files, failed


def _open_chat_on_page(page, chat: dict, phone_display: str, progress_cb) -> tuple[str, dict]:
    """Open a chat on a linked device. Tries chat['id'] first, then falls back
    to <phone>@c.us in case @lid differs across linked devices."""
    eff_id = chat["id"]
    opened = page.evaluate("(id) => window.__fkwa.open(id)", eff_id)
    if opened.get("ok"):
        return eff_id, opened

    log.warning("%s: chat did not open (%s) — retrying", phone_display, opened.get("error"))
    _close_side_panels(page)
    page.keyboard.press("Escape")
    _ui_wait(page, 600)
    progress_cb("opening chat (2nd try)")
    opened = page.evaluate("(id) => window.__fkwa.open(id)", eff_id)
    if opened.get("ok"):
        return eff_id, opened

    digits = re.sub(r"\D", "", chat.get("phone") or "")
    alt_id = f"{digits}@c.us" if digits else ""
    if alt_id and alt_id != eff_id:
        progress_cb("opening chat via phone id")
        opened2 = page.evaluate("(id) => window.__fkwa.open(id)", alt_id)
        if opened2.get("ok"):
            return alt_id, opened2
    return eff_id, opened


def _drain_actions(page, action_q: queue.Queue, fallback_q: queue.Queue, slot: int) -> None:
    """Execute queued WhatsApp post-actions (markUnread / unarchive) safely
    between chats on this browser thread."""
    if page is None or page.is_closed():
        return
    for q_src in (action_q, fallback_q):
        while True:
            try:
                eff_id, action, phone = q_src.get_nowait()
            except queue.Empty:
                break
            try:
                _close_side_panels(page)
                if action == "unarchive":
                    page.evaluate("(id) => window.__fkwa.unarchive(id)", eff_id)
                elif action == "unread":
                    page.evaluate("(id) => window.__fkwa.markUnread(id)", eff_id)
            except Exception as exc:
                log.warning("[B%d] Deferred %s failed for %s: %s",
                            slot, action, phone, str(exc).splitlines()[0])


def _download_chat(page, chat: dict, ctx: dict) -> dict:
    """Stage 1 (runs on a Playwright browser thread):
    Open chat, read panel count, scan messages, download all media into tmp,
    close side panels & chat, and hand off payload to background OCR/Save."""
    row = {"time": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
           "phone": _fmt_phone(chat), "name": chat.get("pushname") or chat.get("title") or "",
           "status": "", "action": "none", "order_id": "", "folder": "", "reason": "",
           "method": "", "chat_id": chat["id"]}

    if chat.get("isGroup"):
        row.update(status="skipped", reason="Group / broadcast chat")
        return {"kind": "immediate", "row": row}

    # 1. open the chat, scroll to its first message, open contact info
    ctx["progress"]("opening chat")
    eff_id, opened = _open_chat_on_page(page, chat, row["phone"], ctx["progress"])
    if not opened.get("ok"):
        raise RuntimeError(f"WhatsApp did not open this chat ({opened.get('error')})")

    page.evaluate(UI_JS)
    _ui_wait(page, 350)
    ctx["progress"]("scrolling to the top of the chat")
    try:
        page.evaluate("() => window.__fkui.scrollChatTop(20000)")
    except Exception as exc:
        if _is_crashed_error(exc):
            raise
        log.warning("Scroll to top failed: %s", str(exc).splitlines()[0])
    ctx["progress"]("opening contact info")
    panel = _read_panel_count(page) if _open_contact_info(page) else None
    row["panel_count"] = "" if panel is None else panel

    def pick(s) -> list[dict]:
        """WhatsApp's media index or the full chat history — whichever matches
        the 'Media, links and docs' count (the index when it is unknown)."""
        idx, full = s["itemsIndex"], s["itemsFull"]
        lk = s["counts"]["links"] or 0
        if panel is None:
            return idx or full
        cands = [lst for lst in (idx, full) if lst] or [[]]
        return min(cands, key=lambda lst: (abs(len(lst) + lk - panel), lst is not idx))

    def wpp_total(s) -> int:
        return len(pick(s)) + (s["counts"]["links"] or 0)

    scan = page.evaluate("(id) => window.__fkwa.scan(id)", eff_id)
    for _ in range(3):
        if panel is None or wpp_total(scan) >= panel:
            break
        _ui_wait(page, 1500)        # messages still arriving from the phone
        scan = page.evaluate("(id) => window.__fkwa.scan(id)", eff_id)

    items = pick(scan)
    lists_info = f"index {len(scan['itemsIndex'])} / chat {len(scan['itemsFull'])}"
    log.info("[B%d] %s: WhatsApp panel %s, media lists: %s, chat ids %s",
             ctx["slot"], row["phone"], panel, lists_info, scan.get("chatIds"))
    if len(items) > MAX_MEDIA_PER_CHAT:
        raise RuntimeError(f"{len(items)} media found for one chat ({lists_info}) — "
                           "looks wrong, skipped to be safe")
    links = scan["counts"]["links"] or 0
    exp_media = sum(1 for it in items if it["kind"] in ("image", "video"))
    exp_docs = sum(1 for it in items if it["kind"] == "document")

    row["photos"] = sum(1 for it in items if it["kind"] == "image")
    row["videos"] = sum(1 for it in items if it["kind"] == "video")
    row["docs"] = exp_docs
    row["own"] = sum(1 for it in items if it["fromMe"])

    max_exp_docs = max(
        sum(1 for it in lst if it["kind"] == "document")
        for lst in (scan["itemsIndex"], scan["itemsFull"])
    )

    tmp = Path(tempfile.mkdtemp(prefix="fkwa_"))
    try:
        def try_ui() -> dict:
            res = _ui_download_all(page, tmp / "ui", ctx,
                                   panel=panel, links=links, exp_docs=max_exp_docs)

            if not res["ok"] and not _is_stopped(ctx["task_id"]):
                shot = _ui_debug(page, ctx, row["phone"], res["error"])   # before closing
                log.warning("[B%d] %s: media panel: %s %s",
                            ctx["slot"], row["phone"], res["error"], shot)

            _close_side_panels(page)
            if not res["ok"]:
                return {"used": "ui", "files": [], "failed": [], "label": "media panel",
                        "problem": f"media panel: {res['error']}"}
            files = [{"path": p, "name": p.name, "mime": mimetypes.guess_type(p.name)[0] or "",
                      "own": _sent_by_me(p.name, items), "sha": _sha1(p)} for p in res["files"]]
            if (res["media"], res["docs"]) != (exp_media, exp_docs):
                log.info("[B%d] %s: media panel ticked %d media + %d docs (WA-JS lists %d + %d, panel %s) — keeping media panel",
                         ctx["slot"], row["phone"], res["media"], res["docs"], exp_media, exp_docs, panel)
            return {"used": "ui", "files": files, "failed": [], "problem": "",
                    "label": f"media panel ({res['media']} media + {res['docs']} docs)"}

        def try_wpp() -> dict:
            ctx["progress"](f"downloading {len(items)} file(s) through WA-JS")
            files, failed = _wpp_files(page, items, tmp / "wajs", ctx)
            problems = []
            if failed:
                problems.append(f"WA-JS: {len(failed)} download(s) failed: " + " | ".join(failed[:5]))
            if panel is not None and wpp_total(scan) < panel:
                problems.append(f"WA-JS: WhatsApp shows {panel} media/links/docs but only "
                                f"{wpp_total(scan)} were found")
            return {"used": "wpp", "files": files, "failed": failed, "problem": "; ".join(problems),
                    "label": f"WA-JS ({len(files)} files ; {lists_info})"}

        order = ["ui", "wpp"] if ctx["method"] == "ui" else ["wpp", "ui"]
        attempts: list[dict] = []
        for method in order if ctx["fallback"] else order[:1]:
            if _is_stopped(ctx["task_id"]):
                break
            a = try_ui() if method == "ui" else try_wpp()
            attempts.append(a)
            if not a["problem"]:
                break
            log.warning("[B%d] %s: %s", ctx["slot"], row["phone"], a["problem"])

        # Close panels and chat right away so this browser is immediately free
        # for the next chat (and deferred markUnread works cleanly later).
        _close_side_panels(page)
        try:
            page.evaluate("(id) => window.__fkwa.close(id)", eff_id)
        except Exception:
            pass

        if _is_stopped(ctx["task_id"]) or not attempts:
            shutil.rmtree(tmp, ignore_errors=True)
            row.update(status="stopped", reason="Stopped by user before finishing this chat")
            return {"kind": "stopped", "row": row}

        chosen = next((a for a in attempts if not a["problem"]),
                      max(attempts, key=lambda a: len(a["files"])))
        notes: list[str] = [chosen["problem"]] if chosen["problem"] else []
        others = [a["problem"] for a in attempts if a is not chosen and a["problem"]]
        row["method"] = chosen["label"] + (f" | other attempt: {'; '.join(others)}" if others else "")
        row["_used"], row["_fallback"] = chosen["used"], chosen is not attempts[0]

        return {
            "kind": "downloaded",
            "tmp": tmp,
            "chat": chat,
            "eff_id": eff_id,
            "slot": ctx["slot"],
            "row": row,
            "scan": scan,
            "files": chosen["files"],
            "failed": chosen["failed"],
            "notes": notes,
        }
    except Exception:
        shutil.rmtree(tmp, ignore_errors=True)
        _close_side_panels(page)
        raise


def _post_process_chat(payload: dict, shared: dict) -> dict:
    """Stage 2 (runs on background post-processor threads):
    Run full OCR on all customer files, match Order ID & Shipped date,
    safely clear & move files (excluding detected order screenshots) into
    the order folder, and queue WhatsApp action."""
    index: OrderIndex = shared["index"]
    dry_run: bool = shared["dry_run"]
    row: dict = payload["row"]
    scan: dict = payload["scan"]
    files: list[dict] = payload["files"]
    failed: list[str] = payload["failed"]
    notes: list[str] = list(payload["notes"])
    tmp: Path = payload["tmp"]
    eff_id: str = payload["eff_id"]
    slot: int = payload["slot"]

    def queue_wa_action(action: str):
        # Route back to the browser that opened the chat (or fallback queue if dead)
        with shared["alive_lock"]:
            target_q = (shared["action_queues"][slot]
                        if slot in shared["alive_slots"]
                        else shared["fallback_action_q"])
        target_q.put((eff_id, action, row["phone"]))

    def finish(status: str, reason: str = "", ok: bool = False) -> dict:
        row["status"], row["reason"] = status, reason
        if dry_run:
            row["action"] = "none (dry run)"
        elif ok and not UNARCHIVE_ON_SUCCESS:
            # Chat was already closed in Stage 1 right after download.
            row["action"] = "kept archived (unarchive off)"
        elif ok:
            queue_wa_action("unarchive")
            row["action"] = "unarchived"
        else:
            queue_wa_action("unread")
            row["action"] = "marked unread"
        return row

    try:
        own_finder = OrderIdFinder(index)
        finder = OrderIdFinder(index)
        for t in scan["texts"]:
            if t["fromMe"]:
                own_finder.add_text(t["text"], source="your message", od_only=True)
            else:
                finder.add_text(t["text"])

        # 4. find the order id: your own OD... chat messages first, then customer text + full OCR
        own_ids = own_finder.ids()
        own_known = [d for d in own_ids if own_finder.found[d]["known"]]
        order_shots = set()
        shipped_by_id: dict[str, str] = {}
        any_shipped = ""

        if own_known:
            ids = own_known
            known = own_known
            row["id_source"] = "; ".join(f"OD{d}: {own_finder.sources(d)}" for d in ids)[:500]
        else:
            ocr_files = [f for f in files if not f["own"] and _is_ocr_file(f)]
            pool = _get_ocr_pool()
            futures = [(f, pool.submit(_ocr_file, str(f["path"]), f["mime"])) for f in ocr_files]
            for f, fut in futures:
                try:
                    lines, ship_date = fut.result()
                except Exception as exc:
                    log.warning("OCR failed for %s: %s", f["name"], exc)
                    continue
                if ship_date and not any_shipped:
                    any_shipped = ship_date
                matched_ids = finder.add_ocr(lines, f["name"])
                if matched_ids:
                    order_shots.add(f["path"])
                    if ship_date:
                        for d in matched_ids:
                            shipped_by_id.setdefault(d, ship_date)

            ids = finder.ids()
            known = [d for d in ids if finder.found[d]["known"]]
            if not ids and own_ids:
                ids = own_ids
                row["id_source"] = "; ".join(f"OD{d}: {own_finder.sources(d)}" for d in ids)[:500]
            else:
                row["id_source"] = "; ".join(f"OD{d}: {finder.sources(d)}" for d in ids)[:500]

        if not ids:
            return finish("failed", "No Flipkart order id (OD…) found in screenshots or messages")
        if len(ids) > 1:
            row["order_id"] = " / ".join("OD" + d for d in ids)
            qty, prod = _lookup_qty_product(row["order_id"], index)
            row.update(quantity=qty, product=prod)
            reason = f"{len(ids)} different order ids found in this chat"
            ship_parts = [f"OD{d}: Shipped {shipped_by_id[d]}" for d in ids if shipped_by_id.get(d)]
            if ship_parts:
                reason += " | " + " / ".join(ship_parts)
            elif any_shipped:
                reason += f" | Shipped {any_shipped}"
            return finish("failed", reason)

        oid = ids[0]
        row["order_id"] = "OD" + oid
        if not known:
            reason = f"Order id not found in {REPORT_FILENAME}"
            ship_date = shipped_by_id.get(oid) or any_shipped
            if ship_date:
                reason += f" | Shipped {ship_date}"
            return finish("failed", reason)

        entry = index.by_digits[oid]
        row.update(buyer=entry["buyer_name"], quantity=entry["quantity"], product=entry["product"])
        folder = index.folder_for(oid)
        if folder is None:
            row["folder"] = entry["folder_key"]
            return finish("failed", f"Order folder '{entry['folder_key']}' does not exist")
        row["folder"] = folder.name

        files_to_save = [f for f in files if f["path"] not in order_shots]
        skipped_shots = len(files) - len(files_to_save)

        if dry_run:
            extra = f" ({skipped_shots} order screenshot skipped)" if skipped_shots else ""
            return finish("matched", f"{len(files_to_save)} file(s) would be saved{extra}"
                          + (f"; {'; '.join(notes)}" if notes else ""))

        # 5. Per-folder lock: prevent two parallel chats targeting the same order
        #    folder from overwriting each other; clear existing files then save all
        #    downloaded files EXCEPT the detected order ID screenshot(s).
        folder_key = str(folder.resolve()).lower()
        with shared["folder_locks_guard"]:
            f_lock = shared["folder_locks"].setdefault(folder_key, threading.Lock())
        with f_lock:
            prev_phone = shared["saved_folders"].get(folder_key)
            if prev_phone is not None:
                return finish("failed", f"Order folder already populated by {prev_phone} in this run")
            saver = FolderSaver(folder, clear=bool(files_to_save))
            if saver.cleared:
                log.info("%s: cleared %d existing item(s) in %s",
                         row["phone"], saver.cleared, folder.name)
            saved = already = 0
            for f in files_to_save:
                if saver.save(f["path"], f["name"], f["sha"]) == "saved":
                    saved += 1
                else:
                    already += 1
            if saved:
                shared["saved_folders"][folder_key] = row["phone"]
        row.update(saved=saved, already=already, failed=len(failed))

        customer_files = [f for f in files if not f["own"]]
        if not customer_files:
            notes.append("Customer sent no photos or documents")
        elif all(f["path"] in order_shots for f in customer_files):
            notes.append("Only the order screenshot was sent — no photos")
        if notes:
            return finish("partial", "; ".join(notes))
        done_parts = [f"{saved} saved"]
        if skipped_shots:
            done_parts.append(f"{skipped_shots} order screenshot skipped")
        if already:
            done_parts.append(f"{already} already in folder")
        return finish("done", ", ".join(done_parts), ok=True)
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


def _open_whatsapp_on_slot(browser: WhatsAppBrowser, q, task_id: str,
                           slot: int, n_browsers: int):
    label = f"B{slot}" if n_browsers > 1 else ""
    prefix = f"[{label}] " if label else ""
    _emit(q, stage="browser", pct=1, done=False, detail=f"{prefix}Opening browser…")
    try:
        page = browser.page(window_rect=_window_rect(slot, n_browsers))
    except Exception as exc:
        log.error("%sFailed to launch browser: %s", prefix, exc)
        return None, None, f"{prefix}Failed to launch browser: {exc}"
    if n_browsers == 1:
        page.bring_to_front()
    _emit(q, stage="whatsapp", pct=2, done=False, detail=f"{prefix}Opening WhatsApp Web…")
    page, st = _ensure_whatsapp(browser, page, q, task_id, label=label)
    if st is None:
        return None, None, f"{prefix}WhatsApp Web did not become ready"
    return page, st, ""


def _run_check(opts: dict, task_id: str):
    q = _get_q(task_id)
    n_browsers: int = opts["browsers"]
    index = OrderIndex(opts["base"])

    slot_results: dict[int, dict] = {}
    handles = []

    for slot in range(1, n_browsers + 1):
        def _do_check(browser, _slot=slot):
            page, st, err = _open_whatsapp_on_slot(browser, q, task_id, _slot, n_browsers)
            if st is None:
                return {"ok": False, "error": err}
            prefix = f"[B{_slot}] " if n_browsers > 1 else ""
            _emit(q, stage="whatsapp", pct=60, done=False,
                  detail=f"{prefix}Logged in — waiting for chats to load…")
            archived = _wait_chat_list_stable(page, task_id)
            return {"ok": True, "me": st.get("me", ""), "archived": archived}

        handles.append((slot, *_get_browser_slot(slot).submit(_do_check)))

    for slot, evt, box in handles:
        evt.wait()
        if "error" in box:
            slot_results[slot] = {"ok": False, "error": str(box["error"])}
        else:
            slot_results[slot] = box.get("value") or {"ok": False, "error": "Unknown error"}

    if _is_stopped(task_id):
        _emit(q, stage="stopped", pct=0, done=True, detail="Stopped by user.")
        return

    ok_slots = [s for s in sorted(slot_results) if slot_results[s].get("ok")]
    if not ok_slots:
        errs = "; ".join(slot_results[s].get("error", "") for s in sorted(slot_results))
        _emit(q, stage="error", pct=0, done=True,
              error=f"WhatsApp Web did not become ready ({errs}).")
        return

    primary = slot_results[ok_slots[0]]
    _emit(q, stage="done", pct=100, done=True,
          detail="WhatsApp is ready.",
          result={"kind": "check",
                  "me": primary.get("me", ""),
                  "archived": primary.get("archived", 0),
                  "orders": len(index.by_digits),
                  "folders": len(index.folders),
                  "browsers_ready": len(ok_slots),
                  "browsers_total": n_browsers})


def _run_automation(opts: dict, task_id: str):
    q = _get_q(task_id)
    t0 = time.perf_counter()
    base: Path = opts["base"]
    n_browsers: int = opts["browsers"]
    index = OrderIndex(base)
    if not index.by_digits:
        _emit(q, stage="error", pct=0, done=True,
              error=f"No Flipkart order ids in {base / REPORT_FILENAME}.")
        return

    _get_ocr_pool()

    chat_q: queue.Queue = queue.Queue()
    post_q: queue.Queue = queue.Queue(maxsize=max(4, n_browsers * 2))
    action_queues: dict[int, queue.Queue] = {s: queue.Queue() for s in range(1, n_browsers + 1)}
    fallback_action_q: queue.Queue = queue.Queue()

    list_ready_evt = threading.Event()
    consumers_done_evt = threading.Event()
    list_lock = threading.Lock()
    alive_lock = threading.Lock()
    report_lock = threading.Lock()
    debug_lock = threading.Lock()

    alive_slots: set[int] = set()
    run_state = {"debug_left": UI_DEBUG_MAX_PER_RUN, "lock": debug_lock}
    counts = {"done": 0, "partial": 0, "failed": 0, "matched": 0, "skipped": 0, "error": 0}
    used = {"ui": 0, "wpp": 0, "fallback": 0}
    rows: list[dict] = []
    meta = {
        "list_populated": False,
        "total": 0,
        "already_done": 0,
        "media_saved": 0,
        "report_path": None,
        "fatal": "",
        "ready_count": 0,
        "failed_init_errors": [],
    }

    shared = {
        "index": index,
        "dry_run": opts["dry_run"],
        "action_queues": action_queues,
        "fallback_action_q": fallback_action_q,
        "alive_lock": alive_lock,
        "alive_slots": alive_slots,
        "folder_locks_guard": threading.Lock(),
        "folder_locks": {},
        "saved_folders": {},
    }

    def record_row(row: dict):
        if row["status"] == "stopped":
            return
        with report_lock:
            counts[row["status"]] = counts.get(row["status"], 0) + 1
            meta["media_saved"] += int(row.get("saved") or 0)
            if row.get("_used"):
                used[row["_used"]] += 1
                used["fallback"] += bool(row.get("_fallback"))
            rows.append(row)
            done_n = len(rows)
            total_n = max(meta["total"], 1)
            try:
                meta["report_path"] = _append_report(base, [row])
            except Exception as exc:
                log.warning("Report write failed: %s", exc)
        log.info("%s -> %s %s %s", row["phone"], row["status"], row.get("folder", ""), row["reason"])
        pct = 5 + int(done_n / total_n * 94)
        _emit(q, stage="chat", pct=pct, done=False,
              detail=f"Completed {done_n}/{meta['total']} ({row['phone']}: {row['status']}) | OCR queue: {post_q.qsize()}",
              chat=row)

    # Background post-processing threads (full OCR on all customer files + save + CSV)
    n_post = max(2, min(4, n_browsers))

    def post_worker():
        while True:
            payload = post_q.get()
            if payload is None:
                post_q.task_done()
                break
            try:
                row = _post_process_chat(payload, shared)
                record_row(row)
            except Exception as exc:
                log.exception("Post-processing failed for %s", payload.get("row", {}).get("phone"))
                r = payload.get("row") or {}
                r.update(status="error",
                         reason=str(exc).splitlines()[0][:300] if str(exc) else repr(exc),
                         action="marked unread" if not opts["dry_run"] else "none (dry run)")
                if not opts["dry_run"] and payload.get("eff_id"):
                    fallback_action_q.put((payload["eff_id"], "unread", r.get("phone", "")))
                record_row(r)
            finally:
                post_q.task_done()

    post_threads = [
        threading.Thread(target=post_worker, daemon=True, name=f"fkwa-post-{k + 1}")
        for k in range(n_post)
    ]
    for pt in post_threads:
        pt.start()

    init_done_lock = threading.Lock()
    init_done_slots: set[int] = set()
    producers_done_lock = threading.Lock()
    finished_producers: set[int] = set()

    def mark_init_done(slot_id: int):
        with init_done_lock:
            init_done_slots.add(slot_id)
            if len(init_done_slots) >= n_browsers and not meta["list_populated"]:
                list_ready_evt.set()

    def mark_producer_finished(slot_id: int):
        with producers_done_lock:
            if slot_id in finished_producers:
                return
            finished_producers.add(slot_id)
            if len(finished_producers) >= n_browsers:
                for _ in range(n_post):
                    post_q.put(None)

    def run_slot(browser: WhatsAppBrowser, slot: int):
        label = f"B{slot}" if n_browsers > 1 else ""
        prefix = f"[{label}] " if label else ""
        page = None
        try:
            page, st, err = _open_whatsapp_on_slot(browser, q, task_id, slot, n_browsers)
            if st is None:
                with init_done_lock:
                    meta["failed_init_errors"].append(err)
                mark_init_done(slot)
                mark_producer_finished(slot)
                return

            win_rect = _window_rect(slot, n_browsers)
            tab_crashed = [False]
            chats_since_recycle = 0
            files_since_recycle = 0

            def watch_crash(p):
                tab_crashed[0] = False

                def _on_crash():
                    tab_crashed[0] = True
                    log.warning("[B%d] Tab crashed (Out of Memory) — scheduling recovery", slot)

                try:
                    p.on("crash", _on_crash)
                except Exception:
                    pass

            watch_crash(page)

            with alive_lock:
                alive_slots.add(slot)
            with init_done_lock:
                meta["ready_count"] += 1
            mark_init_done(slot)

            # First ready slot stabilizes and snapshots the archived chat list once
            need_list = False
            with list_lock:
                if not meta["list_populated"]:
                    meta["list_populated"] = True
                    need_list = True

            if need_list:
                _emit(q, stage="whatsapp", pct=3, done=False,
                      detail=f"{prefix}Waiting for chats to finish loading…")
                _wait_chat_list_stable(page, task_id)
                chats = page.evaluate("() => window.__fkwa.listArchived()")
                already_done = 0
                if not opts["reprocess"]:
                    processed = _processed_chats(base)
                    before = len(chats)
                    chats = [c for c in chats if not (_chat_keys(c) & processed)]
                    already_done = before - len(chats)
                if opts["limit"] > 0:
                    chats = chats[:opts["limit"]]
                meta["total"] = len(chats)
                meta["already_done"] = already_done
                for idx, c in enumerate(chats):
                    chat_q.put((idx, c, 0))
                _emit(q, stage="chats", pct=5, done=False, total=len(chats),
                      detail=f"{len(chats)} archived chat(s) to process across {n_browsers} browser(s) "
                             f"(bottom of the list first)"
                             + (f", {already_done} skipped — already in the report" if already_done else "")
                             + "…")
                list_ready_evt.set()
            else:
                _wait_chat_list_stable(page, task_id, max_wait=15.0)
                list_ready_evt.wait()

            # Main producer loop: pull chats, download, push to post_q, recycle RAM
            while not _is_stopped(task_id):
                # Proactively flush leaked renderer memory every N chats or M files
                if (tab_crashed[0]
                        or chats_since_recycle >= RECYCLE_AFTER_CHATS
                        or files_since_recycle >= RECYCLE_AFTER_FILES):
                    if not tab_crashed[0]:
                        _drain_actions(page, action_queues[slot], fallback_action_q, slot)
                    reason_tag = "recovering from tab crash" if tab_crashed[0] else "clearing browser memory"
                    _emit(q, stage="whatsapp", pct=5, done=False,
                          detail=f"{prefix}{reason_tag}…")
                    log.info("[B%d] Recycling tab (%s; %d chats / %d files)",
                             slot, reason_tag, chats_since_recycle, files_since_recycle)
                    ready_page = _ensure_helper(
                        browser, page, q, task_id, label=label,
                        force_reset=True, window_rect=win_rect)
                    if ready_page is None:
                        break
                    page = ready_page
                    watch_crash(page)
                    chats_since_recycle = 0
                    files_since_recycle = 0

                _drain_actions(page, action_queues[slot], fallback_action_q, slot)
                try:
                    chat_idx, chat, retries = chat_q.get_nowait()
                except queue.Empty:
                    break

                phone = _fmt_phone(chat)
                pct = 5 + int(chat_idx / max(meta["total"], 1) * 94)

                def progress(msg, _idx=chat_idx, _phone=phone, _pct=pct):
                    _emit(q, stage="chat", pct=_pct, done=False,
                          detail=f"{prefix}Chat {_idx + 1}/{meta['total']} {_phone}: {msg}")

                ready_page = _ensure_helper(
                    browser, page, q, task_id, label=label,
                    force_reset=tab_crashed[0], window_rect=win_rect)
                if ready_page is None:
                    # Put chat back so another alive browser can still handle it
                    if not _is_stopped(task_id):
                        chat_q.put((chat_idx, chat, retries))
                    break
                if ready_page is not page:
                    page = ready_page
                    watch_crash(page)
                    chats_since_recycle = 0
                    files_since_recycle = 0

                ctx = {"index": index, "dry_run": opts["dry_run"], "method": opts["method"],
                       "fallback": opts["fallback"], "task_id": task_id, "progress": progress,
                       "run_state": run_state, "slot": slot}
                try:
                    out = _download_chat(page, chat, ctx)
                except Exception as exc:
                    if (tab_crashed[0] or _is_crashed_error(exc)) and retries < MAX_CRASH_RETRIES and not _is_stopped(task_id):
                        log.warning("[B%d] Renderer crashed on %s (retry %d/%d) — recycling tab",
                                    slot, phone, retries + 1, MAX_CRASH_RETRIES)
                        tab_crashed[0] = True
                        chat_q.put((chat_idx, chat, retries + 1))
                        continue

                    log.exception("[B%d] Chat %s failed", slot, chat.get("id"))
                    err_row = {
                        "time": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                        "phone": phone,
                        "name": chat.get("pushname") or chat.get("title") or "",
                        "status": "error", "action": "none", "chat_id": chat["id"],
                        "reason": str(exc).splitlines()[0][:300] if str(exc) else repr(exc),
                    }
                    if not opts["dry_run"] and not tab_crashed[0]:
                        try:
                            _close_side_panels(page)
                            page.evaluate("(id) => window.__fkwa.markUnread(id)", chat["id"])
                            err_row["action"] = "marked unread"
                        except Exception:
                            pass
                    record_row(err_row)
                    continue

                chats_since_recycle += 1
                files_since_recycle += len(out.get("files") or [])
                _gc_page(browser, page)

                if out["kind"] == "immediate":
                    record_row(out["row"])
                elif out["kind"] == "stopped":
                    break
                else:
                    # Hand off to background OCR/Save threads (bounded backpressure)
                    while True:
                        try:
                            post_q.put(out, timeout=0.5)
                            break
                        except queue.Full:
                            _drain_actions(page, action_queues[slot], fallback_action_q, slot)

            # Signal this browser finished producing chats, then stay alive to
            # drain deferred markUnread/unarchive actions until OCR threads finish.
            mark_producer_finished(slot)
            while not consumers_done_evt.is_set():
                if page is None or page.is_closed() or tab_crashed[0]:
                    break
                _drain_actions(page, action_queues[slot], fallback_action_q, slot)
                _ui_wait(page, 150)
            if page is not None and not page.is_closed() and not tab_crashed[0]:
                _drain_actions(page, action_queues[slot], fallback_action_q, slot)
        finally:
            mark_init_done(slot)
            mark_producer_finished(slot)
            with alive_lock:
                alive_slots.discard(slot)
            # Forward any undrained actions to surviving browsers
            while True:
                try:
                    fallback_action_q.put_nowait(action_queues[slot].get_nowait())
                except queue.Empty:
                    break

    # Dispatch all browser slots concurrently
    slot_handles = []
    for slot in range(1, n_browsers + 1):
        def _runner(browser, _slot=slot):
            try:
                run_slot(browser, _slot)
            except Exception:
                log.exception("[B%d] Browser worker crashed", _slot)
                mark_init_done(_slot)
                mark_producer_finished(_slot)

        slot_handles.append((slot, *_get_browser_slot(slot).submit(_runner)))

    # Wait for all OCR/Save background threads to finish once all producers end
    for pt in post_threads:
        pt.join()
    consumers_done_evt.set()

    # Wait for all browser slots to finish draining final WhatsApp actions
    for _, evt, _ in slot_handles:
        evt.wait()

    if meta["ready_count"] == 0 and not _is_stopped(task_id):
        _emit(q, stage="error", pct=0, done=True,
              error="WhatsApp Web did not become ready (browser window closed, "
                    "not logged in, or still syncing).")
        return

    if not chat_q.empty() and not _is_stopped(task_id):
        meta["fatal"] = (
            "WhatsApp Web stopped working (browser closed or logged out) — "
            f"processed {len(rows)} of {meta['total']} chats. Run again to continue."
        )

    elapsed = round(time.perf_counter() - t0, 1)
    result = {
        "kind": "run", "total": meta["total"], "processed": len(rows),
        "media_saved": meta["media_saved"], "elapsed": elapsed,
        "dry_run": opts["dry_run"], "already_done": meta["already_done"],
        "method": opts["method"], "fallback_enabled": opts["fallback"],
        "unarchive_enabled": UNARCHIVE_ON_SUCCESS, "browsers": n_browsers,
        "used_ui": used["ui"], "used_wpp": used["wpp"], "used_fallback": used["fallback"],
        "report": str(meta["report_path"] or base / CHAT_REPORT_FILENAME), **counts,
    }
    try:
        log_activity("flipkart_whatsapp", "run", json.dumps(
            {k: v for k, v in result.items() if k != "report"} | {"base": str(base)}))
    except Exception:
        pass
    if _is_stopped(task_id):
        _emit(q, stage="stopped", pct=100, done=True, detail="Stopped by user.", result=result)
    elif meta["fatal"]:
        _emit(q, stage="error", pct=100, done=True, error=meta["fatal"], result=result)
    else:
        _emit(q, stage="done", pct=100, done=True, detail=f"Completed in {elapsed}s", result=result)


def _worker_loop():
    global _active_task
    while True:
        kind, opts, task_id = _jobs.get()
        try:
            (_run_check if kind == "check" else _run_automation)(opts, task_id)
        except Exception as exc:
            log.exception("Flipkart WhatsApp task failed")
            q = _get_q(task_id)
            if q is not None:
                _emit(q, stage="error", pct=0, done=True, error=str(exc).splitlines()[0])
        finally:
            with _pq_lock:
                if _active_task == task_id:
                    _active_task = None


def _ensure_worker():
    global _worker_thread
    with _worker_lock:
        if _worker_thread is None or not _worker_thread.is_alive():
            _worker_thread = threading.Thread(target=_worker_loop, daemon=True,
                                              name="flipkart-whatsapp")
            _worker_thread.start()


def _start(kind: str):
    global _active_task
    data = request.get_json(silent=True) or {}
    base_str = (data.get("base_folder") or "").strip()
    if not base_str:
        return jsonify({"error": "Set the Base Folder (ship image folder) first."}), 400
    base = Path(os.path.normpath(base_str))
    if not base.is_dir():
        return jsonify({"error": f"Folder not found: {base_str}"}), 400
    if not (base / REPORT_FILENAME).is_file():
        return jsonify({"error": f"{REPORT_FILENAME} not found in {base}."}), 400
    if not WA_JS_PATH.is_file():
        return jsonify({"error": f"WA-JS library missing: {WA_JS_PATH}"}), 500
    try:
        limit = max(0, int(data.get("limit") or 0))
    except (TypeError, ValueError):
        limit = 0
    try:
        browsers = int(data.get("browsers") or DEFAULT_BROWSER_WORKERS)
    except (TypeError, ValueError):
        browsers = DEFAULT_BROWSER_WORKERS
    browsers = max(1, min(MAX_BROWSER_WORKERS, browsers))

    opts = {"base": base, "dry_run": bool(data.get("dry_run")),
            "method": "wpp" if data.get("method") == "wpp" else "ui",
            "fallback": data.get("fallback", True) is not False,
            "reprocess": bool(data.get("reprocess")), "limit": limit,
            "browsers": browsers}

    task_id = f"fkwa_{int(time.time() * 1000)}"
    with _pq_lock:
        if _active_task is not None:
            return jsonify({"error": "A WhatsApp task is already running."}), 409
        _active_task = task_id
    _new_q(task_id)
    _ensure_worker()
    _jobs.put((kind, opts, task_id))
    return jsonify({"task_id": task_id, "base_folder": str(base), "browsers": browsers})


@flipkart_whatsapp_bp.route("/flipkart-whatsapp/config", methods=["GET"])
def fkwa_config():
    return jsonify({
        "unarchive_enabled": UNARCHIVE_ON_SUCCESS,
        "default_browsers": DEFAULT_BROWSER_WORKERS,
        "max_browsers": MAX_BROWSER_WORKERS,
    })


@flipkart_whatsapp_bp.route("/flipkart-whatsapp/check", methods=["POST"])
def fkwa_check():
    """Body JSON: {"base_folder": "<ship image folder>", "browsers": 1..3}"""
    return _start("check")


@flipkart_whatsapp_bp.route("/flipkart-whatsapp/run", methods=["POST"])
def fkwa_run():
    """Body JSON: {"base_folder", "dry_run": bool, "method": "ui" | "wpp" (tried first),
    "fallback": bool (try the other method if the first fails), "reprocess": bool,
    "limit": int, "browsers": 1..3}"""
    return _start("run")


@flipkart_whatsapp_bp.route("/flipkart-whatsapp/progress/<task_id>")
def fkwa_progress(task_id: str):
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
            yield f"data: {json.dumps(msg, default=str)}\n\n"
            if msg.get("done"):
                _del_q(task_id)
                break

    return Response(generate(), mimetype="text/event-stream",
                    headers={"Cache-Control": "no-cache", "X-Accel-Buffering": "no"})


@flipkart_whatsapp_bp.route("/flipkart-whatsapp/stop/<task_id>", methods=["POST"])
def fkwa_stop(task_id: str):
    with _pq_lock:
        if task_id in _stop_flags:
            _stop_flags[task_id] = True
            return jsonify({"ok": True, "message": "Stopping after the current chat."})
    return jsonify({"error": "Task not found."}), 404


@flipkart_whatsapp_bp.route("/flipkart-whatsapp/report", methods=["POST"])
def fkwa_report():
    """Load WhatsAppMediaReport.csv from the base folder and enrich with
    Quantity / Product from FlipkartReport.txt."""
    data = request.get_json(silent=True) or {}
    base_str = (data.get("base_folder") or "").strip()
    if not base_str:
        return jsonify({"error": "Set the Base Folder (ship image folder) first."}), 400
    base = Path(os.path.normpath(base_str))
    if not base.is_dir():
        return jsonify({"error": f"Folder not found: {base_str}"}), 400

    csv_path = base / CHAT_REPORT_FILENAME
    if not csv_path.is_file():
        return jsonify({"error": f"{CHAT_REPORT_FILENAME} not found in {base}."}), 404

    index = None
    if (base / REPORT_FILENAME).is_file():
        try:
            index = OrderIndex(base)
        except Exception as exc:
            log.warning("Could not read %s: %s", REPORT_FILENAME, exc)

    rows: list[dict] = []
    counts = {"done": 0, "partial": 0, "failed": 0, "matched": 0, "skipped": 0, "error": 0}
    media_saved = 0
    try:
        with open(csv_path, newline="", encoding="utf-8-sig") as f:
            for raw in csv.DictReader(f):
                r = {_CSV_TO_KEY.get(k, k): (v or "").strip() for k, v in raw.items() if k}
                for fld in _INT_FIELDS:
                    val = r.get(fld, "")
                    if val != "":
                        try:
                            r[fld] = int(val)
                        except ValueError:
                            pass
                qty, prod = _lookup_qty_product(r.get("order_id", ""), index)
                if qty:
                    r["quantity"] = qty
                if prod:
                    r["product"] = prod
                st = (r.get("status") or "").lower()
                if st in counts:
                    counts[st] += 1
                if isinstance(r.get("saved"), int):
                    media_saved += r["saved"]
                rows.append(r)
    except (OSError, csv.Error) as exc:
        return jsonify({"error": f"Failed to read {CHAT_REPORT_FILENAME}: {exc}"}), 500

    return jsonify({
        "report": str(csv_path),
        "total": len(rows),
        "media_saved": media_saved,
        "counts": counts,
        "rows": rows,
    })
