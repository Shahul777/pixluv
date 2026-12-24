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
WA_ORIGIN = "https://web.whatsapp.com"
_browser_launch_lock = threading.Lock()


def _is_wa_url(url: str | None) -> bool:
    return (url or "").strip().lower().startswith(WA_ORIGIN)
BROWSER_DATA_DIR = Path(__file__).parent / ".whatsapp_browser_data"
WA_JS_PATH = (Path(__file__).parent / "whatsapp-order-media-extension"
              / "lib" / "wppconnect-wa.js")
CHAT_REPORT_FILENAME = "WhatsAppMediaReport.csv"
# Unarchive a chat after its files were saved into the order folder successfully.
UNARCHIVE_ON_SUCCESS = True
# Sibling folder next to Base Folder for "Customised Premium 4x6" orders.
PREMIUM_4X6_FOLDER_NAME = "ship-4-6-image"
_PREMIUM_4X6_RE = re.compile(r"customi[sz]ed\s+premium\s+4\s*[x×]\s*6", re.I)
# Screenshots of media-panel problems, to fix selectors after WhatsApp updates.
UI_DEBUG_DIR = Path(__file__).parent / "whatsapp_debug"
UI_DEBUG_MAX_PER_RUN = 15
# Chats with one of these results in the report are skipped on the next run.
PROCESSED_STATUSES = {"done", "partial", "failed", "skipped"}
UI_SELECT_TIMEOUT_SEC = 240
UI_MEDIA_BATCH_SIZE = 24
UI_DOCS_BATCH_SIZE = 12
WARM_MEDIA_ENABLED = True
WARM_MEDIA_CONCURRENCY = 4
WARM_MEDIA_TIMEOUT_MS = 15000
WARM_MEDIA_MAX_BYTES = 250 * 1024 * 1024
DEFAULT_WAJS_FALLBACK = False
LOGIN_TIMEOUT_SEC = 300
SYNC_TIMEOUT_SEC = 240
DOWNLOAD_BATCH = 8          # files transferred from the page per round trip
DOWNLOAD_CONCURRENCY = 4    # parallel WhatsApp downloads inside the page
PANEL_COUNT_TIMEOUT_SEC = 3.0
MAX_MEDIA_PER_CHAT = 1500
OCR_MAX_WIDTH = 900         # Pass 1 width (fast + readable)
OCR_TILE_HEIGHT = 1200      # Tile tall phone screenshots so detector never crushes width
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
  if (window.__fkwa && window.__fkwa.v === 10) return true;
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
    const byId = new Map();
    const addModel = (c) => {
      if (!c || !c.id) return;
      const id = c.id._serialized || String(c.id);
      if (!id || id === 'status@broadcast') return;
      if (!(c.archive || c.isArchived)) return;
      if (!byId.has(id)) byId.set(id, c);
    };

    // 1. Standard WA-JS archived list
    try {
      const list = await withTimeout(
        WPP.chat.list({ onlyArchived: true, ignoreGroupMetadata: true }),
        30000, 'Reading archived chats');
      for (const c of list || []) addModel(c);
    } catch (_) {}

    // 2. Direct ChatStore scan (catches bottom/older archived chats or @lid entries omitted by list())
    try {
      const store = WPP.whatsapp && WPP.whatsapp.ChatStore;
      const models = store && (
        typeof store.getModelsArray === 'function' ? store.getModelsArray() : store._models
      );
      for (const c of models || []) addModel(c);
    } catch (_) {}

    // 3. Full chat list fallback filtered by archive flag
    try {
      const all = await withTimeout(
        WPP.chat.list({ ignoreGroupMetadata: true }),
        30000, 'Reading all chats');
      for (const c of all || []) addModel(c);
    } catch (_) {}

    return [...byId.values()];
  }

  async function listArchived() {
    const raw = [];
    for (const c of await archivedModels()) {
      const wid = c.id;
      const id = wid._serialized || String(wid);
      raw.push({
        id,
        t: Number(c.t) || 0,
        isGroup: !!c.isGroup || /@(g\.us|newsletter|broadcast)$/.test(id),
        title: str(c.formattedTitle) || str(c.name),
        pushname: (c.contact && str(c.contact.pushname)) || '',
        phone: await resolvePhone(wid),
      });
    }

    // Deduplicate ghost @c.us + @lid pairs for the same 1-on-1 phone number
    const byPhone = new Map();
    const out = [];
    for (const item of raw) {
      const pDigits = String(item.phone || '').replace(/\D/g, '');
      if (!item.isGroup && pDigits.length >= 8) {
        const prev = byPhone.get(pDigits);
        if (!prev) {
          byPhone.set(pDigits, item);
          out.push(item);
        } else if (item.t > prev.t) {
          Object.assign(prev, item);
        }
      } else {
        out.push(item);
      }
    }

    // Oldest activity first = very bottom of WhatsApp's archived list first.
    out.sort((a, b) => a.t - b.t);
    return out;
  }

  function phoneCandidates(raw) {
    const d = String(raw || '').replace(/\D/g, '');
    if (!d) return [];
    const out = [];
    const add = (v) => { if (v && !out.includes(v)) out.push(v); };
    const d0 = d.replace(/^0+/, '');
    if (d0.length === 10) {
      add('91' + d0);
      add(d0);
    } else {
      add(d0);
      if (d !== d0) add(d);
      if (d0.length === 12 && d0.startsWith('91')) add(d0.slice(2));
    }
    return out;
  }

  // Locate existing WhatsApp chats (inbox + archived, @c.us + @lid) for a list of phone numbers.
  async function findChatsByPhones(phones) {
    const result = {};
    const unmatched = new Map();

    const toChatObj = (c, fallbackPhone) => {
      const wid = c.id;
      const id = wid._serialized || String(wid);
      return {
        id,
        t: Number(c.t) || 0,
        isGroup: !!c.isGroup || /@(g\.us|newsletter|broadcast)$/.test(id),
        title: str(c.formattedTitle) || str(c.name),
        pushname: (c.contact && str(c.contact.pushname)) || '',
        phone: fallbackPhone || (wid.server === 'c.us' ? wid.user : ''),
      };
    };

    // Pass 1: Fast direct store lookup (@c.us and phone -> @lid mapping)
    for (const raw of phones || []) {
      if (raw in result) continue;
      const cands = phoneCandidates(raw);
      let found = null;
      for (const cand of cands) {
        try {
          const c = WPP.chat.get(cand + '@c.us');
          if (c && c.id) { found = toChatObj(c, cand); break; }
        } catch (_) {}
        try {
          const e = await withTimeout(WPP.contact.getPnLidEntry(cand + '@c.us'), 3000, 'LID lookup');
          if (e && e.lid) {
            const lidStr = e.lid._serialized || String(e.lid);
            const c = WPP.chat.get(lidStr);
            if (c && c.id) { found = toChatObj(c, cand); break; }
          }
        } catch (_) {}
      }
      if (found) {
        result[raw] = found;
      } else {
        result[raw] = null;
        if (cands.length) unmatched.set(raw, cands);
      }
    }

    if (!unmatched.size) return result;

    // Pass 2: Scan all chats (inbox + archived) for any remaining unmatched phones
    let allChats = [];
    try {
      allChats = await withTimeout(
        WPP.chat.list({ ignoreGroupMetadata: true }), 30000, 'Listing all chats');
    } catch (_) {
      return result;
    }

    const exactIndex = new Map();
    for (const [raw, cands] of unmatched.entries()) {
      for (const cand of cands) {
        if (!exactIndex.has(cand)) exactIndex.set(cand, []);
        exactIndex.get(cand).push(raw);
      }
    }

    const matchPhoneToChat = (phoneDigits, c) => {
      if (!phoneDigits) return;
      const tries = [phoneDigits];
      if (phoneDigits.length === 12 && phoneDigits.startsWith('91')) tries.push(phoneDigits.slice(2));
      if (phoneDigits.length === 10) tries.push('91' + phoneDigits);
      for (const k of tries) {
        const raws = exactIndex.get(k);
        if (!raws) continue;
        for (const raw of raws) {
          if (!result[raw]) {
            result[raw] = toChatObj(c, phoneDigits);
            unmatched.delete(raw);
          }
        }
      }
    };

    const lidChats = [];
    for (const c of allChats) {
      const wid = c && c.id;
      if (!wid) continue;
      const idStr = wid._serialized || String(wid);
      if (c.isGroup || /@(g\.us|newsletter|broadcast)$/.test(idStr)) continue;
      if (wid.server === 'c.us') {
        matchPhoneToChat(wid.user, c);
      } else if (typeof wid.isLid === 'function' && wid.isLid()) {
        lidChats.push(c);
      }
    }

    if (unmatched.size && lidChats.length) {
      let idx = 0;
      const worker = async () => {
        while (idx < lidChats.length && unmatched.size) {
          const c = lidChats[idx++];
          const pn = await resolvePhone(c.id);
          if (pn) matchPhoneToChat(String(pn).replace(/\D/g, ''), c);
        }
      };
      await Promise.all(Array.from({ length: Math.min(12, lidChats.length) }, worker));
    }

    return result;
  }

  async function messages(chatId, media, anchorId) {
    const opts = { count: -1 };
    if (media) opts.media = media;
    if (anchorId) opts.id = anchorId;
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

// Collect messages already hydrated in WhatsApp's Chat.msgs & MsgStore across
// every equivalent @lid / @c.us JID for this contact.
function storeModelsFor(ids) {
  const out = [];
  for (const cid of ids) {
    try {
      const c = WPP.chat.get(cid);
      const col = c && c.msgs;
      const arr = col && (typeof col.getModelsArray === 'function' ? col.getModelsArray() : col._models);
      for (const m of arr || []) out.push(m);
    } catch (_) {}
  }
  try {
    const ms = WPP.whatsapp && WPP.whatsapp.MsgStore;
    const allM = ms && (typeof ms.getModelsArray === 'function' ? ms.getModelsArray() : ms._models);
    for (const m of allM || []) {
      if (ids.has(remoteOf(m))) out.push(m);
    }
  } catch (_) {}
  return uniq(out);
}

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
  const storeMsgs = storeModelsFor(ids);

  let mediaTab = [], docsTab = [], linksTab = [];
  try { mediaTab = mine(uniq(await messages(chatId, 'all'))); } catch (_) {}
  try { docsTab = mine(uniq(await messages(chatId, 'document'))); } catch (_) {}
  try { linksTab = mine(uniq(await messages(chatId, 'url'))); } catch (_) {}

  let rawAll = uniq(await messages(chatId));
  let all = mine(rawAll);
  // ids did not match but the list is clearly one chat: use it
  if (!all.length && new Set(rawAll.map(remoteOf)).size === 1) all = rawAll;

  // When chat.lastReceivedKey is missing (cold/@lid chat), getMessages(id) without
  // an anchor immediately returns [] ("chat 0"). Retry with a known message anchor
  // from storeMsgs/mediaTab/docsTab and pull from alternate JIDs in `ids`.
  if (!all.length) {
    for (const altId of ids) {
      if (altId === chatId) continue;
      try {
        const altRaw = mine(uniq(await messages(altId)));
        if (altRaw.length) { rawAll = uniq([...rawAll, ...altRaw]); break; }
      } catch (_) {}
    }
    const anchorSource = uniq([...storeMsgs, ...mediaTab, ...docsTab, ...linksTab]);
    if (!mine(rawAll).length && anchorSource.length) {
      const latest = anchorSource.reduce((a, b) => ((Number(b.t) || 0) > (Number(a.t) || 0) ? b : a), anchorSource[0]);
      const anchor = msgId(latest);
      if (anchor) {
        try {
          rawAll = uniq([...rawAll, ...mine(await messages(chatId, undefined, anchor)), latest]);
        } catch (_) {}
      }
    }
    all = mine(rawAll);
    if (!all.length && new Set(rawAll.map(remoteOf)).size === 1) all = rawAll;
  }

  // Merge Chat/MsgStore models + media/doc/link indices into `all` so `itemsFull`
  // never drops to 0 when WhatsApp's media index already has items.
  all = uniq([...all, ...storeMsgs, ...mediaTab, ...docsTab, ...linksTab]);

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

  async function warmOne(id, timeoutMs) {
    let msg = null;
    try { msg = await withTimeout(WPP.chat.getMessageById(id), 8000, 'Message lookup'); } catch (_) {}
    if (!msg || msg.isViewOnce) return { id, ok: false, skipped: true };
    const tmo = timeoutMs || 15000;
    for (let attempt = 0; attempt < 2; attempt++) {
      try {
        const blob = await withTimeout(WPP.chat.downloadMedia(id), tmo, 'Warm media');
        const bytes = (blob && typeof blob.size === 'number') ? blob.size : (Number(msg.size) || 0);
        return { id, ok: !!(blob && bytes > 0), bytes };
      } catch (e) {
        const txt = errText(e);
        if (/not[_\s]?found|404|410|gone|no longer/i.test(txt)) {
          return { id, ok: false, missing: true, error: txt };
        }
        if (attempt === 0) await sleep(450);
      }
    }
    return { id, ok: false, error: 'Warm media failed' };
  }

  async function warmMedia(ids, concurrency, timeoutMs, maxBytes, deadlineMs) {
    const start = Date.now();
    const limitMs = deadlineMs || 45000;
    const byteCap = maxBytes || (250 * 1024 * 1024);
    let next = 0, warmed = 0, missing = 0, failed = 0, totalBytes = 0;
    async function worker() {
      while (next < ids.length) {
        if (Date.now() - start > limitMs || totalBytes >= byteCap) break;
        const k = next++;
        const r = await warmOne(ids[k], timeoutMs || 15000);
        if (r.ok) {
          warmed++;
          totalBytes += (r.bytes || 0);
        } else if (!r.skipped) {
          if (r.missing) missing++;
          else failed++;
        }
      }
    }
    const n = Math.max(1, Math.min(concurrency || 4, ids.length));
    await Promise.all(Array.from({ length: n }, worker));
    return { total: ids.length, processed: next, warmed, missing, failed, totalBytes };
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

  async function findChatModel(chatId, phone) {
    const ids = await chatIds(chatId);
    const pCands = new Set(phoneCandidates(phone));
    let fallback = null;
    for (const id of ids) {
      try {
        const c = WPP.chat.get(id);
        if (c && c.id) {
          if (c.archive) return c;
          if (!fallback) fallback = c;
        }
      } catch (_) {}
    }
    for (const p of pCands) {
      try {
        const c = WPP.chat.get(p + '@c.us');
        if (c && c.id) {
          if (c.archive) return c;
          if (!fallback) fallback = c;
        }
      } catch (_) {}
    }
    // Scan archived chat list directly (handles @lid / @c.us mismatches across linked devices)
    try {
      const archived = await archivedModels();
      for (const c of archived) {
        const wid = c && c.id;
        if (!wid) continue;
        const cid = wid._serialized || String(wid);
        if (ids.has(cid)) return c;
        if (pCands.size) {
          const pn = await resolvePhone(wid);
          const pnDigits = String(pn || '').replace(/\D/g, '');
          if (pnDigits && (pCands.has(pnDigits) || (pnDigits.length === 12 && pnDigits.startsWith('91') && pCands.has(pnDigits.slice(2))))) {
            return c;
          }
        }
      }
    } catch (_) {}
    return fallback;
  }

  async function unarchive(chatId, phone) {
    await close(chatId);
    const model = await findChatModel(chatId, phone);
    const targetId = (model && model.id && (model.id._serialized || String(model.id))) || chatId;
    if (model && !model.archive) {
      return { ok: true, method: 'already_unarchived', targetId };
    }

    const errors = [];
    const checkDone = async () => {
      await sleep(500);
      const c = WPP.chat.get(targetId) || model;
      return !(c && c.archive);
    };

    // 1. Primary WA-JS API: WPP.chat.archive(id, false)
    if (typeof WPP.chat.archive === 'function') {
      try {
        await withTimeout(WPP.chat.archive(targetId, false), 20000, 'Unarchive (archive=false)');
        if (await checkDone()) return { ok: true, method: 'WPP.chat.archive', targetId };
      } catch (e) {
        errors.push('archive(false): ' + errText(e));
      }
    }

    // 2. WA-JS alias: WPP.chat.unarchive(id)
    if (typeof WPP.chat.unarchive === 'function') {
      try {
        await withTimeout(WPP.chat.unarchive(targetId), 20000, 'Unarchive');
        if (await checkDone()) return { ok: true, method: 'WPP.chat.unarchive', targetId };
      } catch (e) {
        errors.push('unarchive(): ' + errText(e));
      }
    }

    // 3. WhatsApp Web internal Cmd.archiveChat(chatModel, false)
    try {
      const cmd = WPP.whatsapp && WPP.whatsapp.Cmd;
      const m = WPP.chat.get(targetId) || model;
      if (cmd && typeof cmd.archiveChat === 'function' && m) {
        await withTimeout(Promise.resolve(cmd.archiveChat(m, false)), 20000, 'Cmd.archiveChat');
        if (await checkDone()) return { ok: true, method: 'Cmd.archiveChat', targetId };
      }
    } catch (e) {
      errors.push('Cmd.archiveChat: ' + errText(e));
    }

    const c = WPP.chat.get(targetId) || model;
    const stillArchived = !!(c && c.archive);
    return {
      ok: !stillArchived,
      stillArchived,
      targetId,
      error: errors.join(' | ') || 'chat.archive remained true',
    };
  }

  async function markUnread(chatId) {
    // An open chat would immediately be marked as read again.
    await close(chatId);
    await withTimeout(WPP.chat.markIsUnread(chatId), 20000, 'Marking as unread');
    return true;
  }
  async function markRead(chatId) {
    try { await withTimeout(WPP.chat.markIsRead(chatId), 20000, 'Marking as read'); } catch (_) {}
    await close(chatId);
    return true;
  }

  async function archivedCount() {
    return (await archivedModels()).length;
  }

  window.__fkwa = {v:10, listArchived, archivedCount, findChatsByPhones, scan, warmMedia, fetchMany,
                   open, close, unarchive, markUnread, markRead };
  return true;
}"""

# Reads the number next to "Media, links and docs" in the contact info panel.
PANEL_COUNT_JS = r"""() => {
  const label = /^media,?\s*(?:links,?\s*)?(?:and|&)?\s*docs$/i;
  const fullRe = /media,?\s*(?:links,?\s*)?(?:and|&)?\s*docs\s*([\d,]+)/i;
  const ownText = (el) => {
    let s = '';
    for (const n of el.childNodes) if (n.nodeType === 3) s += n.nodeValue;
    s = s.trim();
    return s || (el.childElementCount ? '' : (el.textContent || '').trim());
  };
  for (const el of document.querySelectorAll('#app span, #app div, #app button, #app li')) {
    if (el.closest('#pane-side') || el.closest('#main')) continue;
    if (!label.test(ownText(el))) continue;
    let n = el;
    for (let i = 0; i < 6 && n; i++) {
      n = n.parentElement;
      if (!n) break;
      const m = (n.innerText || '').replace(/\s+/g, ' ').match(fullRe);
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
  if (window.__fkui && window.__fkui.v === 7) return true;
  const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
  const rectOf = (el) => el.getBoundingClientRect();
  const visible = (el) => {
    const r = rectOf(el);
    return r.width > 0 && r.height > 0 && r.bottom > 0 && r.top < innerHeight && r.right > 0 && r.left < innerWidth;
  };
  const paneRightX = () => {
    const ps = document.querySelector('#pane-side');
    if (ps) {
      const pr = rectOf(ps);
      if (pr.width > 80 && pr.right > 120) return pr.right;
    }
    return innerWidth * 0.28;
  };
  const onRight = (el) => {
    if (!el || el.closest('#pane-side') || el.closest('#main')) return false;
    const r = rectOf(el);
    return r.width > 0 && r.height > 0 && (r.left + r.width / 2) >= paneRightX() - 8;
  };
  const center = (el) => { const r = rectOf(el); return { x: r.left + r.width / 2, y: r.top + r.height / 2 }; };
  const CHECKBOX = '[role="checkbox"], input[type="checkbox"], [aria-checked], [aria-label*="checkbox" i]';
  const hasCheckedAttr = (el) => !!(el && (
    (el.getAttribute && (
      el.getAttribute('aria-checked') === 'true' ||
      /^checkbox,\s*selected/i.test(el.getAttribute('aria-label') || '')
    )) || el.checked === true
  ));
  const MEDIA_DOCS_RE = /^media,?\s*(links,?\s*)?(and|&)?\s*docs$/i;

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
    return el ? center(el.closest('[role="tab"], button, [role="button"]') || el) : null;
  }
  function infoScroller() {
    let best = null, area = 0;
    for (const el of document.querySelectorAll('#app div')) {
      if (el.closest('#pane-side') || el.closest('#main')) continue;
      if (!visible(el)) continue;
      const r = rectOf(el);
      if ((r.left + r.width / 2) < paneRightX() - 8) continue;
      if (el.scrollHeight <= el.clientHeight + 8 || el.clientHeight < 120) continue;
      const oy = getComputedStyle(el).overflowY;
      if (oy !== 'auto' && oy !== 'scroll') continue;
      if (r.width * r.height > area) { area = r.width * r.height; best = el; }
    }
    return best;
  }
  function scrollInfoPanel(step) {
    const sc = infoScroller();
    if (!sc) return { ok: false, atBottom: true };
    if (step === 'top') sc.scrollTop = 0;
    else sc.scrollTop = sc.scrollTop + (typeof step === 'number' ? step : 320);
    return { ok: true, atBottom: sc.scrollTop + sc.clientHeight >= sc.scrollHeight - 4 };
  }
  function mediaLinksDocsEl() {
    let el = findText(MEDIA_DOCS_RE, true, false);
    if (el) return el;
    for (const b of document.querySelectorAll('#app button, #app [role="button"]')) {
      if (!onRight(b) && !(!b.closest('#pane-side, #main') && rendered(b))) continue;
      const al = b.getAttribute('aria-label') || '';
      if (/media,?\s*links.*docs/i.test(al)) return b;
    }
    return null;
  }
  function actionableRow(el) {
    let cur = el, best = null;
    for (let i = 0; i < 5 && cur && cur !== document.body; i++) {
      const r = rectOf(cur);
      if (r.height > 105) break;
      if (cur.matches && cur.matches('button, [role="button"], [tabindex="0"]')) {
        best = cur;
        break;
      }
      if (r.height >= 32) best = cur;
      cur = cur.parentElement;
    }
    return best || el;
  }
  function mediaLinksDocs() {
    const el = mediaLinksDocsEl();
    if (!el) return null;
    const btn = actionableRow(el);
    let r = rectOf(btn);
    if (r.top < 120 || r.bottom > innerHeight - 40) {
      const sc = infoScroller();
      if (sc) {
        const sr = rectOf(sc);
        sc.scrollTop += r.top - (sr.top + 140);
      } else {
        btn.scrollIntoView({ block: 'center', behavior: 'instant' });
      }
      r = rectOf(btn);
    }
    if (r.top < 90 || r.bottom > innerHeight - 10) return null;
    return center(btn);
  }
  function clickMediaLinksDocs() {
    const el = mediaLinksDocsEl();
    if (!el) return false;
    const btn = actionableRow(el);
    const sc = infoScroller();
    if (sc) {
      sc.scrollTop += rectOf(btn).top - (rectOf(sc).top + 140);
    } else {
      btn.scrollIntoView({ block: 'center', behavior: 'instant' });
    }
    btn.click();
    return true;
  }
  function hasDrawerCloseBtn() {
    return !![...document.querySelectorAll('#app [aria-label="Close"], #app [data-icon="x"], #app [data-icon*="close" i]')].find(
      (e) => visible(e) && onRight(e) && rectOf(e).top < 130
    );
  }
  // Contact / business info drawer is open
  function infoOpen() {
    return !!(
      findText(/^(contact|business|group)\s+info$/i, true) ||
      mediaLinksDocsEl() ||
      (hasDrawerCloseBtn() && findText(/^(about|phone number|add to contacts|block|safety tools|encryption|starred messages)$/i, true))
    );
  }
  // Media / Docs / Links panel is open
  function galleryOpen() {
    return !!(leafText(/^docs$/i, true) && leafText(/^links$/i, true));
  }
  // Click points in the chat header: dedicated contact button, name/number, profile picture, menu (⋮)
  function headerTargets() {
    const header = document.querySelector('#main header');
    if (!header || !visible(header)) return null;
    const hr = rectOf(header);
    const contactBtn = [...header.querySelectorAll(
      '[aria-label*="contact info" i], [aria-label*="profile details" i], [aria-label*="profile picture" i], [title*="contact info" i]'
    )].find(visible);
    const title = [...header.querySelectorAll(
      'span[dir="auto"], span[title], div[title], [data-testid*="conversation-info-header"]'
    )].find((e) => visible(e) && (e.textContent || '').trim());
    const avatar = [...header.querySelectorAll(
      '[aria-label*="profile" i], img, [data-icon*="default-user"], [data-icon*="avatar"]'
    )].find(visible);
    let menu = [...header.querySelectorAll(
      '[data-icon="menu"], [data-icon*="more"], [aria-label="Menu"], [aria-label*="options" i]'
    )].find(visible);
    if (menu) menu = menu.closest('button, [role="button"]') || menu;
    const cBtn = contactBtn ? (contactBtn.closest('button, [role="button"]') || contactBtn) : null;
    const tEl = title ? (title.closest('button, [role="button"]') || title) : null;
    const aEl = avatar ? (avatar.closest('button, [role="button"]') || avatar) : null;
    return {
      contactBtn: cBtn ? center(cBtn) : null,
      title: tEl ? center(tEl) : null,
      avatar: aEl ? center(aEl) : null,
      menu: menu ? center(menu) : null,
      left: { x: hr.left + Math.min(120, Math.max(60, hr.width * 0.25)), y: hr.top + hr.height / 2 },
    };
  }
  function menuItem(re) {
    for (const el of document.querySelectorAll(
      '[role="menu"] [role="menuitem"], [role="menu"] li, [role="menu"] button, [role="menu"] [role="button"], ' +
      '[role="menuitem"], #app li, #app [role="button"], #app button, #app span, #app div'
    )) {
      if (el.closest('#pane-side') || el.closest('#main [data-id]')) continue;
      const t = ownText(el);
      if (t && t.length < 40 && re.test(t) && visible(el)) {
        return center(el.closest('[role="menuitem"], li, button, [role="button"]') || el);
      }
    }
    return null;
  }
  // What is on the right side of the screen (for the debug file).
  function dumpRight() {
    const texts = new Set(), icons = new Set(), labels = new Set();
    const minX = paneRightX() - 8;
    for (const el of document.querySelectorAll('#app *')) {
      if (!visible(el) || el.closest('#pane-side')) continue;
      const r = rectOf(el);
      if ((r.left + r.width / 2) < minX) continue;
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
    while (n && n !== document.body && n.id !== 'app') {
      if (rectOf(n).height >= innerHeight * 0.55) return n;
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
  const isChecked = (el) => !!(el && (hasCheckedAttr(el) || [...el.querySelectorAll(CHECKBOX)].some(hasCheckedAttr)));

  function footerTopOf(root) {
    let minTop = innerHeight;
    if (!root) return minTop;
    const rr = rectOf(root);
    for (const el of root.querySelectorAll('button, [role="button"], a, span, div')) {
      const t = ownText(el);
      if (!t || t.length > 50 || !/^view\s+(media|docs|links)\s+from\s+all\s+chats$/i.test(t)) continue;
      let cur = el;
      for (let i = 0; i < 4 && cur && cur !== root; i++) {
        const r = rectOf(cur);
        if (r.height > 20 && r.height <= 96 && r.top > innerHeight * 0.45) {
          if (r.width >= rr.width * 0.5 || i === 0) minTop = Math.min(minTop, r.top);
        }
        cur = cur.parentElement;
      }
    }
    return minTop;
  }

  function checkboxIn(left, top, w, h, minY, maxY) {
    const root = galleryRoot();
    const loY = typeof minY === 'number' ? minY : 0;
    const hiY = typeof maxY === 'number' ? maxY : innerHeight;
    for (const el of document.querySelectorAll(CHECKBOX)) {
      if (!visible(el) || el.closest('#pane-side') || el.closest('#main')) continue;
      const c = center(el);
      if (c.y < loY || c.y > hiY) continue;
      if (c.x >= left - 6 && c.x <= left + w + 6 && c.y >= top - 6 && c.y <= top + h + 6) {
        const hit = document.elementFromPoint(c.x, c.y);
        if (hit && root && !root.contains(hit)) continue;
        return { x: c.x, y: c.y, checked: hasCheckedAttr(el) };
      }
    }
    return null;
  }

  function tabBounds(root, sc) {
    const drawerRect = rectOf(root);
    const area = rectOf(sc || root);
    const tabEl = leafText(/^docs$/i, true) || leafText(/^media$/i, true);
    const tabRow = tabEl ? (tabEl.closest('[role="tablist"]') || tabEl) : null;
    const minTop = Math.max(area.top, tabRow ? rectOf(tabRow).bottom + 4 : area.top);
    const footerTop = footerTopOf(root);
    const maxBottom = Math.min(area.bottom - 2, footerTop - 4);
    return { drawerRect, area, minTop, maxBottom };
  }

  // Visible media tiles ('media') or document rows ('docs').
  function items(kind) {
    const root = galleryRoot();
    if (!root) return null;
    const sc = scroller(root);
    const { drawerRect, area, minTop, maxBottom } = tabBounds(root, sc);
    const scrollTop = sc ? sc.scrollTop : 0;
    const maxTile = Math.min(260, Math.max(150, area.width * 0.48));
    const cands = [];
    for (const el of (sc || root).querySelectorAll('div, button, a, li')) {
      const r = rectOf(el);
      if (r.width < 40 || r.height < 30) continue;
      const visTop = Math.max(r.top, minTop);
      const visBot = Math.min(r.bottom, maxBottom);
      const visH = visBot - visTop;
      if (visH < 24) continue;
      if (kind === 'media') {
        const big = Math.max(r.width, r.height);
        if (big > maxTile || Math.abs(r.width - r.height) > 0.25 * big) continue;
        if (r.top < minTop - 24 || r.bottom > maxBottom + 24) continue;
        if (!el.querySelector('img, video, canvas, [style*="background-image"], [role="checkbox"], [data-icon*="video"], [data-icon*="play"]') &&
            !/url\(/.test(el.style.backgroundImage || '')) continue;
      } else {
        if (r.width < area.width * 0.55 || r.height < 36 || r.height > 240) continue;
        if (!(el.innerText || '').trim()) continue;
        if (!el.querySelector('[data-icon], img, ' + CHECKBOX)) continue;
      }
      cands.push(el);
    }
    const outer = cands.filter((el) => !cands.some((o) => o !== el && o.contains(el)));
    return outer.map((el) => {
      const r = rectOf(el);
      const visTop = Math.max(r.top, minTop + 4);
      const visBot = Math.min(r.bottom, maxBottom - 4);
      const visH = Math.max(0, visBot - visTop);
      const visY = visBot > visTop ? (visTop + visBot) / 2 : (r.top + r.height / 2);
      const absY = Math.round(r.top - area.top + scrollTop);
      const col = kind === 'media'
        ? Math.max(0, Math.round((r.left - area.left) / Math.max(r.width, 40)))
        : 0;
      const topBucket = Math.round(absY / 12);
      const cb = kind === 'docs'
        ? checkboxIn(drawerRect.left - 8, visTop - 8, drawerRect.width + 16, Math.max(r.height, visH) + 16, minTop + 4, maxBottom - 4)
        : checkboxIn(r.left, r.top, r.width, r.height, minTop + 2, maxBottom - 2);
      const cx = r.left + r.width / 2;
      let clickable = false;
      if (kind === 'media') {
        clickable = visH >= Math.min(r.height * 0.60, 50) && visY >= minTop + 6 && visY <= maxBottom - 6;
      } else {
        const refY = cb ? cb.y : (r.top + r.height / 2);
        const refX = cb ? cb.x : (drawerRect.left + 24);
        const hit = document.elementFromPoint(refX, refY);
        clickable = refY >= minTop + 8 && refY <= maxBottom - 8 && (!hit || root.contains(hit));
      }
      return {
        key: kind === 'media' ? topBucket + ':' + Math.round((r.left - area.left) / 12) : 'r' + topBucket,
        col, absY, clickable, minTop, maxBottom,
        x: cx, y: r.top + r.height / 2, visY,
        left: r.left, top: r.top, w: r.width, h: r.height,
        areaLeft: drawerRect.left, areaWidth: drawerRect.width,
        cb,
        checked: isChecked(el) || !!(cb && cb.checked),
      };
    }).sort((a, b) => a.absY - b.absY || a.left - b.left);
  }

  function scrollItemCenter(absY, kind) {
    const root = galleryRoot();
    const sc = root && scroller(root);
    if (!sc) return false;
    const { area } = tabBounds(root, sc);
    const list = items(kind) || [];
    const target = list.find((it) => Math.abs(it.absY - absY) <= 24);
    if (target) {
      const targetMid = target.top + target.h / 2;
      const viewMid = area.top + sc.clientHeight * 0.45;
      sc.scrollTop = Math.max(0, sc.scrollTop + (targetMid - viewMid));
      return true;
    }
    return false;
  }

  function scroll(mode, val) {
    const root = galleryRoot();
    const sc = root && scroller(root);
    if (!sc) return { atBottom: true, scrollable: false, scrollHeight: 0, scrollTop: 0 };
    if (mode === 'top') sc.scrollTop = 0;
    else if (mode === 'set' && typeof val === 'number') sc.scrollTop = Math.max(0, val);
    else if (mode === 'down') sc.scrollTop = sc.scrollTop + Math.max(90, Math.floor(sc.clientHeight * 0.35));
    return {
      atBottom: sc.scrollTop + sc.clientHeight >= sc.scrollHeight - 4,
      scrollable: true,
      scrollHeight: sc.scrollHeight,
      scrollTop: sc.scrollTop,
    };
  }

  function galleryLoading() {
    const root = galleryRoot();
    if (!root) return false;
    if ([...root.querySelectorAll('[role="progressbar"]')].some(visible)) return true;
    return [...root.querySelectorAll('span, div')].some((el) => {
      if (!visible(el)) return false;
      const t = ownText(el);
      return t && t.length < 60 && /loading|syncing|fetching/i.test(t);
    });
  }

  function mediaErrorToast() {
    for (const el of document.querySelectorAll('#app span, #app div, [role="alert"], [role="status"]')) {
      if (!visible(el)) continue;
      const t = (el.innerText || '').replace(/\s+/g, ' ').trim();
      if (!t || t.length > 180) continue;
      if (/couldn.?t be downloaded|no longer on your phone|unable to download/i.test(t)) {
        const m = t.match(/(\d+)\s+files?\s+couldn/i);
        return { text: t, missing: m ? parseInt(m[1], 10) : 1 };
      }
    }
    return null;
  }

  function selectionToolbar() {
    const sel = leafText(/^\d+\s+selected$/i, true);
    const cancel = [...document.querySelectorAll('#app [aria-label="Cancel selection"], #app [title="Cancel selection"]')]
      .find((e) => visible(e) && onRight(e) && rectOf(e).top < 140);
    const anchor = cancel || (sel && rectOf(sel).top < 140 ? sel : null);
    if (!anchor) return null;
    let n = anchor;
    for (let i = 0; i < 5 && n && n !== document.body; i++) {
      const r = rectOf(n);
      if (r.height >= 30 && r.height <= 110 && r.width >= 180 && r.top < 130) {
        if (cancel || n.querySelector('[aria-label="Star"], [aria-label="Delete"], [aria-label="Forward messages"], [aria-label*="Download" i]')) {
          return n;
        }
      }
      n = n.parentElement;
    }
    return null;
  }

  // Download icon in the selection toolbar at the top of the media panel
  // (never inline media/doc icons lower in the list).
  function downloadBtnEl() {
    const bar = selectionToolbar();
    if (bar) {
      let el = [...bar.querySelectorAll('[aria-label*="download" i], [title*="download" i]')].find(visible);
      if (!el) el = [...bar.querySelectorAll('[data-icon*="download" i]')].find(visible);
      if (el) return el.closest('button, [role="button"]') || el;
      const br = rectOf(bar);
      const btns = [...bar.querySelectorAll('button, [role="button"]')]
        .filter((b) => visible(b) && rectOf(b).left > br.left + br.width * 0.45);
      if (btns.length) return btns[btns.length - 1];
    }
    const tabEl = leafText(/^(media|docs|links)$/i, true);
    const maxTop = tabEl ? Math.min(110, rectOf(tabEl).top - 2) : 96;
    const near = (e) => visible(e) && onRight(e) && rectOf(e).top < maxTop;
    let el = [...document.querySelectorAll('[aria-label], [title]')].find((e) => near(e) &&
      /download/i.test(e.getAttribute('aria-label') || e.getAttribute('title') || ''));
    if (!el) el = [...document.querySelectorAll('[data-icon*="download" i]')].find(near);
    return el ? (el.closest('button, [role="button"]') || el) : null;
  }
  function downloadButton() {
    const el = downloadBtnEl();
    return el ? center(el) : null;
  }
  function clickDownloadButton() {
    const el = downloadBtnEl();
    if (!el) return false;
    el.click();
    return true;
  }

  async function scrollChatTop(maxMs) {
    const end = Date.now() + (maxMs || 25000);
    const findChatScroller = () => {
      const main = document.querySelector('#main');
      if (!main) return null;
      let sc = null, best = 0;
      for (const el of main.querySelectorAll('div')) {
        if (el.scrollHeight <= el.clientHeight + 20 || el.clientHeight < 150) continue;
        const oy = getComputedStyle(el).overflowY;
        if (oy !== 'auto' && oy !== 'scroll') continue;
        if (el.clientHeight > best) { best = el.clientHeight; sc = el; }
      }
      return sc;
    };
    let sc = findChatScroller();
    for (let i = 0; !sc && i < 6 && Date.now() < end; i++) {
      await sleep(300);
      sc = findChatScroller();
    }
    if (!sc) return { ok: true, scrolled: false };

    let last = -1, lastMsgs = -1, stable = 0;
    while (Date.now() < end && stable < 4) {
      sc = findChatScroller() || sc;
      sc.scrollTop = 0;
      const main = document.querySelector('#main');
      if (main) {
        for (const el of main.querySelectorAll('button, [role="button"], span[role="button"]')) {
          if (!visible(el)) continue;
          const t = (el.textContent || '').trim();
          if (/older messages|earlier messages|get older/i.test(t) && t.length < 90 && !el.closest('a[href]')) {
            el.click();
            break;
          }
        }
      }
      await sleep(450);
      const curMain = document.querySelector('#main');
      const syncing = !!(curMain && (
        [...curMain.querySelectorAll('[role="progressbar"]')].some(visible) ||
        [...curMain.querySelectorAll('span, div, button')].some((el) => {
          if (!visible(el) || el.closest('[data-id]')) return false;
          const t = ownText(el);
          return t && t.length < 90 && /syncing|downloading messages|loading.*messages|getting older/i.test(t);
        })
      ));
      const msgCount = curMain ? curMain.querySelectorAll('[data-id]').length : 0;
      if (!syncing && sc.scrollHeight === last && msgCount === lastMsgs && sc.scrollTop <= 2) stable++;
      else { stable = 0; last = sc.scrollHeight; lastMsgs = msgCount; }
    }
    return { ok: true, scrolled: true, reachedTop: stable >= 4 };
  }

  // Opens the Archived drawer in the left sidebar (top or bottom of chat list)
  // and scrolls it all the way down so WhatsApp Web loads every older archived
  // chat from IndexedDB into ChatStore before listArchived() runs.
  async function hydrateArchivedList(maxMs) {
    const onLeft = (el) => {
      if (el.closest('#main')) return false;
      const r = rectOf(el);
      return r.width > 0 && r.height > 0 && r.left < innerWidth * 0.42 && r.right <= innerWidth * 0.6;
    };

    const findLeftText = (re) => {
      for (const el of document.querySelectorAll('#app span, #app div, #app button, #app h1, #app h2, #app [role="button"]')) {
        const t = ownText(el);
        if (t && t.length <= 40 && re.test(t) && visible(el) && onLeft(el)) return el;
      }
      return null;
    };

    const findBackBtn = () => {
      for (const el of document.querySelectorAll('#app [data-icon="back"], #app [data-icon="arrow-back"], #app [data-icon*="back-refreshed"], #app [aria-label="Back"]')) {
        if (visible(el) && onLeft(el)) return el.closest('button, [role="button"]') || el;
      }
      return null;
    };

    const leftScroller = () => {
      let best = null, bestScore = 0;
      for (const el of document.querySelectorAll('#app div')) {
        if (el.closest('#main')) continue;
        if (el.scrollHeight <= el.clientHeight + 4 || el.clientHeight < 120) continue;
        const oy = getComputedStyle(el).overflowY;
        if (oy !== 'auto' && oy !== 'scroll') continue;
        const r = rectOf(el);
        if (!visible(el) || r.left >= innerWidth * 0.42 || r.right > innerWidth * 0.6) continue;
        const score = r.height * r.width;
        if (score > bestScore) { bestScore = score; best = el; }
      }
      return best;
    };

    const findArchivedTrigger = () => {
      const lbl = findLeftText(/^archived$/i);
      if (lbl) return lbl.closest('button, [role="button"], [role="listitem"]') || lbl;
      for (const el of document.querySelectorAll('#app [data-icon*="archive" i], #app [aria-label*="Archived" i]')) {
        if (visible(el) && onLeft(el)) return el.closest('button, [role="button"], [role="listitem"]') || el;
      }
      return null;
    };

    let openedByUs = false;
    // Check if we are not already inside the Archived drawer
    if (!findBackBtn()) {
      const mainSc = leftScroller();
      if (mainSc) { mainSc.scrollTop = 0; await sleep(250); }
      let trigger = findArchivedTrigger();
      // If "Keep chats archived" is off, Archived sits at the bottom of the main chat list
      if (!trigger && mainSc) {
        mainSc.scrollTop = mainSc.scrollHeight;
        await sleep(350);
        trigger = findArchivedTrigger();
      }
      if (!trigger) return { ok: false, reason: 'Archived button not found in sidebar' };
      trigger.click();
      openedByUs = true;
      for (let i = 0; i < 15; i++) {
        await sleep(200);
        if (findBackBtn()) break;
      }
    }

    await sleep(450);
    const end = Date.now() + (maxMs || 25000);
    let lastH = -1, lastCount = -1, stable = 0, steps = 0;
    while (Date.now() < end && stable < 3) {
      let count = -1;
      try {
        if (window.__fkwa && window.__fkwa.archivedCount) {
          count = await window.__fkwa.archivedCount();
        }
      } catch (_) {}

      const sc = leftScroller();
      if (!sc) {
        if (count === lastCount && count >= 0) stable++;
        else { stable = 0; lastCount = count; }
        await sleep(400);
        continue;
      }

      const atBottom = sc.scrollTop + sc.clientHeight >= sc.scrollHeight - 4;
      if (!atBottom) {
        sc.scrollTop = Math.min(sc.scrollHeight, sc.scrollTop + Math.max(280, Math.floor(sc.clientHeight * 0.8)));
        steps++;
        stable = 0;
      } else {
        sc.scrollTop = sc.scrollHeight;
        if (sc.scrollHeight === lastH && count === lastCount) stable++;
        else { stable = 0; lastH = sc.scrollHeight; lastCount = count; }
      }
      await sleep(400);
    }

    if (openedByUs) {
      const back = findBackBtn();
      if (back) { back.click(); await sleep(300); }
    }
    return { ok: true, steps, count: lastCount };
  }

  window.__fkui = {v:7, selectedCount, tab, mediaLinksDocs, clickMediaLinksDocs, scrollInfoPanel,
                   infoOpen, galleryOpen, headerTargets, menuItem, dumpRight, galleryOnTop, items,
                   checkboxIn, scroll, scrollItemCenter, galleryLoading, mediaErrorToast,
                   downloadButton, clickDownloadButton, scrollChatTop, hydrateArchivedList };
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


# ── Customised Premium 4x6 & folder naming helpers ──────────────────

def _is_premium_4x6(product: str) -> bool:
    return bool(_PREMIUM_4X6_RE.search(product or ""))


def _premium_4x6_folder_name(orig_name: str) -> str:
    """Rename e.g. 'shahul-1234' -> 'FLIPKART_shahul-1234-4x6' without double prefix/suffix."""
    name = orig_name
    if not name.upper().startswith("FLIPKART_"):
        name = f"FLIPKART_{name}"
    if not name.lower().endswith("-4x6"):
        name = f"{name}-4x6"
    return name


def _move_to_4x6_folder(folder: Path, base: Path) -> Path:
    """Rename an order folder to FLIPKART_<name>-4x6 and move it into the sibling
    ship-4-6-image folder located alongside `base`."""
    dest_root = base.parent / PREMIUM_4X6_FOLDER_NAME
    dest_root.mkdir(parents=True, exist_ok=True)
    new_name = _premium_4x6_folder_name(folder.name)
    dest_folder = dest_root / new_name

    if folder.resolve() == dest_folder.resolve():
        return dest_folder

    if folder.name != new_name:
        renamed_src = folder.parent / new_name
        if renamed_src.exists() and renamed_src.resolve() != folder.resolve():
            shutil.rmtree(renamed_src)
        folder.rename(renamed_src)
        folder = renamed_src

    if folder.parent.resolve() != dest_root.resolve():
        if dest_folder.exists():
            shutil.rmtree(dest_folder)
        shutil.move(str(folder), str(dest_folder))
    return dest_folder


def _clean_mobile_for_folder(phone: str) -> str:
    """Normalize WhatsApp phone to digits (10-digit Indian mobile if +91...) for folder naming."""
    digits = re.sub(r"\D", "", phone or "")
    if len(digits) == 12 and digits.startswith("91"):
        digits = digits[2:]
    elif len(digits) == 11 and digits.startswith("0"):
        digits = digits[1:]
    return digits if len(digits) >= 8 else ""


def _append_mobile_to_folder(folder: Path, phone: str) -> Path:
    """Rename e.g. 'shahul-1234' -> 'shahul-1234-9566198122' without double-appending."""
    mobile = _clean_mobile_for_folder(phone)
    if not mobile or not folder.is_dir():
        return folder
    if folder.name.endswith(f"-{mobile}") or f"-{mobile}-" in folder.name:
        return folder
    new_path = folder.parent / f"{folder.name}-{mobile}"
    if new_path.exists():
        return folder
    folder.rename(new_path)
    return new_path


# ── Amazon folder parsing & mode helpers ────────────────────────────

# Matches e.g.:
#   Aarthi Yerrawar-9543-71816099459-4 X 3 - 18 PHOTOS
#   Alix-8312-9540063009-4 X 3 - 54 PHOTOS
#   Dr.Dhanasree Cv-4346-9539015015-4x6
_AMAZON_FOLDER_RE = re.compile(r"^(.*?)-(\d{4})-(\+?\d{8,15})(?:-(.*))?$")
_AMAZON_PHONE_FALLBACK_RE = re.compile(r"(?:^|[-_\s])(\+?\d{10,15})(?:$|[-_\s])")
_AMAZON_SKIP_DIRS = {"label", "whatsapp_debug"}


def _parse_amazon_folder(folder: Path) -> dict:
    """Extract buyer, 4-digit order ID, mobile number, and variant/product from an
    Amazon order folder name."""
    name = folder.name
    m = _AMAZON_FOLDER_RE.match(name)
    if m:
        buyer = (m.group(1) or "").strip()
        order_id = (m.group(2) or "").strip()
        phone = re.sub(r"\D", "", m.group(3) or "")
        product = (m.group(4) or "").strip()
        return {
            "folder": folder,
            "folder_name": name,
            "buyer": buyer,
            "order_id": order_id,
            "phone": phone,
            "product": product,
        }
    fb = _AMAZON_PHONE_FALLBACK_RE.search(name)
    phone = re.sub(r"\D", "", fb.group(1)) if fb else ""
    return {
        "folder": folder,
        "folder_name": name,
        "buyer": name,
        "order_id": "",
        "phone": phone,
        "product": "",
    }


def _scan_amazon_folders(base: Path) -> list[dict]:
    """List order subfolders inside an Amazon ship-image folder."""
    items: list[dict] = []
    for p in sorted(base.iterdir(), key=lambda x: x.name.lower()):
        if not p.is_dir():
            continue
        if p.name.startswith(".") or p.name.lower() in _AMAZON_SKIP_DIRS:
            continue
        items.append(_parse_amazon_folder(p))
    return items


def _processed_amazon_folders(base: Path) -> set[str]:
    """Order folder names already handled in this folder's WhatsAppMediaReport*.csv."""
    done: set[str] = set()
    for path in sorted(base.glob("WhatsAppMediaReport*.csv")):
        try:
            with open(path, newline="", encoding="utf-8-sig") as f:
                for r in csv.DictReader(f):
                    status = (r.get("Result") or "").strip().lower()
                    if status not in PROCESSED_STATUSES or "dry run" in (r.get("WhatsApp Action") or ""):
                        continue
                    fname = (r.get("Order Folder") or "").strip()
                    if fname:
                        done.add(fname.lower())
        except (OSError, csv.Error) as exc:
            log.warning("Cannot read %s: %s", path.name, exc)
    return done


# ── Order id extraction & matching (Flipkart) ───────────────────────

# "OD" (OCR may read O as 0/Q/C/G/U, D as 0/O/B/P/R) + a run of digits / digit look-alikes.
_OD_RE = re.compile(r"[O0QCGU]\s*[D0OBP]\s*[:#.\-]?\s*([0-9OQDILSBZG!|]{14,26})", re.I)
# Fallback when OCR drops "OD" but keeps "Order #439417318451424100" / "Order ID: ..."
_ORDER_HASH_RE = re.compile(r"(?:order\s*(?:id|no|num|number|#)?|#|id)\s*[:#.\-]?\s*([0-9OQDILSBZG!|]{11,24})", re.I)
# Bare 17-22 digit-like run in OCR text (matched ONLY against known orders in Flipkart_Orders_Report.txt)
_OCR_BARE_RUN_RE = re.compile(r"(?<![0-9A-Z])([0-9OQDILSBZG!|]{17,22})(?![0-9A-Z])", re.I)
# Cropped partial 11-16 digit run (matched STRICTLY as a unique substring of known Flipkart_Orders_Report.txt IDs)
_CROPPED_DIGIT_RUN_RE = re.compile(r"(?<!\d)(\d{11,17})(?!\d)")
_TEXT_OD_RE = re.compile(r"(?<![A-Z0-9])(?:OD|0D)\s*[:#.\-]?\s*([0-9O]{14,24})", re.I)
_BARE18_RE = re.compile(r"(?<!\d)(\d{18})(?!\d)")
_DIGIT_GAP_RE = re.compile(r"(?<=\d)[ \-\t\n.,]+(?=[0-9OQDILSBZG!|])|(?<=[0-9OQDILSBZG!|])[ \-\t\n.,]+(?=\d)", re.I)
_CONFUSABLES = str.maketrans({
    "O": "0", "Q": "0", "D": "0", "I": "1", "L": "1",
    "|": "1", "!": "1", "S": "5", "B": "8", "Z": "2", "G": "6",
})


def _edit_distance(a: str, b: str, cap: int = 4) -> int:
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


def _normalize_ocr_digit_text(text: str) -> str:
    return _DIGIT_GAP_RE.sub("", text or "")


def _od_digit_runs(text: str) -> list[str]:
    """Digit strings that follow an 'OD' marker (OCR look-alikes normalised)."""
    text = _normalize_ocr_digit_text(text)
    out = []
    for m in _OD_RE.finditer(text):
        raw = m.group(1)
        if sum(ch.isdigit() for ch in raw) >= 11:
            out.append(raw.upper().translate(_CONFUSABLES))
    return out


def _order_hash_digit_runs(text: str) -> list[str]:
    """Digit strings following 'Order #' / '#' when OCR dropped the 'OD' prefix."""
    text = _normalize_ocr_digit_text(text)
    out = []
    for m in _ORDER_HASH_RE.finditer(text):
        raw = m.group(1)
        if sum(ch.isdigit() for ch in raw) < 9:
            continue
        run = raw.upper().translate(_CONFUSABLES)
        if run.isdigit() and len(run) >= 11:
            out.append(run)
    return out


def _ocr_bare_digit_runs(text: str) -> list[str]:
    """Bare 17-22 digit runs from OCR lines (used strictly for known-order matching)."""
    text = _normalize_ocr_digit_text(text)
    out = []
    for m in _OCR_BARE_RUN_RE.finditer(text):
        raw = m.group(1)
        # Require mostly real digits so words are never confused for order IDs
        if sum(ch.isdigit() for ch in raw) >= 12:
            out.append(raw.upper().translate(_CONFUSABLES))
    return out


def _text_od_digit_runs(text: str) -> list[str]:
    """Digit strings starting with 'OD' (or typo '0D') in typed chat text."""
    text = _normalize_ocr_digit_text(text)
    return [m.group(1).upper().replace("O", "0") for m in _TEXT_OD_RE.finditer(text)]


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
    """Flipkart_Orders_Report.txt+ order folders of one ship image folder."""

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
        Checks full string, leading/trailing 18 digits, and sliding 18-digit
        windows (handles stray '#' before or copy-icon artifacts after the ID).
        Fuzzy matching accepts up to 2 OCR errors only when the best match is
        at least 3 edits closer than the next candidate.
        """
        variants: list[str] = [digits]
        if len(digits) > 18:
            for cand in (digits[:18], digits[-18:]):
                if cand not in variants:
                    variants.append(cand)
            if len(digits) <= 22:
                for start in range(1, len(digits) - 18):
                    sub = digits[start:start + 18]
                    if sub not in variants:
                        variants.append(sub)

        for v in variants:
            if v in self.by_digits:
                return "exact", v

        if fuzzy and self.by_digits:
            best: tuple[int, int, str] | None = None  # (dist, runner_up_dist, ref)
            for v in variants:
                if not 17 <= len(v) <= 19:
                    continue
                dists = sorted((_edit_distance(v, r, cap=7), r) for r in self.by_digits)
                if not dists:
                    continue
                d0, ref = dists[0]
                d1 = dists[1][0] if len(dists) > 1 else 99
                if d0 <= 3 and d1 >= d0 + 4:
                    if best is None or d0 < best[0]:
                        best = (d0, d1, ref)
            if best is not None:
                return "fuzzy", best[2]

            # Cropped/partial ID fallback: 11-17 digit run matching a single unique order in report
            for v in variants:
                if 11 <= len(v) <= 17 and v.isdigit():
                    subs = [ref for ref in self.by_digits if v in ref]
                    if len(subs) == 1:
                        return "fuzzy", subs[0]

        for v in variants:
            if len(v) == 18:
                return "unknown", v
        return None

    def folder_for(self, digits: str) -> Path | None:
        entry = self.by_digits[digits]
        folder = self.base / entry["folder_key"]
        if folder.is_dir():
            return folder
        # Match folders already renamed with a mobile number: e.g. shahul-1234-9566198122
        prefixed = [
            f for f in self.folders
            if f.is_dir() and f.name.startswith(entry["folder_key"] + "-")
        ]
        if len(prefixed) == 1:
            return prefixed[0]
        same_digits = [
            f for f in self.folders
            if f.is_dir() and (
                f.name.endswith("-" + entry["digits"])
                or f"-{entry['digits']}-" in f.name
            )
        ]
        if len(same_digits) == 1:
            return same_digits[0]
        # Re-run support: check if a Customised Premium 4x6 order was already moved to ship-4-6-image
        if _is_premium_4x6(entry.get("product", "")):
            dest_root = self.base.parent / PREMIUM_4X6_FOLDER_NAME
            moved = dest_root / _premium_4x6_folder_name(entry["folder_key"])
            if moved.is_dir():
                return moved
            if dest_root.is_dir():
                prefix_4x6 = f"FLIPKART_{entry['folder_key']}-"
                matches_4x6 = [
                    p for p in dest_root.iterdir()
                    if p.is_dir() and p.name.startswith(prefix_4x6)
                ]
                if len(matches_4x6) == 1:
                    return matches_4x6[0]
        return None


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
        joined = " ".join(lines)

        def try_runs(runs: list[str], known_only: bool = False):
            for run in runs:
                res = self.index.match(run, fuzzy=True)
                if not res:
                    continue
                if known_only and res[0] == "unknown":
                    continue
                d = self._add(res, source)
                if d:
                    hits.append(d)

        # 1. Standard OD... patterns on individual lines, then joined lines
        for line in lines:
            try_runs(_od_digit_runs(line))
        if not hits:
            try_runs(_od_digit_runs(joined))

        # 2. "Order #4394..." patterns when OCR dropped "OD"
        if not hits:
            for line in lines:
                try_runs(_order_hash_digit_runs(line))
        if not hits:
            try_runs(_order_hash_digit_runs(joined))

        # 3. Bare 17-22 digit runs matched strictly against known Flipkart_Orders_Report.txt orders
        if not hits:
            for line in lines:
                try_runs(_ocr_bare_digit_runs(line), known_only=True)
        if not hits:
            try_runs(_ocr_bare_digit_runs(joined), known_only=True)

        # 4. Joined adjacent line pairs & cropped 11-17 digit runs when order context is visible
        if not hits:
            for idx in range(len(lines) - 1):
                pair = lines[idx] + " " + lines[idx + 1]
                try_runs(_od_digit_runs(pair))
                if not hits:
                    try_runs(_order_hash_digit_runs(pair))
        if not hits:
            has_fk_context = bool(re.search(
                r"(?:flipkart|order\s*(?:id|no|details)|delivery|shipped|confirmed|item)",
                joined,
                re.I,
            ))
            if has_fk_context:
                norm_joined = _normalize_ocr_digit_text(joined)
                try_runs(
                    [m.group(1) for m in _CROPPED_DIGIT_RUN_RE.finditer(norm_joined)],
                    known_only=True,
                )

        return hits

    def ids(self) -> list[str]:
        return sorted(self.found)

    def sources(self, digits: str) -> str:
        return ", ".join(sorted(self.found[digits]["sources"]))[:300]


# ── OCR (thread pool; onnxruntime releases the GIL) ───────────────────

_ocr_local = threading.local()
_ocr_init_lock = threading.Lock()
_ocr_pool: ThreadPoolExecutor | None = None


def _ocr_engine(rescue: bool = False):
    attr = "rescue_engine" if rescue else "engine"
    eng = getattr(_ocr_local, attr, None)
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
        det_resize = eng.text_detector.preprocess_op[0]
        if rescue:
            # High-sensitivity settings for faint light-gray or compressed text
            det_resize.limit_type, det_resize.limit_side_len = "max", 1600
            post = getattr(eng.text_detector, "postprocess_op", None)
            if post is not None:
                if hasattr(post, "box_thresh"):
                    post.box_thresh = 0.25
                if hasattr(post, "thresh"):
                    post.thresh = 0.20
                if hasattr(post, "unclip_ratio"):
                    post.unclip_ratio = 1.8
            if hasattr(eng, "text_score"):
                eng.text_score = 0.30
        else:
            # 1280px cap paired with 1200px tiles keeps full 900px screenshot width intact
            det_resize.limit_type, det_resize.limit_side_len = "max", 1280
    setattr(_ocr_local, attr, eng)
    _ocr_local.np = np
    return eng, np


def _run_ocr_tiles(img, eng, np, tile_height: int) -> tuple[list[str], str]:
    w, h = img.size
    if h <= tile_height * 1.2:
        tiles = [(0, img)]
    else:
        step = max(200, tile_height - 180)
        tiles = [(y, img.crop((0, y, w, min(h, y + tile_height)))) for y in range(0, h, step)]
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


def _has_order_candidate(lines: list[str]) -> bool:
    joined = " ".join(lines)
    return bool(
        _od_digit_runs(joined)
        or _order_hash_digit_runs(joined)
        or _ocr_bare_digit_runs(joined)
    )


def _ocr_pil(img, rescue: bool = False) -> tuple[list[str], str]:
    from PIL import Image, ImageEnhance, ImageFilter, ImageOps

    eng, np = _ocr_engine(rescue=rescue)
    img = ImageOps.exif_transpose(img).convert("RGB")
    w, h = img.size

    if not rescue:
        if w > OCR_MAX_WIDTH:
            img = img.resize((OCR_MAX_WIDTH, max(1, round(h * OCR_MAX_WIDTH / w))),
                             Image.BILINEAR)
        return _run_ocr_tiles(img, eng, np, OCR_TILE_HEIGHT)

    # Rescue pass: upscale small screenshots to 1200px wide, cap very large ones at 1600px
    if w < 1200:
        scale = 1200 / max(w, 1)
        img = img.resize((1200, max(1, round(h * scale))), Image.LANCZOS)
    elif w > 1600:
        img = img.resize((1600, max(1, round(h * 1600 / w))), Image.LANCZOS)

    gray = ImageOps.grayscale(img)
    enhanced = ImageOps.autocontrast(gray, cutoff=2)
    enhanced = ImageEnhance.Contrast(enhanced).enhance(1.8)
    enhanced = enhanced.filter(ImageFilter.UnsharpMask(radius=1.5, percent=180, threshold=2))

    # Try contrast-boosted grayscale first (best for Flipkart light-gray text),
    # then full-res RGB, then inverted grayscale (for Dark Mode screenshots),
    # and finally rotated orientations in case customer photographed another screen sideways.
    inv_enhanced = (
        ImageOps.autocontrast(ImageOps.invert(gray), cutoff=2)
        .filter(ImageFilter.UnsharpMask(radius=1.5, percent=180, threshold=2))
        .convert("RGB")
    )
    enh_rgb = enhanced.convert("RGB")
    variants = [
        enh_rgb,
        img,
        inv_enhanced,
        enh_rgb.rotate(-90, expand=True),
        enh_rgb.rotate(90, expand=True),
        enh_rgb.rotate(180, expand=True),
    ]

    all_lines: list[str] = []
    seen_lines: set[str] = set()
    best_shipped = ""
    for var_img in variants:
        v_lines, v_ship = _run_ocr_tiles(var_img, eng, np, OCR_TILE_HEIGHT)
        if v_ship and not best_shipped:
            best_shipped = v_ship
        for ln in v_lines:
            if ln not in seen_lines:
                seen_lines.add(ln)
                all_lines.append(ln)
        if _has_order_candidate(v_lines):
            break
    return all_lines, best_shipped


def _ocr_file(path: str, mime: str, rescue: bool = False) -> tuple[list[str], str]:
    """Text lines and Shipped date of an image or of the first pages of a PDF."""
    if mime == "application/pdf" or path.lower().endswith(".pdf"):
        import fitz
        from PIL import Image

        lines: list[str] = []
        shipped = ""
        scale = 3 if rescue else 2
        with fitz.open(path) as doc:
            for page in list(doc)[:3]:
                text = page.get_text("text") or ""
                if not rescue and _od_digit_runs(text):
                    page_lines = text.splitlines()
                    lines.extend(page_lines)
                    if not shipped:
                        shipped = _extract_shipped_from_lines(page_lines)
                    continue
                pix = page.get_pixmap(matrix=fitz.Matrix(scale, scale))
                p_lines, p_ship = _ocr_pil(Image.open(io.BytesIO(pix.tobytes("png"))), rescue=rescue)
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
        if not rescue and img.format == "JPEG" and img.width > OCR_MAX_WIDTH:
            # Pass 1 fast decode; Rescue pass decodes full resolution without JPEG draft blur
            img.draft("RGB", (OCR_MAX_WIDTH, max(1, img.height * OCR_MAX_WIDTH // img.width)))
        if getattr(img, "is_animated", False):
            img.seek(0)
        return _ocr_pil(img, rescue=rescue)


_AI_ORDER_KEYWORDS_RE = re.compile(
    r"(?:flipkart|order\s*(?:id|no|details)?|delivery|shipped|confirmed|tracking|seller|invoice|supercoin|total|paid|upi|cash|qty|items?)",
    re.I,
)


def _score_ai_candidate(f: dict, lines: list[str], idx_in_chat: int, total_files: int) -> tuple[int, int]:
    """Score downloaded chat files by likelihood of being a Flipkart order screenshot."""
    score = 0
    if not f.get("own"):
        score += 25
    joined = " ".join(lines or [])
    kw_hits = len(set(m.group(0).lower() for m in _AI_ORDER_KEYWORDS_RE.finditer(joined)))
    score += min(160, kw_hits * 45)
    if re.search(r"\d{6,}", _normalize_ocr_digit_text(joined)):
        score += 55
    if len(lines or []) >= 6:
        score += 25
    elif len(lines or []) >= 2:
        score += 10

    path = Path(f["path"])
    mime = (f.get("mime") or "").lower()
    if mime == "application/pdf" or path.suffix.lower() == ".pdf":
        score += 80
    else:
        if path.suffix.lower() == ".png":
            score += 25
        try:
            fsize = path.stat().st_size
            if fsize <= 380 * 1024:
                score += 20
        except OSError:
            pass
        try:
            from PIL import Image
            with Image.open(path) as im:
                w, h = im.size
                if w > 0 and h > 0:
                    ratio = h / w
                    if ratio >= 1.55 or (w / h) >= 1.70:
                        score += 35
        except Exception:
            pass

    # Customers almost always send the order screenshot at the very start or end of the chat
    if idx_in_chat < 2 or idx_in_chat >= max(0, total_files - 2):
        score += 15
    return (score, -idx_in_chat)


def _encode_file_for_gemini(path: Path, mime: str, max_side: int = 1280) -> bytes | None:
    """Render first PDF page or resize image cleanly to JPEG bytes for Gemini Vision."""
    try:
        from PIL import Image, ImageOps

        if mime == "application/pdf" or path.suffix.lower() == ".pdf":
            import fitz
            with fitz.open(str(path)) as doc:
                if len(doc) == 0:
                    return None
                pix = doc[0].get_pixmap(matrix=fitz.Matrix(2, 2))
                img = Image.open(io.BytesIO(pix.tobytes("png")))
        else:
            try:
                import pillow_heif  # noqa: F401
                pillow_heif.register_heif_opener()
            except Exception:
                pass
            with Image.open(str(path)) as raw:
                if getattr(raw, "is_animated", False):
                    raw.seek(0)
                img = ImageOps.exif_transpose(raw).convert("RGB")
        w, h = img.size
        if max(w, h) > max_side and max(w, h) > 0:
            scale = max_side / max(w, h)
            img = img.resize((max(1, round(w * scale)), max(1, round(h * scale))), Image.Resampling.LANCZOS)
        elif img.mode != "RGB":
            img = img.convert("RGB")
        buf = io.BytesIO()
        img.save(buf, format="JPEG", quality=86)
        return buf.getvalue()
    except Exception as exc:
        log.debug("Could not encode %s for AI Vision: %s", path.name, exc)
        return None


def _call_gemini_order_vision(
    api_key: str,
    model: str,
    batch_items: list[tuple[dict, bytes]],
    chat_texts: list[dict],
) -> dict[str, Any]:
    """Call Gemini Vision API cleanly with fallback models and return parsed JSON."""
    import base64
    import urllib.error
    import urllib.request

    text_lines = []
    for t in chat_texts:
        txt = (t.get("text") or "").strip()
        if txt:
            who = "Seller" if t.get("fromMe") else "Customer"
            text_lines.append(f"[{who}] {txt[:300]}")
    chat_ctx = "\n".join(text_lines[-20:]) or "(no typed messages)"

    prompt = (
        "You are inspecting a customer WhatsApp chat for a Flipkart order.\n"
        "OCR already missed the Flipkart Order ID in this chat (the screenshot may be blurry, "
        "cropped, dark mode, low-contrast, rotated sideways/upside-down, or typed weirdly in chat).\n\n"
        f"CHAT TEXT MESSAGES:\n{chat_ctx}\n\n"
        f"ATTACHED IMAGES: {len(batch_items)} candidate image(s) indexed 0 to {len(batch_items) - 1} in order.\n"
        "Carefully inspect EVERY image (even if rotated/cropped/dim) and the chat text for Flipkart Order IDs "
        "(usually starting with 'OD' followed by ~18 digits, e.g. OD339444283556276100 or OD4394..., "
        "or an 18-digit order number without OD).\n"
        "Do NOT invent or guess digits you cannot actually see.\n\n"
        "Return ONLY valid JSON matching:\n"
        '{"orders": [{"image_index": 0, "order_id": "OD...", "shipped_date": ""}], '
        '"text_order_ids": ["OD..."]}\n'
        "Use empty arrays if none are found."
    )

    parts: list[dict[str, Any]] = [{"text": prompt}]
    for idx, (f, jpg_bytes) in enumerate(batch_items):
        parts.append({"text": f"[Image index {idx}: {f['name']}]"})
        parts.append({
            "inlineData": {
                "mimeType": "image/jpeg",
                "data": base64.b64encode(jpg_bytes).decode("ascii"),
            }
        })

    models_to_try = [model] + [
        m for m in ("gemini-3.5-flash-lite", "gemini-3.1-flash-lite-preview", "gemini-flash-latest") if m != model
    ]
    payload = json.dumps({
        "contents": [{"role": "user", "parts": parts}],
        "generationConfig": {"temperature": 0.1, "maxOutputTokens": 600, "responseMimeType": "application/json"},
    }).encode("utf-8")

    last_err = ""
    for i, m_name in enumerate(models_to_try):
        url = f"https://generativelanguage.googleapis.com/v1beta/models/{m_name}:generateContent?key={api_key}"
        req = urllib.request.Request(url, data=payload, headers={"Content-Type": "application/json"}, method="POST")
        try:
            with urllib.request.urlopen(req, timeout=28) as resp:
                raw = json.loads(resp.read().decode("utf-8"))
            try:
                import copilot_ai as _cp_ai
                tok = _cp_ai.record_gemini_usage(raw.get("usageMetadata"), source="whatsapp_vision", model=m_name, api_key=api_key)
                log.info("WhatsApp AI Vision (%s) used %d token(s) (in=%d out=%d)",
                         m_name, tok.get("total_tokens", 0), tok.get("prompt_tokens", 0), tok.get("output_tokens", 0))
            except Exception as tok_exc:
                log.warning("Could not record WhatsApp AI Vision token usage: %s", tok_exc)
            txt_parts = ((raw.get("candidates") or [{}])[0].get("content") or {}).get("parts") or []
            raw_txt = "".join(str(p.get("text") or "") for p in txt_parts).strip()
            raw_txt = re.sub(r"^```(?:json)?\s*|\s*```$", "", raw_txt, flags=re.I | re.S).strip()
            m_obj = re.search(r"\{.*\}", raw_txt, flags=re.S)
            return json.loads(m_obj.group(0) if m_obj else raw_txt)
        except urllib.error.HTTPError as he:
            last_err = f"HTTP {he.code}"
            if he.code in (404, 429, 500, 503) and i + 1 < len(models_to_try):
                time.sleep(0.4)
                continue
            raise RuntimeError(last_err)
        except Exception as exc:
            last_err = str(exc)
            if i + 1 < len(models_to_try):
                time.sleep(0.4)
                continue
            raise RuntimeError(last_err)
    return {"orders": [], "text_order_ids": []}


def _ai_find_order_ids_fallback(
    files: list[dict],
    scan_texts: list[dict],
    finder: OrderIdFinder,
    ocr_text_by_path: dict[str, list[str]],
    order_shots: set,
    shipped_by_id: dict[str, str],
    phone: str = "",
) -> tuple[bool, bool, str]:
    """AI Vision + text fallback when OCR found 0 order IDs.

    Returns (found_any, matched_report, model_or_note).
    """
    try:
        import copilot_ai
        cfg = copilot_ai.get_config()
        api_key = (cfg.get("gemini_api_key") or "").strip()
        model = copilot_ai._normalize_gemini_model(cfg.get("gemini_model") or "gemini-3.5-flash-lite")
    except Exception:
        return False, False, ""

    if not api_key:
        return False, False, ""

    candidates = [f for f in files if _is_ocr_file(f)]
    if not candidates and not scan_texts:
        return False, False, ""

    scored = sorted(
        [(f, _score_ai_candidate(f, ocr_text_by_path.get(str(f["path"]), []), idx, len(candidates)))
         for idx, f in enumerate(candidates)],
        key=lambda pair: pair[1],
        reverse=True,
    )
    ranked_files = [f for f, _ in scored][:12]

    found_any = False
    matched_report = False

    def _register_ai_candidate(oid_raw: str, source_label: str, img_path: Path | None, shipped_str: str) -> None:
        nonlocal found_any, matched_report
        norm = _normalize_ocr_digit_text(str(oid_raw or ""))
        runs = _od_digit_runs(norm) or _order_hash_digit_runs(norm) or _ocr_bare_digit_runs(norm)
        if not runs:
            digits_only = re.sub(r"\D", "", norm)
            if 11 <= len(digits_only) <= 24:
                runs = [digits_only]
        for run in runs:
            res = finder.index.match(run, fuzzy=True)
            if not res:
                continue
            digits = finder._add(res, source_label)
            if not digits:
                continue
            found_any = True
            if res[0] != "unknown":
                matched_report = True
            if img_path is not None:
                order_shots.add(img_path)
            if shipped_str:
                shipped_by_id.setdefault(digits, shipped_str.strip())

    # Send up to 2 compact batches of 6 images; stop immediately after Batch 1 if matched in report!
    batches: list[list[dict]] = []
    if ranked_files:
        for start in range(0, len(ranked_files), 6):
            batches.append(ranked_files[start:start + 6])
    else:
        batches.append([])

    log.info("%s: OCR found 0 order IDs — running Gemini AI fallback (%d candidate image(s))",
             phone, len(ranked_files))

    for bi, batch in enumerate(batches):
        encoded: list[tuple[dict, bytes]] = []
        for f in batch:
            jb = _encode_file_for_gemini(Path(f["path"]), f.get("mime") or "")
            if jb:
                encoded.append((f, jb))
        if not encoded and (scan_texts == [] or bi > 0):
            continue
        try:
            ai_res = _call_gemini_order_vision(api_key, model, encoded, scan_texts)
        except Exception as exc:
            log.warning("%s: Gemini AI fallback failed on batch %d: %s", phone, bi + 1, exc)
            break

        for item in (ai_res.get("orders") or []):
            if not isinstance(item, dict):
                continue
            oid_str = str(item.get("order_id") or "").strip()
            if not oid_str:
                continue
            idx_val = item.get("image_index")
            matched_file = None
            try:
                if idx_val is not None and 0 <= int(idx_val) < len(encoded):
                    matched_file = encoded[int(idx_val)][0]
            except (TypeError, ValueError):
                matched_file = None
            src_lbl = f"{matched_file['name']} [AI Vision]" if matched_file else "AI Vision"
            _register_ai_candidate(
                oid_str,
                src_lbl,
                matched_file["path"] if matched_file else None,
                str(item.get("shipped_date") or ""),
            )

        for t_oid in (ai_res.get("text_order_ids") or []):
            if t_oid:
                _register_ai_candidate(str(t_oid), "chat text [AI]", None, "")

        if matched_report:
            break

    return found_any, matched_report, model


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

_OCR_IMAGE_EXTS = {
    ".jpg", ".jpeg", ".png", ".webp", ".heic", ".heif",
    ".bmp", ".tif", ".tiff", ".jfif", ".gif", ".avif",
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
    ("chat_id", "Chat ID"), ("run_id", "Run ID"),
]
_REPORT_HEADER = [title for _, title in REPORT_COLUMNS]
_CSV_TO_KEY = {title: key for key, title in REPORT_COLUMNS}
_INT_FIELDS = {"panel_count", "photos", "videos", "docs", "saved", "already", "failed", "own"}


def _lookup_qty_product(order_id_str: str, index: OrderIndex | None) -> tuple[str, str]:
    """Match one or more OD... order IDs against Flipkart_Orders_Report.txt."""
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
    for _ in range(2):
        try:
            if path.exists() and path.stat().st_size > 0 and not _report_header_ok(path):
                # Upgrade existing CSV in-place without deleting or renaming it.
                with open(path, newline="", encoding="utf-8-sig") as f:
                    old_rows = list(csv.DictReader(f))
                with open(path, "w", newline="", encoding="utf-8-sig") as f:
                    w = csv.writer(f)
                    w.writerow(_REPORT_HEADER)
                    for old in old_rows:
                        w.writerow([old.get(title, "") for _, title in REPORT_COLUMNS])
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
    """Headed Microsoft Edge (with Chromium / Chrome fallback) using a persistent
    profile so the WhatsApp Web login is kept.  Bound to a single slot thread."""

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
                wa_pages = [p for p in pages if _is_wa_url(p.url)]
                if wa_pages:
                    return wa_pages[0]
                return pages[0] if pages else self.context.new_page()
            except Exception:
                self.close()

        from playwright.sync_api import sync_playwright

        self.data_dir.mkdir(parents=True, exist_ok=True)
        _allow_multiple_downloads(self.data_dir)
        args = [
            "--disable-blink-features=AutomationControlled",
            "--no-first-run",
            "--no-default-browser-check",
            "--disable-session-crashed-bubble",
            "--disable-background-timer-throttling",
            "--disable-renderer-backgrounding",
            "--disable-backgrounding-occluded-windows",
            "--disable-background-networking",
            "--disable-features=Translate,OptimizationHints,MediaRouter,DialMediaRouteProvider",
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

        # Serialize cold browser launches so parallel slots don't contend on startup
        with _browser_launch_lock:
            self.pw = sync_playwright().start()
            last_exc = None
            launched_channel = ""
            for channel in ("msedge", "chromium", "chrome"):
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
                    launched_channel = channel
                    break
                except Exception as exc:
                    last_exc = exc
                    log.warning("[B%d] Could not launch %s: %s",
                                self.slot, channel, str(exc).splitlines()[0])
            else:
                self.close()
                raise last_exc
            self.context.add_init_script(script=WPP_CONFIG_JS)

        log.info("[B%d] Browser launched (%s, profile %s)", self.slot, launched_channel, self.data_dir)
        existing = [p for p in self.context.pages if not p.is_closed()]
        wa_pages = [p for p in existing if _is_wa_url(p.url)]
        if wa_pages:
            return wa_pages[0]

        # Open a clean tab after add_init_script and close the initial startup
        # about:blank tab to avoid Chromium's startup-tab navigation deadlock.
        try:
            fresh = self.context.new_page()
            for p in existing:
                try:
                    if not p.is_closed():
                        p.close()
                except Exception:
                    pass
            return fresh
        except Exception:
            return existing[0] if existing else self.context.new_page()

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


def close_whatsapp_browsers() -> dict:
    """Close all open WhatsAppBrowser instances cleanly on their owning slot threads."""
    with _slot_lock:
        items = list(_browser_slots.items())
    handles = []
    for slot, bslot in items:
        handles.append((slot, *bslot.submit(lambda browser: browser.close() or True)))
    closed = 0
    errors = []
    for slot, evt, box in handles:
        if evt.wait(timeout=15):
            if "error" in box:
                errors.append(f"[B{slot}] {box['error']}")
            else:
                closed += 1
        else:
            errors.append(f"[B{slot}] Timed out closing browser")
    return {"ok": not errors, "closed": closed, "errors": errors}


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


def _goto_whatsapp(page, timeout_ms: int = 18000) -> bool:
    try:
        if _is_wa_url(page.url):
            return True
        page.goto(WA_URL, wait_until="commit", timeout=timeout_ms)
        return _is_wa_url(page.url)
    except Exception as exc:
        log.warning("Navigation issue: %s", str(exc).splitlines()[0])
        try:
            if _is_wa_url(page.url):
                return True
            if (page.url or "").strip() in ("", "about:blank"):
                page.evaluate("(u) => { window.location.replace(u); }", WA_URL)
                page.wait_for_url(re.compile(r"^https://web\.whatsapp\.com", re.I), timeout=8000)
                return _is_wa_url(page.url)
        except Exception:
            pass
        return _is_wa_url(getattr(page, "url", ""))


def _ensure_whatsapp(browser, page, q, task_id, label: str = ""):
    """Open WhatsApp Web, inject WA-JS and wait for login + sync.
    Returns (page, status) — page may be a new tab or restarted browser if
    the old one stuck/crashed — or (page, None) on timeout / stop."""
    prefix = f"[{label}] " if label else ""
    blank_retries = 0
    browser_restarts = 0
    if not _goto_whatsapp(page):
        blank_retries += 1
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
        if not _is_wa_url(page.url):
            blank_retries += 1
            if blank_retries >= 3 and browser_restarts < 2:
                log.warning("%sBrowser stuck on '%s' — restarting browser context",
                            prefix, page.url or "about:blank")
                _emit(q, stage="whatsapp", pct=1, done=False,
                      detail=f"{prefix}Browser stuck on blank page — restarting browser…")
                browser.close()
                time.sleep(1.0)
                page = browser.page()
                browser_restarts += 1
                blank_retries = 0
            else:
                log.warning("%sTab stuck on '%s' — opening fresh tab and retrying WhatsApp Web",
                            prefix, page.url or "about:blank")
                _emit(q, stage="whatsapp", pct=1, done=False,
                      detail=f"{prefix}Tab stuck on blank page — retrying in a fresh tab…")
                page = browser.reset_page(page)
            if not _goto_whatsapp(page):
                time.sleep(1.5)
                continue
        else:
            blank_retries = 0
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
                if not _is_wa_url(page.url):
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
                    "() => !!(window.__fkwa && window.__fkwa.v === 10 && window.WPP && window.WPP.isReady)"):
                return page
        except Exception as exc:
            if _is_crashed_error(exc):
                force_reset = True

    if force_reset or page is None or page.is_closed():
        page = browser.reset_page(page, window_rect=window_rect)
    page, st = _ensure_whatsapp(browser, page, q, task_id, label=label)
    return page if st is not None else None


def _wait_chat_list_stable(page, task_id, max_wait: float = 35.0) -> int:
    """WhatsApp keeps processing offline/phone messages right after start-up;
    wait until the archived chat count stabilizes and sidebar sync finishes."""
    deadline = time.time() + max_wait
    last, stable = -1, 0
    while time.time() < deadline and not _is_stopped(task_id):
        try:
            n = page.evaluate("() => window.__fkwa.archivedCount()")
        except Exception:
            n = -1
        try:
            syncing = bool(page.evaluate(
                "() => [...document.querySelectorAll('#pane-side [role=\"progressbar\"], header [role=\"progressbar\"]')]"
                ".some((e) => { const r = e.getBoundingClientRect(); return r.width > 0 && r.height > 0; })"
            ))
        except Exception:
            syncing = False
        stable = stable + 1 if (n == last and n >= 0 and not syncing) else 0
        if stable >= 2:
            return n
        last = n
        time.sleep(1.5)
    return max(last, 0)


def _hydrate_archived_list(page, task_id) -> None:
    """Open and scroll WhatsApp's Archived drawer to the very bottom so older
    archived chats are loaded from IndexedDB into ChatStore before listing."""
    if _is_stopped(task_id):
        return
    try:
        page.evaluate(UI_JS)
        before = page.evaluate("() => window.__fkwa.archivedCount()")
        res = page.evaluate("() => window.__fkui.hydrateArchivedList(25000)")
        after = page.evaluate("() => window.__fkwa.archivedCount()")
        log.info("Archived drawer hydration: %s -> %s chats (%s)", before, after, res)
    except Exception as exc:
        log.warning("Archived drawer hydration skipped: %s", str(exc).splitlines()[0])


def _ui_wait(page, ms: int) -> None:
    # page.wait_for_timeout (not time.sleep) keeps Playwright events such as
    # downloads flowing while we wait.
    page.wait_for_timeout(ms)


def _open_contact_info(page) -> bool:
    """Open 'Contact info' like by hand: click the header contact button /
    name / profile picture, then ⋮ → Contact info."""
    is_open = "() => window.__fkui.infoOpen() || window.__fkui.galleryOpen()"
    if page.evaluate(is_open):
        return True
    for _ in range(8):
        if page.evaluate("() => !!window.__fkui.headerTargets()"):
            break
        _ui_wait(page, 250)
    for how in ("contactBtn", "title", "avatar", "left", "menu"):
        try:
            pts = page.evaluate("() => window.__fkui.headerTargets()")
        except Exception:
            pts = None
        if not pts or not pts.get(how):
            continue
        page.mouse.click(pts[how]["x"], pts[how]["y"])
        if how == "menu":
            item = None
            for _ in range(10):
                _ui_wait(page, 200)
                item = page.evaluate(
                    "(s) => window.__fkui.menuItem(new RegExp(s, 'i'))",
                    r"^(contact|business|group)\s+info$|^view\s+(contact|business|group)$",
                )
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

    # Direct DOM click fallback on header title/button
    try:
        page.evaluate("""() => {
            const h = document.querySelector('#main header');
            if (!h) return;
            const t = h.querySelector('span[dir="auto"], [data-testid*="conversation-info-header"], img');
            (t && (t.closest('button, [role="button"]') || t) || h).click();
        }""")
        for _ in range(10):
            _ui_wait(page, 250)
            if page.evaluate(is_open):
                return True
    except Exception:
        pass
    return False


def _find_media_links_docs(page) -> dict | None:
    """Find 'Media, links and docs' in Contact Info, scrolling down if long
    business descriptions/catalogs push it below the fold."""
    for _ in range(6):
        pos = page.evaluate("() => window.__fkui.mediaLinksDocs()")
        if pos:
            return pos
        _ui_wait(page, 220)
    for _ in range(5):
        st = page.evaluate("() => window.__fkui.scrollInfoPanel(340)")
        _ui_wait(page, 250)
        pos = page.evaluate("() => window.__fkui.mediaLinksDocs()")
        if pos:
            return pos
        if st and st.get("atBottom"):
            break
    return None


def _read_panel_count(page) -> int | None:
    """The number next to 'Media, links and docs' in the open contact info."""
    if not _find_media_links_docs(page):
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
        pos = _find_media_links_docs(page)
        if not pos:
            return "no 'Media, links and docs' row in contact info"
        _ui_wait(page, 250)                    # let drawer animation & scroll settle
        if attempt == 0:
            pos = page.evaluate("() => window.__fkui.mediaLinksDocs()") or pos
            page.mouse.click(pos["x"], pos["y"])
        else:
            # Fallback: direct DOM click bypasses sticky headers / overlays
            page.evaluate("() => window.__fkui.clickMediaLinksDocs()")
            if attempt >= 2:
                _ui_wait(page, 180)
                pos = page.evaluate("() => window.__fkui.mediaLinksDocs()")
                if pos:
                    page.mouse.click(pos["x"], pos["y"])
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


def _context_select(page, x: float, y: float, before: int) -> bool:
    """Right-click an item and click 'Select' in the context menu as fallback."""
    page.mouse.click(x, y, button="right")
    item = None
    for _ in range(6):
        _ui_wait(page, 120)
        item = page.evaluate(
            "(s) => window.__fkui.menuItem(new RegExp(s, 'i'))",
            r"^(select(\s+messages?)?|choose)$",
        )
        if item:
            break
    if not item:
        page.keyboard.press("Escape")
        _ui_wait(page, 150)
        return False
    page.mouse.click(item["x"], item["y"])
    after = _ui_wait_count(page, before, timeout_ms=900)
    return after > before


def _ui_toggle(page, kind: str, it: dict) -> str:
    """Tick one tile / document row.  Returns an error text or ''."""
    before = _ui_selected(page)
    click_y = it.get("visY", it["y"])

    def recover_overlay() -> str:
        if page.evaluate("() => window.__fkui.galleryOnTop()"):
            return ""
        page.keyboard.press("Escape")           # photo / document viewer opened
        _ui_wait(page, 400)
        if not page.evaluate("() => window.__fkui.galleryOnTop()"):
            return "the media panel was closed by a click"
        if before > 0 and _ui_selected(page) != before:
            return "the selection was lost"
        return ""

    # Fast path for media grid: once selection mode is already active, clicking a
    # thumbnail toggles it directly without hover polling. (Never do this blindly on
    # Docs rows, because clicking the doc bubble downloads the individual file instead
    # of ticking the left checkbox!)
    if kind == "media" and before > 0:
        page.mouse.click(it["x"], click_y)
        after = _ui_wait_count(page, before, timeout_ms=700)
        if after == before + 1:
            return ""
        if after == before - 1:                 # already ticked — restore tick
            page.mouse.click(it["x"], click_y)
            _ui_wait_count(page, after, timeout_ms=700)
            return ""
        err = recover_overlay()
        if err:
            return err

    cb = it.get("cb") if kind == "docs" else None
    if cb and cb.get("checked"):
        return ""

    if not cb:
        # Hover the item so the tick box renders, then search for its checkbox
        page.mouse.move(it["x"], click_y)
        if kind == "docs":
            box = [
                it.get("areaLeft", it["left"]) - 8,
                it["top"] - 6,
                it.get("areaWidth", it["w"]) + 16,
                it["h"] + 12,
            ]
        else:
            box = [it["left"], it["top"], it["w"], it["h"]]
        polls = 6 if before == 0 else 4
        for _ in range(polls):
            _ui_wait(page, 85)
            cb = page.evaluate("(r) => window.__fkui.checkboxIn(r[0], r[1], r[2], r[3])", box)
            if cb:
                break
        if cb and cb.get("checked"):
            return ""

    spots = []
    if cb:
        spots.append((cb["x"], cb["y"]))
    elif kind == "media":
        if before == 0:
            spots.append((it["left"] + 16, it["top"] + 16))
        else:
            spots.append((it["x"], click_y))
    else:
        # Left margin checkbox gutter inside the Docs drawer
        spots.append((it.get("areaLeft", it["left"]) + 24, click_y))

    for x, y in spots:
        page.mouse.click(x, y)
        after = _ui_wait_count(page, before)
        if after == before + 1:
            return ""
        if after == before - 1:                 # it was ticked already — restore tick
            page.mouse.click(x, y)
            _ui_wait_count(page, after)
            return ""
        err = recover_overlay()
        if err:
            return err

    # Context-menu fallback (right-click -> Select)
    if _context_select(page, it["x"], click_y, before):
        return ""
    return "could not tick an item"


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
    """Click the download button of the selection toolbar and collect the files."""
    got = []

    def handler(download):
        got.append(download)

    page.on("download", handler)
    try:
        btn = page.evaluate("() => window.__fkui.downloadButton()")
        if not btn:
            return [], "download button not found"
        page.mouse.click(btn["x"], btn["y"])
        # Verify the click registered: if selection stayed open and nothing started,
        # retry once via DOM .click() on the toolbar Download button.
        for _ in range(6):
            _ui_wait(page, 250)
            if got or not _ui_selected(page):
                break
        if not got and _ui_selected(page):
            clicked = page.evaluate("() => window.__fkui.clickDownloadButton()")
            if not clicked:
                btn2 = page.evaluate("() => window.__fkui.downloadButton()")
                if btn2:
                    page.mouse.click(btn2["x"], btn2["y"])
        start = last = time.time()
        seen = 0
        first_wait = max(60, min(240, 3 * n))   # WhatsApp zips / fetches large batches before downloading
        total_wait = first_wait + max(60, 5 * n)
        while time.time() - start < total_wait:
            _ui_wait(page, 250)
            if len(got) != seen:
                seen, last = len(got), time.time()
            if seen >= n or (seen == 1 and (got[0].suggested_filename or "").lower().endswith(".zip")):
                _ui_wait(page, 1200)            # catch any extra trailing file
                break
            idle_limit = first_wait if seen == 0 else (45 if seen < n else 15)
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


def _ui_download_tab_batched(page, tab: str, kind: str, dest: Path, ctx: dict,
                             expected: int | None = None) -> tuple[list[Path], int, str]:
    """Scroll through `tab` from top to bottom, ticking and downloading in safe batches
    (25 media / 12 docs) so WhatsApp never stalls on huge ZIPs."""
    batch_limit = UI_MEDIA_BATCH_SIZE if kind == "media" else UI_DOCS_BATCH_SIZE
    page.evaluate("() => window.__fkui.scroll('top')")
    _ui_wait(page, 400)

    if expected and expected > 0:
        for _ in range(8):
            its_init = page.evaluate("(k) => window.__fkui.items(k)", kind)
            if its_init is None:
                return [], 0, "the media panel was closed"
            if its_init:
                break
            _ui_wait(page, 350)

    all_files: list[Path] = []
    total_ticked = 0
    done_keys: set[str] = set()
    at_bottom = False
    bottom_checks = 0
    last_height = 0
    deadline = time.time() + UI_SELECT_TIMEOUT_SEC

    def _flush_batch() -> str:
        sel = _ui_selected(page)
        if sel <= 0:
            return ""
        ctx["progress"](f"{tab} tab: downloading batch of {sel} file(s) ({total_ticked} total)")
        files, err = _ui_download_selected(page, sel, dest)
        all_files.extend(files)
        for _ in range(6):
            if not _ui_selected(page):
                break
            _ui_wait(page, 200)
        if _ui_selected(page):
            page.keyboard.press("Escape")
            _ui_wait(page, 350)
        if err:
            return err
        if len(files) != sel:
            return f"{sel} ticked but {len(files)} downloaded"
        return ""

    for _ in range(2500):
        if _is_stopped(ctx["task_id"]):
            return all_files, total_ticked, "stopped"
        if time.time() > deadline:
            return all_files, total_ticked, f"timed out after {UI_SELECT_TIMEOUT_SEC}s"

        its = page.evaluate("(k) => window.__fkui.items(k)", kind)
        if its is None:
            return all_files, total_ticked, "the media panel was closed"

        new_found = 0
        flushed_in_pass = False
        for it in its:
            if it["key"] in done_keys:
                continue
            if not it.get("clickable", True):
                page.evaluate("([y, k]) => window.__fkui.scrollItemCenter(y, k)", [it["absY"], kind])
                _ui_wait(page, 180)
                refreshed = page.evaluate("(k) => window.__fkui.items(k)", kind) or []
                match = next((x for x in refreshed if x["key"] == it["key"]), None)
                if match:
                    it = match
            done_keys.add(it["key"])
            new_found += 1
            if not it["checked"]:
                err = _ui_toggle(page, kind, it)
                if err:
                    return all_files, total_ticked, err
                total_ticked += 1

            if _ui_selected(page) >= batch_limit:
                err = _flush_batch()
                if err:
                    return all_files, total_ticked, err
                flushed_in_pass = True
                break

        # Re-scan the SAME viewport after a batch flush (never scroll past remaining items on this row!)
        if flushed_in_pass:
            continue

        if at_bottom and not new_found:
            _ui_wait(page, 500)
            if page.evaluate("() => window.__fkui.galleryLoading()"):
                bottom_checks = 0
                continue
            chk = page.evaluate("() => window.__fkui.scroll('check')")
            h = chk.get("scrollHeight", 0)
            if h > last_height and not chk.get("atBottom"):
                last_height = h
                at_bottom = False
                bottom_checks = 0
                continue
            bottom_checks += 1
            needed = 4 if (expected and total_ticked < expected) else 2
            if bottom_checks >= needed:
                break
            continue

        bottom_checks = 0
        st = page.evaluate("() => window.__fkui.scroll('down')")
        _ui_wait(page, 250)
        at_bottom = bool(st.get("atBottom"))
        last_height = st.get("scrollHeight", last_height)
        ctx["progress"](f"{tab} tab: {total_ticked} ticked")

    err = _flush_batch()
    return all_files, total_ticked, err


def _ui_download_all(page, dest: Path, ctx: dict, panel: int | None = None,
                     links: int = 0, exp_media: int | None = None,
                     exp_docs: int | None = None) -> dict:
    """Media tab then Docs tab: tick and download in safe batches."""
    res = {"ok": False, "files": [], "media": 0, "docs": 0, "error": ""}
    for tab, kind in (("Media", "media"), ("Docs", "docs")):
        if kind == "docs" and exp_docs == 0 and panel is not None and res["media"] + links >= panel:
            continue
        err = _ui_open_gallery(page)
        if err:
            res["error"] = err
            return res
        if not _ui_click_tab(page, tab):
            res["error"] = f"'{tab}' tab not found"
            return res
        if _ui_selected(page):
            page.keyboard.press("Escape")
            _ui_wait(page, 350)
        exp = exp_media if kind == "media" else exp_docs
        files, ticked, err = _ui_download_tab_batched(page, tab, kind, dest / kind, ctx, expected=exp)
        res["files"].extend(files)
        res[kind] = ticked
        if err:
            res["error"] = f"{tab} tab: {err}"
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


# ── Per-chat Stage 1 (Browser download) & Stage 2 (Save / OCR) ─────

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
    ext = Path(str(f["path"])).suffix.lower()
    return mime.startswith("image/") or mime == "application/pdf" or ext == ".pdf" or ext in _OCR_IMAGE_EXTS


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
    to <phone>@c.us and local phone lookup in case @lid differs across devices."""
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

    if digits:
        try:
            resolved = page.evaluate("(p) => window.__fkwa.findChatsByPhones([p])", digits) or {}
            found = resolved.get(digits)
            if found and found.get("id") and found["id"] not in (eff_id, alt_id):
                progress_cb("opening chat via resolved device id")
                opened3 = page.evaluate("(id) => window.__fkwa.open(id)", found["id"])
                if opened3.get("ok"):
                    return found["id"], opened3
        except Exception:
            pass
    return eff_id, opened


def _drain_actions(page, action_q: queue.Queue, fallback_q: queue.Queue, slot: int) -> bool:
    """Execute queued WhatsApp post-actions (markRead / markUnread / unarchive)
    safely between chats on this browser thread. Returns True if any action ran."""
    if page is None or page.is_closed():
        return False
    did_any = False
    for q_src in (action_q, fallback_q):
        while True:
            try:
                eff_id, action, phone = q_src.get_nowait()
            except queue.Empty:
                break
            did_any = True
            try:
                _close_side_panels(page)
                if action == "unarchive":
                    res = page.evaluate(
                        "([id, ph]) => window.__fkwa.unarchive(id, ph)", [eff_id, phone]
                    )
                    if not (isinstance(res, dict) and res.get("ok")):
                        _ui_wait(page, 600)
                        res = page.evaluate(
                            "([id, ph]) => window.__fkwa.unarchive(id, ph)", [eff_id, phone]
                        )
                    if isinstance(res, dict) and res.get("ok"):
                        log.info("[B%d] Unarchived %s (%s)", slot, phone, res.get("method", ""))
                    else:
                        log.warning("[B%d] Unarchive failed for %s: %s", slot, phone, res)
                elif action == "unread":
                    page.evaluate("(id) => window.__fkwa.markUnread(id)", eff_id)
                elif action == "read":
                    page.evaluate("(id) => window.__fkwa.markRead(id)", eff_id)
            except Exception as exc:
                log.warning("[B%d] Deferred %s failed for %s: %s",
                            slot, action, phone, str(exc).splitlines()[0])
    return did_any


def _download_chat(page, chat: dict, ctx: dict) -> dict:
    """Stage 1 (runs on a Playwright browser thread):
    Open chat, read panel count, scan messages, download all media into tmp,
    close side panels & chat, and hand off payload to background post-processing."""
    row = {"time": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
           "phone": _fmt_phone(chat), "name": chat.get("pushname") or chat.get("title") or "",
           "status": "", "action": "none", "order_id": "", "folder": "", "reason": "",
           "method": "", "chat_id": chat["id"]}

    amz = chat.get("_amazon")
    if amz:
        row.update(
            order_id=amz["order_id"],
            folder=amz["folder_name"],
            buyer=amz["buyer"],
            product=amz["product"],
        )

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
        page.evaluate("() => window.__fkui.scrollChatTop(25000)")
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
        if panel is None or panel == 0:
            return idx or full
        cands = [lst for lst in (idx, full) if lst] or [[]]
        return min(cands, key=lambda lst: (abs(len(lst) + lk - panel), lst is not idx))

    def wpp_total(s) -> int:
        return len(pick(s)) + (s["counts"]["links"] or 0)

    scan = page.evaluate("(id) => window.__fkwa.scan(id)", eff_id)
    for _ in range(5):
        cur_items = pick(scan)
        cur_texts = scan.get("texts") or []
        if panel is not None and panel > 0 and wpp_total(scan) >= panel:
            break
        if (panel is None or panel == 0) and (cur_items or cur_texts):
            break
        _ui_wait(page, 1500)        # messages still arriving from the phone / cold chat hydrating
        scan = page.evaluate("(id) => window.__fkwa.scan(id)", eff_id)

    if panel == 0 and wpp_total(scan) > 0:
        refreshed = _read_panel_count(page)
        if refreshed is not None and refreshed > 0:
            panel = refreshed
            row["panel_count"] = panel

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

    max_exp_media = max(
        sum(1 for it in lst if it["kind"] in ("image", "video"))
        for lst in (scan["itemsIndex"], scan["itemsFull"])
    )
    max_exp_docs = max(
        sum(1 for it in lst if it["kind"] == "document")
        for lst in (scan["itemsIndex"], scan["itemsFull"])
    )

    # Pre-warm media blobs in WhatsApp Web's memory cache before UI clicking (no disk save)
    if WARM_MEDIA_ENABLED and items and ctx["method"] == "ui":
        warm_ids = [it["id"] for it in items if not it.get("viewOnce")]
        if warm_ids:
            ctx["progress"](f"pre-loading {len(warm_ids)} media item(s) in WhatsApp cache…")
            try:
                wres = page.evaluate(
                    "([ids, c, tmo, cap]) => window.__fkwa.warmMedia(ids, c, tmo, cap, 45000)",
                    [warm_ids, WARM_MEDIA_CONCURRENCY, WARM_MEDIA_TIMEOUT_MS, WARM_MEDIA_MAX_BYTES],
                )
                log.info("[B%d] %s: pre-warmed %s/%s items",
                         ctx["slot"], row["phone"], (wres or {}).get("warmed"), len(warm_ids))
            except Exception as exc:
                log.warning("[B%d] %s: pre-warm skipped: %s",
                            ctx["slot"], row["phone"], str(exc).splitlines()[0])

    tmp = Path(tempfile.mkdtemp(prefix="fkwa_"))
    try:
        def try_ui() -> dict:
            res = _ui_download_all(page, tmp / "ui", ctx,
                                   panel=panel, links=links,
                                   exp_media=max_exp_media, exp_docs=max_exp_docs)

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
            exp_total = exp_media + exp_docs
            if (res["media"], res["docs"]) != (exp_media, exp_docs):
                log.info("[B%d] %s: media panel ticked %d media + %d docs (WA-JS lists %d + %d, panel %s)",
                         ctx["slot"], row["phone"], res["media"], res["docs"], exp_media, exp_docs, panel)
            # Compare against WhatsApp's own UI panel count when available (avoid false
            # rejection when WA-JS's store includes old/deleted messages not in the panel).
            expected_ui = max(0, panel - links) if (panel is not None and panel > 0) else (exp_media + exp_docs)
            problem = ""
            if expected_ui > 0 and len(files) == 0:
                problem = f"media panel returned 0 files (expected {expected_ui})"
            elif expected_ui > 0 and len(files) < expected_ui:
                problem = f"media panel incomplete ({len(files)}/{expected_ui} items)"
            return {"used": "ui", "files": files, "failed": [], "problem": problem,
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
        # for the next chat (and deferred markRead/markUnread/unarchive works cleanly).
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


def _post_process_amazon_chat(payload: dict, shared: dict) -> dict:
    """Stage 2 for Amazon WhatsApp download (no OCR, no Flipkart_Orders_Report matching):
    Save all downloaded media & documents directly into the matched order folder."""
    dry_run: bool = shared["dry_run"]
    row: dict = payload["row"]
    files: list[dict] = payload["files"]
    failed: list[str] = payload["failed"]
    notes: list[str] = list(payload["notes"])
    tmp: Path = payload["tmp"]
    amz: dict = payload["chat"]["_amazon"]
    folder: Path = amz["folder"]

    try:
        row.update(
            order_id=amz["order_id"],
            folder=folder.name,
            buyer=amz["buyer"],
            product=amz["product"],
            id_source="folder phone number",
            action="none (dry run)" if dry_run else "chat closed (amazon)",
        )

        if not folder.is_dir():
            row.update(status="failed", reason=f"Order folder '{folder.name}' does not exist")
            return row

        if dry_run:
            row.update(
                status="matched",
                reason=f"{len(files)} file(s) would be saved"
                       + (f"; {'; '.join(notes)}" if notes else ""),
            )
            return row

        folder_key = str(folder.resolve()).lower()
        with shared["folder_locks_guard"]:
            f_lock = shared["folder_locks"].setdefault(folder_key, threading.Lock())
        with f_lock:
            saver = FolderSaver(folder, clear=bool(files))
            if saver.cleared:
                log.info("%s: cleared %d existing item(s) in %s",
                         row["phone"], saver.cleared, folder.name)
            saved = already = 0
            for f in files:
                if saver.save(f["path"], f["name"], f["sha"]) == "saved":
                    saved += 1
                else:
                    already += 1

        row.update(saved=saved, already=already, failed=len(failed))
        if not files:
            notes.append("No media or documents found in chat")
        if notes:
            row.update(status="partial", reason="; ".join(notes))
            return row
        row.update(status="done", reason=f"{saved} saved")
        return row
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


def _post_process_chat(payload: dict, shared: dict) -> dict:
    """Stage 2 for Flipkart WhatsApp download (runs on background threads):
    Run full OCR on all customer files (with automatic Pass 2 Deep Rescue if
    Pass 1 finds no order ID), match Order ID & Shipped date, clear & move
    files (excluding detected order screenshots) into the order folder, append
    customer mobile number to folder name on 'done', move Customised Premium
    4x6 folders into ship-4-6-image, and queue the exact WhatsApp chat action
    (unarchive / read / unread)."""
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

    def finish(status: str, reason: str = "", wa_action: str = "read") -> dict:
        row["status"], row["reason"] = status, reason
        if dry_run:
            row["action"] = "none (dry run)"
        elif wa_action == "unarchive":
            if UNARCHIVE_ON_SUCCESS:
                queue_wa_action("unarchive")
                row["action"] = "unarchived"
            else:
                queue_wa_action("read")
                row["action"] = "kept archived (unarchive off)"
        elif wa_action == "unread":
            queue_wa_action("unread")
            row["action"] = "kept archived (marked unread)"
        else:
            queue_wa_action("read")
            row["action"] = "kept archived (marked read)"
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
            ai_notes: list[str] = []
        else:
            ocr_files = [f for f in files if not f["own"] and _is_ocr_file(f)]
            ocr_text_by_path: dict[str, list[str]] = {}
            pool = _get_ocr_pool()
            futures = [(f, pool.submit(_ocr_file, str(f["path"]), f["mime"])) for f in ocr_files]
            for f, fut in futures:
                try:
                    lines, ship_date = fut.result()
                except Exception as exc:
                    log.warning("OCR failed for %s: %s", f["name"], exc)
                    continue
                ocr_text_by_path[str(f["path"])] = lines
                if ship_date and not any_shipped:
                    any_shipped = ship_date
                matched_ids = finder.add_ocr(lines, f["name"])
                if matched_ids:
                    order_shots.add(f["path"])
                    if ship_date:
                        for d in matched_ids:
                            shipped_by_id.setdefault(d, ship_date)

            # Pass 2 (Deep Rescue): runs on the rare chat where Pass 1 found 0 order IDs.
            # Scans full-res contrast-enhanced, dark-mode inverted, and rotated images
            # (and falls back to own images if customer files still yield nothing).
            if not finder.ids() and not own_ids:
                rescue_targets = list(ocr_files)
                for candidate_group, tag in (
                    (rescue_targets, "customer"),
                    ([f for f in files if f["own"] and _is_ocr_file(f)], "own"),
                ):
                    if not candidate_group or finder.ids():
                        break
                    log.info("%s: Pass 1 found no order ID — running Deep OCR Rescue on %d %s file(s)",
                             row["phone"], len(candidate_group), tag)
                    r_futures = [
                        (f, pool.submit(_ocr_file, str(f["path"]), f["mime"], True))
                        for f in candidate_group
                    ]
                    for f, fut in r_futures:
                        try:
                            lines, ship_date = fut.result()
                        except Exception as exc:
                            log.warning("Rescue OCR failed for %s: %s", f["name"], exc)
                            continue
                        if lines and not ocr_text_by_path.get(str(f["path"])):
                            ocr_text_by_path[str(f["path"])] = lines
                        if ship_date and not any_shipped:
                            any_shipped = ship_date
                        matched_ids = finder.add_ocr(lines, f["name"] + " [rescue]")
                        if matched_ids:
                            order_shots.add(f["path"])
                            if ship_date:
                                for d in matched_ids:
                                    shipped_by_id.setdefault(d, ship_date)

            # Pass 3 (Gemini AI Vision Fallback): runs only if both Pass 1 & Deep Rescue OCR
            # found zero order IDs — uses Copilot's Gemini API key to inspect candidate media/text.
            ai_notes = []
            if not finder.ids() and not own_ids:
                ai_found, ai_matched, _ai_model = _ai_find_order_ids_fallback(
                    files=files,
                    scan_texts=scan.get("texts") or [],
                    finder=finder,
                    ocr_text_by_path=ocr_text_by_path,
                    order_shots=order_shots,
                    shipped_by_id=shipped_by_id,
                    phone=row["phone"],
                )
                if ai_matched:
                    ai_notes.append("AI has found the order id and order id is matched in the Flipkart order report file")
                elif ai_found:
                    ai_notes.append("AI has found the order id (not matched in the Flipkart order report file)")

            ids = finder.ids()
            known = [d for d in ids if finder.found[d]["known"]]
            if not ids and own_ids:
                ids = own_ids
                row["id_source"] = "; ".join(f"OD{d}: {own_finder.sources(d)}" for d in ids)[:500]
            else:
                row["id_source"] = "; ".join(f"OD{d}: {finder.sources(d)}" for d in ids)[:500]

        # Failed: no order ID found -> keep archived, mark as read
        if not ids:
            return finish("failed", "No Flipkart order id (OD…) found in screenshots or messages",
                          wa_action="read")

        # Failed: multiple order IDs found -> keep archived, mark as read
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
            if ai_notes:
                reason += " | " + "; ".join(ai_notes)
            return finish("failed", reason, wa_action="read")

        oid = ids[0]
        row["order_id"] = "OD" + oid

        # Failed: order ID found but not in Flipkart_Orders_Report.txt-> keep archived, mark as unread
        if not known:
            reason = f"Order id not found in {REPORT_FILENAME}"
            ship_date = shipped_by_id.get(oid) or any_shipped
            if ship_date:
                reason += f" | Shipped {ship_date}"
            if ai_notes:
                reason += " | " + "; ".join(ai_notes)
            return finish("failed", reason, wa_action="unread")

        entry = index.by_digits[oid]
        product_name = entry.get("product") or ""
        row.update(buyer=entry["buyer_name"], quantity=entry["quantity"], product=product_name)
        folder = index.folder_for(oid)
        if folder is None:
            row["folder"] = entry["folder_key"]
            return finish("failed", f"Order folder '{entry['folder_key']}' does not exist",
                          wa_action="unread")
        row["folder"] = folder.name

        files_to_save = [f for f in files if f["path"] not in order_shots]
        skipped_shots = len(files) - len(files_to_save)
        is_4x6_order = _is_premium_4x6(product_name)

        if dry_run:
            extra = f" ({skipped_shots} order screenshot skipped)" if skipped_shots else ""
            move_note = (
                f" -> would rename to {_premium_4x6_folder_name(folder.name)} "
                f"and move to {PREMIUM_4X6_FOLDER_NAME}"
                if is_4x6_order and files_to_save else ""
            )
            dry_notes = notes + ai_notes
            return finish("matched", f"{len(files_to_save)} file(s) would be saved{extra}{move_note}"
                          + (f"; {'; '.join(dry_notes)}" if dry_notes else ""),
                          wa_action="read")

        # 5. Per-order lock: clear existing files, save downloaded files EXCEPT
        #    detected order ID screenshot(s), append mobile number on 'done',
        #    and move Customised Premium 4x6 orders into sibling ship-4-6-image
        #    as FLIPKART_<name>-4x6.
        order_lock_key = oid
        moved_4x6_name = ""
        customer_files = [f for f in files if not f["own"]]
        with shared["folder_locks_guard"]:
            f_lock = shared["folder_locks"].setdefault(order_lock_key, threading.Lock())
        with f_lock:
            prev_phone = shared["saved_folders"].get(order_lock_key)
            if prev_phone is not None:
                return finish("failed", f"Order folder already populated by {prev_phone} in this run",
                              wa_action="unread")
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

            will_be_done = (
                saved > 0
                and not notes
                and bool(customer_files)
                and not all(f["path"] in order_shots for f in customer_files)
            )
            if saved:
                shared["saved_folders"][order_lock_key] = row["phone"]
                if will_be_done:
                    folder = _append_mobile_to_folder(folder, row["phone"])
                    row["folder"] = folder.name
                    log.info("%s: appended mobile number to order folder -> %s",
                             row["phone"], folder.name)
                if is_4x6_order:
                    with shared["move_lock"]:
                        dest_folder = _move_to_4x6_folder(folder, index.base)
                    moved_4x6_name = dest_folder.name
                    row["folder"] = f"{PREMIUM_4X6_FOLDER_NAME}/{dest_folder.name}"
                    log.info("%s: renamed & moved 4x6 order folder -> %s",
                             row["phone"], dest_folder)
        row.update(saved=saved, already=already, failed=len(failed))

        if not customer_files:
            notes.append("Customer sent no photos or documents")
        elif all(f["path"] in order_shots for f in customer_files):
            notes.append("Only the order screenshot was sent — no photos")
        elif saved == 0 and not notes:
            notes.append("No files saved to order folder")

        # Partial result -> keep archived, mark as read
        if notes:
            return finish("partial", "; ".join(notes + ai_notes), wa_action="read")

        # Done & media saved -> UNARCHIVE the chat
        done_parts = [f"{saved} saved"]
        if skipped_shots:
            done_parts.append(f"{skipped_shots} order screenshot skipped")
        if already:
            done_parts.append(f"{already} already in folder")
        if moved_4x6_name:
            done_parts.append(f"moved to {PREMIUM_4X6_FOLDER_NAME}/{moved_4x6_name}")
        if ai_notes:
            done_parts.extend(ai_notes)
        return finish("done", ", ".join(done_parts), wa_action="unarchive")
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
    base: Path = opts["base"]
    n_browsers: int = opts["browsers"]
    is_flipkart = (base / REPORT_FILENAME).is_file()
    if is_flipkart:
        index = OrderIndex(base)
        order_count = len(index.by_digits)
        folder_count = len(index.folders)
    else:
        amz_items = _scan_amazon_folders(base)
        order_count = sum(1 for a in amz_items if a["phone"])
        folder_count = len(amz_items)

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
            if is_flipkart and _slot == 1:
                _hydrate_archived_list(page, task_id)
                archived = page.evaluate("() => window.__fkwa.archivedCount()")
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
    mode_label = "Flipkart" if is_flipkart else "Amazon (by folder phone number)"
    _emit(q, stage="done", pct=100, done=True,
          detail=f"WhatsApp is ready ({mode_label} mode).",
          result={"kind": "check",
                  "mode": "flipkart" if is_flipkart else "amazon",
                  "me": primary.get("me", ""),
                  "archived": primary.get("archived", 0),
                  "orders": order_count,
                  "folders": folder_count,
                  "browsers_ready": len(ok_slots),
                  "browsers_total": n_browsers})


def _run_automation(opts: dict, task_id: str):
    q = _get_q(task_id)
    t0 = time.perf_counter()
    base: Path = opts["base"]
    n_browsers: int = opts["browsers"]
    is_flipkart = (base / REPORT_FILENAME).is_file()
    mode = "flipkart" if is_flipkart else "amazon"
    run_id = datetime.now().strftime("run_%Y%m%d_%H%M%S")

    index = None
    amazon_items: list[dict] = []
    if is_flipkart:
        index = OrderIndex(base)
        if not index.by_digits:
            _emit(q, stage="error", pct=0, done=True,
                  error=f"No Flipkart order ids in {base / REPORT_FILENAME}.")
            return
        _get_ocr_pool()
    else:
        amazon_items = _scan_amazon_folders(base)
        if not amazon_items:
            _emit(q, stage="error", pct=0, done=True,
                  error=f"No order folders found in {base}.")
            return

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
        "mode": mode,
        "index": index,
        "dry_run": opts["dry_run"],
        "action_queues": action_queues,
        "fallback_action_q": fallback_action_q,
        "alive_lock": alive_lock,
        "alive_slots": alive_slots,
        "folder_locks_guard": threading.Lock(),
        "folder_locks": {},
        "saved_folders": {},
        "move_lock": threading.Lock(),
    }

    def record_row(row: dict):
        if row["status"] == "stopped":
            return
        row["run_id"] = run_id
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
        queue_note = f" | OCR queue: {post_q.qsize()}" if is_flipkart else ""
        _emit(q, stage="chat", pct=pct, done=False,
              detail=f"Completed {done_n}/{meta['total']} ({row['phone']}: {row['status']}){queue_note}",
              chat=row)

    # Background post-processing threads (Flipkart: OCR + Save; Amazon: direct Save)
    n_post = max(2, min(4, n_browsers))

    def post_worker():
        while True:
            payload = post_q.get()
            if payload is None:
                post_q.task_done()
                break
            try:
                if payload["chat"].get("_amazon"):
                    row = _post_process_amazon_chat(payload, shared)
                else:
                    row = _post_process_chat(payload, shared)
                record_row(row)
            except Exception as exc:
                log.exception("Post-processing failed for %s", payload.get("row", {}).get("phone"))
                r = payload.get("row") or {}
                r.update(
                    status="error",
                    reason=str(exc).splitlines()[0][:300] if str(exc) else repr(exc),
                    action=("none (dry run)" if opts["dry_run"]
                            else ("chat closed (amazon)" if not is_flipkart
                                  else "kept archived (marked unread)")),
                )
                if is_flipkart and not opts["dry_run"] and payload.get("eff_id"):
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

            # First ready slot stabilizes and populates the work queue once
            need_list = False
            with list_lock:
                if not meta["list_populated"]:
                    meta["list_populated"] = True
                    need_list = True

            if need_list:
                _emit(q, stage="whatsapp", pct=3, done=False,
                      detail=f"{prefix}Waiting for chats to finish loading…")
                _wait_chat_list_stable(page, task_id)

                if is_flipkart:
                    # ── Flipkart Mode: hydrate & list all archived chats ──
                    _emit(q, stage="whatsapp", pct=4, done=False,
                          detail=f"{prefix}Scrolling archived list to load all chats…")
                    _hydrate_archived_list(page, task_id)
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
                else:
                    # ── Amazon Mode: resolve folder phone numbers directly ──
                    pending = list(amazon_items)
                    already_done = 0
                    if not opts["reprocess"]:
                        done_folders = _processed_amazon_folders(base)
                        before = len(pending)
                        pending = [a for a in pending if a["folder_name"].lower() not in done_folders]
                        already_done = before - len(pending)
                    if opts["limit"] > 0:
                        pending = pending[:opts["limit"]]
                    meta["total"] = len(pending)
                    meta["already_done"] = already_done

                    phones_to_find = sorted({a["phone"] for a in pending if a["phone"]})
                    _emit(q, stage="whatsapp", pct=4, done=False,
                          detail=f"{prefix}Amazon mode: matching {len(phones_to_find)} phone number(s) in WhatsApp…")
                    resolved_map = (
                        page.evaluate("(ps) => window.__fkwa.findChatsByPhones(ps)", phones_to_find)
                        if phones_to_find else {}
                    ) or {}

                    queued_count = 0
                    for idx, item in enumerate(pending):
                        if not item["phone"]:
                            record_row({
                                "time": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                                "phone": item["buyer"],
                                "name": item["buyer"],
                                "status": "skipped",
                                "action": "none",
                                "order_id": item["order_id"],
                                "folder": item["folder_name"],
                                "buyer": item["buyer"],
                                "product": item["product"],
                                "reason": "No mobile number found in folder name",
                                "method": "",
                                "chat_id": "",
                            })
                            continue

                        found_chat = resolved_map.get(item["phone"])
                        if not found_chat:
                            record_row({
                                "time": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                                "phone": "+" + item["phone"],
                                "name": item["buyer"],
                                "status": "failed",
                                "action": "none",
                                "order_id": item["order_id"],
                                "folder": item["folder_name"],
                                "buyer": item["buyer"],
                                "product": item["product"],
                                "reason": f"No WhatsApp chat found for mobile number {item['phone']}",
                                "method": "",
                                "chat_id": "",
                            })
                            continue

                        chat_entry = dict(found_chat)
                        chat_entry["_amazon"] = item
                        chat_q.put((idx, chat_entry, 0))
                        queued_count += 1

                    _emit(q, stage="chats", pct=5, done=False, total=len(pending),
                          detail=f"Amazon mode: {queued_count}/{len(pending)} order folder(s) matched in WhatsApp "
                                 f"across {n_browsers} browser(s)"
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
                        if _drain_actions(page, action_queues[slot], fallback_action_q, slot):
                            _ui_wait(page, 1000)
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
                    amz = chat.get("_amazon")
                    err_row = {
                        "time": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                        "phone": phone,
                        "name": chat.get("pushname") or chat.get("title") or "",
                        "status": "error", "action": "none", "chat_id": chat["id"],
                        "order_id": amz["order_id"] if amz else "",
                        "folder": amz["folder_name"] if amz else "",
                        "buyer": amz["buyer"] if amz else "",
                        "product": amz["product"] if amz else "",
                        "reason": str(exc).splitlines()[0][:300] if str(exc) else repr(exc),
                    }
                    if is_flipkart and not opts["dry_run"] and not tab_crashed[0]:
                        try:
                            _close_side_panels(page)
                            page.evaluate("(id) => window.__fkwa.markUnread(id)", chat["id"])
                            err_row["action"] = "kept archived (marked unread)"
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
                    # Hand off to background post-processing threads (bounded backpressure)
                    while True:
                        try:
                            post_q.put(out, timeout=0.5)
                            break
                        except queue.Full:
                            _drain_actions(page, action_queues[slot], fallback_action_q, slot)

            # Signal this browser finished producing chats, then stay alive to
            # drain deferred markRead/markUnread/unarchive actions until post threads finish.
            mark_producer_finished(slot)
            while not consumers_done_evt.is_set():
                if page is None or page.is_closed() or tab_crashed[0]:
                    break
                _drain_actions(page, action_queues[slot], fallback_action_q, slot)
                _ui_wait(page, 150)
            if page is not None and not page.is_closed() and not tab_crashed[0]:
                if _drain_actions(page, action_queues[slot], fallback_action_q, slot):
                    _ui_wait(page, 1000)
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

    # Wait for all post-processing threads to finish once all producers end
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
        "kind": "run", "mode": mode, "run_id": run_id, "total": meta["total"], "processed": len(rows),
        "media_saved": meta["media_saved"], "elapsed": elapsed,
        "dry_run": opts["dry_run"], "already_done": meta["already_done"],
        "method": opts["method"], "fallback_enabled": opts["fallback"],
        "unarchive_enabled": UNARCHIVE_ON_SUCCESS if is_flipkart else False,
        "browsers": n_browsers,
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
    if not WA_JS_PATH.is_file():
        return jsonify({"error": f"WA-JS library missing: {WA_JS_PATH}"}), 500

    is_flipkart = (base / REPORT_FILENAME).is_file()
    mode = "flipkart" if is_flipkart else "amazon"
    if not is_flipkart and not _scan_amazon_folders(base):
        return jsonify({
            "error": f"{REPORT_FILENAME} not found and no Amazon order folders exist in {base}."
        }), 400

    try:
        limit = max(0, int(data.get("limit") or 0))
    except (TypeError, ValueError):
        limit = 0
    try:
        browsers = int(data.get("browsers") or DEFAULT_BROWSER_WORKERS)
    except (TypeError, ValueError):
        browsers = DEFAULT_BROWSER_WORKERS
    browsers = max(1, min(MAX_BROWSER_WORKERS, browsers))

    opts = {"base": base, "mode": mode, "dry_run": bool(data.get("dry_run")),
            "method": "wpp" if data.get("method") == "wpp" else "ui",
            "fallback": bool(data.get("fallback", DEFAULT_WAJS_FALLBACK)),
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
    return jsonify({"task_id": task_id, "base_folder": str(base), "browsers": browsers, "mode": mode})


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


@flipkart_whatsapp_bp.route("/flipkart-whatsapp/close-browsers", methods=["POST"])
def fkwa_close_browsers():
    """Close open Playwright WhatsApp check/run browser windows cleanly on their slot threads."""
    with _pq_lock:
        if _active_task is not None:
            return jsonify({"error": "A WhatsApp task is currently running."}), 409
    res = close_whatsapp_browsers()
    return jsonify(res), (200 if res.get("ok") else 500)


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
    Quantity / Product from Flipkart_Orders_Report.txt(when present)."""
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
    run_ids: list[str] = []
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
                rid = r.get("run_id") or "previous"
                r["run_id"] = rid
                if rid not in run_ids:
                    run_ids.append(rid)
                rows.append(r)
    except (OSError, csv.Error) as exc:
        return jsonify({"error": f"Failed to read {CHAT_REPORT_FILENAME}: {exc}"}), 500

    return jsonify({
        "report": str(csv_path),
        "total": len(rows),
        "media_saved": media_saved,
        "counts": counts,
        "run_ids": run_ids,
        "latest_run_id": run_ids[-1] if run_ids else "",
        "rows": rows,
    })