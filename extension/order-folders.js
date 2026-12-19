(function (root) {
  'use strict';

  const NS = (root[Symbol.for('waOrderMedia')] = root[Symbol.for('waOrderMedia')] || {});

  const REPORT_FILENAME = 'Flipkart_Orders_Report.txt';
  const REPORT_DATE_RE = /^\d{4}-\d{2}-\d{2}/;
  const IMAGE_EXT_RE = /\.(jpe?g|png|bmp|tiff?|webp|heic|heif)$/i;
  // A real extension has a letter in it ('.pdf', '.7z'), unlike '.09' in 'at 22.05.09'.
  const HAS_EXT_RE = /\.(?=[A-Za-z0-9]*[A-Za-z])[A-Za-z0-9]{1,8}$/;
  // Python's str.splitlines() boundaries
  const LINE_SPLIT_RE = /\r\n|[\n\r\v\f\x1c-\x1e\x85\u2028\u2029]/;

  const pyStrip = (s) => String(s).replace(/^[\s\x1c-\x1f]+|[\s\x1c-\x1f]+$/g, '');
  const errorMessage = (err) => (err && (err.message || err.name)) || String(err);

  // ── flipkart_orders.py parity ─────────────────────────────────────────────

  /** _sanitize_name: 'Shahul  M' -> 'Shahul_M' */
  function sanitizeName(name) {
    return pyStrip(name == null ? '' : name)
      .replace(/\s+/g, ' ')
      .replace(/[<>:"/\\|?*]/g, '')
      .replace(/ /g, '_');
  }

  /** _extract_order_digits: 'OD336112345678901' -> '1234' (skip 4, take next 4). */
  function extractOrderDigits(orderId) {
    let clean = pyStrip(pyStrip(orderId == null ? '' : orderId).replace(/^'+|'+$/g, ''));
    if (clean.toUpperCase().startsWith('OD')) clean = clean.slice(2);
    if (clean.length >= 8) return clean.slice(4, 8);
    return clean.length >= 4 ? clean.slice(0, 4) : clean;
  }

  /** read_report_entries: legacy 4-field and current 5-field lines. */
  function parseFlipkart_Orders_Report(text) {
    const entries = [];
    for (const raw of String(text || '').split(LINE_SPLIT_RE)) {
      const line = pyStrip(raw);
      if (!line || line.startsWith('#')) continue;
      const parts = line.split('|').map(pyStrip);
      if (parts.length < 3 || !parts[0]) continue;

      const [orderId, buyerName, quantity] = parts;
      let rest = parts.slice(3);
      let date = '';
      let product = '';
      if (rest.length && REPORT_DATE_RE.test(rest[rest.length - 1])) {
        date = rest[rest.length - 1];
        rest = rest.slice(0, -1);
      }
      if (rest.length) product = rest[0];

      const digits = extractOrderDigits(orderId);
      entries.push({
        order_id: orderId,
        buyer_name: buyerName,
        quantity,
        product,
        date,
        digits,
        folder_key: `${sanitizeName(buyerName)}-${digits}`,
      });
    }
    return entries;
  }

  // ── Order ids ─────────────────────────────────────────────────────────────

  /** Every "-1234" group in a folder name ('shahul-1234', 'name-1234-(12)-3x2'). */
  function folderOrderIds(name) {
    return [...String(name).matchAll(/-(\d{4})(?=-|$)/g)].map((m) => m[1]);
  }

  /** polaroid_tool._extract_name_part: 'mike-doe-5678' -> 'mike-doe'. */
  function extractNamePart(folderName) {
    const m = /-(\d{4})(?:-|$)/.exec(String(folderName));
    if (!m) return null;
    const prefix = String(folderName).slice(0, m.index);
    return prefix ? prefix.replace(/-+$/, '').toLowerCase() : null;
  }

  const normName = (value) => String(value || '').toLowerCase().replace(/[^a-z0-9]/g, '');

  /**
   * What the user typed -> the 4-digit folder code.
   */
  function orderQueryToDigits(input) {
    const compact = String(input || '').replace(/\s+/g, '');
    if (/^\d{4}$/.test(compact)) return compact;
    if (/^OD\d{8,}$/i.test(compact)) return extractOrderDigits(compact);
    if (/^\d{3}-\d{7}-\d{7}$/.test(compact)) return compact.slice(-4);
    const m = /-(\d{4})(?:-|$)/.exec(compact);
    return m ? m[1] : '';
  }

  /**
   * Order-number candidates inside chat text, non-overlapping, in text order:
   * Flipkart ids (OD…), Amazon ids (123-1234567-1234567) and plain 4-digit numbers.
   */
  function findOrderIdsInText(text) {
    const s = String(text || '');
    const patterns = [
      { re: /OD\d{8,}/gi, digits: (m) => extractOrderDigits(m) },
      { re: /(?<!\d)\d{3}-\d{7}-\d{7}(?!\d)/g, digits: (m) => m.slice(-4) },
      { re: /(?<!\d)\d{4}(?!\d)/g, digits: (m) => m },
    ];
    const found = [];
    const overlaps = (a, b) => a.index < b.index + b.length && b.index < a.index + a.length;
    for (const p of patterns) {
      for (const m of s.matchAll(p.re)) {
        const hit = { index: m.index, length: m[0].length, raw: m[0], digits: p.digits(m[0]) };
        if (!found.some((f) => overlaps(f, hit))) found.push(hit);
      }
    }
    return found.sort((a, b) => a.index - b.index);
  }

  /**
   * Flipkart_Orders_Report.txtrows for one order folder.
   * how: 'exact' (folder name == BuyerName-XXXX), 'name' (buyer name matches like
   * polaroid_tool._flipkart_match) or 'digits' (only the 4 digits match – buyer differs).
   */
  function matchReportEntries(report, folderName, digits) {
    const key = String(folderName).toLowerCase();
    const exact = report.filter((e) => e.folder_key.toLowerCase() === key);
    if (exact.length) return { entries: exact, how: 'exact' };

    const candidates = report.filter((e) => e.digits === digits);
    if (!candidates.length) return null;
    const folderBuyer = normName(extractNamePart(folderName) || '');
    const byName = candidates.filter((c) => {
      const rb = normName(c.buyer_name);
      return folderBuyer && rb && (rb === folderBuyer || rb.startsWith(folderBuyer) || folderBuyer.startsWith(rb));
    });
    if (byName.length) return { entries: byName, how: 'name' };
    return candidates.length === 1 ? { entries: candidates, how: 'digits' } : null;
  }

  // ── File names ────────────────────────────────────────────────────────────

  const MIME_EXT = {
    'image/jpeg': '.jpeg', 'image/jpg': '.jpeg', 'image/png': '.png', 'image/webp': '.webp',
    'image/gif': '.gif', 'image/bmp': '.bmp', 'image/tiff': '.tiff', 'image/heic': '.heic',
    'image/heif': '.heif', 'application/pdf': '.pdf', 'application/zip': '.zip',
    'application/x-zip-compressed': '.zip', 'application/vnd.rar': '.rar',
    'application/x-rar-compressed': '.rar', 'application/x-7z-compressed': '.7z',
    'application/msword': '.doc',
    'application/vnd.openxmlformats-officedocument.wordprocessingml.document': '.docx',
    'application/vnd.ms-excel': '.xls',
    'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': '.xlsx',
    'text/plain': '.txt', 'text/csv': '.csv',
  };

  function extForMime(mime) {
    return MIME_EXT[String(mime || '').split(';')[0].trim().toLowerCase()] || '';
  }

  /** Same stamp WhatsApp uses for downloads: '2026-11-18 at 22.15.32' (local time). */
  function waTimestamp(t) {
    const seconds = Number(t) > 0 ? Number(t) : Date.now() / 1000;
    const d = new Date(seconds * 1000);
    const p = (n) => String(n).padStart(2, '0');
    return `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())} at ${p(d.getHours())}.${p(d.getMinutes())}.${p(d.getSeconds())}`;
  }

  /** Make a name safe for Windows/Chrome file writes; '' when nothing usable is left. */
  function sanitizeFileName(name) {
    let s = String(name || '')
      .replace(/[<>:"/\\|?*\u0000-\u001f]/g, '_')
      .replace(/\s+/g, ' ')
      .trim()
      .replace(/[. ]+$/, '');
    if (!s || /^\.+$/.test(s)) return '';
    if (/^(con|prn|aux|nul|com\d|lpt\d)(\.|$)/i.test(s)) s = `_${s}`;
    if (s.length > 150) {
      const dot = s.lastIndexOf('.');
      const ext = dot > 0 && s.length - dot <= 10 ? s.slice(dot) : '';
      s = s.slice(0, 150 - ext.length).trim() + ext;
    }
    return s;
  }

  /** Images: 'WhatsApp Image <stamp>.jpeg'; documents keep the sender's file name. */
  function buildFileName(item) {
    const stamp = waTimestamp(item.t);
    if (item.kind === 'image') return `WhatsApp Image ${stamp}${extForMime(item.mimetype) || '.jpeg'}`;
    const name = sanitizeFileName(item.filename);
    if (!name) return `WhatsApp Document ${stamp}${extForMime(item.mimetype)}`;
    return HAS_EXT_RE.test(name) ? name : name + extForMime(item.mimetype);
  }

  /** 'a.jpeg' -> 'a (1).jpeg' while the (lower-cased) name is taken. */
  function uniqueName(name, taken) {
    if (!taken.has(name.toLowerCase())) return name;
    const dot = name.lastIndexOf('.');
    const base = dot > 0 ? name.slice(0, dot) : name;
    const ext = dot > 0 ? name.slice(dot) : '';
    for (let i = 1; ; i += 1) {
      const candidate = `${base} (${i})${ext}`;
      if (!taken.has(candidate.toLowerCase())) return candidate;
    }
  }

  // ── File System Access API ──────────────────────────────────────────────

  async function pickBaseFolder() {
    if (typeof root.showDirectoryPicker !== 'function') {
      throw new Error('This browser cannot open folders (File System Access API missing). Use Chrome or Edge.');
    }
    // `id` makes the picker reopen in the last chosen location.
    return root.showDirectoryPicker({ id: 'waOrderMediaBase', mode: 'readwrite' });
  }

  async function scanBaseFolder(dirHandle) {
    const folders = [];
    let reportText = null;
    for await (const [name, handle] of dirHandle.entries()) {
      if (handle.kind === 'directory') {
        if (name.toLowerCase() === 'whatsapp') continue; // same exclusion as polaroid_tool
        folders.push({ name, handle, ids: folderOrderIds(name) });
      } else if (name.toLowerCase() === REPORT_FILENAME.toLowerCase()) {
        reportText = await (await handle.getFile()).text();
      }
    }
    folders.sort((a, b) => a.name.localeCompare(b.name, undefined, { numeric: true, sensitivity: 'base' }));
    return {
      name: dirHandle.name,
      handle: dirHandle,
      folders,
      hasReport: reportText !== null,
      report: reportText === null ? [] : parseFlipkart_Orders_Report(reportText),
    };
  }

  async function folderStats(folderHandle) {
    let files = 0;
    let images = 0;
    for await (const [name, handle] of folderHandle.entries()) {
      if (handle.kind !== 'file') continue;
      files += 1;
      if (IMAGE_EXT_RE.test(name)) images += 1;
    }
    return { files, images };
  }

  /** Must run inside a click handler when permission has to be asked again. */
  async function ensureWritePermission(handle) {
    const opts = { mode: 'readwrite' };
    if ((await handle.queryPermission(opts)) === 'granted') return true;
    return (await handle.requestPermission(opts)) === 'granted';
  }

  /** True when Chrome still allows writing without asking (no click needed). */
  async function hasWritePermission(handle) {
    return (await handle.queryPermission({ mode: 'readwrite' })) === 'granted';
  }

  /** Write one blob; a half-written file is removed again if anything fails. */
  async function writeFile(dirHandle, name, blob) {
    const fileHandle = await dirHandle.getFileHandle(name, { create: true });
    let writable = null;
    try {
      writable = await fileHandle.createWritable();
      await writable.write(blob);
      await writable.close();
    } catch (err) {
      if (writable) {
        try { await writable.abort(); } catch (_) { /* already closed */ }
      }
      try { await dirHandle.removeEntry(name); } catch (_) { /* best effort */ }
      throw new Error(`${name}: ${errorMessage(err)}`);
    }
  }

  /**
   * Write blobs into an order folder without overwriting anything there.
   * All or nothing: on any failure the files written by this call are removed again,
   * so a retry cannot leave duplicates behind.
   */
  async function saveFiles(folderHandle, files, onProgress) {
    const taken = new Set();
    for await (const [name] of folderHandle.entries()) taken.add(name.toLowerCase());

    const written = [];
    try {
      for (let i = 0; i < files.length; i += 1) {
        const name = uniqueName(files[i].name, taken);
        taken.add(name.toLowerCase());
        await writeFile(folderHandle, name, files[i].blob);
        written.push(name);
        if (onProgress) onProgress(i + 1, files.length, name);
      }
    } catch (err) {
      for (const name of written) {
        try { await folderHandle.removeEntry(name); } catch (_) { /* best effort */ }
      }
      throw new Error(`${errorMessage(err)} - nothing was kept in the folder`);
    }
    return written;
  }

  // ── Temp folder: downloaded media waits here instead of in memory ──────────

  const TEMP_DIR = 'order-media-temp';
  // Only a folder holding this marker is ever deleted, so a user folder that happens
  // to have the same name is never touched.
  const TEMP_MARKER = '_order-media-placer-temp.txt';
  const DB_NAME = 'waOrderMediaPlacer';
  const DB_STORE = 'handles';
  const DB_KEY = 'tempFolder';

  async function pickTempFolder() {
    if (typeof root.showDirectoryPicker !== 'function') {
      throw new Error('This browser cannot open folders (File System Access API missing). Use Chrome or Edge.');
    }
    return root.showDirectoryPicker({ id: 'waOrderMediaTemp', mode: 'readwrite' });
  }

  function withStore(mode, run) {
    return new Promise((resolve, reject) => {
      const open = root.indexedDB.open(DB_NAME, 1);
      open.onupgradeneeded = () => open.result.createObjectStore(DB_STORE);
      open.onerror = () => reject(open.error);
      open.onsuccess = () => {
        const db = open.result;
        const tx = db.transaction(DB_STORE, mode);
        const request = run(tx.objectStore(DB_STORE));
        tx.oncomplete = () => { db.close(); resolve(request.result); };
        tx.onerror = () => { db.close(); reject(tx.error); };
      };
    });
  }

  async function loadRememberedTempFolder() {
    try {
      return (await withStore('readonly', (store) => store.get(DB_KEY))) || null;
    } catch (_) {
      return null;
    }
  }

  async function rememberTempFolder(handle) {
    await withStore('readwrite', (store) => store.put(handle, DB_KEY));
  }

  /** Delete our temp folder (only when it carries our marker file). */
  async function removeTempSession(tempHandle) {
    let dir;
    try {
      dir = await tempHandle.getDirectoryHandle(TEMP_DIR);
    } catch (err) {
      if (err && err.name === 'NotFoundError') return;
      throw err;
    }
    try {
      await dir.getFileHandle(TEMP_MARKER);
    } catch (_) {
      throw new Error(`"${tempHandle.name}" already has a folder named "${TEMP_DIR}" that was not created by this extension. Rename it or choose another temp folder.`);
    }
    await tempHandle.removeEntry(TEMP_DIR, { recursive: true });
  }

  /** Fresh, empty temp folder for one Process run (leftovers of a crashed run are cleared). */
  async function openTempSession(tempHandle) {
    await removeTempSession(tempHandle);
    const dir = await tempHandle.getDirectoryHandle(TEMP_DIR, { create: true });
    await writeFile(dir, TEMP_MARKER, new Blob([
      'Temporary downloads of the WhatsApp Order Media Placer extension.\r\n'
      + 'This folder is deleted automatically when processing ends; you can also delete it yourself.\r\n',
    ], { type: 'text/plain' }));
    return dir;
  }

  NS.folders = {
    REPORT_FILENAME,
    TEMP_DIR,
    sanitizeName,
    extractOrderDigits,
    parseFlipkart_Orders_Report,
    folderOrderIds,
    extractNamePart,
    orderQueryToDigits,
    findOrderIdsInText,
    matchReportEntries,
    extForMime,
    waTimestamp,
    sanitizeFileName,
    buildFileName,
    uniqueName,
    pickBaseFolder,
    scanBaseFolder,
    folderStats,
    ensureWritePermission,
    hasWritePermission,
    writeFile,
    saveFiles,
    pickTempFolder,
    loadRememberedTempFolder,
    rememberTempFolder,
    openTempSession,
    removeTempSession,
  };
})(typeof window !== 'undefined' ? window : globalThis);