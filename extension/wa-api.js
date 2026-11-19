(() => {
  'use strict';

  const NS = (window[Symbol.for('waOrderMedia')] = window[Symbol.for('waOrderMedia')] || {});
  // Private reference: another WA-JS based extension could replace window.WPP later.
  const WPP = window.WPP;

  // Message types that are downloaded and can be saved into an order folder.
  const SAVE_TYPES = new Set(['image', 'document']);

  // Non-text message types shown (as a label) in the chat text panel.
  const TYPE_LABELS = {
    image: '📷 Photo',
    video: '🎥 Video',
    document: '📄 Document',
    audio: '🎵 Audio',
    ptt: '🎤 Voice message',
    sticker: '🏷 Sticker',
    location: '📍 Location',
    vcard: '👤 Contact card',
    multi_vcard: '👥 Contact cards',
    revoked: '🚫 This message was deleted',
    poll_creation: '📊 Poll',
  };

  function errorText(err) {
    if (!err) return 'Unknown error';
    if (typeof err === 'string') return err;
    // WA-JS also throws plain objects such as { code: 'media_not_found', message }.
    return err.message || err.code || err.name || JSON.stringify(err);
  }

  function status() {
    try {
      if (!WPP || !WPP.chat || !WPP.conn || !WPP.loader) {
        return { ready: false, text: 'WA-JS library not loaded' };
      }
      if (!WPP.isReady) return { ready: false, text: 'Loading WhatsApp…' };
      if (!WPP.conn.isAuthenticated()) return { ready: false, text: 'Log in to WhatsApp Web first' };
      if (!WPP.conn.isMainReady()) return { ready: false, text: 'WhatsApp is still syncing…' };
      return { ready: true, text: 'Ready' };
    } catch (err) {
      return { ready: false, text: `Waiting for WhatsApp (${errorText(err)})` };
    }
  }

  const msgId = (m) => (m && m.id ? m.id._serialized || String(m.id) : '');
  const isFromMe = (m) => !!(m && m.id && m.id.fromMe);
  const str = (v) => (typeof v === 'string' ? v : '');

  async function resolvePhone(wid) {
    try {
      if (wid.server === 'c.us') return wid.user;
      // Newer chats can be keyed by a privacy id (@lid); the number comes from WA's local cache.
      if (typeof wid.isLid === 'function' && wid.isLid()) {
        const entry = await WPP.contact.getPnLidEntry(wid);
        return (entry && entry.phoneNumber && entry.phoneNumber.id) || '';
      }
    } catch (_) {
      // fall through: number unknown
    }
    return '';
  }

  /** Archived chats, oldest activity first = bottom of WhatsApp's archived list first. */
  async function listArchivedChats() {
    const models = await WPP.chat.list({ onlyArchived: true, ignoreGroupMetadata: true });
    const chats = [];
    for (const c of models) {
      const wid = c.id;
      chats.push({
        id: wid._serialized || String(wid),
        t: Number(c.t) || 0,
        isGroup: !!c.isGroup,
        title: str(c.formattedTitle) || str(c.name),
        pushname: (c.contact && str(c.contact.pushname)) || '',
        phone: await resolvePhone(wid),
        lid: typeof wid.isLid === 'function' && wid.isLid() ? wid.user : '',
      });
    }
    chats.sort((a, b) => a.t - b.t);
    return chats;
  }

  async function messages(chatId, media) {
    const options = media ? { count: -1, media } : { count: -1 };
    const list = await WPP.chat.getMessages(chatId, options);
    return Array.isArray(list) ? list : [];
  }

  function uniqueById(list) {
    const seen = new Set();
    const out = [];
    for (const m of list) {
      const id = msgId(m);
      if (!id || seen.has(id)) continue;
      seen.add(id);
      out.push(m);
    }
    return out;
  }

  function toItem(m) {
    return {
      id: msgId(m),
      kind: m.type, // 'image' | 'document'
      fromMe: isFromMe(m),
      t: Number(m.t) || 0,
      mimetype: str(m.mimetype),
      filename: str(m.filename),
      caption: str(m.caption), // never m.body: for media it holds the base64 thumbnail
      size: Number(m.size) || 0,
      viewOnce: !!m.isViewOnce,
      ready: false, // true once the file is stored in the temp folder
      tempName: '',
      file: null,
      error: '',
      excluded: false,
    };
  }

  function toText(m) {
    if (m.type === 'chat') {
      const body = str(m.body);
      return body ? { t: Number(m.t) || 0, fromMe: isFromMe(m), label: '', text: body } : null;
    }
    let label = TYPE_LABELS[m.type];
    if (!label) return null; // system / protocol messages
    if (m.type === 'document' && str(m.filename)) label = `📄 ${m.filename}`;
    return { t: Number(m.t) || 0, fromMe: isFromMe(m), label, text: str(m.caption) };
  }

  /**
   * Everything the gallery needs for one chat.
   * `waCounts` mirrors WhatsApp's own "Media, links and docs" screen (Media tab = photos,
   * videos and GIFs, Docs tab = documents) so the downloaded count can be cross-checked.
   */
  async function loadChat(chatId) {
    const all = uniqueById(await messages(chatId)).sort((a, b) => (Number(a.t) || 0) - (Number(b.t) || 0));

    let mediaTab = null;
    let docsTab = null;
    try { mediaTab = uniqueById(await messages(chatId, 'all')); } catch (_) { /* counts unknown */ }
    try { docsTab = uniqueById(await messages(chatId, 'document')); } catch (_) { /* counts unknown */ }

    const items = [];
    const seen = new Set();
    for (const m of [...all, ...(mediaTab || []), ...(docsTab || [])]) {
      if (!SAVE_TYPES.has(m.type)) continue;
      const id = msgId(m);
      if (!id || seen.has(id)) continue;
      seen.add(id);
      items.push(toItem(m));
    }
    items.sort((a, b) => a.t - b.t);

    const countType = (list, pred) => (list ? list.filter(pred).length : null);
    const waCounts = {
      photos: countType(mediaTab, (m) => m.type === 'image'),
      videos: countType(mediaTab, (m) => m.type === 'video'),
      docs: countType(docsTab, (m) => m.type === 'document'),
    };
    const skippedVideos = all.filter((m) => m.type === 'video').length;
    const texts = all.map(toText).filter(Boolean);

    return { items, texts, waCounts, skippedVideos };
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

  async function downloadItem(item) {
    if (item.viewOnce) {
      // Opening it here would also tell the sender it was viewed.
      throw new Error('View-once media can only be opened on the phone');
    }
    let blob = toBlob(await WPP.chat.downloadMedia(item.id), item.mimetype);
    if (!blob.size) throw new Error('Downloaded file is empty');
    if (!blob.type && item.mimetype) blob = new Blob([blob], { type: item.mimetype });
    return blob;
  }

  async function unarchive(chatId) {
    await WPP.chat.unarchive(chatId);
  }

  async function markUnread(chatId) {
    await WPP.chat.markIsUnread(chatId);
  }

  NS.wa = { status, listArchivedChats, loadChat, downloadItem, unarchive, markUnread, errorText };
})();