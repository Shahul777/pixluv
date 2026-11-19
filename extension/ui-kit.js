(() => {
  'use strict';

  const NS = (window[Symbol.for('waOrderMedia')] = window[Symbol.for('waOrderMedia')] || {});

  const CSS = `
:host { all: initial; }
*, *::before, *::after { box-sizing: border-box; }
.root { font: 14px/1.45 "Segoe UI", system-ui, -apple-system, Roboto, Helvetica, Arial, sans-serif; color: #e9edef; }
button { font: inherit; color: inherit; cursor: pointer; border: 0; background: none; padding: 0; }
button:disabled { cursor: not-allowed; opacity: .45; }
input { font: inherit; }
.hidden { display: none !important; }
.muted { color: #8696a0; }

/* ── Buttons ── */
.btn { display: inline-flex; align-items: center; justify-content: center; gap: 6px; padding: 8px 14px; border-radius: 8px;
  font-weight: 600; font-size: 13px; background: #2a3942; color: #e9edef; white-space: nowrap; transition: filter .15s; }
.btn:hover:not(:disabled) { filter: brightness(1.18); }
.btn.primary { background: #00a884; color: #0b141a; }
.btn.amber { background: #c98a1d; color: #111b21; }
.btn.ghost { background: transparent; border: 1px solid #3b4a54; }
.btn.small { padding: 5px 10px; font-size: 12px; }
.btn.big { padding: 11px 18px; font-size: 14px; }
.btn.armed { background: #ffb02e; color: #111b21; animation: pulse 1s infinite; }
.icon-btn { width: 36px; height: 36px; border-radius: 50%; font-size: 17px; display: inline-flex; align-items: center; justify-content: center; }
.icon-btn:hover { background: #2a3942; }
@keyframes pulse { 50% { filter: brightness(1.3); } }

/* ── Launcher ── */
.launcher { position: fixed; left: 14px; bottom: 14px; z-index: 2147483646; display: flex; flex-direction: column; gap: 6px;
  padding: 10px 12px; min-width: 230px; background: #202c33; border: 1px solid #2a3942; border-radius: 12px;
  box-shadow: 0 6px 24px rgba(0,0,0,.45); }
.launcher-title { font-weight: 700; font-size: 13px; }
.launcher-status { font-size: 12px; color: #8696a0; }
.launcher-status.ready { color: #25d366; }
.launcher-temp { font-size: 12px; color: #8696a0; display: flex; gap: 6px; align-items: center; flex-wrap: wrap; }
.launcher-temp .name { color: #e9edef; }
.launcher-temp .warn { color: #ffb3bc; }
.link { color: #53bdeb; text-decoration: underline; font-size: 12px; }
.launcher-actions { display: flex; gap: 6px; flex-wrap: wrap; }

/* ── Overlay & progress ── */
.overlay { position: fixed; inset: 0; z-index: 2147483647; display: flex; flex-direction: column; background: #0b141a; }
.center { flex: 1; display: flex; align-items: center; justify-content: center; padding: 24px; overflow: auto; }
.card { width: min(760px, 100%); background: #202c33; border: 1px solid #2a3942; border-radius: 14px; padding: 24px 26px;
  box-shadow: 0 10px 40px rgba(0,0,0,.5); }
.card h2 { margin: 0 0 4px; font-size: 19px; }
.pct { font-size: 36px; font-weight: 700; margin-top: 12px; }
.bar { height: 14px; border-radius: 7px; background: #111b21; overflow: hidden; margin: 8px 0 12px; }
.bar-fill { height: 100%; width: 0; background: linear-gradient(90deg, #00a884, #25d366); transition: width .25s; }
.kv { display: grid; grid-template-columns: max-content 1fr; gap: 4px 16px; font-size: 13px; }
.kv .k { color: #8696a0; }
.error-box { margin-top: 14px; padding: 10px 12px; border-radius: 8px; background: rgba(241,92,109,.12);
  border: 1px solid rgba(241,92,109,.45); color: #ffb3bc; white-space: pre-wrap; }
.card-actions { display: flex; gap: 8px; justify-content: flex-end; margin-top: 18px; flex-wrap: wrap; }

/* ── Gallery header ── */
.g-header { display: flex; align-items: center; gap: 18px; padding: 10px 16px; background: #202c33;
  border-bottom: 1px solid #2a3942; flex-wrap: wrap; }
.chat-pos { font-size: 12px; color: #8696a0; text-transform: uppercase; letter-spacing: .05em; }
.chat-phone { font-size: 21px; font-weight: 700; letter-spacing: .02em; }
.chat-sub { color: #8696a0; font-size: 12.5px; }
.stats { display: flex; gap: 8px; flex-wrap: wrap; margin-left: auto; align-items: center; }
.pill { padding: 4px 10px; border-radius: 999px; background: #111b21; border: 1px solid #2a3942; font-size: 12px; white-space: nowrap; }
.pill.ok { border-color: rgba(0,168,132,.7); }
.pill.bad { border-color: rgba(241,92,109,.8); color: #ffb3bc; }
.pill.warn { border-color: rgba(255,176,46,.8); color: #ffd58a; }
.pill.session { color: #8696a0; }

/* ── Gallery body ── */
.g-body { flex: 1; display: grid; grid-template-columns: minmax(0, 1fr) 440px; min-height: 0; }
.media-pane { display: flex; flex-direction: column; min-height: 0; }
.media-toolbar { display: flex; align-items: center; gap: 8px; padding: 9px 14px; border-bottom: 1px solid #1f2c34; flex-wrap: wrap; }
.media-toolbar .title { font-weight: 600; margin-right: auto; }
.grid-wrap { flex: 1; overflow: auto; padding: 14px; }
.grid { display: grid; grid-template-columns: repeat(auto-fill, minmax(170px, 1fr)); gap: 12px; }
.empty { padding: 48px 16px; text-align: center; color: #8696a0; }
.tile { position: relative; border-radius: 10px; overflow: hidden; background: #202c33; border: 3px solid transparent; display: flex; flex-direction: column; }
.thumb { position: relative; aspect-ratio: 1 / 1; background: #111b21; display: flex; align-items: center; justify-content: center;
  cursor: zoom-in; overflow: hidden; width: 100%; }
.thumb img { width: 100%; height: 100%; object-fit: cover; display: block; }
.doc-icon { font-size: 46px; line-height: 1; }
.thumb .loading { font-size: 12px; color: #8696a0; }
.meta { padding: 6px 8px; font-size: 12px; color: #aebac1; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; min-height: 30px; }
.num { position: absolute; left: 6px; top: 6px; padding: 1px 7px; border-radius: 6px; background: rgba(0,0,0,.7); font-size: 12px; font-weight: 700; }
.x { position: absolute; right: 6px; top: 6px; width: 32px; height: 32px; border-radius: 50%; background: rgba(0,0,0,.65); color: #fff;
  font-size: 15px; font-weight: 800; display: flex; align-items: center; justify-content: center; border: 2px solid rgba(255,255,255,.75); }
.x:hover:not(:disabled) { background: #f15c6d; border-color: #f15c6d; }
.badges { position: absolute; left: 6px; bottom: 6px; display: flex; gap: 4px; }
.badge { padding: 1px 6px; border-radius: 5px; font-size: 11px; font-weight: 700; background: rgba(0,0,0,.7); }
.badge.me { background: #005c4b; }
.badge.doc { background: #53bdeb; color: #0b141a; }
.tile.excluded { border-color: #f15c6d; }
.tile.excluded .thumb img, .tile.excluded .doc-icon { opacity: .22; filter: grayscale(1); }
.tile.excluded .x { background: #f15c6d; border-color: #f15c6d; }
.excluded-label { position: absolute; left: 0; right: 0; top: 44%; text-align: center; font-weight: 800; color: #f15c6d;
  letter-spacing: .08em; text-shadow: 0 1px 3px #000; pointer-events: none; }
.tile.failed { border-color: #c98a1d; }
.fail { padding: 10px; text-align: center; font-size: 12px; color: #ffd58a; white-space: pre-line; }

/* ── Side panel ── */
.side { display: flex; flex-direction: column; min-height: 0; border-left: 1px solid #2a3942; background: #111b21; }
/* Search stays in view; only the folder cards scroll. */
.order-panel { display: flex; flex-direction: column; padding: 12px 14px; border-bottom: 1px solid #2a3942; max-height: 62%; min-height: 0; }
.section-title { font-size: 12px; text-transform: uppercase; letter-spacing: .06em; color: #8696a0; margin-bottom: 8px;
  display: flex; align-items: center; gap: 8px; }
.section-title .spacer { margin-left: auto; }
.log-title { padding: 10px 14px 0; margin: 0; }
.search { display: flex; gap: 6px; }
.search input { flex: 1; min-width: 0; padding: 9px 12px; border-radius: 8px; border: 1px solid #3b4a54; background: #202c33;
  color: #e9edef; font-size: 17px; letter-spacing: .1em; outline: none; }
.search input:focus { border-color: #00a884; }
.chips { display: flex; flex-wrap: wrap; gap: 6px; margin-top: 8px; align-items: center; font-size: 12px; color: #8696a0; }
.chip { padding: 3px 10px; border-radius: 999px; background: #233138; border: 1px solid #3b4a54; font-size: 12px; color: #e9edef; }
.chip:hover { border-color: #00a884; }
.hint { font-size: 12px; color: #8696a0; margin-top: 8px; }
.hint.warn { color: #ffd58a; }
.results { display: flex; flex-direction: column; gap: 8px; margin-top: 10px; overflow: auto; min-height: 0; flex: 0 1 auto; }
.folder-card { text-align: left; width: 100%; padding: 10px 12px; border-radius: 10px; background: #202c33; border: 2px solid #2a3942; display: block; }
.folder-card:hover { border-color: #3b8a74; }
.folder-card.selected { border-color: #00a884; background: #10372d; }
.folder-card span { display: block; }
.fc-head { display: flex !important; align-items: center; gap: 8px; }
.fc-radio { font-size: 16px; color: #00a884; }
.fc-name { font-weight: 700; font-size: 15px; word-break: break-all; }
.fc-files { margin-left: auto; font-size: 12px; color: #8696a0; white-space: nowrap; }
.fc-files.has { color: #ffd58a; }
.fc-entry { margin-top: 8px; padding-top: 6px; border-top: 1px dashed #2a3942; }
.fc-grid { display: grid !important; grid-template-columns: max-content 1fr; gap: 2px 10px; font-size: 12.5px; }
.fc-grid .k { color: #8696a0; }
.fc-grid .v { word-break: break-word; }
.qty-many { color: #ffb02e; font-weight: 800; }
.fc-note { margin-top: 6px; font-size: 12px; color: #8696a0; }
.fc-note.warn { color: #ffd58a; }
.chat-log { flex: 1; overflow: auto; padding: 10px 14px 16px; display: flex; flex-direction: column; gap: 6px; min-height: 120px; }
.msg { max-width: 92%; align-self: flex-start; padding: 6px 9px 4px; border-radius: 8px; background: #202c33; font-size: 13px;
  white-space: pre-wrap; word-break: break-word; user-select: text; }
.msg.me { align-self: flex-end; background: #005c4b; }
.msg .label { display: block; color: #53bdeb; font-size: 12px; }
.msg .time { display: block; text-align: right; font-size: 10.5px; color: #8696a0; margin-top: 2px; }
.msg.me .time { color: #9fd6c9; }
.oid { display: inline; padding: 0 4px; border-radius: 4px; background: #ffb02e; color: #111b21; font-weight: 800; }
.oid:hover { background: #ffd58a; }
.day { align-self: center; font-size: 11px; color: #8696a0; background: #182229; padding: 2px 10px; border-radius: 6px; margin: 6px 0 2px; }

/* ── Footer ── */
.g-footer { display: flex; align-items: center; gap: 10px; padding: 10px 16px; background: #202c33; border-top: 1px solid #2a3942; flex-wrap: wrap; }
.save-summary { flex: 1; min-width: 280px; font-size: 13px; }
.save-summary .target { font-weight: 800; color: #25d366; font-size: 14px; }
.save-summary .none { color: #ffd58a; font-weight: 600; }
.notice { width: 100%; padding: 8px 12px; border-radius: 8px; font-size: 13px; display: flex; align-items: center; gap: 10px; flex-wrap: wrap; }
.notice.error { background: rgba(241,92,109,.12); border: 1px solid rgba(241,92,109,.5); color: #ffb3bc; }
.notice.info { background: rgba(0,168,132,.12); border: 1px solid rgba(0,168,132,.5); color: #b5f2e1; }
.notice.warn { background: rgba(255,176,46,.12); border: 1px solid rgba(255,176,46,.55); color: #ffd58a; }
.notice .text { flex: 1; min-width: 200px; }

/* ── Summary table ── */
.table-wrap { max-height: 52vh; overflow: auto; margin-top: 14px; border: 1px solid #2a3942; border-radius: 8px; }
table { width: 100%; border-collapse: collapse; font-size: 12.5px; }
th, td { padding: 6px 10px; text-align: left; border-bottom: 1px solid #2a3942; vertical-align: top; }
th { position: sticky; top: 0; background: #202c33; color: #8696a0; font-weight: 600; }

/* ── Lightbox ── */
.lightbox { position: fixed; inset: 0; z-index: 2147483647; background: rgba(5,10,14,.97); display: flex; flex-direction: column; }
.lb-top { display: flex; align-items: center; gap: 8px; padding: 9px 14px; background: #202c33; flex-wrap: wrap; }
.lb-info { flex: 1; min-width: 220px; }
.lb-title { font-weight: 700; }
.lb-sub { font-size: 12px; color: #8696a0; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
.lb-zoom { font-size: 12px; color: #8696a0; min-width: 46px; text-align: center; }
.lb-stage { position: relative; flex: 1; overflow: hidden; cursor: grab; touch-action: none; }
.lb-stage.dragging { cursor: grabbing; }
.lb-stage img { position: absolute; left: 0; top: 0; transform-origin: 0 0; user-select: none; max-width: none; max-height: none; }
.lb-doc { position: absolute; inset: 0; display: flex; flex-direction: column; align-items: center; justify-content: center; gap: 12px;
  color: #aebac1; text-align: center; padding: 20px; }
.lb-doc .doc-icon { font-size: 84px; }
.lb-nav { position: absolute; top: 50%; transform: translateY(-50%); width: 54px; height: 54px; border-radius: 50%;
  background: rgba(32,44,51,.9); font-size: 28px; display: flex; align-items: center; justify-content: center; z-index: 2; }
.lb-nav:hover:not(:disabled) { background: #2a3942; }
.lb-nav.prev { left: 14px; }
.lb-nav.next { right: 14px; }
.lb-banner { position: absolute; top: 12px; left: 50%; transform: translateX(-50%); background: #f15c6d; color: #111b21;
  font-weight: 800; padding: 5px 16px; border-radius: 8px; z-index: 2; pointer-events: none; }
`;

  /** Tiny element builder: h('div', { class, text, onclick, ... }, ...children). */
  function h(tag, props, ...children) {
    const el = document.createElement(tag);
    if (props) {
      for (const [key, value] of Object.entries(props)) {
        if (value == null || value === false) continue;
        if (key === 'class') el.className = value;
        else if (key === 'text') el.textContent = value;
        else if (key === 'dataset') Object.assign(el.dataset, value);
        else if (key.startsWith('on') && typeof value === 'function') el.addEventListener(key.slice(2), value);
        else if (key in el) el[key] = value;
        else el.setAttribute(key, value === true ? '' : String(value));
      }
    }
    for (const child of children.flat(Infinity)) {
      if (child == null || child === false) continue;
      el.append(child instanceof Node ? child : String(child));
    }
    return el;
  }

  const pad2 = (n) => String(n).padStart(2, '0');

  const fmt = {
    bytes(n) {
      if (!n) return '';
      const units = ['B', 'KB', 'MB', 'GB'];
      let v = n;
      let i = 0;
      while (v >= 1024 && i < units.length - 1) { v /= 1024; i += 1; }
      return `${v.toFixed(v >= 10 || i === 0 ? 0 : 1)} ${units[i]}`;
    },
    time(t) {
      const d = new Date(t * 1000);
      return `${pad2(d.getHours())}:${pad2(d.getMinutes())}`;
    },
    day(t) {
      return new Date(t * 1000).toLocaleDateString(undefined, { day: 'numeric', month: 'short', year: 'numeric' });
    },
    dateTime(t) {
      return t ? `${fmt.day(t)} ${fmt.time(t)}` : '–';
    },
    phone(digits) {
      const d = String(digits || '').replace(/\D/g, '');
      if (!d) return '';
      if (d.length === 12 && d.startsWith('91')) return `+91 ${d.slice(2, 7)} ${d.slice(7)}`;
      return `+${d}`;
    },
    count(n, one, many) {
      return `${n} ${n === 1 ? one : many || `${one}s`}`;
    },
    duration(sec) {
      const s = Math.max(0, Math.round(sec));
      return s >= 60 ? `${Math.floor(s / 60)}m ${pad2(s % 60)}s` : `${s}s`;
    },
  };

  /**
   * Full-screen zoom viewer.
   * api: count(), item(i), canPreview(item), urlFor(item) -> url or Promise<url>, onToggle(i), openFile(item)
   */
  function createLightbox(mountEl, api) {
    let index = 0;
    let isOpen = false;
    let scale = 1;
    let fitScale = 1;
    let tx = 0;
    let ty = 0;
    let natural = { w: 0, h: 0 };
    let drag = null;
    let expectedSrc = '';
    let loadToken = 0;

    const img = h('img', { alt: '', draggable: false });
    const docBox = h('div', { class: 'lb-doc hidden' });
    const banner = h('div', { class: 'lb-banner hidden', text: 'EXCLUDED – will not be saved' });
    const prevBtn = h('button', { class: 'lb-nav prev', text: '‹', title: 'Previous (←)', onclick: () => go(-1) });
    const nextBtn = h('button', { class: 'lb-nav next', text: '›', title: 'Next (→)', onclick: () => go(1) });
    const stage = h('div', { class: 'lb-stage' }, img, docBox, banner, prevBtn, nextBtn);
    const title = h('div', { class: 'lb-title' });
    const sub = h('div', { class: 'lb-sub' });
    const zoomLabel = h('span', { class: 'lb-zoom' });
    const toggleBtn = h('button', { class: 'btn', onclick: () => { api.onToggle(index); render(); } });

    const root = h('div', { class: 'lightbox hidden' },
      h('div', { class: 'lb-top' },
        h('div', { class: 'lb-info' }, title, sub),
        toggleBtn,
        h('button', { class: 'btn ghost small', text: '−', title: 'Zoom out (-)', onclick: () => zoomBy(1 / 1.25) }),
        zoomLabel,
        h('button', { class: 'btn ghost small', text: '+', title: 'Zoom in (+)', onclick: () => zoomBy(1.25) }),
        h('button', { class: 'btn ghost small', text: 'Fit', title: 'Fit to screen (0)', onclick: () => fit() }),
        h('button', { class: 'btn ghost small', text: '100%', title: 'Actual size', onclick: () => zoomTo(1) }),
        h('button', { class: 'icon-btn', text: '✕', title: 'Close (Esc)', onclick: () => close() })),
      stage);
    mountEl.append(root);

    const stageSize = () => ({ w: stage.clientWidth, h: stage.clientHeight });

    function apply() {
      img.style.transform = `translate(${tx}px, ${ty}px) scale(${scale})`;
      zoomLabel.textContent = `${Math.round(scale * 100)}%`;
    }

    function fit() {
      const { w, h: sh } = stageSize();
      if (!natural.w || !natural.h || !w || !sh) return;
      fitScale = Math.min(w / natural.w, sh / natural.h);
      scale = fitScale;
      tx = (w - natural.w * scale) / 2;
      ty = (sh - natural.h * scale) / 2;
      apply();
    }

    function zoomAt(factor, cx, cy) {
      if (!natural.w) return;
      const next = Math.min(Math.max(scale * factor, fitScale * 0.5, 0.05), 16);
      tx = cx - (cx - tx) * (next / scale);
      ty = cy - (cy - ty) * (next / scale);
      scale = next;
      apply();
    }

    function zoomBy(factor) {
      const { w, h: sh } = stageSize();
      zoomAt(factor, w / 2, sh / 2);
    }

    function zoomTo(target) {
      zoomBy(target / scale);
    }

    img.addEventListener('load', () => {
      if (img.src !== expectedSrc) return; // a previous item finished loading late
      natural = { w: img.naturalWidth, h: img.naturalHeight };
      img.style.width = `${natural.w}px`;
      img.style.height = `${natural.h}px`;
      img.classList.remove('hidden');
      fit();
    });
    img.addEventListener('error', () => {
      if (!expectedSrc || img.src !== expectedSrc) return;
      showDoc(api.item(index), 'Preview not available for this file');
    });

    stage.addEventListener('wheel', (e) => {
      e.preventDefault();
      const r = stage.getBoundingClientRect();
      zoomAt(e.deltaY < 0 ? 1.15 : 1 / 1.15, e.clientX - r.left, e.clientY - r.top);
    }, { passive: false });

    stage.addEventListener('pointerdown', (e) => {
      if (e.button !== 0 || e.target.closest('button')) return;
      drag = { x: e.clientX, y: e.clientY, tx, ty };
      stage.setPointerCapture(e.pointerId);
      stage.classList.add('dragging');
    });
    stage.addEventListener('pointermove', (e) => {
      if (!drag) return;
      tx = drag.tx + (e.clientX - drag.x);
      ty = drag.ty + (e.clientY - drag.y);
      apply();
    });
    const endDrag = () => { drag = null; stage.classList.remove('dragging'); };
    stage.addEventListener('pointerup', endDrag);
    stage.addEventListener('pointercancel', endDrag);
    stage.addEventListener('dblclick', (e) => {
      if (e.target.closest('button')) return;
      if (scale > fitScale * 1.05) { fit(); return; }
      const r = stage.getBoundingClientRect();
      zoomAt(2.5, e.clientX - r.left, e.clientY - r.top);
    });
    window.addEventListener('resize', () => { if (isOpen) fit(); });

    function showDoc(item, note) {
      expectedSrc = '';
      img.classList.add('hidden');
      img.removeAttribute('src');
      natural = { w: 0, h: 0 };
      zoomLabel.textContent = '';
      docBox.replaceChildren(...[
        h('div', { class: 'doc-icon', text: '📄' }),
        h('div', { text: item.filename || 'Document' }),
        h('div', { class: 'muted', text: [item.mimetype, fmt.bytes(item.size)].filter(Boolean).join(' · ') }),
        note ? h('div', { class: 'muted', text: note }) : null,
        item.ready ? h('button', { class: 'btn primary', text: 'Open file in a new tab', onclick: () => api.openFile(item) }) : null,
      ].filter(Boolean)); // replaceChildren would print null as text
      docBox.classList.remove('hidden');
    }

    function render() {
      const item = api.item(index);
      const total = api.count();
      if (!item) return;
      const who = item.fromMe ? 'Sent by you' : 'Customer';
      const kind = item.kind === 'image' ? 'Photo' : `Document${item.filename ? `: ${item.filename}` : ''}`;
      title.textContent = `${index + 1} / ${total} · ${kind}`;
      sub.textContent = [who, fmt.dateTime(item.t), item.caption, item.error ? `Download failed: ${item.error}` : '']
        .filter(Boolean).join(' · ');
      toggleBtn.textContent = item.excluded ? '↩ Include this file' : '✕ Exclude this file';
      toggleBtn.className = item.excluded ? 'btn primary' : 'btn amber';
      toggleBtn.disabled = !item.ready;
      banner.classList.toggle('hidden', !item.excluded);
      prevBtn.disabled = index <= 0;
      nextBtn.disabled = index >= total - 1;
    }

    function load() {
      const item = api.item(index);
      if (!item) return;
      render();
      loadToken += 1;
      if (item.ready && api.canPreview(item)) {
        const token = loadToken;
        docBox.classList.add('hidden');
        img.classList.add('hidden');
        img.removeAttribute('src');
        expectedSrc = '';
        natural = { w: 0, h: 0 };
        zoomLabel.textContent = '…';
        // The file is read from the temp folder, so the URL arrives asynchronously.
        Promise.resolve(api.urlFor(item)).then((url) => {
          if (token !== loadToken || !isOpen) return; // user moved on meanwhile
          img.src = url;
          expectedSrc = img.src;
        }).catch((err) => {
          if (token === loadToken) showDoc(item, `Cannot read the file: ${(err && err.message) || err}`);
        });
      } else {
        showDoc(item, item.error ? `Download failed: ${item.error}` : '');
      }
    }

    function go(step) {
      const next = index + step;
      if (next < 0 || next >= api.count()) return;
      index = next;
      load();
    }

    function open(i) {
      index = i;
      isOpen = true;
      root.classList.remove('hidden');
      load();
    }

    function close() {
      isOpen = false;
      loadToken += 1;
      expectedSrc = '';
      root.classList.add('hidden');
      img.removeAttribute('src');
    }

    /** Keyboard while open; returns true when the key was used. */
    function handleKey(e) {
      if (!isOpen) return false;
      switch (e.key) {
        case 'Escape': close(); return true;
        case 'ArrowLeft': go(-1); return true;
        case 'ArrowRight': go(1); return true;
        case 'x': case 'X': case 'Delete':
          if (api.item(index) && api.item(index).ready) { api.onToggle(index); render(); }
          return true;
        case '+': case '=': zoomBy(1.25); return true;
        case '-': case '_': zoomBy(1 / 1.25); return true;
        case '0': fit(); return true;
        default: return false;
      }
    }

    return { open, close, handleKey, refresh: render, isOpen: () => isOpen };
  }

  NS.ui = { CSS, h, fmt, createLightbox };
})();