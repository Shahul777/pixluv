(() => {
  'use strict';

  const NS = window[Symbol.for('waOrderMedia')];
  const APP_KEY = Symbol.for('waOrderMedia.app');
  if (!NS || !NS.wa || !NS.folders || !NS.ui || window[APP_KEY]) return;
  window[APP_KEY] = true;

  const guard = window[Symbol.for('waOrderMedia.guard')] || { active: false, host: null, onKey: null };
  const { wa, folders, ui } = NS;
  const { h, fmt } = ui;

const DOWNLOAD_CONCURRENCY = 2;
  const MAX_CHATS_PER_RUN = 20;
  const THUMB_CONCURRENCY = 3;
  const THUMB_WIDTH = 360;
  const SCAN_SHARE = 10; // % of the progress bar used while reading the chats
  const CONFIRM_MS = 8000;
  const canPreview = (item) => item.kind === 'image' || /^image\/(jpe?g|png|webp|gif|bmp)$/i.test(item.mimetype);
  const chatLabel = (chat) => fmt.phone(chat.phone) || chat.title || chat.pushname || chat.id;
  const docExt = (item) => {
    const m = /\.([A-Za-z0-9]{1,5})$/.exec(item.filename || '');
    return m ? m[1].toUpperCase() : 'DOC';
  };

  async function runPool(list, limit, worker, shouldStop) {
    let next = 0;
    const lanes = Array.from({ length: Math.min(limit, list.length) }, async () => {
      while (next < list.length && !(shouldStop && shouldStop())) {
        const i = next;
        next += 1;
        await worker(list[i], i);
      }
    });
    await Promise.all(lanes);
  }

  /** Small JPEG for the grid, so dozens of full-size photos are never decoded at once. */
  async function makeThumbUrl(blob) {
    try {
      const bmp = await createImageBitmap(blob, { resizeWidth: THUMB_WIDTH, resizeQuality: 'medium' });
      const canvas = new OffscreenCanvas(bmp.width, bmp.height);
      const ctx = canvas.getContext('2d');
      ctx.fillStyle = '#fff';
      ctx.fillRect(0, 0, bmp.width, bmp.height);
      ctx.drawImage(bmp, 0, 0);
      bmp.close();
      return URL.createObjectURL(await canvas.convertToBlob({ type: 'image/jpeg', quality: 0.82 }));
    } catch (_) {
      return '';
    }
  }

  class App {
    constructor() {
      this.session = null;
      this.view = null;
      this.progressEls = null;
      this.tempHandle = null;
      this.tempError = '';
      // Deleting a finished run's temp folder must complete before the next run reuses it.
      this.pendingCleanup = Promise.resolve();
      this.mount();
      this.refreshLauncher();
      setInterval(() => this.refreshLauncher(), 1500);
      folders.loadRememberedTempFolder().then((handle) => {
        if (!this.tempHandle) this.tempHandle = handle;
        this.refreshLauncher();
      });
    }

    get chat() {
      return this.session ? this.session.chats[this.session.index] : null;
    }

    // ── Mounting / launcher ────────────────────────────────────────────────────

    mount() {
      const host = document.createElement('div');
      host.id = 'wa-order-media-placer';
      const shadow = host.attachShadow({ mode: 'open' });
      const sheet = new CSSStyleSheet();
      sheet.replaceSync(ui.CSS);
      shadow.adoptedStyleSheets = [sheet];
      this.host = host;

      this.root = h('div', { class: 'root' });
      shadow.append(this.root);

      this.lStatus = h('div', { class: 'launcher-status', text: 'Starting…' });
      this.lTempName = h('span', { class: 'name' });
      this.lTempBtn = h('button', { class: 'link', type: 'button', onclick: () => this.changeTempFolder() });
      this.lTempError = h('span', { class: 'warn' });
      this.lResume = h('button', { class: 'btn hidden', onclick: () => this.resume() });
      this.lProcess = h('button', { class: 'btn primary', onclick: () => this.startProcess() });
      this.launcher = h('div', { class: 'launcher' },
        h('div', { class: 'launcher-title', text: 'Order Media Placer' }),
        this.lStatus,
        h('div', { class: 'launcher-temp' }, 'Temp folder:', this.lTempName, this.lTempBtn, this.lTempError),
        h('div', { class: 'launcher-actions' }, this.lResume, this.lProcess));
      this.overlay = h('div', { class: 'overlay hidden' });
      this.root.append(this.launcher, this.overlay);

      this.lightbox = ui.createLightbox(this.root, {
        count: () => (this.view && this.chat ? this.chat.items.length : 0),
        item: (i) => (this.view && this.chat ? this.chat.items[i] : null),
        canPreview,
        urlFor: (item) => this.objectUrl(this.chat, item),
        onToggle: (i) => this.toggleExclude(i),
        openFile: (item) => this.openFile(item),
      });

      document.body.append(host);
      guard.host = host;
      guard.onKey = (e) => this.onKey(e);
    }

    refreshLauncher() {
      if (!this.host.isConnected && document.body) document.body.append(this.host);
      const st = wa.status();
      const s = this.session;
      const loading = !!s && s.phase === 'loading';
      this.lStatus.textContent = loading ? 'Downloading archived chats…' : st.text;
      this.lStatus.classList.toggle('ready', st.ready && !loading);
      this.lProcess.disabled = !st.ready || loading;
      this.lProcess.textContent = s ? '↻ Process again' : '▶ Process archived chats';
      const canResume = !!s && !loading && this.overlay.classList.contains('hidden');
      this.lResume.classList.toggle('hidden', !canResume);
      if (canResume) {
        this.lResume.textContent = s.phase === 'summary'
          ? 'Show summary'
          : `Resume chat ${s.index + 1}/${s.chats.length}`;
      }
      this.lTempName.textContent = this.tempHandle ? this.tempHandle.name : 'not set';
      this.lTempBtn.textContent = this.tempHandle ? 'Change' : 'Choose';
      this.lTempBtn.disabled = loading;
      this.lTempError.textContent = this.tempError;
    }

    /** Launcher "Change": pick and remember another temp folder for the next Process. */
    async changeTempFolder() {
      try {
        const handle = await folders.pickTempFolder();
        await folders.rememberTempFolder(handle);
        this.tempHandle = handle;
        this.tempError = '';
      } catch (err) {
        if (!err || err.name !== 'AbortError') this.tempError = wa.errorText(err);
      }
      this.refreshLauncher();
    }

    showOverlay() {
      this.overlay.classList.remove('hidden');
      guard.active = true;
      this.refreshLauncher();
    }

    hideOverlay() {
      this.lightbox.close();
      this.overlay.classList.add('hidden');
      guard.active = false;
      if (document.fullscreenElement === this.host) document.exitFullscreen().catch(() => {});
      this.refreshLauncher();
    }

    resume() {
      if (!this.session) return;
      // Re-render only if a card replaced the gallery; otherwise keep the user's selection.
      if (this.session.phase === 'gallery' && !this.view) this.renderChat();
      else if (this.session.phase === 'summary') this.renderSummary();
      this.showOverlay();
    }

    toggleFullscreen() {
      if (document.fullscreenElement) {
        document.exitFullscreen().catch(() => {});
      } else {
        this.host.requestFullscreen().catch((err) => this.notice('warn', `Full screen not available: ${wa.errorText(err)}`));
      }
    }

    /** All keys pressed while the overlay is open arrive here (see page-guard.js). */
    onKey(e) {
      if (e.type !== 'keydown') return;
      if (this.lightbox.isOpen() && this.lightbox.handleKey(e)) e.preventDefault();
    }

    async openFile(item) {
      if (!item.ready) return;
      try {
        window.open(await this.objectUrl(this.chat, item), '_blank', 'noopener');
      } catch (err) {
        this.notice('error', `Cannot open the file: ${wa.errorText(err)}`);
      }
    }

    // ── Downloaded files live in the temp folder ──────────────────────────────

    async storeItem(session, chat, item, blob) {
      const name = folders.uniqueName(folders.buildFileName(item), chat.tempNames);
      chat.tempNames.add(name.toLowerCase());
      await folders.writeFile(chat.tempDir, name, blob);
      item.tempName = name;
      item.file = null;
      item.ready = true;
      item.error = '';
      session.tempBytes += blob.size;
    }

    /** The temp file as a disk-backed File (read only when it is used). */
    async fileOf(chat, item) {
      if (!item.ready || !chat || !chat.tempDir) throw new Error('This file is no longer in the temp folder');
      if (!item.file) item.file = await (await chat.tempDir.getFileHandle(item.tempName)).getFile();
      return item.file;
    }

    objectUrl(chat, item) {
      if (!item.urlPromise) {
        item.urlPromise = this.fileOf(chat, item).then((file) => {
          item.url = URL.createObjectURL(file);
          return item.url;
        }).catch((err) => {
          item.urlPromise = null;
          throw err;
        });
      }
      return item.urlPromise;
    }

    // ── Session: pick folders, read chats, download media to the temp folder ──

    async startProcess(force = false) {
      if (!force && this.session && this.session.phase === 'gallery') {
        this.confirmReprocess();
        return;
      }

      let baseHandle;
      try {
        baseHandle = await folders.pickBaseFolder(); // needs this click, so it comes first
      } catch (err) {
        if (err && err.name === 'AbortError') return; // picker closed without choosing
        this.endSession();
        this.showMessage('Cannot open the folder', wa.errorText(err));
        return;
      }
      this.endSession();

      // A remembered temp folder that Chrome still allows is used without asking again.
      const temp = this.tempHandle;
      let allowed = false;
      if (temp) {
        try {
          allowed = await folders.hasWritePermission(temp);
        } catch (_) {
          allowed = false;
        }
      }
      const problem = allowed ? await this.tempProblem(baseHandle, temp) : '';
      if (allowed && !problem) this.runSession(baseHandle, temp);
      else this.showTempCard(baseHandle, problem);
    }

    /** Why a temp folder can't be used with this base folder ('' when it is fine). */
    async tempProblem(baseHandle, temp) {
      try {
        // resolve() returns a path when `temp` is the base folder or inside it, null otherwise.
        if ((await baseHandle.resolve(temp)) !== null) {
          return `"${temp.name}" is inside the ship folder "${baseHandle.name}". Choose a temp folder outside it so the order folders stay clean.`;
        }
      } catch (_) {
        // not comparable (different locations), which is fine
      }
      return '';
    }

    /** Choosing a temp folder, or allowing a remembered one again, needs a click. */
    showTempCard(baseHandle, problem) {
      const remembered = this.tempHandle;
      const errorBox = h('div', { class: `error-box${problem ? '' : ' hidden'}`, text: problem });
      const setError = (text) => {
        errorBox.textContent = text;
        errorBox.classList.toggle('hidden', !text);
      };
      const begin = async (temp) => {
        const why = await this.tempProblem(baseHandle, temp);
        if (why) {
          setError(why);
          return;
        }
        try {
          await folders.rememberTempFolder(temp);
        } catch (_) {
          // still usable for this run, just not remembered
        }
        this.tempHandle = temp;
        this.tempError = '';
        this.runSession(baseHandle, temp);
      };
      const useRemembered = async () => {
        try {
          if (await folders.ensureWritePermission(remembered)) {
            await begin(remembered);
            return;
          }
          setError(`Chrome did not allow writing to "${remembered.name}". Click again and choose Allow, or choose another folder.`);
        } catch (err) {
          setError(wa.errorText(err));
        }
      };
      const chooseNew = async () => {
        let temp;
        try {
          temp = await folders.pickTempFolder();
        } catch (err) {
          if (!err || err.name !== 'AbortError') setError(wa.errorText(err));
          return;
        }
        await begin(temp);
      };
      this.showCard(
        h('h2', { text: 'Temp folder for downloads' }),
        h('div', {
          class: 'muted',
          text: 'Downloaded media waits in a temp folder on disk until each chat is saved or skipped, instead of filling the browser memory. '
            + `The extension only creates its own "${folders.TEMP_DIR}" folder there and deletes it when you are done. `
            + 'Pick a normal folder outside the ship folder, on a drive with enough free space (for example D:\\WA-temp).',
        }),
        errorBox,
        h('div', { class: 'card-actions' },
          h('button', { class: 'btn ghost', text: 'Cancel', onclick: () => this.hideOverlay() }),
          remembered ? h('button', { class: 'btn', text: 'Choose another folder', onclick: chooseNew }) : null,
          h('button', {
            class: 'btn primary',
            text: remembered ? `Use ${remembered.name}` : 'Choose temp folder',
            onclick: remembered ? useRemembered : chooseNew,
          })));
    }

    async runSession(baseHandle, tempHandle) {
      const session = {
        phase: 'loading',
        base: null,
        tempHandle,
        tempRoot: null,
        tempBytes: 0,
        chats: [],
        index: 0,
        cancelled: false,
        folderIds: new Set(),
        stats: { saved: 0, files: 0, unread: 0, skipped: 0 },
      };
      this.session = session;
      this.renderProgress();
      this.showOverlay();

      this.setProgress({ title: 'Preparing the temp folder…', pct: 0 });
      try {
        await this.pendingCleanup; // the previous run's temp folder must be gone first
        session.tempRoot = await folders.openTempSession(tempHandle);
      } catch (err) {
        if (this.session !== session) return undefined;
        this.session = null;
        this.showTempCard(baseHandle, `Cannot use the temp folder "${tempHandle.name}": ${wa.errorText(err)}`);
        return undefined;
      }
      const tempRow = () => ['Temp folder', `${tempHandle.name}\\${folders.TEMP_DIR} · ${fmt.bytes(session.tempBytes) || '0 B'} stored`];

      try {
        if (session.cancelled) return this.abortLoading(session);
        this.setProgress({ title: 'Reading the base folder…', rows: [tempRow()] });
        session.base = await folders.scanBaseFolder(baseHandle);
        const base = session.base;
        if (!base.folders.length) {
          throw new Error(`"${base.name}" has no order folders.\nChoose the ship-…-image folder that contains folders like shahul-1234.`);
        }
        session.folderIds = new Set(base.folders.flatMap((f) => f.ids));
        const baseRow = ['Base folder', `${base.name} · ${fmt.count(base.folders.length, 'order folder')} · ${
          base.hasReport ? `Flipkart_Orders_Report.txt: ${fmt.count(base.report.length, 'order')}` : 'no Flipkart_Orders_Report.txt'}`];

        const st = wa.status();
        if (!st.ready) throw new Error(st.text);
        this.setProgress({ title: 'Finding archived chats…', rows: [baseRow, tempRow()] });
        // const chats = await wa.listArchivedChats();
        // if (session.cancelled) return this.abortLoading(session);
        // if (!chats.length) throw new Error('There are no archived chats.');
        // session.chats = chats.map((c) => ({
        //   ...c, items: [], texts: [], waCounts: null, skippedVideos: 0, loadError: '', outcome: null, tempDir: null, tempNames: null,
        // }));
        // const total = session.chats.length;

        // // 1) Read every chat's messages (local data, quick).
        // for (let i = 0; i < total; i += 1) {
        //   if (session.cancelled) return this.abortLoading(session);
        //   const chat = session.chats[i];
        //   this.setProgress({
        //     title: 'Reading archived chats…',
        //     pct: (i / total) * SCAN_SHARE,
        //     rows: [baseRow, tempRow(), ['Archived chats', String(total)], ['Reading chat', `${i + 1} / ${total} · ${chatLabel(chat)}`]],
        //   });
        //   try {
        //     Object.assign(chat, await wa.loadChat(chat.id));
        //   } catch (err) {
        //     chat.loadError = wa.errorText(err);
        //   }
        // }

        const allChats = await wa.listArchivedChats();
        if (session.cancelled) return this.abortLoading(session);
        if (!allChats.length) throw new Error('There are no archived chats.');
        session.totalArchived = allChats.length;
        const chats = allChats.slice(0, MAX_CHATS_PER_RUN);
        session.chats = chats.map((c) => ({
          ...c, items: [], texts: [], waCounts: null, skippedVideos: 0, loadError: '', outcome: null, tempDir: null, tempNames: null,
        }));
        const total = session.chats.length;
        const archivedLabel = total < session.totalArchived
          ? `${total} of ${session.totalArchived} (batch)`
          : String(total);

        // 1) Read every chat's messages (local data, quick).
        for (let i = 0; i < total; i += 1) {
          if (session.cancelled) return this.abortLoading(session);
          const chat = session.chats[i];
          this.setProgress({
            title: 'Reading archived chats…',
            pct: (i / total) * SCAN_SHARE,
            rows: [baseRow, tempRow(), ['Archived chats', archivedLabel], ['Reading chat', `${i + 1} / ${total} · ${chatLabel(chat)}`]],
          });
          try {
            Object.assign(chat, await wa.loadChat(chat.id));
          } catch (err) {
            chat.loadError = wa.errorText(err);
          }
          await new Promise((r) => setTimeout(r, 50));
        }

        // One temp subfolder per chat, e.g. "003 +91 95661 98122".
        for (let i = 0; i < total; i += 1) {
          const chat = session.chats[i];
          if (!chat.items.length) continue;
          const num = String(i + 1).padStart(3, '0');
          chat.tempDir = await session.tempRoot.getDirectoryHandle(
            folders.sanitizeFileName(`${num} ${chatLabel(chat)}`) || num, { create: true });
          chat.tempNames = new Set();
        }

        // 2) Download every image and document straight into the temp folder.
        const jobs = session.chats.flatMap((chat, ci) => chat.items.map((item) => ({ chat, ci, item })));
        const started = performance.now();
        let done = 0;
        let failed = 0;
        const report = (job) => {
          const elapsed = (performance.now() - started) / 1000;
          const left = done ? (elapsed / done) * (jobs.length - done) : null;
          this.setProgress({
            title: 'Downloading images and documents…',
            pct: SCAN_SHARE + (jobs.length ? (done / jobs.length) * (100 - SCAN_SHARE) : 100 - SCAN_SHARE),
            rows: [
              baseRow,
              tempRow(),
      ['Archived chats', archivedLabel],
              ['Files', `${done} / ${jobs.length} downloaded`],
              ['Current chat', job ? `${chatLabel(job.chat)} (${job.ci + 1}/${total})` : '–'],
              ['Failed', String(failed)],
              ['Time left', left == null ? 'estimating…' : fmt.duration(left)],
            ],
          });
        };
        report(null);
        await runPool(jobs, DOWNLOAD_CONCURRENCY, async (job) => {
          try {
            let blob = await wa.downloadItem(job.item);
            if (session.cancelled) return; // the temp folder is about to be deleted
            await this.storeItem(session, job.chat, job.item, blob);
            blob = null;
          } catch (err) {
            job.item.error = wa.errorText(err);
            failed += 1;
          }
          done += 1;
          report(job);
        }, () => session.cancelled);
        if (session.cancelled) return this.abortLoading(session);
        if (this.session !== session) return undefined;

        session.phase = 'gallery';
        this.renderChat();
      } catch (err) {
        if (this.session !== session) return undefined;
        this.endSession();
        this.showMessage('Could not prepare the archived chats', wa.errorText(err));
      }
      this.refreshLauncher();
      return undefined;
    }

    abortLoading(session) {
      if (this.session === session) {
        this.endSession();
        this.hideOverlay();
      }
    }

    /** End the run: forget everything and delete its temp folder (in the background). */
    endSession() {
      const s = this.session;
      if (s) for (const chat of s.chats) this.releaseChat(chat, false);
      this.session = null;
      this.view = null;
      this.lightbox.close();
      if (s && s.tempRoot) {
        s.tempRoot = null;
        this.queueCleanup(() => folders.removeTempSession(s.tempHandle), 'temp folder');
      }
      this.refreshLauncher();
      return this.pendingCleanup;
    }

    /** Temp deletions run one after another, and the next run waits for them. */
    queueCleanup(task, what) {
      this.pendingCleanup = this.pendingCleanup
        .then(task)
        .catch((err) => console.warn(`[Order Media Placer] could not delete the ${what}`, err));
    }

    /** A chat is done: drop its previews and delete its temp files. */
    releaseChat(chat, deleteTemp = true) {
      for (const item of chat.items) {
        if (item.thumbUrl) URL.revokeObjectURL(item.thumbUrl);
        if (item.url) URL.revokeObjectURL(item.url);
        item.thumbUrl = '';
        item.url = '';
        item.urlPromise = null;
        item.file = null;
        item.ready = false;
      }
      const dir = chat.tempDir;
      const tempRoot = this.session && this.session.tempRoot;
      chat.tempDir = null;
      if (deleteTemp && dir && tempRoot) {
        this.queueCleanup(() => tempRoot.removeEntry(dir.name, { recursive: true }), `temp files of ${chatLabel(chat)}`);
      }
    }

    // ── Cards: progress / message / confirm ───────────────────────────────────

    showCard(...children) {
      this.progressEls = null;
      this.view = null;
      this.lightbox.close();
      this.overlay.replaceChildren(h('div', { class: 'center' }, h('div', { class: 'card' }, ...children)));
      this.showOverlay();
    }

    renderProgress() {
      const p = {
        title: h('h2', { text: 'Preparing…' }),
        pct: h('div', { class: 'pct', text: '0%' }),
        fill: h('div', { class: 'bar-fill' }),
        rows: h('div', { class: 'kv' }),
      };
      this.showCard(
        p.title,
        h('div', { class: 'muted', text: 'Images and documents of every archived chat are downloaded into the temp folder first. Keep this tab open.' }),
        p.pct,
        h('div', { class: 'bar' }, p.fill),
        p.rows,
        h('div', { class: 'card-actions' },
          h('button', {
            class: 'btn ghost',
            text: 'Cancel',
            onclick: (e) => {
              if (!this.session) return;
              this.session.cancelled = true; // running downloads finish, nothing new starts
              e.currentTarget.disabled = true;
              this.setProgress({ title: 'Cancelling…' });
            },
          })));
      this.progressEls = p;
    }

    setProgress({ title, pct, rows }) {
      const p = this.progressEls;
      if (!p) return;
      if (title) p.title.textContent = this.session && this.session.cancelled ? 'Cancelling…' : title;
      if (pct != null) {
        const v = Math.max(0, Math.min(100, pct));
        p.pct.textContent = `${Math.floor(v)}%`;
        p.fill.style.width = `${v}%`;
      }
      if (rows) p.rows.replaceChildren(...rows.flatMap(([k, val]) => [h('span', { class: 'k', text: k }), h('span', { text: val })]));
    }

    showMessage(title, text) {
      this.showCard(
        h('h2', { text: title }),
        h('div', { class: 'error-box', text }),
        h('div', { class: 'card-actions' },
          h('button', { class: 'btn ghost', text: 'Close', onclick: () => this.hideOverlay() }),
          h('button', { class: 'btn primary', text: 'Choose folder & try again', onclick: () => this.startProcess(true) })));
    }

    confirmReprocess() {
      const s = this.session;
      this.showCard(
        h('h2', { text: 'Process again?' }),
        h('div', {
          class: 'muted',
          text: `You are at chat ${s.index + 1} of ${s.chats.length}. Processing again discards the downloaded media and downloads every archived chat again.`,
        }),
        h('div', { class: 'card-actions' },
          h('button', { class: 'btn ghost', text: 'Cancel', onclick: () => { this.renderChat(); this.hideOverlay(); } }),
          h('button', { class: 'btn primary', text: 'Choose folder & process again', onclick: () => this.startProcess(true) })));
    }

    // ── Gallery ───────────────────────────────────────────────────────────────

    renderChat() {
      const chat = this.chat;
      this.progressEls = null;
      this.lightbox.close();
      this.view = {
        token: {},
        tiles: [],
        query: '',
        digits: '',
        matches: [],
        message: '',
        selected: null,
        searchToken: null,
        armedUntil: 0,
        busy: '',
        saved: null,
      };
      this.overlay.replaceChildren(
        this.buildHeader(),
        h('div', { class: 'g-body' }, this.buildMediaPane(), this.buildSide()),
        this.buildFooter());
      this.renderFooter();
      this.makeThumbs(chat, this.view.token);
      const found = this.orderSuggestions();
      if (found.length === 1) this.searchOrder(found[0], { autoSelect: false });
      this.refreshLauncher();
    }

    buildHeader() {
      const s = this.session;
      const chat = this.chat;
      const main = chatLabel(chat);
      const sub = [];
      if (chat.title && chat.title !== main && chat.title.replace(/\D/g, '') !== chat.phone) sub.push(chat.title);
      if (chat.pushname && chat.pushname !== chat.title) sub.push(`~${chat.pushname}`);
      if (!chat.phone) sub.push(chat.lid ? 'number hidden by WhatsApp' : 'no phone number');
      if (chat.isGroup) sub.push('group');
      sub.push(`last activity ${fmt.dateTime(chat.t)}`);

      this.statsEl = h('div', { class: 'stats' });
      this.renderStats();
      return h('div', { class: 'g-header' },
        h('div', {},
          h('div', { class: 'chat-pos', text: `Archived chat ${s.index + 1} of ${s.chats.length} · bottom → top` }),
          h('div', { class: 'chat-phone', text: main }),
          h('div', { class: 'chat-sub', text: sub.join(' · ') })),
        this.statsEl,
        h('button', { class: 'icon-btn', text: '⛶', title: 'Full screen', onclick: () => this.toggleFullscreen() }),
        h('button', { class: 'icon-btn', text: '✕', title: 'Hide (resume from the panel at the bottom-left)', onclick: () => this.hideOverlay() }));
    }

    renderStats() {
      const s = this.session;
      const chat = this.chat;
      const c = chat.waCounts;
      const n = (v) => (v == null ? '?' : v);
      const ok = chat.items.filter((i) => i.ready);
      const images = ok.filter((i) => i.kind === 'image').length;
      const failed = chat.items.length - ok.length;
      const excluded = ok.filter((i) => i.excluded).length;
      const waMedia = c && c.photos != null
        ? `WhatsApp media screen: ${fmt.count(c.photos, 'photo')}, ${fmt.count(n(c.videos), 'video')} · ${fmt.count(n(c.docs), 'doc')}`
        : 'WhatsApp media screen: count not available';
      this.statsEl.replaceChildren(...[
        h('span', { class: 'pill', text: waMedia }),
        h('span', { class: 'pill ok', text: `Downloaded: ${fmt.count(images, 'image')} · ${fmt.count(ok.length - images, 'document')}` }),
        failed ? h('span', { class: 'pill bad', text: `Failed: ${failed}` }) : null,
        excluded ? h('span', { class: 'pill warn', text: `Excluded: ${excluded}` }) : null,
        chat.skippedVideos ? h('span', { class: 'pill', text: `Videos (not saved): ${chat.skippedVideos}` }) : null,
        h('span', { class: 'pill session', text: `Done so far: saved ${s.stats.saved} · unread ${s.stats.unread} · skipped ${s.stats.skipped}` }),
      ].filter(Boolean)); // replaceChildren would print null as text
    }

    buildMediaPane() {
      const chat = this.chat;
      this.retryBtn = h('button', { class: 'btn small amber hidden', onclick: () => this.retryFailed() });
      const toolbar = h('div', { class: 'media-toolbar' },
        h('div', { class: 'title', text: `Images & documents (${chat.items.length})` }),
        h('span', { class: 'muted', text: 'Click a picture to zoom · ✕ excludes it from saving' }),
        this.retryBtn,
        h('button', { class: 'btn small ghost', text: 'Include all', onclick: () => this.setAllExcluded(false) }),
        h('button', { class: 'btn small ghost', text: 'Exclude all', onclick: () => this.setAllExcluded(true) }));

      const wrap = h('div', { class: 'grid-wrap' });
      if (chat.loadError) wrap.append(h('div', { class: 'error-box', text: `Could not read this chat: ${chat.loadError}` }));
      if (chat.items.length) {
        const grid = h('div', { class: 'grid' });
        chat.items.forEach((item, i) => grid.append(this.buildTile(i)));
        wrap.append(grid);
      } else {
        wrap.append(h('div', { class: 'empty', text: 'No images or documents in this chat.' }));
      }
      this.updateRetry();
      return h('div', { class: 'media-pane' }, toolbar, wrap);
    }

    buildTile(i) {
      const item = this.chat.items[i];
      const thumb = h('button', { class: 'thumb', type: 'button', title: 'Zoom', onclick: () => this.lightbox.open(i) });
      const x = h('button', { class: 'x', type: 'button', onclick: (e) => { e.stopPropagation(); this.toggleExclude(i); } });
      const meta = item.kind === 'document'
        ? [item.filename || 'Document', fmt.bytes(item.size)].filter(Boolean).join(' · ')
        : [fmt.time(item.t), item.caption].filter(Boolean).join(' · ');
      const tile = h('div', { class: 'tile' }, thumb, x, h('div', { class: 'meta', title: meta, text: meta }));
      this.view.tiles[i] = { tile, thumb, x };
      this.updateTile(i);
      return tile;
    }

    updateTile(i) {
      const item = this.chat.items[i];
      const t = this.view && this.view.tiles[i];
      if (!item || !t) return;
      t.tile.classList.toggle('excluded', item.excluded);
      t.tile.classList.toggle('failed', !item.ready);
      const parts = [];
      if (!item.ready) parts.push(h('div', { class: 'fail', text: `⚠ Download failed\n${item.error}` }));
      else if (canPreview(item) && item.thumbUrl) parts.push(h('img', { src: item.thumbUrl, alt: '' }));
      else if (canPreview(item) && !item.noPreview) parts.push(h('span', { class: 'loading', text: 'Loading…' }));
      else parts.push(h('span', { class: 'doc-icon', text: item.kind === 'image' ? '🖼' : '📄' }));
      parts.push(h('span', { class: 'num', text: String(i + 1) }));
      const badges = h('span', { class: 'badges' });
      if (item.fromMe) badges.append(h('span', { class: 'badge me', text: 'Sent by you' }));
      if (item.kind === 'document') badges.append(h('span', { class: 'badge doc', text: docExt(item) }));
      parts.push(badges);
      if (item.excluded) parts.push(h('span', { class: 'excluded-label', text: 'EXCLUDED' }));
      t.thumb.replaceChildren(...parts);
      t.x.textContent = item.excluded ? '↩' : '✕';
      t.x.title = item.excluded ? 'Include again' : 'Exclude from saving';
      t.x.disabled = !item.ready;
    }

    toggleExclude(i) {
      const v = this.view;
      const item = this.chat && this.chat.items[i];
      if (!v || !item || !item.ready || v.busy || v.saved) return;
      item.excluded = !item.excluded;
      v.armedUntil = 0;
      this.notice(null);
      this.updateTile(i);
      this.renderStats();
      this.renderFooter();
    }

    setAllExcluded(value) {
      const v = this.view;
      if (!v || v.busy || v.saved) return;
      this.chat.items.forEach((item, i) => {
        if (!item.ready) return;
        item.excluded = value;
        this.updateTile(i);
      });
      v.armedUntil = 0;
      this.notice(null);
      this.renderStats();
      this.renderFooter();
    }

    updateRetry() {
      const n = this.chat.items.filter((i) => !i.ready && !i.viewOnce).length;
      this.retryBtn.classList.toggle('hidden', !n);
      this.retryBtn.disabled = false;
      this.retryBtn.textContent = `↻ Retry failed (${n})`;
    }

    async retryFailed() {
      const session = this.session;
      const chat = this.chat;
      const token = this.view.token;
      const todo = chat.items.map((item, i) => ({ item, i })).filter(({ item }) => !item.ready && !item.viewOnce);
      if (!todo.length) return;
      this.retryBtn.disabled = true;
      this.retryBtn.textContent = 'Retrying…';
      await runPool(todo, DOWNLOAD_CONCURRENCY, async ({ item, i }) => {
        try {
          const blob = await wa.downloadItem(item);
          if (chat.outcome || !chat.tempDir) return; // chat finished meanwhile
          await this.storeItem(session, chat, item, blob);
        } catch (err) {
          item.error = wa.errorText(err);
        }
        if (this.view && this.view.token === token) this.updateTile(i);
      });
      if (!this.view || this.view.token !== token) return;
      this.updateRetry();
      this.renderStats();
      this.renderFooter();
      this.makeThumbs(chat, token);
    }

    async makeThumbs(chat, token) {
      const todo = chat.items
        .map((item, i) => ({ item, i }))
        .filter(({ item }) => item.ready && canPreview(item) && !item.thumbUrl && !item.noPreview);
      await runPool(todo, THUMB_CONCURRENCY, async ({ item, i }) => {
        if (!item.ready) return;
        let url = '';
        try {
          url = await makeThumbUrl(await this.fileOf(chat, item));
        } catch (_) {
          url = '';
        }
        if (!item.ready) { // chat was finished while the thumbnail was made
          if (url) URL.revokeObjectURL(url);
          return;
        }
        if (url) item.thumbUrl = url;
        else item.noPreview = true;
        if (this.view && this.view.token === token) this.updateTile(i);
      }, () => !this.view || this.view.token !== token);
    }

    // ── Side panel: order folder + chat text ──────────────────────────────────

    buildSide() {
      const base = this.session.base;
      this.input = h('input', {
        type: 'text', inputMode: 'numeric', autocomplete: 'off', placeholder: 'Order no. e.g. 1234',
      });
      this.input.addEventListener('input', () => {
        const value = this.input.value.trim();
        if (/^\d{4}$/.test(value)) this.searchOrder(value, { autoSelect: true });
      });
      const form = h('form', {
        class: 'search',
        onsubmit: (e) => { e.preventDefault(); this.searchOrder(this.input.value, { autoSelect: true }); },
      }, this.input, h('button', { class: 'btn primary', type: 'submit', text: 'Find' }));

      this.suggestEl = h('div', { class: 'chips' });
      this.resultsEl = h('div', { class: 'results' });
      this.chatLog = h('div', { class: 'chat-log' });
      this.renderSuggestions();
      this.renderResults();
      this.renderChatLog();

      return h('div', { class: 'side' },
        h('div', { class: 'order-panel' },
          h('div', { class: 'section-title' },
            'Order folder',
            h('span', { class: 'spacer' }),
            h('button', { class: 'btn small ghost', text: '↻ Rescan folders', title: `Read ${base.name} again`, onclick: () => this.rescanBase() })),
          form,
          this.suggestEl,
          this.resultsEl),
        h('div', { class: 'section-title log-title', text: `Chat messages (${this.chat.texts.length})` }),
        this.chatLog);
    }

    /** Order numbers in the chat text that match an existing order folder. */
    orderSuggestions() {
      const ids = this.session.folderIds;
      const found = [];
      for (const m of this.chat.texts) {
        for (const hit of folders.findOrderIdsInText(m.text)) {
          if (ids.has(hit.digits) && !found.includes(hit.digits)) found.push(hit.digits);
        }
      }
      return found;
    }

    renderSuggestions() {
      const found = this.orderSuggestions();
      this.suggestEl.replaceChildren(...(found.length
        ? ['Found in chat:', ...found.map((d) => h('button', { class: 'chip', type: 'button', text: d, onclick: () => this.searchOrder(d, { autoSelect: true }) }))]
        : []));
    }

    async searchOrder(query, { autoSelect }) {
      const v = this.view;
      if (!v || v.busy || v.saved) return;
      this.notice(null);
      const base = this.session.base;
      const digits = folders.orderQueryToDigits(query);
      v.query = String(query).trim();
      if (this.input.value.trim() !== v.query) this.input.value = v.query;
      v.selected = null;
      v.armedUntil = 0;
      v.digits = digits;
      if (!digits) {
        v.matches = [];
        v.message = 'Type the 4-digit order number (or a full OD… / Amazon order id).';
      } else {
        v.matches = base.folders
          .filter((f) => f.ids.includes(digits))
          .map((folder) => ({ folder, report: folders.matchReportEntries(base.report, folder.name, digits), stats: null }));
        v.message = v.matches.length ? '' : `No order folder with -${digits} in ${base.name}.`;
        if (autoSelect && v.matches.length === 1) v.selected = v.matches[0];
      }
      this.renderResults();
      this.renderFooter();

      const token = {};
      v.searchToken = token;
      await Promise.all(v.matches.map(async (m) => {
        try {
          m.stats = await folders.folderStats(m.folder.handle);
        } catch (_) {
          m.stats = null;
        }
      }));
      if (this.view !== v || v.searchToken !== token) return;
      this.renderResults();
      this.renderFooter();
    }

    renderResults() {
      const v = this.view;
      const base = this.session.base;
      const nodes = [];
      if (v.message) nodes.push(h('div', { class: 'hint warn', text: v.message }));
      if (v.matches.length > 1) {
        nodes.push(h('div', { class: 'hint warn', text: `${v.matches.length} folders use ${v.digits} – pick the right buyer:` }));
      }
      for (const m of v.matches) nodes.push(this.buildFolderCard(m));
      if (!v.matches.length && !v.message) {
        nodes.push(h('div', {
          class: 'hint',
          text: `Type the order number to find its folder · ${fmt.count(base.folders.length, 'folder')} in ${base.name}${
            base.hasReport ? ` · ${fmt.count(base.report.length, 'order')} in Flipkart_Orders_Report.txt` : ' · no Flipkart_Orders_Report.txt'}`,
        }));
      }
      this.resultsEl.replaceChildren(...nodes);
    }

    buildFolderCard(m) {
      const v = this.view;
      const selected = v.selected === m;
      let filesText = '';
      if (m.stats) filesText = m.stats.files ? `${fmt.count(m.stats.files, 'file')} already inside` : 'empty folder';
      const card = h('button', {
        class: `folder-card${selected ? ' selected' : ''}`,
        type: 'button',
        onclick: () => {
          if (v.busy || v.saved) return;
          v.selected = m;
          v.armedUntil = 0;
          this.notice(null);
          this.renderResults();
          this.renderFooter();
        },
      }, h('span', { class: 'fc-head' },
        h('span', { class: 'fc-radio', text: selected ? '◉' : '○' }),
        h('span', { class: 'fc-name', text: m.folder.name }),
        h('span', { class: `fc-files${m.stats && m.stats.files ? ' has' : ''}`, text: filesText })));

      if (m.report) {
        for (const e of m.report.entries) {
          const many = Number(e.quantity) > 1;
          card.append(h('span', { class: 'fc-entry' }, h('span', { class: 'fc-grid' },
            h('span', { class: 'k', text: 'Order ID' }), h('span', { class: 'v', text: e.order_id }),
            h('span', { class: 'k', text: 'Buyer' }), h('span', { class: 'v', text: e.buyer_name }),
            h('span', { class: 'k', text: 'Quantity' }), h('span', { class: `v${many ? ' qty-many' : ''}`, text: e.quantity || '–' }),
            h('span', { class: 'k', text: 'Product' }), h('span', { class: 'v', text: e.product || '–' }),
            h('span', { class: 'k', text: 'Processed' }), h('span', { class: 'v', text: e.date || '–' }))));
          if (m.report.how === 'name') card.append(h('span', { class: 'fc-note', text: 'Flipkart_Orders_Report.txtrow matched by buyer name' }));
          if (m.report.how === 'digits') {
            card.append(h('span', { class: 'fc-note warn', text: '⚠ The Flipkart_Orders_Report.txtbuyer name differs from this folder name – check before saving' }));
          }
        }
      } else {
        const base = this.session.base;
        card.append(h('span', {
          class: 'fc-note',
          text: base.hasReport ? 'Not in Flipkart_Orders_Report.txt(Amazon or manually created folder)' : `No Flipkart_Orders_Report.txtin ${base.name}`,
        }));
      }
      return card;
    }

    renderChatLog() {
      const ids = this.session.folderIds;
      const nodes = [];
      let lastDay = '';
      for (const m of this.chat.texts) {
        const day = fmt.day(m.t);
        if (day !== lastDay) {
          nodes.push(h('div', { class: 'day', text: day }));
          lastDay = day;
        }
        const bubble = h('div', { class: `msg${m.fromMe ? ' me' : ''}` });
        if (m.label) bubble.append(h('span', { class: 'label', text: m.label }));
        if (m.text) bubble.append(...this.highlightOrderIds(m.text, ids));
        bubble.append(h('span', { class: 'time', text: `${m.fromMe ? 'You' : 'Customer'} · ${fmt.time(m.t)}` }));
        nodes.push(bubble);
      }
      if (!nodes.length) nodes.push(h('div', { class: 'empty', text: 'No text messages in this chat.' }));
      this.chatLog.replaceChildren(...nodes);
    }

    /** Text with clickable order numbers (only those that have a folder). */
    highlightOrderIds(text, ids) {
      const out = [];
      let pos = 0;
      for (const hit of folders.findOrderIdsInText(text)) {
        if (!ids.has(hit.digits)) continue;
        if (hit.index > pos) out.push(text.slice(pos, hit.index));
        out.push(h('button', {
          class: 'oid', type: 'button', text: hit.raw, title: `Find order folder ${hit.digits}`,
          onclick: () => this.searchOrder(hit.digits, { autoSelect: true }),
        }));
        pos = hit.index + hit.length;
      }
      if (pos < text.length) out.push(text.slice(pos));
      return out;
    }

    async rescanBase() {
      const s = this.session;
      const v = this.view;
      if (!s || !v || v.busy || v.saved) return;
      try {
        s.base = await folders.scanBaseFolder(s.base.handle);
        s.folderIds = new Set(s.base.folders.flatMap((f) => f.ids));
        if (this.view !== v) return;
        this.renderSuggestions();
        this.renderChatLog();
        if (v.query) await this.searchOrder(v.query, { autoSelect: true });
        else this.renderResults();
        this.notice('info', `Read ${s.base.name} again: ${fmt.count(s.base.folders.length, 'order folder')}.`);
      } catch (err) {
        this.notice('error', `Could not read the base folder: ${wa.errorText(err)}`);
      }
    }

    // ── Footer and actions ────────────────────────────────────────────────────

    buildFooter() {
      this.noticeEl = h('div', { class: 'notice hidden' });
      this.footerSummary = h('div', { class: 'save-summary' });
      this.btnSkip = h('button', {
        class: 'btn ghost big', text: 'Skip Chat Only', title: 'Leave this chat archived and untouched', onclick: () => this.onSkipOnly(),
      });
      this.btnUnread = h('button', {
        class: 'btn amber big', text: 'Skip Chat & Mark as Unread', title: 'Leave it archived, marked unread to check later', onclick: () => this.onSkipUnread(),
      });
      this.btnSave = h('button', { class: 'btn primary big', onclick: () => this.onSave() });
      return h('div', { class: 'g-footer' }, this.noticeEl, this.footerSummary, this.btnSkip, this.btnUnread, this.btnSave);
    }

    renderFooter() {
      const v = this.view;
      const chat = this.chat;
      if (!v) return;
      const ok = chat.items.filter((i) => i.ready);
      const toSave = ok.filter((i) => !i.excluded);
      const images = toSave.filter((i) => i.kind === 'image').length;
      const excluded = ok.length - toSave.length;
      const failed = chat.items.length - ok.length;

      const parts = [];
      if (v.selected) {
        const e = v.selected.report && v.selected.report.entries[0];
        parts.push(`Save ${fmt.count(toSave.length, 'file')} (${fmt.count(images, 'image')}, ${fmt.count(toSave.length - images, 'document')}) into `);
        parts.push(h('span', { class: 'target', text: v.selected.folder.name }));
        if (e) parts.push(` · ${e.buyer_name} · Qty ${e.quantity}${e.product ? ` · ${e.product}` : ''}`);
      } else {
        parts.push(h('span', { class: 'none', text: 'Type the order number on the right and select its folder to save this chat.' }));
      }
      const extra = [excluded ? `${excluded} excluded` : '', failed ? `${failed} failed – not saved` : ''].filter(Boolean).join(' · ');
      if (extra) parts.push(h('div', { class: 'muted', text: extra }));
      this.footerSummary.replaceChildren(...parts);

      const locked = !!v.busy || !!v.saved;
      const armed = v.armedUntil > Date.now();
      this.btnSave.disabled = locked || !v.selected || !toSave.length;
      this.btnUnread.disabled = locked;
      this.btnSkip.disabled = locked;
      this.btnSave.classList.toggle('armed', armed && !locked);
      if (v.busy === 'save') this.btnSave.textContent = 'Saving…';
      else if (armed) this.btnSave.textContent = '⚠ Click again to confirm save';
      else this.btnSave.textContent = '💾 Save Images & Unarchive Chat';
      this.btnUnread.textContent = v.busy === 'unread' ? 'Marking unread…' : 'Skip Chat & Mark as Unread';
    }

    notice(kind, text, actions = []) {
      if (!this.view || !this.noticeEl) return;
      if (!kind) {
        this.noticeEl.className = 'notice hidden';
        this.noticeEl.replaceChildren();
        return;
      }
      this.noticeEl.className = `notice ${kind}`;
      this.noticeEl.replaceChildren(
        h('span', { class: 'text', text }),
        ...actions.map((a) => h('button', { class: 'btn small', type: 'button', text: a.text, onclick: a.onClick })));
    }

    async onSave() {
      const v = this.view;
      const chat = this.chat;
      if (!v || v.busy || v.saved || v.checking) return;
      if (!v.selected) {
        this.notice('warn', 'Select the order folder first.');
        return;
      }
      const items = chat.items.filter((i) => i.ready && !i.excluded);
      if (!items.length) {
        this.notice('warn', 'Nothing to save – every file is excluded or failed.');
        return;
      }

      // Set synchronously so a double click cannot start a second save.
      v.checking = true;
      try {
        // Asking for write access again needs this click, so it happens before anything else.
        let granted = false;
        try {
          granted = await folders.ensureWritePermission(this.session.base.handle);
        } catch (err) {
          this.notice('error', `Cannot get write access to ${this.session.base.name}: ${wa.errorText(err)}`);
          return;
        }
        if (!granted) {
          this.notice('error', `Writing to ${this.session.base.name} was not allowed. Click Save again and choose "Allow".`);
          return;
        }

        if (v.armedUntil <= Date.now()) {
          const warnings = [];
          const failed = chat.items.filter((i) => !i.ready).length;
          if (failed) warnings.push(`${fmt.count(failed, 'file')} failed to download and will NOT be saved`);
          if (v.selected.stats && v.selected.stats.files) {
            warnings.push(`${v.selected.folder.name} already has ${fmt.count(v.selected.stats.files, 'file')}`);
          }
          if (warnings.length) {
            v.armedUntil = Date.now() + CONFIRM_MS;
            this.notice('warn', `${warnings.join(' · ')}. Click Save again to confirm.`);
            this.renderFooter();
            setTimeout(() => { if (this.view === v) this.renderFooter(); }, CONFIRM_MS + 100);
            return;
          }
        }
        v.armedUntil = 0;
        v.busy = 'save';
      } finally {
        v.checking = false;
      }

      this.renderFooter();
      const target = v.selected.folder;
      let files;
      try {
        // Disk-backed files from the temp folder; their data is streamed while writing.
        files = [];
        for (const i of items) files.push({ name: folders.buildFileName(i), blob: await this.fileOf(chat, i) });
      } catch (err) {
        v.busy = '';
        this.renderFooter();
        this.notice('error', `Cannot read the downloaded files from the temp folder: ${wa.errorText(err)}. The chat was not unarchived.`);
        return;
      }
      this.notice('info', `Saving 0/${files.length} into ${target.name}…`);
      let saved;
      try {
        saved = await folders.saveFiles(target.handle, files, (n, total) => this.notice('info', `Saving ${n}/${total} into ${target.name}…`));
      } catch (err) {
        v.busy = '';
        this.renderFooter();
        this.notice('error', `Save failed: ${wa.errorText(err)}. The chat was not unarchived.`);
        return;
      }
      v.saved = { folder: target.name, files: saved.length };
      await this.unarchiveAndNext();
    }

    async unarchiveAndNext() {
      const v = this.view;
      const chat = this.chat;
      v.busy = 'save';
      this.renderFooter();
      this.notice('info', `Saved ${fmt.count(v.saved.files, 'file')} into ${v.saved.folder}. Unarchiving the chat…`);
      try {
        await wa.unarchive(chat.id);
      } catch (err) {
        v.busy = '';
        this.renderFooter();
        this.notice('error', `Saved ${fmt.count(v.saved.files, 'file')} into ${v.saved.folder}, but unarchiving failed: ${wa.errorText(err)}`, [
          { text: 'Retry unarchive', onClick: () => this.unarchiveAndNext() },
          { text: 'Continue (chat stays archived)', onClick: () => this.finishChat({ action: 'saved', folder: v.saved.folder, files: v.saved.files, note: 'still archived' }) },
        ]);
        return;
      }
      this.finishChat({ action: 'saved', folder: v.saved.folder, files: v.saved.files });
    }

    async onSkipUnread() {
      const v = this.view;
      if (!v || v.busy || v.saved) return;
      v.busy = 'unread';
      this.renderFooter();
      this.notice('info', 'Marking the chat as unread…');
      try {
        await wa.markUnread(this.chat.id);
      } catch (err) {
        v.busy = '';
        this.renderFooter();
        this.notice('error', `Could not mark the chat as unread: ${wa.errorText(err)}`, [
            { text: 'Retry', onClick: () => this.onSkipUnread() },
          { text: 'Skip without marking', onClick: () => this.finishChat({ action: 'skipped', note: 'mark as unread failed' }) },
        ]);
        return;
      }
      this.finishChat({ action: 'unread' });
    }

    onSkipOnly() {
      const v = this.view;
      if (!v || v.busy || v.saved) return;
      this.finishChat({ action: 'skipped' });
    }

    finishChat(outcome) {
      const s = this.session;
      const chat = this.chat;
      chat.outcome = outcome;
      s.stats[outcome.action] += 1;
      if (outcome.files) s.stats.files += outcome.files;
      this.lightbox.close();
      this.view = null;
      this.releaseChat(chat);
      s.index += 1;
      if (s.index < s.chats.length) {
        this.renderChat();
      } else {
        s.phase = 'summary';
        if (s.tempRoot) { // every chat is done: remove the run's temp folder too
          s.tempRoot = null;
          this.queueCleanup(() => folders.removeTempSession(s.tempHandle), 'temp folder');
        }
        this.renderSummary();
      }
    }

    // ── Summary ───────────────────────────────────────────────────────────────

    renderSummary() {
      const s = this.session;
      const label = { saved: 'Saved & unarchived', unread: 'Skipped · marked unread', skipped: 'Skipped' };
      const rows = s.chats.map((c, i) => {
        const o = c.outcome || {};
        return h('tr', {},
          h('td', { text: String(i + 1) }),
          h('td', { text: chatLabel(c) }),
          h('td', { text: String(c.items.length) }),
          h('td', { text: label[o.action] || '–' }),
          h('td', { text: o.folder || '' }),
          h('td', { text: o.files ? String(o.files) : '' }),
          h('td', { text: o.note || '' }));
      });
const remaining = Math.max(0, (s.totalArchived || s.chats.length) - s.chats.length);
      this.showCard(
        h('h2', { text: remaining ? `Batch done (${s.chats.length} of ${s.totalArchived} archived chats)` : 'All archived chats are done' }),
        h('div', {
          class: 'muted',
          text: `Saved ${fmt.count(s.stats.saved, 'chat')} (${fmt.count(s.stats.files, 'file')}) · marked unread ${s.stats.unread} · skipped ${s.stats.skipped} · temp files deleted from ${s.tempHandle.name}`
            + (remaining ? ` · ${fmt.count(remaining, 'archived chat')} remaining` : ''),
        }),
        h('div', { class: 'table-wrap' },
          h('table', {},
            h('thead', {}, h('tr', {}, ...['#', 'Chat', 'Media', 'Result', 'Folder', 'Files', 'Note'].map((t) => h('th', { text: t })))),
            h('tbody', {}, ...rows))),
        h('div', { class: 'card-actions' },
          h('button', { class: remaining ? 'btn ghost' : 'btn primary', text: 'Close', onclick: () => { this.endSession(); this.hideOverlay(); } }),
          remaining ? h('button', { class: 'btn primary', text: 'Process next batch', onclick: () => this.startProcess(true) }) : null));
      this.refreshLauncher();
    }
  }

  const start = () => { window[APP_KEY] = new App(); };
  if (document.body) start();
  else document.addEventListener('DOMContentLoaded', start, { once: true });
})();