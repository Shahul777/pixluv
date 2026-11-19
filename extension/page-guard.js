(() => {
  'use strict';

  window.WPPConfig = Object.assign({}, window.WPPConfig, {
    disableGoogleAnalytics: true, // WA-JS reports usage to Google Analytics unless disabled
    deviceName: false,            // never rename the linked device
    syncAllStatus: false,         // no extra status sync traffic
  });

  const guard = { active: false, host: null, onKey: null };
  Object.defineProperty(window, Symbol.for('waOrderMedia.guard'), { value: guard });

  const fromOverlay = (e) => guard.host !== null && e.composedPath().includes(guard.host);

  function onKeyboard(e) {
    if (!guard.active) return;
    e.stopImmediatePropagation();
    // Focus is somewhere in WhatsApp's page: don't let the key type into it.
    if (!fromOverlay(e)) e.preventDefault();
    if (typeof guard.onKey === 'function') {
      try {
        guard.onKey(e);
      } catch (err) {
        console.error('[Order Media Placer] key handler failed', err);
      }
    }
  }

  function onClipboard(e) {
    if (!guard.active) return;
    e.stopImmediatePropagation();
    if (!fromOverlay(e)) e.preventDefault();
  }

  function onDrag(e) {
    if (!guard.active) return;
    e.stopImmediatePropagation();
    e.preventDefault(); // a drop must never reach WhatsApp's "send file" handler
  }

  for (const type of ['keydown', 'keyup', 'keypress']) window.addEventListener(type, onKeyboard, true);
  for (const type of ['paste', 'copy', 'cut']) window.addEventListener(type, onClipboard, true);
  for (const type of ['dragenter', 'dragover', 'drop']) window.addEventListener(type, onDrag, true);
})();