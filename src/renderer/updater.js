'use strict';

/*
 * Update dialog. The Hub check, download, and install run in the main process.
 * This file only shows the state those events report.
 */

const Updater = (() => {
  const els = {};
  let state = 'idle';
  let available = null;

  function init() {
    els.modal = document.getElementById('update-modal');
    if (!els.modal) return;
    els.current = document.getElementById('update-current');
    els.status = document.getElementById('update-status');
    els.notes = document.getElementById('update-notes');
    els.progress = document.getElementById('update-progress');
    els.bar = document.getElementById('update-bar');
    els.close = document.getElementById('update-close');
    els.action = document.getElementById('update-action');

    els.close.addEventListener('click', close);
    els.action.addEventListener('click', onAction);

    window.api.onUpdate('checking', () => setState('checking', 'Checking for updates…'));
    window.api.onUpdate('available', (info) => setAvailable(info));
    window.api.onUpdate('not-available', () => setState('up-to-date', 'You are up to date.'));
    window.api.onUpdate('progress', (p) => setProgress(p));
    window.api.onUpdate('downloaded', (info) => setDownloaded(info));
    window.api.onUpdate('error', (e) => setState('error', 'Update error: ' + ((e && e.message) || 'unknown')));

    window.api.appInfo().then((info) => {
      if (els.current && info && info.version) els.current.textContent = 'You have version ' + info.version + '.';
    }).catch(() => {});
  }

  function open() { if (els.modal) els.modal.hidden = false; }
  function close() { if (els.modal) els.modal.hidden = true; }
  function isOpen() { return els.modal && !els.modal.hidden; }

  async function check() {
    if (!els.modal) return;
    open();
    setState('checking', 'Checking for updates…');
    const res = await window.api.checkForUpdates();
    if (res && !res.ok) {
      if (res.reason === 'dev') setState('info', 'Updates are delivered to installed builds only. This is a development run.');
      else if (res.reason === 'unavailable') setState('info', 'The updater is not available in this build.');
      else setState('error', 'Could not check for updates: ' + (res.message || 'unknown error'));
    }
  }

  function setState(next, message) {
    state = next;
    els.status.textContent = message;
    els.notes.hidden = true;
    els.progress.hidden = true;
    els.action.hidden = true;
  }

  function setAvailable(info) {
    available = info || {};
    state = 'available';
    els.status.textContent = 'Version ' + available.version + ' is available.';
    els.progress.hidden = true;
    if (available.releaseNotes) {
      els.notes.textContent = available.releaseNotes;
      els.notes.hidden = false;
    } else {
      els.notes.hidden = true;
    }
    els.action.textContent = 'Download update';
    els.action.disabled = false;
    els.action.hidden = false;
    if (!isOpen()) notify('Update available: version ' + available.version + '. Help, Check for Updates to install.');
  }

  function setProgress(p) {
    state = 'downloading';
    const pct = Math.max(0, Math.min(100, Math.round(p && p.percent || 0)));
    els.status.textContent = 'Downloading update… ' + pct + '%';
    els.notes.hidden = true;
    els.progress.hidden = false;
    els.bar.style.width = pct + '%';
    els.action.disabled = true;
    els.action.hidden = false;
  }

  function setDownloaded(info) {
    state = 'downloaded';
    els.status.textContent = ('Version ' + (info && info.version ? info.version : '') + ' is ready to install.').trim();
    els.progress.hidden = true;
    els.action.textContent = 'Restart & Install';
    els.action.disabled = false;
    els.action.hidden = false;
    if (!isOpen()) notify('Update downloaded. Restart to install.');
  }

  async function onAction() {
    if (state === 'available') {
      setProgress({ percent: 0 });
      const res = await window.api.downloadUpdate();
      if (res && !res.ok) setState('error', 'Download failed: ' + (res.message || 'unknown error'));
    } else if (state === 'downloaded') {
      els.action.disabled = true;
      await window.api.installUpdate();
    }
  }

  function notify(message) {
    const el = document.getElementById('toast');
    if (!el) return;
    el.textContent = message;
    el.className = 'toast';
    el.hidden = false;
    clearTimeout(notify._t);
    notify._t = setTimeout(() => { el.hidden = true; }, 7000);
  }

  return { init, check, open, close, isOpen };
})();

window.Updater = Updater;
Updater.init();
