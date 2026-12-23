'use strict';

/*
 * Online updates from the Rubix Hub generic feed baked into package.json.
 * The renderer never talks to the network. A missing electron-updater
 * reports "unavailable" instead of stopping the app.
 */

function scrubUpdateMessage(err) {
  const message = String((err && err.message) || err || 'Update failed');
  if (/sig=|token|key|secret|bearer/i.test(message)) return 'Update failed.';
  return message.slice(0, 300);
}

function createUpdater({ app, ipcMain, getSettings, broadcast }) {
  let autoUpdater = null;
  try {
    ({ autoUpdater } = require('electron-updater'));
    autoUpdater.autoDownload = false;
    autoUpdater.autoInstallOnAppQuit = true;
    // The Hub feed serves the latest build only, so a blockmap is not required.
    autoUpdater.disableDifferentialDownload = true;
    autoUpdater.logger = null;
  } catch {
    autoUpdater = null;
  }

  let wired = false;

  function wire() {
    if (!autoUpdater || wired) return;
    wired = true;
    autoUpdater.on('checking-for-update', () => broadcast('update:checking'));
    autoUpdater.on('update-available', (info) => broadcast('update:available', {
      version: info.version,
      releaseName: info.releaseName || null,
      releaseNotes: typeof info.releaseNotes === 'string' ? info.releaseNotes.slice(0, 4000) : null,
      releaseDate: info.releaseDate || null,
    }));
    autoUpdater.on('update-not-available', (info) => broadcast('update:not-available', {
      version: info ? info.version : null,
    }));
    autoUpdater.on('download-progress', (p) => broadcast('update:progress', {
      percent: p.percent, transferred: p.transferred, total: p.total, bytesPerSecond: p.bytesPerSecond,
    }));
    autoUpdater.on('update-downloaded', (info) => broadcast('update:downloaded', {
      version: info.version,
    }));
    autoUpdater.on('error', (err) => broadcast('update:error', { message: scrubUpdateMessage(err) }));
  }

  function unavailable() {
    if (!autoUpdater) return { ok: false, reason: 'unavailable' };
    if (!app.isPackaged) return { ok: false, reason: 'dev' };
    return null;
  }

  ipcMain.handle('update:check', async () => {
    const blocked = unavailable();
    if (blocked) return blocked;
    try {
      wire();
      const result = await autoUpdater.checkForUpdates();
      return { ok: true, version: result && result.updateInfo ? result.updateInfo.version : null };
    } catch (err) {
      return { ok: false, reason: 'error', message: scrubUpdateMessage(err) };
    }
  });

  ipcMain.handle('update:download', async () => {
    const blocked = unavailable();
    if (blocked) return blocked;
    try {
      wire();
      await autoUpdater.downloadUpdate();
      return { ok: true };
    } catch (err) {
      return { ok: false, message: scrubUpdateMessage(err) };
    }
  });

  ipcMain.handle('update:install', async () => {
    const blocked = unavailable();
    if (blocked) return blocked;
    setImmediate(() => autoUpdater.quitAndInstall(false, true));
    return { ok: true };
  });

  ipcMain.handle('app:info', async () => ({
    name: app.getName(),
    version: app.getVersion(),
  }));

  function scheduleLaunchCheck() {
    wire();
    let auto = true;
    try { auto = getSettings().autoCheck !== false; } catch { auto = true; }
    if (autoUpdater && app.isPackaged && auto) {
      setTimeout(() => { autoUpdater.checkForUpdates().catch(() => {}); }, 3000);
    }
  }

  return { scheduleLaunchCheck, scrubUpdateMessage };
}

module.exports = { createUpdater, scrubUpdateMessage };
