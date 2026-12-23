'use strict';

/*
 * Main-process side of App Telemetry. The ingest key stays in this process.
 * Renderers send an error's name, message, and stack, or a bug note, over IPC.
 *
 * The key comes from telemetry/generated-config.json, written at build time
 * from APPTELEMETRY_INGEST_KEY_PURVIEWLOGVIEWER. With no key the client is
 * off: nothing is sent, Report a bug is hidden, and nothing throws.
 */

const os = require('os');
const path = require('path');
const fs = require('fs');
const core = require('./core');

const startedAt = new Date();

function loadConfig(file = path.join(__dirname, 'generated-config.json')) {
  try {
    return JSON.parse(fs.readFileSync(file, 'utf8'));
  } catch {
    return {};
  }
}

/** Settings key for Send crash reports. Missing means on. */
const PREF_KEY = 'sendCrashReports';

function crashReportsEnabled(settings) {
  return !(settings && settings[PREF_KEY] === false);
}

function install({ app, ipcMain, config = loadConfig(), fetch = globalThis.fetch, getSettings = () => ({}), setSettings = () => ({}) }) {
  const environment = app.isPackaged ? 'production' : 'development';
  const client = core.createClient({ config: { release: app.getVersion(), ...config }, fetch, environment });
  const tags = { 'electron.version': process.versions.electron };

  const autoEnabled = () => {
    try { return crashReportsEnabled(getSettings()); } catch { return true; }
  };
  const sendFatal = (err, surface) => {
    if (!autoEnabled()) return Promise.resolve({ sent: false, reason: 'off' });
    return client.captureFatal(err, { surface, tags }).catch(() => ({ sent: false, reason: 'error' }));
  };

  // Observe without changing Electron's own handling of the exception.
  process.on('uncaughtExceptionMonitor', (err, origin) => {
    if (origin === 'unhandledRejection') return;
    sendFatal(err, 'main');
  });
  process.on('unhandledRejection', (reason) => {
    console.error('Unhandled rejection in main process:', reason && reason.message ? reason.message : 'rejected');
    sendFatal(reason, 'main');
  });

  app.on('render-process-gone', (_e, _contents, details) => {
    if (details && details.reason === 'clean-exit') return;
    sendFatal({ name: 'RenderProcessGone', message: `renderer ${details && details.reason} (exit ${details && details.exitCode})` }, 'renderer');
  });
  app.on('child-process-gone', (_e, details) => {
    if (!details || details.reason === 'clean-exit') return;
    sendFatal({ name: 'ChildProcessGone', message: `${details.type} ${details.reason} (exit ${details.exitCode})` }, 'main');
  });

  ipcMain.handle('telemetry:status', () => ({ enabled: client.enabled, crashReports: autoEnabled() }));

  ipcMain.handle('telemetry:renderer-error', (_e, info) => {
    if (!autoEnabled()) return { sent: false, reason: 'off' };
    const safe = info && typeof info === 'object' ? info : {};
    return client.captureFatal({
      name: String(safe.name || 'Error').slice(0, 200),
      message: String(safe.message || '').slice(0, 8000),
      stack: String(safe.stack || '').slice(0, 20000),
    }, { surface: 'renderer', tags });
  });

  ipcMain.handle('telemetry:report-bug', async (event, { whatHappened, includeScreenshot } = {}) => {
    if (!client.enabled) return { sent: false, reason: 'disabled' };
    let screenshot = null;
    let screenshotType = null;
    if (includeScreenshot) {
      // The renderer has already hidden the log, mailbox list, and dialogs.
      // Picture bytes are not scrubbed after this, so that hide is the control.
      try {
        let image = await event.sender.capturePage();
        const size = image.getSize();
        if (size.width > 1600) image = image.resize({ width: 1600 });
        screenshot = image.toPNG();
        screenshotType = 'image/png';
        if (screenshot.length > core.LIMITS.screenshotBytes) {
          screenshot = image.toJPEG(70);
          screenshotType = 'image/jpeg';
        }
        if (screenshot.length > core.LIMITS.screenshotBytes) screenshot = null;
      } catch {
        screenshot = null;
      }
    }
    return client.submitReport(
      { whatHappened: String(whatHappened || '').slice(0, core.LIMITS.whatHappened), screenshot, screenshotType },
      { system: core.systemSnapshot({ os, proc: process, startedAt }), tags },
    );
  });

  client.menuItem = () => ({
    label: 'Send Crash Reports',
    type: 'checkbox',
    visible: client.enabled,
    checked: autoEnabled(),
    click: (item) => { setSettings({ [PREF_KEY]: Boolean(item.checked) }); },
  });
  client.crashReportsEnabled = autoEnabled;
  return client;
}

module.exports = { install, loadConfig, crashReportsEnabled, PREF_KEY };
