'use strict';

const { app, BrowserWindow, dialog, ipcMain, Menu, shell, clipboard } = require('electron');
const fs = require('fs');
const path = require('path');

// Settings were stored under the original product name. Keep that folder so a
// display-name change does not drop the tenant connection or crash-report choice.
app.setPath('userData', path.join(app.getPath('appData'), 'Purview Log Viewer'));

const { loadFile, buildFacets } = require('./loader');
const { columnMeta, COLUMN_KEYS, COLUMNS, MINIMAL_EXPORT } = require('../shared/schema');
const { toCsv, parseCsv } = require('../shared/csv');
const { runDetections } = require('../shared/detections');
const { parseGeoFile } = require('../shared/ipinfo');
const { buildDigest } = require('../shared/openwebui');
const ai = require('./ai');
const appSettings = require('./app-settings');
require('./tenant').install();
const telemetry = require('../../telemetry/main').install({
  app,
  ipcMain,
  getSettings: () => appSettings.read(app),
  setSettings: (patch) => appSettings.write(app, patch),
});
const updates = require('./updates').createUpdater({
  app,
  ipcMain,
  getSettings: () => appSettings.read(app),
  broadcast(channel, payload) {
    if (mainWindow && !mainWindow.isDestroyed()) mainWindow.webContents.send(channel, payload);
  },
});

// The loaded document lives in the main process. The renderer gets the flat
// cell values for display and sends back row indices when it wants an export,
// so a large log is never copied across the IPC boundary twice.
let doc = null;
let mainWindow = null;
// IP coordinates, when the user has supplied a file. There is no network
// access here, so without one the travel rules cannot measure distance.
let geoTable = null;

function createWindow() {
  mainWindow = new BrowserWindow({
    width: 1500,
    height: 950,
    minWidth: 900,
    minHeight: 600,
    backgroundColor: '#12151b',
    show: false,
    title: 'Rubix Forensics',
    webPreferences: {
      preload: path.join(__dirname, 'preload.js'),
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: false,
      spellcheck: false,
    },
  });

  mainWindow.loadFile(path.join(__dirname, '..', 'renderer', 'index.html'));
  mainWindow.once('ready-to-show', () => mainWindow.show());
  mainWindow.on('closed', () => {
    mainWindow = null;
  });

  // This app only ever shows its own local UI.
  mainWindow.webContents.setWindowOpenHandler(() => ({ action: 'deny' }));
  mainWindow.webContents.on('will-navigate', (e) => e.preventDefault());
}

function buildMenu() {
  const isMac = process.platform === 'darwin';
  const template = [
    ...(isMac ? [{ role: 'appMenu' }] : []),
    {
      label: '&File',
      submenu: [
        {
          label: 'Open CSV…',
          accelerator: 'CmdOrCtrl+O',
          click: () => promptOpen(),
        },
        {
          label: 'Tenant Tools',
          accelerator: 'CmdOrCtrl+Shift+T',
          click: () => mainWindow && mainWindow.webContents.send('menu:tenant'),
        },
        {
          label: 'Tenant Connection…',
          click: () => mainWindow && mainWindow.webContents.send('menu:tenant-connection'),
        },
        {
          label: 'Export Filtered CSV…',
          accelerator: 'CmdOrCtrl+E',
          click: () => mainWindow && mainWindow.webContents.send('menu:export'),
        },
        {
          label: 'Export Findings…',
          click: () => mainWindow && mainWindow.webContents.send('menu:export-findings'),
        },
        {
          label: 'Export Client IP List…',
          click: () => mainWindow && mainWindow.webContents.send('menu:export-ips'),
        },
        { type: 'separator' },
        {
          label: 'Load IP Geolocation…',
          click: () => mainWindow && mainWindow.webContents.send('menu:load-geo'),
        },
        { type: 'separator' },
        {
          label: 'Open WebUI Settings…',
          click: () => mainWindow && mainWindow.webContents.send('menu:ai-settings'),
        },
        { type: 'separator' },
        {
          label: 'Close File',
          accelerator: 'CmdOrCtrl+W',
          click: () => {
            doc = null;
            if (mainWindow) mainWindow.webContents.send('menu:close-file');
          },
        },
        { type: 'separator' },
        isMac ? { role: 'close' } : { role: 'quit' },
      ],
    },
    {
      label: '&Edit',
      submenu: [
        { role: 'copy' },
        { role: 'selectAll' },
        { type: 'separator' },
        {
          label: 'Find',
          accelerator: 'CmdOrCtrl+F',
          click: () => mainWindow && mainWindow.webContents.send('menu:focus-search'),
        },
        {
          label: 'Clear All Filters',
          accelerator: 'CmdOrCtrl+Shift+X',
          click: () => mainWindow && mainWindow.webContents.send('menu:clear-filters'),
        },
        { type: 'separator' },
        {
          label: 'Detections',
          accelerator: 'CmdOrCtrl+D',
          click: () => mainWindow && mainWindow.webContents.send('menu:detections'),
        },
        { type: 'separator' },
        {
          label: 'Ask Open WebUI…',
          accelerator: 'CmdOrCtrl+Shift+A',
          click: () => mainWindow && mainWindow.webContents.send('menu:ask'),
        },
      ],
    },
    {
      label: '&View',
      submenu: [
        { role: 'reload' },
        { role: 'toggleDevTools' },
        { type: 'separator' },
        { role: 'resetZoom' },
        { role: 'zoomIn' },
        { role: 'zoomOut' },
        { type: 'separator' },
        { role: 'togglefullscreen' },
      ],
    },
    {
      label: '&Help',
      submenu: [
        {
          label: 'Check for Updates…',
          click: () => mainWindow && mainWindow.webContents.send('menu:check-updates'),
        },
        {
          label: 'Report a Bug…',
          visible: telemetry.enabled,
          click: () => mainWindow && mainWindow.webContents.send('menu:report-bug'),
        },
        telemetry.menuItem(),
        {
          label: 'Check for updates at startup',
          type: 'checkbox',
          checked: appSettings.read(app).autoCheck !== false,
          click: (item) => appSettings.write(app, { autoCheck: Boolean(item.checked) }),
        },
      ],
    },
  ];
  Menu.setApplicationMenu(Menu.buildFromTemplate(template));
}

async function promptOpen() {
  if (!mainWindow) return;
  const result = await dialog.showOpenDialog(mainWindow, {
    title: 'Open Purview audit log CSV',
    properties: ['openFile'],
    filters: [
      { name: 'CSV', extensions: ['csv'] },
      { name: 'All Files', extensions: ['*'] },
    ],
  });
  if (result.canceled || !result.filePaths.length) return;
  mainWindow.webContents.send('menu:open-path', result.filePaths[0]);
}

// ------------------------------------------------------------------ IPC

ipcMain.handle('columns', () => columnMeta());

ipcMain.handle('minimal-columns', () => MINIMAL_EXPORT.slice());

ipcMain.handle('open-dialog', async () => {
  if (!mainWindow) return null;
  const result = await dialog.showOpenDialog(mainWindow, {
    title: 'Open Purview audit log CSV',
    properties: ['openFile'],
    filters: [
      { name: 'CSV', extensions: ['csv'] },
      { name: 'All Files', extensions: ['*'] },
    ],
  });
  return result.canceled || !result.filePaths.length ? null : result.filePaths[0];
});

ipcMain.handle('load', async (event, filePath) => {
  try {
    const loaded = await loadFile(filePath, (p) => {
      if (mainWindow) mainWindow.webContents.send('load:progress', p);
    });
    doc = loaded;
    computeDetections();
    if (mainWindow) mainWindow.setTitle(loaded.meta.name + ' — Rubix Forensics');
    return {
      ok: true,
      meta: loaded.meta,
      rows: loaded.rows,
      facets: buildFacets(loaded.rows),
    };
  } catch (e) {
    return { ok: false, error: e.message };
  }
});

/** Full detail for one row: flattened fields plus the original AuditData JSON. */
ipcMain.handle('row-detail', (event, index) => {
  if (!doc || index < 0 || index >= doc.rows.length) return null;
  const values = doc.rows[index];
  const fields = COLUMNS.map((col, i) => ({ key: col.key, label: col.label, value: values[i] }))
    .filter((f) => f.value !== '');
  let json = doc.rawAuditData[index] || '';
  try {
    json = JSON.stringify(JSON.parse(json), null, 2);
  } catch (e) {
    // leave the raw text as-is if it is not parseable
  }
  return { index, fields, json };
});

ipcMain.handle('copy', (event, text) => {
  clipboard.writeText(String(text == null ? '' : text));
  return true;
});

/**
 * Write the selected rows and columns to a new CSV.
 * @param {{indices:number[], columnKeys:string[], timeFormat:string, defaultName:string}} req
 */
ipcMain.handle('export', async (event, req) => {
  if (!doc) return { ok: false, error: 'No file is open.' };
  if (!mainWindow) return { ok: false, error: 'No window.' };

  const keys = (req.columnKeys && req.columnKeys.length) ? req.columnKeys : MINIMAL_EXPORT;
  const colIdx = keys.map((k) => COLUMN_KEYS.indexOf(k)).filter((i) => i >= 0);
  if (!colIdx.length) return { ok: false, error: 'No valid columns selected.' };

  const save = await dialog.showSaveDialog(mainWindow, {
    title: 'Export filtered CSV',
    defaultPath: path.join(path.dirname(doc.meta.path), req.defaultName || 'audit-export.csv'),
    filters: [{ name: 'CSV', extensions: ['csv'] }],
  });
  if (save.canceled || !save.filePath) return { ok: false, canceled: true };

  const tsIdx = COLUMN_KEYS.indexOf('timestamp');
  const useLocal = req.timeFormat === 'local';

  const header = colIdx.map((i) => (i === tsIdx && useLocal ? 'Timestamp (Local)' : COLUMNS[i].label));
  const out = [];
  for (const rowIndex of req.indices) {
    const row = doc.rows[rowIndex];
    if (!row) continue;
    out.push(colIdx.map((i) => {
      const v = row[i];
      if (i === tsIdx && useLocal && v) {
        const d = new Date(v);
        if (!Number.isNaN(d.getTime())) return formatLocal(d);
      }
      return v;
    }));
  }

  try {
    fs.writeFileSync(save.filePath, toCsv(header, out), 'utf8');
  } catch (e) {
    return { ok: false, error: 'Could not write file: ' + e.message };
  }
  return { ok: true, filePath: save.filePath, rowCount: out.length, columnCount: colIdx.length };
});

/** Re-run the detections over the loaded document. */
function computeDetections() {
  if (!doc) return null;
  const getAuditData = (i) => {
    try {
      return JSON.parse(doc.rawAuditData[i]);
    } catch (e) {
      return null;
    }
  };
  doc.detections = runDetections(doc.rows, getAuditData, { geo: geoTable });
  return doc.detections;
}

ipcMain.handle('detections', () => (doc ? doc.detections : null));

/**
 * Load IP coordinates from a file the user chooses, then re-run the detections
 * so the travel rules can measure real distances.
 */
ipcMain.handle('load-geo', async () => {
  if (!mainWindow) return { ok: false, error: 'No window.' };
  const result = await dialog.showOpenDialog(mainWindow, {
    title: 'Load IP geolocation (CSV or JSON with ip, latitude, longitude)',
    properties: ['openFile'],
    filters: [
      { name: 'Geolocation data', extensions: ['csv', 'json'] },
      { name: 'All Files', extensions: ['*'] },
    ],
  });
  if (result.canceled || !result.filePaths.length) return { ok: false, canceled: true };

  const filePath = result.filePaths[0];
  try {
    const table = parseGeoFile(fs.readFileSync(filePath, 'utf8'), parseCsv);
    if (!table.count) {
      return {
        ok: false,
        error: 'No usable entries in ' + path.basename(filePath) + '. ' +
          'Each row needs an ip (or network/cidr) plus latitude and longitude.',
      };
    }
    table.source = path.basename(filePath);
    geoTable = table;
  } catch (e) {
    return { ok: false, error: 'Could not read ' + path.basename(filePath) + ': ' + e.message };
  }

  const detections = computeDetections();
  return { ok: true, entries: geoTable.count, source: geoTable.source, detections };
});

ipcMain.handle('clear-geo', () => {
  geoTable = null;
  return { ok: true, detections: computeDetections() };
});

/** Write the findings themselves out, for a report or a ticket. */
ipcMain.handle('export-findings', async () => {
  if (!doc || !doc.detections) return { ok: false, error: 'No file is open.' };
  if (!mainWindow) return { ok: false, error: 'No window.' };

  const save = await dialog.showSaveDialog(mainWindow, {
    title: 'Export findings',
    defaultPath: path.join(path.dirname(doc.meta.path),
      doc.meta.name.replace(/\.csv$/i, '') + '-findings.csv'),
    filters: [{ name: 'CSV', extensions: ['csv'] }],
  });
  if (save.canceled || !save.filePath) return { ok: false, canceled: true };

  const header = ['Severity', 'Detection', 'Title', 'User', 'First seen (UTC)',
    'Last seen (UTC)', 'Records', 'Summary', 'Evidence'];
  const out = doc.detections.findings.map((f) => [
    f.severity,
    f.ruleLabel,
    f.title,
    f.user,
    f.firstSeen,
    f.lastSeen,
    String(f.rowIndices.length),
    f.summary,
    f.evidence.map((e) => e.label + ': ' + e.value).join(' | '),
  ]);

  try {
    fs.writeFileSync(save.filePath, toCsv(header, out), 'utf8');
  } catch (e) {
    return { ok: false, error: 'Could not write file: ' + e.message };
  }
  return { ok: true, filePath: save.filePath, rowCount: out.length };
});

/**
 * Write the distinct client addresses out for enrichment. The result has the
 * column names the geolocation loader expects, so adding latitude and longitude
 * columns and loading it back is all that is needed for travel analysis.
 */
ipcMain.handle('export-ip-list', async () => {
  if (!doc) return { ok: false, error: 'No file is open.' };
  if (!mainWindow) return { ok: false, error: 'No window.' };

  const save = await dialog.showSaveDialog(mainWindow, {
    title: 'Export client IP list for enrichment',
    defaultPath: path.join(path.dirname(doc.meta.path),
      doc.meta.name.replace(/\.csv$/i, '') + '-ips.csv'),
    filters: [{ name: 'CSV', extensions: ['csv'] }],
  });
  if (save.canceled || !save.filePath) return { ok: false, canceled: true };

  const ipIdx = COLUMN_KEYS.indexOf('clientIp');
  const userIdx = COLUMN_KEYS.indexOf('userId');
  const appIdx = COLUMN_KEYS.indexOf('app');
  const tsIdx = COLUMN_KEYS.indexOf('timestamp');

  const seen = new Map();
  for (const row of doc.rows) {
    const addr = row[ipIdx];
    if (!addr) continue;
    if (!seen.has(addr)) {
      seen.set(addr, { events: 0, users: new Set(), apps: new Set(), first: '', last: '' });
    }
    const e = seen.get(addr);
    e.events++;
    if (row[userIdx]) e.users.add(row[userIdx]);
    if (row[appIdx]) e.apps.add(row[appIdx]);
    const t = row[tsIdx];
    if (t && (!e.first || t < e.first)) e.first = t;
    if (t && (!e.last || t > e.last)) e.last = t;
  }

  const excluded = new Map();
  if (doc.detections) {
    for (const x of doc.detections.excludedIps) excluded.set(x.addr, x.reason);
  }

  const header = ['ip', 'events', 'users', 'apps', 'first_seen', 'last_seen',
    'classification', 'latitude', 'longitude', 'city', 'region', 'country'];
  const out = [...seen.entries()]
    .sort((a, b) => b[1].events - a[1].events)
    .map(([addr, e]) => [
      addr,
      String(e.events),
      [...e.users].join('; '),
      [...e.apps].join('; '),
      e.first,
      e.last,
      excluded.has(addr) ? 'service — ' + excluded.get(addr) : 'user',
      '', '', '', '', '',
    ]);

  try {
    fs.writeFileSync(save.filePath, toCsv(header, out), 'utf8');
  } catch (e) {
    return { ok: false, error: 'Could not write file: ' + e.message };
  }
  return { ok: true, filePath: save.filePath, rowCount: out.length };
});

ipcMain.handle('show-in-folder', (event, filePath) => {
  if (filePath) shell.showItemInFolder(filePath);
  return true;
});

ipcMain.handle('ai-settings-get', () => ai.publicSettings(ai.readSettings()));

ipcMain.handle('ai-settings-save', (event, input) => {
  try {
    return { ok: true, settings: ai.saveSettings(input || {}) };
  } catch (e) {
    return { ok: false, error: e.message };
  }
});

ipcMain.handle('ai-test', async () => {
  try {
    const text = await ai.complete('Reply with the single word ok.');
    return { ok: true, text };
  } catch (e) {
    return { ok: false, error: e.message };
  }
});

ipcMain.handle('ai-ask', async (event, req) => {
  if (!doc) return { ok: false, error: 'Open a CSV before asking about it.' };
  try {
    const colIndex = {};
    COLUMN_KEYS.forEach((key, index) => { colIndex[key] = index; });
    const indices = req && Array.isArray(req.indices) ? req.indices : [];
    const digest = buildDigest(doc.rows, colIndex, indices, req && req.question);
    const text = await ai.complete(digest.prompt);
    return { ok: true, text, note: digest.note, filtered: digest.filtered, included: digest.included };
  } catch (e) {
    return { ok: false, error: e.message };
  }
});

/** "2026-09-22 11:27:10 -04:00" — sortable, and explicit about the offset. */
function formatLocal(d) {
  const pad = (n, w = 2) => String(Math.abs(n)).padStart(w, '0');
  const off = -d.getTimezoneOffset();
  const sign = off >= 0 ? '+' : '-';
  return (
    d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' + pad(d.getDate()) + ' ' +
    pad(d.getHours()) + ':' + pad(d.getMinutes()) + ':' + pad(d.getSeconds()) + ' ' +
    sign + pad(Math.floor(Math.abs(off) / 60)) + ':' + pad(Math.abs(off) % 60)
  );
}

// ------------------------------------------------------------------ app

// A path passed on the command line (or via "Open with") opens on launch.
function fileFromArgv(argv) {
  const args = argv.slice(app.isPackaged ? 1 : 2);
  for (const a of args) {
    if (a.startsWith('-')) continue;
    if (/\.csv$/i.test(a) && fs.existsSync(a)) return path.resolve(a);
  }
  return null;
}

let pendingOpen = null;

if (!app.requestSingleInstanceLock()) {
  app.quit();
} else {
  app.on('second-instance', (event, argv) => {
    const f = fileFromArgv(argv);
    if (mainWindow) {
      if (mainWindow.isMinimized()) mainWindow.restore();
      mainWindow.focus();
      if (f) mainWindow.webContents.send('menu:open-path', f);
    }
  });

  app.whenReady().then(() => {
    pendingOpen = fileFromArgv(process.argv);
    buildMenu();
    createWindow();
    updates.scheduleLaunchCheck();

    app.on('activate', () => {
      if (BrowserWindow.getAllWindows().length === 0) createWindow();
    });
  });
}

app.on('open-file', (event, filePath) => {
  event.preventDefault();
  if (mainWindow) mainWindow.webContents.send('menu:open-path', filePath);
  else pendingOpen = filePath;
});

ipcMain.handle('pending-open', () => {
  const p = pendingOpen;
  pendingOpen = null;
  return p;
});

app.on('window-all-closed', () => {
  if (process.platform !== 'darwin') app.quit();
});
