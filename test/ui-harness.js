'use strict';

// Drives the real app in Electron and saves screenshots, so the UI can be
// checked without a human clicking through it.
//
//   npx electron test/ui-harness.js <csv> <out-dir>

const { app, BrowserWindow } = require('electron');
const fs = require('fs');
const path = require('path');

require('../src/main/main.js'); // registers the IPC handlers and opens the window

const outDir = process.argv[3] || path.join(__dirname, 'shots');
fs.mkdirSync(outDir, { recursive: true });

const wait = (ms) => new Promise((r) => setTimeout(r, ms));

async function shoot(win, name) {
  const img = await win.capturePage();
  const file = path.join(outDir, name + '.png');
  fs.writeFileSync(file, img.toPNG());
  console.log('shot: ' + file);
}

/** Run an expression in the page and return its value. */
async function run(win, js) {
  return win.webContents.executeJavaScript(js, true);
}

app.whenReady().then(async () => {
  const win = BrowserWindow.getAllWindows()[0];
  if (!win) {
    console.error('no window');
    app.exit(1);
    return;
  }

  const errors = [];
  win.webContents.on('console-message', (e, level, message) => {
    if (level >= 2) errors.push(message);
  });
  win.webContents.on('render-process-gone', (e, d) => {
    errors.push('renderer gone: ' + JSON.stringify(d));
  });

  await wait(3500); // load + parse + first render

  const loaded = await run(win, 'JSON.stringify({rows: state.rows.length, view: state.view.length, cols: state.visible, sort: state.sortKey})');
  console.log('loaded: ' + loaded);
  await shoot(win, '01-loaded');

  // Facet filter: click the UserLoginFailed checkbox path directly.
  await run(win, `
    state.filters.operation = new Set(['UserLoginFailed', 'New-InboxRule']);
    applyFilters(); buildFacets(); 'ok'
  `);
  await wait(400);
  const filtered = await run(win, 'state.view.length');
  console.log('filtered to: ' + filtered);
  await shoot(win, '02-facet-filter');

  // Row detail pane.
  await run(win, 'selectRow(state.view[0])');
  await wait(600);
  const detail = await run(win, 'document.querySelectorAll("#detail-fields .dfield").length');
  console.log('detail fields: ' + detail);
  await shoot(win, '03-detail');

  // Raw JSON tab.
  await run(win, 'document.querySelector(\'.tab[data-tab="json"]\').click(); 1');
  await wait(300);
  await shoot(win, '04-detail-json');

  // Free-text search across all fields.
  await run(win, `
    state.filters = {}; state.search = 'activesync';
    document.getElementById('search').value = 'activesync';
    applyFilters(); buildFacets(); 'ok'
  `);
  await wait(400);
  const searched = await run(win, 'state.view.length');
  console.log('search hits: ' + searched);
  await shoot(win, '05-search');

  // Time range.
  await run(win, `
    state.search=''; document.getElementById('search').value='';
    state.timeFrom = Date.parse('2026-09-23T00:00:00Z');
    state.timeTo = Date.parse('2026-09-23T23:59:59Z');
    applyFilters(); 'ok'
  `);
  await wait(400);
  console.log('time filtered: ' + (await run(win, 'state.view.length')));
  await shoot(win, '06-time-range');

  // Column chooser and export dialog.
  await run(win, 'clearFilters(); openColumnsModal(); 1');
  await wait(400);
  await shoot(win, '07-columns');
  await run(win, 'document.getElementById("columns-modal").hidden = true; openExportModal(); 1');
  await wait(400);
  await shoot(win, '08-export');

  // Scroll to the end of the virtualised list.
  await run(win, `
    document.getElementById('export-modal').hidden = true;
    const s = document.getElementById('scroller');
    s.scrollTop = s.scrollHeight; renderRows(false); 'ok'
  `);
  await wait(400);
  const lastRow = await run(win, 'document.querySelectorAll(".tr").length');
  console.log('rendered row nodes at bottom: ' + lastRow);
  await shoot(win, '09-scrolled');

  // Local-time toggle.
  await run(win, 'document.getElementById("tz-local").click(); 1');
  await wait(400);
  const firstCell = await run(win, 'document.querySelector(".tr .td").textContent');
  console.log('first timestamp cell (local): ' + firstCell);
  await shoot(win, '10-local-time');

  console.log('console errors: ' + (errors.length ? '\n  ' + errors.join('\n  ') : 'none'));
  app.exit(errors.length ? 2 : 0);
});
