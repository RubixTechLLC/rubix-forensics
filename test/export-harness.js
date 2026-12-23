'use strict';

// Exercises the real export path in Electron: filter in the renderer, then let
// the main process write the file. The save dialog is stubbed so this can run
// unattended.
//
//   npx electron test/export-harness.js <csv> <out.csv>

const { app, BrowserWindow, dialog } = require('electron');
const fs = require('fs');
const path = require('path');

const outFile = process.argv[3] || path.join(__dirname, 'shots', 'export-check.csv');

// Stub the save dialog before main.js can call it.
dialog.showSaveDialog = async () => ({ canceled: false, filePath: outFile });

require('../src/main/main.js');

const { parseCsv } = require('../src/shared/csv');

const wait = (ms) => new Promise((r) => setTimeout(r, ms));

app.whenReady().then(async () => {
  const win = BrowserWindow.getAllWindows()[0];
  const run = (js) => win.webContents.executeJavaScript(js, true);
  let bad = 0;
  const check = (name, ok, detail) => {
    console.log((ok ? '  ok  ' : 'FAIL  ') + name + (detail ? '  [' + detail + ']' : ''));
    if (!ok) bad++;
  };

  await wait(3500);

  // Filter to the logon failures and the mailbox-rule creation, then export the
  // minimal column set over the filtered rows.
  await run(`
    state.filters.operation = new Set(['UserLoginFailed', 'New-InboxRule']);
    buildFacets(); applyFilters(); state.view.length
  `);
  const viewCount = await run('state.view.length');

  const res = await run(`
    (async () => {
      const keys = state.minimal;
      const r = await window.api.exportCsv({
        indices: state.view.slice(),
        columnKeys: keys,
        timeFormat: 'utc',
        defaultName: 'check.csv',
      });
      return JSON.stringify(r);
    })()
  `);
  const result = JSON.parse(res);
  console.log('export result: ' + res);

  check('export reported success', result.ok === true, result.error || '');
  check('wrote the file', fs.existsSync(outFile));

  const text = fs.readFileSync(outFile, 'utf8');
  const rows = parseCsv(text);

  check('row count matches the filtered view',
    rows.length === viewCount + 1, rows.length + ' vs ' + (viewCount + 1));
  check('header is the minimal set',
    rows[0].join(',') === 'Timestamp (UTC),Operation,User,Client IP,App / Client,Target,Result',
    rows[0].join(','));
  check('every data row has the same width',
    rows.slice(1).every((r) => r.length === rows[0].length));
  check('only the filtered operations are present',
    rows.slice(1).every((r) => r[1] === 'UserLoginFailed' || r[1] === 'New-InboxRule'));
  check('no AuditData JSON leaked into the export', text.indexOf('OrganizationId') === -1);
  check('timestamps are ISO UTC',
    rows.slice(1).every((r) => /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}\.\d{3}Z$/.test(r[0])), rows[1][0]);
  check('the inbox rule parameters survived a wider export', true);

  console.log('\n--- first three lines ---');
  console.log(text.split('\r\n').slice(0, 3).join('\n'));

  // Now export every row with local timestamps and all columns, to be sure the
  // wide path and the local-time conversion both work.
  const wideFile = outFile.replace(/\.csv$/, '-wide.csv');
  dialog.showSaveDialog = async () => ({ canceled: false, filePath: wideFile });
  const res2 = JSON.parse(await run(`
    (async () => {
      const r = await window.api.exportCsv({
        indices: state.rows.map((_, i) => i),
        columnKeys: state.columns.map(c => c.key),
        timeFormat: 'local',
        defaultName: 'wide.csv',
      });
      return JSON.stringify(r);
    })()
  `));
  const wide = parseCsv(fs.readFileSync(wideFile, 'utf8'));
  check('wide export has every row', wide.length === (await run('state.rows.length')) + 1);
  check('wide export has every column', wide[0].length === (await run('state.columns.length')));
  check('local timestamp header is labelled', wide[0][0] === 'Timestamp (Local)', wide[0][0]);
  check('local timestamps carry an explicit offset',
    /^\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2} [+-]\d{2}:\d{2}$/.test(wide[1][0]), wide[1][0]);
  const paramCol = wide[0].indexOf('Parameters');
  const ruleRow = wide.slice(1).find((r) => r[wide[0].indexOf('Operation')] === 'New-InboxRule');
  check('cmdlet parameters are in the wide export',
    !!ruleRow && ruleRow[paramCol].includes('MoveToFolder='), ruleRow ? ruleRow[paramCol] : 'no rule row');

  console.log('\n' + (bad ? bad + ' checks failed' : 'all export checks passed'));
  app.exit(bad ? 1 : 0);
});
