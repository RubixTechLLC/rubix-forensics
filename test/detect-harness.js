'use strict';

// Drives the detections panel in the real app: opens a log, screenshots the
// findings, loads a geolocation file, and checks that "show records" filters the
// table to exactly the rows behind a finding.
//
//   npx electron test/detect-harness.js <csv> [geo.csv]

const { app, BrowserWindow, dialog } = require('electron');
const fs = require('fs');
const path = require('path');

const geoFile = process.argv[3] || '';
const outDir = path.join(__dirname, 'shots');
fs.mkdirSync(outDir, { recursive: true });

// Stub the geolocation picker so this can run unattended.
const realOpen = dialog.showOpenDialog;
dialog.showOpenDialog = async (win, opts) => {
  if (opts && /geolocation/i.test(opts.title || '')) {
    return geoFile ? { canceled: false, filePaths: [geoFile] } : { canceled: true, filePaths: [] };
  }
  return realOpen.call(dialog, win, opts);
};

require('../src/main/main.js');

const wait = (ms) => new Promise((r) => setTimeout(r, ms));

app.whenReady().then(async () => {
  const win = BrowserWindow.getAllWindows()[0];
  const run = (js) => win.webContents.executeJavaScript(js, true);
  const shoot = async (name) => {
    fs.writeFileSync(path.join(outDir, name + '.png'), (await win.capturePage()).toPNG());
    console.log('shot: ' + name);
  };

  let bad = 0;
  const check = (name, ok, detail) => {
    console.log((ok ? '  ok  ' : 'FAIL  ') + name + (detail ? '  [' + detail + ']' : ''));
    if (!ok) bad++;
  };
  const errors = [];
  win.webContents.on('console-message', (e, level, message) => {
    if (level >= 2) errors.push(message);
  });

  await wait(3500);

  const summary = JSON.parse(await run('JSON.stringify(state.detections.counts)'));
  const total = await run('state.detections.total');
  console.log('findings without geo: ' + total + ' ' + JSON.stringify(summary));
  check('detections ran on load', total > 0);
  check('badge is showing', !(await run('document.getElementById("detections-badge").hidden')));

  await run('openDetections(); 1');
  await wait(500);
  await shoot('11-detections');

  const cards = await run('document.querySelectorAll("#detections-list .finding").length');
  check('every finding is rendered', cards === total, cards + ' of ' + total);
  check('geolocation warning is shown while none is loaded',
    /No IP coordinates/.test(await run('document.getElementById("geo-status").textContent')));

  // Severity tab.
  await run('state.detectSeverity = "high"; renderDetections(); 1');
  await wait(300);
  const highCards = await run('document.querySelectorAll("#detections-list .finding").length');
  check('severity tab filters the list', highCards === summary.high, highCards + ' vs ' + summary.high);
  await run('state.detectSeverity = "all"; renderDetections(); 1');

  // "Show records" must filter the table to exactly that finding's rows.
  const expected = await run('state.detections.findings[0].rowIndices.length');
  await run('showFindingRecords(state.detections.findings[0]); 1');
  await wait(600);
  const viewed = await run('state.view.length');
  check('show records filters the table to the finding', viewed === expected, viewed + ' vs ' + expected);
  check('a removable chip appears for it',
    /RULE-|TRAVEL-|NET-|CONC-|FWD-/.test(await run('document.getElementById("active-filters").textContent')));
  await shoot('12-finding-records');

  // Clearing filters must restore the full set.
  await run('clearFilters(); 1');
  await wait(400);
  check('clearing filters drops the record filter',
    (await run('state.view.length')) === (await run('state.rows.length')));

  if (geoFile) {
    await run('openDetections(); 1');
    await wait(300);
    await run('loadGeoFile(); 1');
    await wait(1500);
    const geoLoaded = await run('state.detections.geo.loaded');
    check('geolocation loaded', geoLoaded === true);
    const travel = await run(`state.detections.findings.filter(f => f.rule === 'impossible-travel').length`);
    check('impossible travel is detected once coordinates exist', travel > 0, String(travel));
    console.log('findings with geo: ' + (await run('state.detections.total')) + ' ' +
      (await run('JSON.stringify(state.detections.counts)')));
    await wait(300);
    await shoot('13-detections-geo');

    const titles = JSON.parse(await run(
      `JSON.stringify(state.detections.findings.filter(f => f.rule === 'impossible-travel').map(f => f.title))`));
    titles.forEach((t) => console.log('    travel: ' + t));
  }

  console.log('\nconsole errors: ' + (errors.length ? '\n  ' + errors.join('\n  ') : 'none'));
  console.log(bad || errors.length ? (bad + ' checks failed, ' + errors.length + ' console errors') : 'all detection UI checks passed');
  app.exit(bad || errors.length ? 1 : 0);
});
