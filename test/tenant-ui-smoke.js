'use strict';

// Opens the real window and walks the tenant screen without a Microsoft 365
// connection. A CSV is not required.
//
//   npx electron test/tenant-ui-smoke.js

const { app, BrowserWindow } = require('electron');
const fs = require('fs');
const path = require('path');

require('../src/main/main.js');

const shot = path.join(__dirname, 'shots', '14-tenant.png');
const wait = (ms) => new Promise((r) => setTimeout(r, ms));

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
  win.webContents.on('console-message', function (event, level, message) {
    const text = message || (event && event.message) || '';
    const severity = level != null ? level : (event && event.level);
    if (Number(severity) >= 3 && text) errors.push(String(text));
  });

  for (let i = 0; i < 40; i++) {
    const ready = await run(win, 'Boolean(document.getElementById("welcome-tenant"))');
    if (ready) break;
    await wait(250);
  }

  const brand = await run(win, 'document.querySelector("#welcome h1").textContent');
  if (brand !== 'Rubix Forensics') {
    console.error('welcome heading is ' + brand);
    app.exit(1);
    return;
  }

  await run(win, 'document.getElementById("welcome-tenant").click()');
  await wait(300);
  const opened = await run(win, `JSON.stringify({
    tenant: !document.getElementById("tenant").hidden,
    welcome: document.getElementById("welcome").hidden,
    refresh: Boolean(document.getElementById("mbx-refresh")),
    trace: Boolean(document.getElementById("trace-search")),
    ediscovery: Boolean(document.getElementById("mbx-ediscovery")),
    inactive: Boolean(document.getElementById("mbx-inactive"))
  })`);
  const state = JSON.parse(opened);
  if (!state.tenant || !state.welcome || !state.refresh || !state.trace || !state.ediscovery || !state.inactive) {
    console.error('tenant screen did not open: ' + opened);
    app.exit(1);
    return;
  }

  await run(win, 'document.getElementById("mbx-refresh").click()');
  let refreshStatus = '';
  for (let i = 0; i < 30; i++) {
    await wait(200);
    refreshStatus = await run(win, 'document.getElementById("tenant-status").textContent');
    if (/Connect to the tenant first/.test(refreshStatus)) break;
  }
  if (!/Connect to the tenant first/.test(refreshStatus)) {
    console.error('refresh without a connection: ' + refreshStatus);
    app.exit(1);
    return;
  }

  await run(win, 'document.getElementById("tab-trace").click()');
  await wait(200);
  const traceVisible = await run(win, '!document.getElementById("view-trace").hidden && document.getElementById("trace-start").value !== ""');
  if (!traceVisible) {
    console.error('message trace form did not open with a default range');
    app.exit(1);
    return;
  }

  // Search and collect: the query preview is built by the shared module through
  // preload, so a wrong wiring shows up here as the wrong KQL rather than at
  // the point a Purview case has already been created.
  await run(win, 'document.getElementById("tab-search").click()');
  await wait(200);
  const searchState = await run(win, `(() => {
    const fire = (id, type) => document.getElementById(id).dispatchEvent(new Event(type));
    const preview = document.getElementById('search-preview');
    document.getElementById('search-terms').value = 'Jane Roe\\nDr. Roe\\nDr. Vance';
    fire('search-terms', 'input');
    const terms = preview.textContent;
    document.getElementById('search-mode').value = 'people';
    fire('search-mode', 'change');
    document.getElementById('search-people').value = 'ada@contoso.com';
    document.getElementById('search-keyword').value = 'Roe';
    fire('search-keyword', 'input');
    const people = preview.textContent;
    const keywordShown = !document.getElementById('search-keyword-wrap').hidden;
    document.getElementById('search-mode').value = 'terms';
    fire('search-mode', 'change');
    return JSON.stringify({
      visible: !document.getElementById('view-search').hidden,
      terms,
      people,
      keywordShown,
    });
  })()`);
  const search = JSON.parse(searchState);
  if (!search.visible || !search.keywordShown) {
    console.error('search screen did not open: ' + searchState);
    app.exit(1);
    return;
  }
  if (search.terms !== '"Jane Roe" OR "Dr. Roe" OR "Dr. Vance"') {
    console.error('terms query was ' + search.terms);
    app.exit(1);
    return;
  }
  if (search.people !== '(participants:"ada@contoso.com") AND "Roe"') {
    console.error('correspondence query was ' + search.people);
    app.exit(1);
    return;
  }

  // A hold policy has to name its mailboxes, so it refuses an empty list
  // instead of creating an empty case in Purview.
  await run(win, 'document.getElementById("search-hold").click()');
  await wait(100);
  const holdScope = await run(win, `JSON.stringify({
    status: document.getElementById('tenant-search-status').textContent,
    closed: document.getElementById('qhold-modal').hidden
  })`);
  const scope = JSON.parse(holdScope);
  if (!scope.closed || !/Load the mailbox list/.test(scope.status)) {
    console.error('query hold with no mailboxes loaded: ' + holdScope);
    app.exit(1);
    return;
  }

  await run(win, 'document.getElementById("search-continue").click()');
  await wait(100);
  const resumeStatus = await run(win, 'document.getElementById("tenant-search-status").textContent');
  if (!/name of the eDiscovery case/.test(resumeStatus)) {
    console.error('resume without a case name: ' + resumeStatus);
    app.exit(1);
    return;
  }

  // Matter: holds have to be planned before collections, so that nothing can
  // be deleted between preserving and exporting.
  await run(win, 'document.getElementById("tab-matter").click()');
  await wait(200);
  const matterState = await run(win, `(() => {
    const set = function (id, value) {
      var el = document.getElementById(id);
      el.value = value;
      el.dispatchEvent(new Event('input'));
    };
    set('matter-name', 'Smoke matter');
    set('matter-mailboxes', 'person@contoso.com');
    set('matter-hold-keyword', 'Roe');
    set('matter-terms', 'Jane Roe\\nDr. Roe');
    document.getElementById('step-export-terms-keyword').checked = true;
    set('matter-terms-keyword', 'Roe');
    renderMatterPlan();
    return JSON.stringify({
      visible: !document.getElementById('view-matter').hidden,
      phases: matter.steps.map(function (s) { return s.phase; }),
      labels: matter.steps.map(function (s) { return s.label; }),
      errors: matter.steps.map(function (s) { return s.error; }).filter(Boolean),
      holdQuery: (matter.steps[1] || {}).detail || '',
      dateNote: document.getElementById('matter-date-note').textContent,
      usesCustodians: matter.steps.some(function (st) { return /custodian/i.test(st.label); }),
      narrowed: (matter.steps[4] || {}).detail || '',
    });
  })()`);
  const plan = JSON.parse(matterState);
  if (!plan.visible) {
    console.error('matter screen did not open: ' + matterState);
    app.exit(1);
    return;
  }
  if (plan.phases.join(',') !== 'Preservation,Preservation,Collection,Collection,Collection') {
    console.error('matter steps ran out of order: ' + plan.phases.join(','));
    app.exit(1);
    return;
  }
  // Names given without mailboxes are matched as text and narrowed by the
  // keyword, not resolved to senders and recipients.
  if (plan.narrowed.indexOf('("Jane Roe" OR "Dr. Roe") AND "Roe"') !== 0) {
    console.error('narrowed term search was ' + plan.narrowed);
    app.exit(1);
    return;
  }
  // No step may route through a Purview custodian: a custodian has to resolve
  // to a user, so a shared or disabled mailbox could not be held that way.
  if (plan.usesCustodians) {
    console.error('a matter step still uses a custodian: ' + plan.labels.join(', '));
    app.exit(1);
    return;
  }
  // Both date fields blank has to mean no restriction, not an empty clause.
  if (!/No date restriction/.test(plan.dateNote)) {
    console.error('blank dates did not read as unrestricted: ' + plan.dateNote);
    app.exit(1);
    return;
  }
  // No mailbox list is loaded, so the org-wide hold must say so rather than
  // quietly placing a hold that covers nothing.
  if (!plan.errors.some((e) => /Load the mailbox list/.test(e))) {
    console.error('org-wide hold did not require a mailbox list: ' + matterState);
    app.exit(1);
    return;
  }

  await run(win, 'document.getElementById("matter-report").click()');
  await wait(100);
  const reportStatus = await run(win, 'document.getElementById("tenant-status").textContent');
  if (!/Run the matter before saving/.test(reportStatus)) {
    console.error('report saved without a run: ' + reportStatus);
    app.exit(1);
    return;
  }

  await run(win, 'document.getElementById("tab-mailboxes").click()');
  await wait(100);
  await run(win, 'document.getElementById("mbx-ediscovery").click()');
  const holdPrompt = await run(win, 'document.getElementById("tenant-status").textContent');
  if (!/Select at least one mailbox/.test(holdPrompt)) {
    console.error('ediscovery hold without a selection: ' + holdPrompt);
    app.exit(1);
    return;
  }
  const holdClosed = await run(win, 'document.getElementById("ediscovery-modal").hidden');
  if (!holdClosed) {
    console.error('ediscovery dialog opened with nothing selected');
    app.exit(1);
    return;
  }

  await run(win, 'document.getElementById("tenant-settings").click()');
  await wait(200);
  const dialogOpen = await run(win, '!document.getElementById("tenant-conn-modal").hidden && document.getElementById("conn-client") !== null');
  if (!dialogOpen) {
    console.error('connection dialog did not open');
    app.exit(1);
    return;
  }

  fs.mkdirSync(path.dirname(shot), { recursive: true });
  const image = await win.capturePage();
  fs.writeFileSync(shot, image.toPNG());
  console.log('shot: ' + shot);

  await run(win, 'document.getElementById("conn-cancel").click(); document.getElementById("tenant-back").click()');
  await wait(200);
  const back = await run(win, 'document.getElementById("tenant").hidden && !document.getElementById("welcome").hidden');
  if (!back) {
    console.error('back did not return to the start screen');
    app.exit(1);
    return;
  }

  const updateText = await run(win, `(async () => {
    if (!window.Updater || !document.getElementById('update-modal')) return 'missing';
    await window.Updater.check();
    return document.getElementById('update-status').textContent || '';
  })()`);
  if (!/development run/.test(String(updateText))) {
    console.error('update check did not report a development run: ' + updateText);
    app.exit(1);
    return;
  }
  await run(win, 'document.getElementById("update-close").click()');
  const reportHidden = await run(win, 'document.getElementById("report-modal").hidden === true');
  if (!reportHidden) {
    console.error('report dialog opened on its own');
    app.exit(1);
    return;
  }

  const realErrors = errors.filter((line) => !/Autofill|electron|devtools/i.test(line));
  if (realErrors.length) {
    console.error(realErrors.join('\n'));
    app.exit(1);
    return;
  }
  console.log('tenant ui ok');
  app.exit(0);
});
