'use strict';

// Tenant screen. The audit-log view stays in memory behind it.

const $t = (id) => document.getElementById(id);

const tenant = {
  mailboxes: [],
  selected: new Set(),
  traces: [],
  traceSelected: -1,
  holdEnabled: true,
};

const RENDER_LIMIT = 400;

function esc(s) {
  return String(s == null ? '' : s).replace(/[&<>"']/g, (c) => (
    { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]
  ));
}

let statusBase = '';
let statusAt = 0;
let statusTimer = 0;
let searchBase = '';
let searchAt = 0;
let searchTimer = 0;
let activityTimer = 0;
const activity = {
  token: 0,
  caseName: '',
  note: '',
  download: null,
  pending: false,
};

function checkedAgo(ms) {
  const seconds = Math.max(0, Math.round(ms / 1000));
  if (seconds < 5) return 'just now';
  if (seconds < 60) return seconds + ' seconds ago';
  const minutes = Math.floor(seconds / 60);
  const rest = seconds % 60;
  return minutes + 'm ' + rest + 's ago';
}

function withLastCheck(base, ago) {
  let body = base;
  const old = body.match(/^([\s\S]*?): running(?: \((\d+)%\))?$/);
  if (old) {
    const reported = old[2] == null ? 'no progress percent yet' : old[2] + '%';
    body = old[1] + ' is running.\n' +
      'Purview answered the status check and reports ' + reported + '.\n' +
      'The check is healthy. A long stay at 0% is normal. The file is saved when the export finishes.';
  }
  if (body.indexOf(' is running') === -1) return body;
  return body.replace(/\nLast checked [^\n]+/, '') + '\nLast checked ' + ago + '.';
}

function paintStatus() {
  const el = $t('tenant-status');
  if (!statusBase) {
    el.textContent = '';
    return;
  }
  const text = withLastCheck(statusBase, checkedAgo(Date.now() - statusAt));
  el.textContent = text;
  const running = text.indexOf(' is running') !== -1;
  if (running && !statusTimer) statusTimer = setInterval(paintStatus, 1000);
  if (!running && statusTimer) {
    clearInterval(statusTimer);
    statusTimer = 0;
  }
}

function setStatus(text, isError) {
  const el = $t('tenant-status');
  el.className = 'tenant-status' + (isError ? ' error' : '');
  statusBase = text || '';
  statusAt = Date.now();
  paintStatus();
}

function paintSearch() {
  const el = $t('tenant-search-status');
  if (!searchBase) {
    el.textContent = '';
    el.hidden = true;
  } else {
    el.hidden = false;
    el.textContent = withLastCheck(searchBase, checkedAgo(Date.now() - searchAt));
  }
  paintActivityNote();
  const running = el.textContent.indexOf(' is running') !== -1;
  if (running && !searchTimer) searchTimer = setInterval(paintSearch, 1000);
  if (!running && searchTimer) {
    clearInterval(searchTimer);
    searchTimer = 0;
  }
}

function showPackageSize(summary) {
  const el = $t('search-size');
  if (!el) return;
  const text = String(summary || '').trim();
  el.hidden = !text;
  el.textContent = text ? 'Package ' + text : '';
}

function setSearchStatus(text, isError) {
  const el = $t('tenant-search-status');
  el.className = 'tenant-status' + (isError ? ' error' : '');
  searchBase = text || '';
  searchAt = Date.now();
  noteLiveStatus(text, isError);
  paintSearch();
}

function showCancelForIdle() {
  if (busyDepth !== 0) return;
  const holdText = $t('tenant-status').textContent;
  const searchText = $t('tenant-search-status').textContent;
  const running = holdText.indexOf(' is running') !== -1 || holdText.indexOf(': running') !== -1 ||
    searchText.indexOf(' is running') !== -1 || searchText.indexOf(': running') !== -1;
  $t('tenant-cancel').hidden = !running;
}

let busyDepth = 0;

function setBusy(busy) {
  busyDepth += busy ? 1 : -1;
  if (busyDepth < 0) busyDepth = 0;
  const on = busyDepth > 0;
  const buttons = document.querySelectorAll('[data-tenant-action]');
  for (let i = 0; i < buttons.length; i++) buttons[i].disabled = on;
  $t('tenant-cancel').hidden = !on;
  $t('conn-go').disabled = on;
}

function showTenant() {
  $t('welcome').hidden = true;
  $t('app').hidden = true;
  $t('tenant').hidden = false;
  refreshStatus();
}

function leaveTenant() {
  $t('tenant').hidden = true;
  if (document.body.dataset.csv) $t('app').hidden = false;
  else $t('welcome').hidden = false;
}

const TENANT_TABS = ['mailboxes', 'search', 'matter', 'trace'];

function showTab(name) {
  const tab = TENANT_TABS.indexOf(name) === -1 ? 'mailboxes' : name;
  TENANT_TABS.forEach((item) => {
    $t('view-' + item).hidden = item !== tab;
    $t('tab-' + item).classList.toggle('active', item === tab);
  });
  watchActivity(tab === 'search');
}

function shortTime(iso) {
  if (!iso) return '';
  return String(iso).replace('T', ' ').replace(/\.\d+Z$/, 'Z');
}

function yesNo(value) {
  if (value === true) return 'Yes';
  if (value === false) return 'No';
  return '—';
}

function holdText(box) {
  if (box.holdEnabled === true) return 'On';
  if (box.holdEnabled === false) return 'Off';
  return '—';
}

function typeText(box) {
  const type = box.type || '—';
  return box.inactive ? type + ' · inactive' : type;
}

function filteredMailboxes() {
  const q = $t('mbx-search').value.trim().toLowerCase();
  if (!q) return tenant.mailboxes;
  return tenant.mailboxes.filter((box) => {
    const hay = (box.displayName + ' ' + box.email + ' ' + typeText(box) + ' ' + holdText(box)).toLowerCase();
    return hay.indexOf(q) !== -1;
  });
}

function renderMailboxes() {
  const rows = filteredMailboxes();
  const shown = rows.slice(0, RENDER_LIMIT);
  const body = $t('mbx-body');
  const html = shown.map((box) => {
    const key = box.email.toLowerCase();
    const on = box.holdEnabled === true;
    return '<tr data-email="' + esc(key) + '">' +
      '<td class="col-check"><input type="checkbox" data-check="1"' + (tenant.selected.has(key) ? ' checked' : '') + ' /></td>' +
      '<td title="' + esc(box.displayName) + '">' + esc(box.displayName) + '</td>' +
      '<td title="' + esc(box.email) + '">' + esc(box.email) + '</td>' +
      '<td>' + esc(typeText(box)) + '</td>' +
      '<td>' + yesNo(box.enabled) + '</td>' +
      '<td class="' + (on ? 'hold-on' : 'hold-off') + '">' + holdText(box) + '</td>' +
      '<td>' + esc(box.holdDuration || '') + '</td>' +
      '<td>' + esc(shortTime(box.holdSince)) + '</td>' +
      '<td title="' + esc(box.holdOwner) + '">' + esc(box.holdOwner) + '</td>' +
      '</tr>';
  }).join('');
  body.innerHTML = html;
  const all = $t('mbx-all');
  const selectedCount = rows.filter((box) => tenant.selected.has(box.email.toLowerCase())).length;
  all.checked = rows.length > 0 && selectedCount === rows.length;
  all.indeterminate = selectedCount > 0 && selectedCount < rows.length;
  const extra = rows.length > shown.length ? ' · showing ' + shown.length : '';
  const onHold = tenant.mailboxes.filter((box) => box.holdEnabled === true).length;
  const inactiveCount = tenant.mailboxes.filter((box) => box.inactive).length;
  $t('mbx-count').textContent = tenant.mailboxes.length
    ? rows.length + ' shown · ' + tenant.selected.size + ' selected · ' + onHold + ' on hold' +
      (inactiveCount ? ' · ' + inactiveCount + ' inactive' : '') + extra
    : '';
  // The search screen and the matter plan scope themselves to the same list.
  syncSearchFields();
  renderMatterPlan();
}

function selectedBoxes() {
  return tenant.mailboxes.filter((box) => tenant.selected.has(box.email.toLowerCase()));
}

function applyStatus(status) {
  if (!status) return;
  const who = status.account || (status.connected ? 'Connected' : 'Not connected');
  $t('tenant-account').textContent = who;
  const parts = [];
  if (status.tenant) parts.push(status.tenant);
  if (status.graph) parts.push('Graph');
  if (status.exchange) parts.push('Exchange');
  if (status.connected && !status.graph && !status.exchange) parts.push('session expired');
  $t('tenant-conn').textContent = parts.join(' · ');
  if (status.warning) setStatus(status.warning, true);
}

async function refreshStatus() {
  try {
    applyStatus(await window.api.tenantStatus());
  } catch (e) {
    setStatus(e.message, true);
  }
}

function fillConnection(status) {
  $t('conn-tenant').value = status.tenant || '';
  $t('conn-client').value = status.clientId || '';
  const mode = status.mode === 'secret' ? 'secret' : 'device';
  const radios = document.querySelectorAll('input[name="conn-mode"]');
  for (let i = 0; i < radios.length; i++) radios[i].checked = radios[i].value === mode;
  $t('conn-secret').value = '';
  $t('conn-clear').checked = false;
  $t('conn-clear-wrap').hidden = !status.hasSecret;
  $t('conn-secret').placeholder = status.hasSecret ? 'Saved — leave blank to keep it' : '';
  syncSecretField();
  $t('device-code-box').hidden = true;
  $t('conn-status').textContent = '';
}

function syncSecretField() {
  const selected = document.querySelector('input[name="conn-mode"]:checked');
  const secret = Boolean(selected && selected.value === 'secret');
  $t('conn-secret-wrap').hidden = !secret;
  $t('conn-clear-wrap').hidden = !secret || !$t('conn-secret').placeholder;
}

async function openConnection() {
  const status = await window.api.tenantStatus();
  fillConnection(status);
  $t('tenant-conn-modal').hidden = false;
  $t('conn-tenant').focus();
}

function connectionInput() {
  const mode = document.querySelector('input[name="conn-mode"]:checked').value;
  return {
    tenant: $t('conn-tenant').value,
    clientId: $t('conn-client').value,
    mode,
    secret: $t('conn-secret').value,
    clearSecret: $t('conn-clear').checked,
  };
}

function showDeviceCode(payload, messageId, codeId, urlId, boxId) {
  $t(boxId).hidden = false;
  $t(messageId).textContent = payload.message || '';
  $t(codeId).textContent = payload.userCode || '';
  $t(urlId).textContent = payload.verificationUrl || '';
}

async function openSetup() {
  const status = await window.api.tenantStatus();
  $t('setup-tenant').value = $t('conn-tenant').value.trim() || status.tenant || '';
  $t('setup-log').textContent = '';
  $t('setup-status').textContent = '';
  $t('setup-code-box').hidden = true;
  $t('setup-remove').hidden = !status.hasSetup;
  $t('tenant-conn-modal').hidden = true;
  $t('setup-modal').hidden = false;
  $t('setup-tenant').focus();
}

async function runSetup() {
  setBusy(true);
  $t('setup-status').textContent = '';
  $t('setup-code-box').hidden = true;
  try {
    const result = await window.api.tenantSetup({ tenant: $t('setup-tenant').value });
    if (result.status) {
      applyStatus(result.status);
      $t('setup-remove').hidden = !result.status.hasSetup;
    }
    if (!result.ok) {
      $t('setup-status').textContent = result.error;
      setStatus(result.error, true);
      return;
    }
    $t('setup-modal').hidden = true;
    setStatus(result.status && result.status.warning ? result.status.warning : 'Tenant setup finished.', Boolean(result.status && result.status.warning));
    await loadMailboxes();
  } finally {
    setBusy(false);
  }
}

async function removeSetup() {
  const accepted = window.confirm('Remove the Rubix Forensics app registration from this tenant? Litigation holds and eDiscovery cases stay in Purview.');
  if (!accepted) return;
  setBusy(true);
  $t('setup-status').textContent = '';
  $t('setup-code-box').hidden = true;
  try {
    const result = await window.api.tenantRemoveSetup();
    if (result.status) applyStatus(result.status);
    if (!result.ok) {
      $t('setup-status').textContent = result.error;
      setStatus(result.error, true);
      return;
    }
    fillConnection(result.status);
    $t('setup-remove').hidden = true;
    setStatus('Removed the Rubix Forensics app registration. Holds and eDiscovery cases were left in place.');
  } finally {
    setBusy(false);
  }
}

async function connect() {
  setBusy(true);
  $t('conn-status').textContent = '';
  $t('device-code-box').hidden = true;
  try {
    const saved = await window.api.tenantSave(connectionInput());
    if (!saved.ok) {
      $t('conn-status').textContent = saved.error;
      return;
    }
    setStatus('Connecting…');
    const result = await window.api.tenantConnect();
    if (result.status) applyStatus(result.status);
    if (!result.ok) {
      $t('conn-status').textContent = result.error;
      setStatus(result.error, true);
      return;
    }
    $t('tenant-conn-modal').hidden = true;
    setStatus(result.status && result.status.warning ? result.status.warning : 'Connected.', Boolean(result.status && result.status.warning));
    await loadMailboxes();
  } finally {
    setBusy(false);
  }
}

async function loadMailboxes() {
  setBusy(true);
  setStatus('Loading mailboxes…');
  try {
    const result = await window.api.tenantListMailboxes();
    if (!result.ok) {
      setStatus(result.error, true);
      return;
    }
    const inactive = tenant.mailboxes.filter((box) => box.inactive);
    tenant.mailboxes = result.mailboxes || [];
    const keep = new Set(tenant.mailboxes.map((box) => box.email.toLowerCase()));
    for (let i = 0; i < inactive.length; i++) {
      const key = inactive[i].email.toLowerCase();
      if (keep.has(key)) continue;
      tenant.mailboxes.push(inactive[i]);
      keep.add(key);
    }
    tenant.mailboxes.sort((a, b) => a.displayName.localeCompare(b.displayName) || a.email.localeCompare(b.email));
    tenant.selected.forEach((email) => { if (!keep.has(email)) tenant.selected.delete(email); });
    renderMailboxes();
    const keptInactive = tenant.mailboxes.length - (result.mailboxes || []).length;
    const loaded = (result.warning || ((result.mailboxes || []).length + ' mailboxes.')) +
      (keptInactive > 0 ? ' ' + keptInactive + ' inactive mailboxes stay in the list.' : '');
    setStatus(loaded, Boolean(result.warning));
  } finally {
    setBusy(false);
  }
}

function openHold(enabled) {
  const boxes = selectedBoxes();
  if (!boxes.length) {
    setStatus('Select at least one mailbox.', true);
    return;
  }
  tenant.holdEnabled = enabled;
  $t('hold-title').textContent = enabled ? 'Place on litigation hold' : 'Remove litigation hold';
  $t('hold-copy').textContent = enabled
    ? 'Deleted and edited items stay in Recoverable Items until the hold ends. Each mailbox needs Exchange Online Plan 2, or Plan 1 with Exchange Online Archiving.'
    : 'Removing the hold lets Exchange purge the preserved items on the normal schedule.';
  const lines = boxes.slice(0, 30).map((box) => box.email);
  if (boxes.length > 30) lines.push('and ' + (boxes.length - 30) + ' more');
  $t('hold-targets').textContent = lines.join('\n');
  $t('hold-days').value = '';
  $t('hold-comment').value = '';
  $t('hold-owner').value = '';
  $t('hold-days-wrap').hidden = !enabled;
  $t('hold-owner-wrap').hidden = !enabled;
  $t('hold-status').textContent = '';
  $t('hold-modal').hidden = false;
}

async function applyHold() {
  const boxes = selectedBoxes();
  $t('hold-go').disabled = true;
  $t('hold-status').textContent = 'Working…';
  setBusy(true);
  try {
    const result = await window.api.tenantSetHold({
      emails: boxes.map((box) => box.email),
      enabled: tenant.holdEnabled,
      durationDays: $t('hold-days').value,
      comment: $t('hold-comment').value,
      owner: $t('hold-owner').value,
    });
    if (!result.ok) {
      $t('hold-status').textContent = result.error;
      setStatus(result.error, true);
      return;
    }
    const failed = result.results.filter((row) => !row.ok);
    const unverified = result.results.filter((row) => row.ok && row.verified === false);
    for (let i = 0; i < result.results.length; i++) {
      const row = result.results[i];
      if (!row.ok || !row.mailbox) continue;
      const idx = tenant.mailboxes.findIndex((box) => box.email.toLowerCase() === row.email.toLowerCase());
      if (idx >= 0) tenant.mailboxes[idx] = row.mailbox;
    }
    renderMailboxes();
    const summary = (result.results.length - failed.length) + ' updated' +
      (unverified.length ? ', ' + unverified.length + ' not verified by a follow-up read' : '') +
      (failed.length ? ', ' + failed.length + ' failed' : '') + '.';
    $t('hold-status').textContent = summary + (failed.length ? ' ' + failed[0].error : '');
    setStatus(summary + (failed.length ? ' ' + failed[0].error : ''), failed.length > 0);
    if (!failed.length) $t('hold-modal').hidden = true;
  } finally {
    $t('hold-go').disabled = false;
    setBusy(false);
  }
}

async function loadInactive() {
  setBusy(true);
  setStatus('Loading inactive mailboxes…');
  try {
    const result = await window.api.tenantListInactive();
    if (!result.ok) {
      setStatus(result.error, true);
      return;
    }
    const incoming = result.mailboxes || [];
    const byEmail = new Map();
    for (let i = 0; i < tenant.mailboxes.length; i++) {
      byEmail.set(tenant.mailboxes[i].email.toLowerCase(), tenant.mailboxes[i]);
    }
    for (let i = 0; i < incoming.length; i++) {
      const box = incoming[i];
      box.inactive = true;
      const key = box.email.toLowerCase();
      const existing = byEmail.get(key);
      if (existing) existing.inactive = true;
      else {
        tenant.mailboxes.push(box);
        byEmail.set(key, box);
      }
    }
    tenant.mailboxes.sort((a, b) => a.displayName.localeCompare(b.displayName) || a.email.localeCompare(b.email));
    renderMailboxes();
    setStatus(incoming.length
      ? incoming.length + ' inactive mailboxes. Select the ones to hold.'
      : 'No inactive mailboxes.');
  } finally {
    setBusy(false);
  }
}

function openEdiscovery() {
  const boxes = selectedBoxes();
  if (!boxes.length) {
    setStatus('Select at least one mailbox.', true);
    return;
  }
  const lines = boxes.slice(0, 30).map((box) => box.email + (box.inactive ? ' (inactive)' : ''));
  if (boxes.length > 30) lines.push('and ' + (boxes.length - 30) + ' more');
  $t('ediscovery-targets').textContent = lines.join('\n');
  $t('ediscovery-name').value = '';
  $t('ediscovery-comment').value = '';
  $t('ediscovery-groups').checked = true;
  $t('ediscovery-sites').value = '';
  $t('ediscovery-status').textContent = '';
  $t('ediscovery-modal').hidden = false;
  $t('ediscovery-name').focus();
}

async function placeEdiscovery() {
  const boxes = selectedBoxes();
  if (!boxes.length) {
    $t('ediscovery-status').textContent = 'Select at least one mailbox.';
    return;
  }
  $t('ediscovery-go').disabled = true;
  $t('ediscovery-status').textContent = 'Working…';
  setBusy(true);
  try {
    const result = await window.api.tenantEdiscoveryHold({
      mailboxes: boxes.map((box) => ({ email: box.email, inactive: Boolean(box.inactive), type: box.type || '' })),
      name: $t('ediscovery-name').value,
      comment: $t('ediscovery-comment').value,
      includeGroups: $t('ediscovery-groups').checked,
      sites: $t('ediscovery-sites').value,
    });
    if (!result.ok) {
      $t('ediscovery-status').textContent = result.error;
      setStatus(result.error, true);
      return;
    }
    const info = result.result || {};
    const rows = info.results || [];
    const confirmed = rows.filter((row) => row.ok && row.verified).length;
    const pending = rows.filter((row) => row.ok && !row.verified);
    const failed = rows.filter((row) => !row.ok);
    let text = 'Case "' + (info.caseName || '') + '" was left in Purview. ' + confirmed + ' confirmed';
    if (pending.length) text += ', ' + pending.length + ' not confirmed yet';
    if (failed.length) text += ', ' + failed.length + ' failed';
    text += '.';
    if (failed.length && failed[0].error) text += ' ' + failed[0].error;
    else if (pending.length && pending[0].error) text += ' ' + pending[0].error;
    if (info.notes && info.notes.length) text += ' ' + info.notes[0];
    $t('ediscovery-status').textContent = text;
    setStatus(text, failed.length > 0 || pending.length > 0);
    if (!failed.length) $t('ediscovery-modal').hidden = true;
  } finally {
    $t('ediscovery-go').disabled = false;
    setBusy(false);
  }
}

function openRelease() {
  $t('release-name').value = '';
  $t('release-all').checked = false;
  $t('release-delete').checked = false;
  $t('release-name').disabled = false;
  $t('release-status').textContent = '';
  $t('release-modal').hidden = false;
  $t('release-name').focus();
}

async function releaseHolds() {
  const allRubix = $t('release-all').checked;
  const deleteCase = $t('release-delete').checked;
  const caseName = $t('release-name').value.trim();
  if (!allRubix && !caseName) {
    $t('release-status').textContent = 'Enter the case name, or choose every Rubix Forensics case.';
    return;
  }
  const target = allRubix ? 'every case named Rubix Forensics' : 'case "' + caseName + '"';
  let question = 'Release the Purview eDiscovery holds on ' + target + '? Mail stays in the mailboxes.';
  if (deleteCase) question += ' Those cases are then deleted from Purview.';
  if (!window.confirm(question)) return;
  $t('release-go').disabled = true;
  $t('release-status').textContent = 'Working…';
  setBusy(true);
  try {
    const result = await window.api.tenantReleaseHolds({ caseName, allRubix, deleteCase });
    if (!result.ok) {
      $t('release-status').textContent = result.error;
      setStatus(result.error, true);
      return;
    }
    const rows = (result.result && result.result.results) || [];
    const parts = rows.map((row) => {
      const holds = (row.holds || []).length;
      return '"' + row.caseName + '" released ' + holds + ' hold' + (holds === 1 ? '' : 's') +
        (row.deleted ? ' and the case was deleted' : '');
    });
    const text = parts.join(' ') || 'No holds were released.';
    $t('release-status').textContent = text;
    setStatus(text, false);
    $t('release-modal').hidden = true;
  } finally {
    $t('release-go').disabled = false;
    setBusy(false);
  }
}

async function exportEml() {
  const boxes = selectedBoxes();
  if (!boxes.length) {
    setStatus('Select at least one mailbox.', true);
    return;
  }
  setBusy(true);
  setStatus('Exporting EML…');
  try {
    const result = await window.api.tenantExportEml({
      mailboxes: boxes.map((box) => ({ email: box.email, displayName: box.displayName })),
    });
    if (result.canceled) {
      setStatus('Export canceled.');
      return;
    }
    if (!result.ok) {
      setStatus(result.error, true);
      return;
    }
    const ok = result.results.filter((row) => row.ok);
    const failed = result.results.filter((row) => !row.ok);
    const messages = ok.reduce((sum, row) => sum + (row.count || 0), 0);
    const text = ok.length + ' zip file' + (ok.length === 1 ? '' : 's') + ', ' + messages + ' messages.' +
      (failed.length ? ' ' + failed.length + ' failed. ' + failed[0].error : '');
    setStatus(text, failed.length > 0);
    if (ok.length === 1 && ok[0].filePath) window.api.showInFolder(ok[0].filePath);
  } finally {
    setBusy(false);
  }
}

function openPst() {
  const boxes = selectedBoxes();
  if (!boxes.length) {
    setStatus('Select at least one mailbox.', true);
    return;
  }
  const lines = boxes.slice(0, 30).map((box) => box.email + ' · litigation hold ' + holdText(box).toLowerCase());
  if (boxes.length > 30) lines.push('and ' + (boxes.length - 30) + ' more');
  $t('pst-targets').textContent = lines.join('\n');
  $t('pst-hold').checked = false;
  $t('pst-status').textContent = '';
  $t('pst-modal').hidden = false;
  $t('pst-go').focus();
}

function withHoldNote(note, text) {
  return note ? note + '\n' + text : text;
}

async function exportPst() {
  const boxes = selectedBoxes();
  if (!boxes.length) {
    $t('pst-status').textContent = 'Select at least one mailbox.';
    return;
  }
  const placeHold = $t('pst-hold').checked;
  $t('pst-modal').hidden = true;
  setBusy(true);
  let holdNote = '';
  try {
    if (placeHold) {
      setStatus('Placing the eDiscovery hold…');
      const stamp = new Date().toISOString().replace(/[-:]/g, '').replace(/\.\d{3}Z$/, 'Z');
      const held = await window.api.tenantEdiscoveryHold({
        mailboxes: boxes.map((box) => ({ email: box.email, inactive: Boolean(box.inactive), type: box.type || '' })),
        name: 'Rubix Forensics hold ' + stamp,
        comment: 'Placed with a PST export.',
        includeGroups: false,
        sites: '',
      });
      const decision = window.api.holdExportNote(held);
      if (!decision.continueExport) {
        setStatus('Export canceled.');
        return;
      }
      holdNote = decision.note || '';
      if (holdNote) setStatus(holdNote);
    }
    setStatus(withHoldNote(holdNote, 'Starting the Purview export…'));
    const result = await window.api.tenantExportPst({ emails: boxes.map((box) => box.email) });
    if (result.canceled) {
      setStatus(withHoldNote(holdNote, 'Export canceled.'));
      return;
    }
    if (!result.ok) {
      setStatus(withHoldNote(holdNote, result.error), true);
      return;
    }
    const info = result.result;
    const text = 'Downloaded ' + info.files.length + ' file' + (info.files.length === 1 ? '' : 's') +
      ' for case ' + info.caseName + '.' + (info.partial ? ' The export was only partly successful.' : '');
    setStatus(withHoldNote(holdNote, text), Boolean(info.partial));
    if (info.files && info.files[0]) window.api.showInFolder(info.files[0]);
  } finally {
    setBusy(false);
  }
}

function localInputValue(date) {
  const p = (n) => String(n).padStart(2, '0');
  return date.getFullYear() + '-' + p(date.getMonth() + 1) + '-' + p(date.getDate()) +
    'T' + p(date.getHours()) + ':' + p(date.getMinutes()) + ':' + p(date.getSeconds());
}

function defaultTraceRange() {
  if ($t('trace-start').value || $t('trace-end').value) return;
  const end = new Date();
  const start = new Date(end.getTime() - 2 * 24 * 60 * 60 * 1000);
  $t('trace-start').value = localInputValue(start);
  $t('trace-end').value = localInputValue(end);
}

function renderTraces() {
  const shown = tenant.traces.slice(0, 1000);
  $t('trace-body').innerHTML = shown.map((row, index) => (
    '<tr data-index="' + index + '"' + (index === tenant.traceSelected ? ' class="selected"' : '') + '>' +
    '<td>' + esc(shortTime(row.received)) + '</td>' +
    '<td>' + esc(row.status) + '</td>' +
    '<td title="' + esc(row.sender) + '">' + esc(row.sender) + '</td>' +
    '<td title="' + esc(row.recipient) + '">' + esc(row.recipient) + '</td>' +
    '<td title="' + esc(row.subject) + '">' + esc(row.subject) + '</td>' +
    '<td>' + (row.size ? Number(row.size).toLocaleString() : '') + '</td>' +
    '<td>' + esc(row.fromIp) + '</td>' +
    '<td>' + esc(row.toIp) + '</td>' +
    '</tr>'
  )).join('');
}

async function searchTrace() {
  defaultTraceRange();
  const start = $t('trace-start').value ? new Date($t('trace-start').value).toISOString() : '';
  const end = $t('trace-end').value ? new Date($t('trace-end').value).toISOString() : '';
  setBusy(true);
  setStatus('Searching message trace…');
  $t('trace-detail').hidden = true;
  try {
    const result = await window.api.tenantTrace({
      start,
      end,
      sender: $t('trace-sender').value,
      recipient: $t('trace-recipient').value,
      subject: $t('trace-subject').value,
      status: $t('trace-status').value,
      messageId: $t('trace-message-id').value,
    });
    if (!result.ok) {
      setStatus(result.error, true);
      return;
    }
    tenant.traces = result.rows || [];
    tenant.traceSelected = -1;
    renderTraces();
    const extra = result.truncated ? ' The list stopped at 20,000 rows. Narrow the search.' : '';
    const blocks = result.windows > 1 ? ' Searched in ' + result.windows + ' blocks of 10 days.' : '';
    setStatus(tenant.traces.length + ' trace rows.' + blocks + extra, Boolean(result.truncated));
  } finally {
    setBusy(false);
  }
}

async function openTraceDetail(index) {
  const row = tenant.traces[index];
  if (!row) return;
  tenant.traceSelected = index;
  renderTraces();
  $t('trace-detail').hidden = false;
  $t('trace-events').textContent = 'Loading delivery events…';
  const result = await window.api.tenantTraceDetail({ id: row.id, recipient: row.recipient });
  if (tenant.traceSelected !== index) return;
  if (!result.ok) {
    $t('trace-events').textContent = result.error;
    return;
  }
  const events = result.events || [];
  if (!events.length) {
    $t('trace-events').textContent = 'No delivery events were returned.';
    return;
  }
  $t('trace-events').innerHTML = events.map((event) => (
    '<article class="trace-event">' +
    '<h3>' + esc(shortTime(event.dateTime) + ' · ' + (event.event || 'Event')) + '</h3>' +
    (event.action ? '<p>' + esc(event.action) + '</p>' : '') +
    '<p>' + esc(event.description) + '</p>' +
    (event.data ? '<pre>' + esc(event.data.length > 4000 ? event.data.slice(0, 4000) + '…' : event.data) + '</pre>' : '') +
    '</article>'
  )).join('');
}

async function exportTrace() {
  if (!tenant.traces.length) {
    setStatus('Search the message trace before exporting it.', true);
    return;
  }
  const result = await window.api.tenantExportTrace(tenant.traces);
  if (result.canceled) return;
  if (!result.ok) {
    setStatus(result.error, true);
    return;
  }
  setStatus('Wrote ' + result.rowCount + ' rows.');
  window.api.showInFolder(result.filePath);
}

// --- Search and collect -----------------------------------------------------
// The query is built by the same shared module the main process validates with,
// so the preview on screen is the text Purview is sent, and a rejected term is
// reported here rather than after a case has been created.

function searchMode() {
  return $t('search-mode').value;
}

function searchIsTenantWide() {
  return $t('search-scope').value === 'allTenantMailboxes';
}

/**
 * The mailbox table and the matter plan both repaint through the query
 * builder, so a bridge that is missing it must not take the screen down.
 */
function buildQuery(input) {
  if (!window.api || typeof window.api.buildSearchQuery !== 'function') {
    return { ok: false, error: 'This build cannot build a search query. Reinstall Rubix Forensics.' };
  }
  return window.api.buildSearchQuery(input);
}

function currentSearchQuery() {
  return buildQuery({
    mode: searchMode(),
    terms: $t('search-terms').value,
    people: $t('search-people').value.split(/\r?\n/),
    keyword: $t('search-keyword').value,
    kql: $t('search-kql').value,
  });
}

/** The collection query. A hold uses currentSearchQuery and ignores these limits. */
function collectionQuery() {
  const built = currentSearchQuery();
  if (!built.ok) return built;
  let query = built.query;
  if ($t('search-email-only').checked) query = '(' + query + ') AND kind:email';
  const dateFrom = $t('search-date-from').value;
  const dateTo = $t('search-date-to').value;
  const range = window.api.buildDateRange(dateFrom, dateTo);
  if (!range.ok) return range;
  const sent = range.query ? '(' + query + ') AND ' + range.query : query;
  return { ok: true, query, sent, dateFrom, dateTo };
}

/**
 * Tenant-wide searches still send the loaded mailboxes. Purview is asked for
 * the allTenantMailboxes scope first, and a tenant that refuses it falls back
 * to adding these addresses one at a time.
 */
function searchScopeEmails() {
  const boxes = searchIsTenantWide() ? tenant.mailboxes : selectedBoxes();
  return boxes.map((box) => box.email).filter((email) => email && email.indexOf('@') !== -1);
}

function syncSearchFields() {
  if (!$t('view-search')) return;
  const mode = searchMode();
  const usesTerms = mode === 'terms' || mode === 'termsKeyword';
  $t('search-terms-wrap').hidden = !usesTerms;
  $t('search-people-wrap').hidden = mode !== 'people';
  $t('search-keyword-wrap').hidden = mode !== 'people' && mode !== 'termsKeyword';
  $t('search-kql-wrap').hidden = mode !== 'kql';
  $t('search-terms-label').textContent = mode === 'termsKeyword'
    ? 'Terms, one per line. Any term, plus the keyword.'
    : 'Terms, one per line. Any term matches.';
  const built = collectionQuery();
  const preview = $t('search-preview');
  preview.textContent = built.ok ? built.sent : built.error;
  preview.className = 'setup-log' + (built.ok ? '' : ' error');
  const count = searchScopeEmails().length;
  $t('search-scope-count').textContent = searchIsTenantWide()
    ? (count ? count + ' mailboxes loaded as the fallback list' : 'No mailbox list loaded')
    : count + ' selected';
}

function setStep(id, state, detail) {
  const li = $t(id);
  if (!li) return;
  li.dataset.state = state || 'wait';
  const em = li.querySelector('em');
  if (em) em.textContent = detail || '';
}

function setBadge(badge) {
  const el = $t('search-activity-badge');
  if (!el || !badge) return;
  el.dataset.state = badge.state || 'wait';
  el.dataset.next = badge.next || '';
  el.textContent = badge.label || 'Idle';
}

function applyPhase(phase) {
  if (!phase) return;
  ['query', 'collect', 'export', 'download'].forEach((key) => {
    if (!phase[key]) return;
    setStep('step-' + key, phase[key].state, phase[key].detail);
  });
  if (phase.badge) setBadge(phase.badge);
}

function paintActivityNote() {
  const note = $t('search-activity-note');
  if (!note) return;
  const badge = $t('search-activity-badge');
  const isError = $t('tenant-search-status').className.indexOf('error') !== -1;
  if (activity.note && activity.caseName === selectedCaseName()) {
    note.textContent = withLastCheck(activity.note, checkedAgo(Date.now() - searchAt));
    note.className = 'activity-note' + (isError ? ' error' : '');
    return;
  }
  note.className = 'activity-note';
  note.textContent = (badge && badge.dataset.next) || '';
}

function selectedCaseName() {
  const select = $t('search-case-name');
  return select ? select.value.trim() : '';
}

function noteLiveStatus(text, isError) {
  activity.note = text || '';
  activity.caseName = selectedCaseName();
  if (!window.SearchActivity) return;
  const phase = window.SearchActivity.phaseFromStatus(text, Boolean(isError));
  if (!phase) return;
  applyPhase(phase);
  if (phase.download && phase.download.state === 'run') {
    activity.download = {
      caseName: activity.caseName,
      state: 'run',
      detail: phase.download.detail,
    };
  }
}

function savedDownload(caseName) {
  if (activity.download && activity.download.caseName === caseName) return activity.download;
  try {
    const saved = JSON.parse(localStorage.getItem('rubix-last-download') || 'null');
    if (saved && saved.caseName === caseName && saved.state === 'done') return saved;
  } catch (e) {
    return null;
  }
  return null;
}

function rememberSavedDownload(info) {
  const summary = info.packageSummary ? info.packageSummary + '. ' : '';
  const where = info.folder ? 'Saved in ' + info.folder : 'Saved';
  const record = {
    caseName: info.caseName || selectedCaseName(),
    state: 'done',
    detail: summary + where + (info.partial ? ' Some locations were not collected.' : ''),
  };
  activity.download = record;
  try {
    localStorage.setItem('rubix-last-download', JSON.stringify(record));
  } catch (e) {
    // The steps still show the result for this session.
  }
  applyPhase({
    download: { state: 'done', detail: record.detail },
    badge: {
      state: 'done',
      label: 'Complete',
      next: 'Finished. The download step names the folder.',
    },
  });
  paintActivityNote();
}

async function refreshActivity() {
  if (!window.SearchActivity || !$t('search-activity')) return;
  const name = selectedCaseName();
  if (activity.pending && activity.caseName === name && name) return;
  const token = ++activity.token;
  if (!name) {
    activity.caseName = '';
    activity.note = '';
    activity.pending = false;
    $t('search-activity-title').textContent = 'No collection selected';
    applyPhase(window.SearchActivity.idlePhase());
    paintActivityNote();
    return;
  }
  const changed = activity.caseName !== name;
  if (changed) {
    activity.caseName = name;
    activity.note = '';
    setBadge({ state: 'run', label: 'Checking', next: 'Reading this collection from Purview.' });
    paintActivityNote();
  }
  activity.pending = true;
  $t('search-activity-title').textContent = name;
  let result;
  try {
    result = await window.api.tenantCaseProgress({ caseName: name });
  } catch (e) {
    result = { ok: false, error: e.message };
  } finally {
    if (activity.token === token) activity.pending = false;
  }
  if (token !== activity.token || selectedCaseName() !== name) return;
  if (!result.ok) {
    const running = activity.note.indexOf(' is running') !== -1;
    if (!running) {
      applyPhase({
        badge: {
          state: 'error',
          label: 'Needs attention',
          next: result.error || 'Could not read this collection.',
        },
      });
      paintActivityNote();
    }
    return;
  }
  const phase = window.SearchActivity.phaseFromOperations(result.result && result.result.operations);
  const saved = savedDownload(name);
  if (saved && saved.state === 'done') {
    phase.download = { state: 'done', detail: saved.detail };
    phase.badge = {
      state: 'done',
      label: 'Complete',
      next: 'Finished. The download step names the folder.',
    };
  } else if (saved && saved.state === 'run') {
    phase.download = { state: 'run', detail: saved.detail };
    phase.badge = { state: 'run', label: 'Downloading', next: saved.detail };
  }
  applyPhase(phase);
  paintActivityNote();
}

function watchActivity(on) {
  if (activityTimer) {
    clearInterval(activityTimer);
    activityTimer = 0;
  }
  if (!on) return;
  activityTimer = setInterval(() => {
    if ($t('view-search').hidden) return;
    refreshActivity();
  }, 20000);
}

function collectionLabel(row) {
  let label = row.name;
  const status = String(row.status || '').toLowerCase();
  if (status && status !== 'active' && status !== 'unknown') label += ' (' + row.status + ')';
  if (row.created) label += ' — ' + shortTime(row.created);
  return label;
}

/** prefer null keeps the current choice. An empty string clears it. */
async function loadCollections(prefer, quiet) {
  const select = $t('search-case-name');
  if (!select || !window.api || typeof window.api.tenantListCases !== 'function') return;
  const previous = prefer == null ? select.value : prefer;
  let result;
  try {
    result = await window.api.tenantListCases();
  } catch (e) {
    result = { ok: false, error: e.message };
  }
  if (!result.ok) {
    if (!quiet) setSearchStatus(result.error || 'Could not load collections.', true);
    return;
  }
  const cases = (result.result && result.result.cases) || [];
  select.innerHTML = '';
  cases.forEach((row) => {
    const opt = document.createElement('option');
    opt.value = row.name;
    opt.textContent = collectionLabel(row);
    select.appendChild(opt);
  });
  if (previous && !Array.from(select.options).some((opt) => opt.value === previous)) {
    const opt = document.createElement('option');
    opt.value = previous;
    opt.textContent = previous;
    select.insertBefore(opt, select.firstChild);
  }
  if (!select.options.length) {
    const opt = document.createElement('option');
    opt.value = '';
    opt.textContent = 'No collections';
    select.appendChild(opt);
    refreshActivity();
    return;
  }
  if (previous) select.value = previous;
  refreshActivity();
}

function reportExport(result) {
  if (result.canceled) {
    setSearchStatus('Export canceled.');
    return;
  }
  if (!result.ok) {
    $t('search-result').textContent = result.error;
    setSearchStatus(result.error, true);
    return;
  }
  const info = result.result || {};
  if (info.caseName) loadCollections(info.caseName, true);
  if (info.submitted && !(info.files && info.files.length)) {
    const text = info.already
      ? 'Case "' + (info.caseName || '') + '" is already in Purview. The search was not submitted again.'
      : 'Search submitted. Case "' + (info.caseName || '') + '" is in Purview. The collection has started. Use Continue when you want the PST.';
    $t('search-result').textContent = text;
    setSearchStatus(text, false);
    return;
  }
  const files = info.files || [];
  let text = 'Downloaded ' + files.length + ' file' + (files.length === 1 ? '' : 's') +
    ' for case "' + (info.caseName || '') + '".';
  if (info.partial) text += ' The export was only partly successful; some locations were not collected.';
  if (info.packageSummary) {
    text += '\nPackage ' + info.packageSummary + '.';
    showPackageSize(info.packageSummary);
  }
  if (info.folder) text += '\nSaved in ' + info.folder;
  $t('search-result').textContent = text;
  setSearchStatus(text, Boolean(info.partial));
  rememberSavedDownload(info);
  if (files[0]) window.api.showInFolder(files[0]);
}

async function runSearchExport() {
  const built = collectionQuery();
  if (!built.ok) {
    setSearchStatus(built.error, true);
    return;
  }
  const tenantWide = searchIsTenantWide();
  const emails = searchScopeEmails();
  if (!tenantWide && !emails.length) {
    setSearchStatus('Select the mailboxes on the Mailboxes tab, or search every mailbox in the tenant.', true);
    return;
  }
  const where = tenantWide
    ? 'every mailbox in the tenant'
    : emails.length + ' selected mailbox' + (emails.length === 1 ? '' : 'es');
  const named = $t('search-case').value.trim();
  let question = 'Submit this search to Purview for ' + where + '?\n\n' + built.sent +
    '\n\nThis starts the collection. The PST download is a separate step.';
  if (named) question += '\n\nCase name: ' + named;
  if (tenantWide && !emails.length) {
    question += '\n\nNo mailbox list is loaded. If this tenant refuses the tenant-wide scope there is nothing to fall back to, and the collection will fail.';
  }
  if (!window.confirm(question)) return;
  setBusy(true);
  $t('search-result').textContent = '';
  setSearchStatus('Submitting the search…');
  try {
    reportExport(await window.api.tenantSubmitSearch({
      contentQuery: built.query,
      dateFrom: built.dateFrom,
      dateTo: built.dateTo,
      scope: tenantWide ? 'allTenantMailboxes' : 'selected',
      emails,
      caseName: named,
    }));
  } finally {
    setBusy(false);
  }
}

async function deleteSearchCase() {
  const caseName = $t('search-case-name').value.trim();
  if (!caseName) {
    setSearchStatus('Enter the name of the eDiscovery case to delete.', true);
    return;
  }
  const question = 'Delete the eDiscovery case "' + caseName + '" from Purview?\n\n' +
    'This removes that search and its export package. Mail already in the mailboxes is not deleted. ' +
    'A case that still has a preservation hold is refused.';
  if (!window.confirm(question)) return;
  setBusy(true);
  $t('search-result').textContent = '';
  setSearchStatus('Deleting case "' + caseName + '"…');
  try {
    const result = await window.api.tenantDeleteCase({ caseName });
    if (!result.ok) {
      $t('search-result').textContent = result.error;
      setSearchStatus(result.error, true);
      return;
    }
    const text = 'Deleted case "' + ((result.result && result.result.caseName) || caseName) + '".';
    $t('search-result').textContent = text;
    setSearchStatus(text, false);
    loadCollections('', true);
  } finally {
    setBusy(false);
  }
}

async function resumeCase(downloadOnly) {
  const caseName = $t('search-case-name').value.trim();
  if (!caseName) {
    setSearchStatus('Enter the name of the eDiscovery case to resume.', true);
    return;
  }
  setBusy(true);
  $t('search-result').textContent = '';
  setSearchStatus(downloadOnly ? 'Looking for the finished export…' : 'Checking the case in Purview…');
  try {
    reportExport(downloadOnly
      ? await window.api.tenantDownloadPstCase({ caseName })
      : await window.api.tenantContinuePstCase({ caseName }));
  } finally {
    setBusy(false);
  }
}

function openQueryHold() {
  const built = currentSearchQuery();
  if (!built.ok) {
    setSearchStatus(built.error, true);
    return;
  }
  const emails = searchScopeEmails();
  if (!emails.length) {
    setSearchStatus('A hold policy has to list its mailboxes. Load the mailbox list on the Mailboxes tab first, and load the inactive mailboxes too if they belong in the matter.', true);
    return;
  }
  const scope = searchIsTenantWide() ? ' loaded mailbox' : ' selected mailbox';
  let targets = emails.length + scope + (emails.length === 1 ? '' : 'es') + ' will be added to the policy.';
  if (emails.length > 2000) {
    targets += ' Purview takes 2000 at most, so this will be refused. Narrow the list first.';
  }
  $t('qhold-query').textContent = built.query;
  $t('qhold-targets').textContent = targets;
  $t('qhold-name').value = 'Rubix Forensics preservation ' + new Date().toISOString().slice(0, 10);
  $t('qhold-comment').value = '';
  $t('qhold-status').textContent = '';
  $t('qhold-modal').hidden = false;
  $t('qhold-name').focus();
}

async function placeQueryHold() {
  const built = currentSearchQuery();
  if (!built.ok) {
    $t('qhold-status').textContent = built.error;
    return;
  }
  const emails = searchScopeEmails();
  const name = $t('qhold-name').value.trim();
  const comment = $t('qhold-comment').value;
  if (!name) {
    $t('qhold-status').textContent = 'Enter a matter name.';
    return;
  }
  $t('qhold-go').disabled = true;
  $t('qhold-status').textContent = 'Working…';
  setBusy(true);
  try {
    const result = await window.api.tenantLegalHolds({
      name,
      comment,
      policies: [{ name, comment, contentQuery: built.query, emails }],
    });
    if (!result.ok) {
      $t('qhold-status').textContent = result.error;
      setSearchStatus(result.error, true);
      return;
    }
    const info = result.result || {};
    const row = (info.results || [])[0] || {};
    const added = Number(row.added) || 0;
    let text = 'Case "' + (info.caseName || '') + '" was left in Purview. Hold "' + (row.name || name) +
      '" covers ' + added + ' mailbox' + (added === 1 ? '' : 'es');
    if (row.failed) text += ', ' + row.failed + ' failed';
    text += '. Purview reports ' + (row.status || 'no status') +
      (row.verified ? ', confirmed applied.' : ', not confirmed yet.');
    if (row.error) text += ' ' + row.error;
    $t('qhold-status').textContent = text;
    setSearchStatus(text, Boolean(row.failed) || !row.verified);
    if (!row.failed) $t('qhold-modal').hidden = true;
  } finally {
    $t('qhold-go').disabled = false;
    setBusy(false);
  }
}

// --- Matter: one preservation and collection request, run end to end --------
// Holds go first so nothing can be deleted between preserving and collecting.
// A failed step does not stop the rest; the report says what each one did.

const matter = { folder: '', steps: [], ran: null, running: false };

function matterLines(id) {
  return $t(id).value.split(/\r?\n/).map((line) => line.trim()).filter(Boolean);
}

function matterCaseName(suffix) {
  const name = $t('matter-name').value.trim();
  const stamp = new Date().toISOString().replace(/[-:]/g, '').replace(/\.\d{3}Z$/, 'Z');
  return ('Rubix Forensics ' + (name ? name + ' ' : '') + suffix + ' ' + stamp).slice(0, 200);
}

/** Wraps one keyword as KQL through the shared builder, so it is quoted the
 * same way the search screen quotes it and rejects the same bad input. */
function matterKeywordQuery(keyword) {
  return buildQuery({ mode: 'terms', terms: String(keyword || '') });
}

/**
 * The plan the user reviews before anything runs. Every entry carries its own
 * validation error rather than throwing, so one bad field does not hide the
 * rest of the plan.
 */
function matterPlan() {
  const targets = matterLines('matter-mailboxes');
  const loaded = tenant.mailboxes.map((box) => box.email).filter((e) => e && e.indexOf('@') !== -1);
  const dateFrom = $t('matter-date-from').value;
  const dateTo = $t('matter-date-to').value;
  const steps = [];

  // The range narrows collections only. Both ends blank means no restriction,
  // which is the request shape that asks for every item.
  const range = (window.api && typeof window.api.buildDateRange === 'function')
    ? window.api.buildDateRange(dateFrom, dateTo)
    : { ok: true, query: '' };
  const rangeError = range.ok ? '' : range.error;
  const rangeNote = range.ok && range.query ? '\n' + range.query : '';
  $t('matter-date-note').textContent = range.ok
    ? (range.query
      ? 'Collections are limited to ' + range.query + '. Holds are not limited by it.'
      : 'No date restriction: collections take every item, at any date.')
    : range.error;

  const badTarget = targets.find((e) => e.indexOf('@') === -1);
  const targetError = !targets.length
    ? 'Enter at least one mailbox address.'
    : (badTarget ? badTarget + ' is not an email address.' : '');

  // Every hold here is a mailbox source on a hold policy. Purview custodians
  // are deliberately not used: a custodian has to resolve to a user, so a
  // shared, room, equipment or disabled mailbox cannot be one, and the hold
  // would fail on exactly the mailboxes a departure matter cares about.
  const holdComment = 'Preservation request. Maintain until released.';

  if ($t('step-hold-mailbox').checked) {
    const name = matterCaseName('mailbox hold');
    steps.push({
      phase: 'Preservation',
      label: 'Hold on the named mailboxes',
      detail: targets.join(', ') || '(no mailbox)',
      error: targetError,
      run: () => window.api.tenantLegalHolds({
        name,
        comment: holdComment,
        // No contentQuery: everything in these mailboxes is preserved.
        policies: [{ name, comment: holdComment, contentQuery: '', emails: targets }],
      }),
      read: readLegalHoldResult,
    });
  }

  if ($t('step-hold-query').checked) {
    const built = matterKeywordQuery($t('matter-hold-keyword').value);
    const name = matterCaseName('keyword hold');
    steps.push({
      phase: 'Preservation',
      label: 'Organization-wide keyword hold',
      detail: built.ok ? built.query + ' · ' + loaded.length + ' mailboxes' : '',
      error: built.ok
        ? (loaded.length ? '' : 'Load the mailbox list first; a hold policy has to name its mailboxes.')
        : built.error,
      run: () => window.api.tenantLegalHolds({
        name,
        comment: 'Preservation request. Maintain until released.',
        policies: [{
          name,
          comment: 'Preservation request. Maintain until released.',
          contentQuery: built.query,
          emails: loaded,
        }],
      }),
      read: readLegalHoldResult,
    });
  }

  if ($t('step-export-mailbox').checked) {
    steps.push({
      phase: 'Collection',
      label: 'Named mailboxes to PST',
      detail: (targets.join(', ') || '(no mailbox)') + rangeNote,
      error: targetError || rangeError,
      run: () => window.api.tenantExportPst({
        emails: targets,
        dateFrom,
        dateTo,
        folder: matter.folder,
        caseName: matterCaseName('mailbox export'),
      }),
      read: readExportResult,
    });
  }

  if ($t('step-export-terms').checked) {
    const built = buildQuery({ mode: 'terms', terms: $t('matter-terms').value });
    steps.push({
      phase: 'Collection',
      label: 'Term search across every mailbox',
      detail: built.ok ? built.query + rangeNote : '',
      error: built.ok ? rangeError : built.error,
      run: () => window.api.tenantExportQueryPst({
        contentQuery: built.query,
        scope: 'allTenantMailboxes',
        emails: loaded,
        dateFrom,
        dateTo,
        folder: matter.folder,
        caseName: matterCaseName('term search'),
      }),
      read: readExportResult,
    });
  }

  if ($t('step-export-terms-keyword').checked) {
    // The same terms as the step above, narrowed to mail that also carries the
    // keyword. Names are matched as text, so a mention in the body counts.
    const built = buildQuery({
      mode: 'termsKeyword',
      terms: $t('matter-terms').value,
      keyword: $t('matter-terms-keyword').value,
    });
    steps.push({
      phase: 'Collection',
      label: 'Term search narrowed by keyword, across every mailbox',
      detail: built.ok ? built.query + rangeNote : '',
      error: built.ok ? rangeError : built.error,
      run: () => window.api.tenantExportQueryPst({
        contentQuery: built.query,
        scope: 'allTenantMailboxes',
        emails: loaded,
        dateFrom,
        dateTo,
        folder: matter.folder,
        caseName: matterCaseName('term and keyword search'),
      }),
      read: readExportResult,
    });
  }
  return steps;
}

function readHoldResult(result) {
  if (!result.ok) return { ok: false, confirmed: false, text: result.error, caseName: '', kinds: {} };
  const info = result.result || {};
  const rows = info.results || [];
  const confirmed = rows.filter((row) => row.ok && row.verified).length;
  const pending = rows.filter((row) => row.ok && !row.verified).length;
  const failed = rows.filter((row) => !row.ok);
  // Purview held each location as a custodian, a plain mailbox, an inactive
  // mailbox or a site. The report says which, because what a hold covers
  // depends on it: a custodian brings OneDrive, a mailbox source does not.
  const kinds = {};
  rows.forEach((row) => {
    if (!row.ok) return;
    const kind = row.kind || 'mailbox';
    kinds[kind] = (kinds[kind] || 0) + 1;
  });
  let text = confirmed + ' location' + (confirmed === 1 ? '' : 's') + ' confirmed applied';
  if (pending) text += ', ' + pending + ' applied but not yet confirmed';
  if (failed.length) text += ', ' + failed.length + ' failed: ' + (failed[0].error || '');
  const held = Object.keys(kinds).map((kind) => kinds[kind] + ' ' + kind).join(', ');
  if (held) text += ' (held as ' + held + ')';
  return {
    ok: !failed.length,
    confirmed: Boolean(confirmed) && !pending && !failed.length,
    text,
    caseName: info.caseName || '',
    kinds,
  };
}

function readLegalHoldResult(result) {
  if (!result.ok) return { ok: false, confirmed: false, text: result.error, caseName: '' };
  const info = result.result || {};
  const row = (info.results || [])[0] || {};
  const added = Number(row.added) || 0;
  let text = added + ' mailbox' + (added === 1 ? '' : 'es') + ' on the policy';
  if (row.failed) text += ', ' + row.failed + ' failed';
  text += '. Purview reports ' + (row.status || 'no status');
  if (row.error) text += '. ' + row.error;
  return {
    ok: added > 0 && !row.failed,
    confirmed: Boolean(row.verified),
    text,
    caseName: info.caseName || '',
  };
}

function readExportResult(result) {
  if (result.canceled) return { ok: false, confirmed: false, text: 'Canceled.', caseName: '' };
  if (!result.ok) return { ok: false, confirmed: false, text: result.error, caseName: '' };
  const info = result.result || {};
  const files = info.files || [];
  let text = files.length + ' file' + (files.length === 1 ? '' : 's') + ' downloaded';
  if (info.partial) text += ', export only partly successful';
  if (info.folder) text += '. Saved in ' + info.folder;
  return { ok: files.length > 0, confirmed: !info.partial && files.length > 0, text, caseName: info.caseName || '' };
}

/**
 * Rebuilds the plan from the form, then paints it. Never while a run is in
 * progress: rebuilding replaces the step objects, which would throw away the
 * state and the outcome each finished step is holding, and the report is
 * written from those outcomes.
 */
function renderMatterPlan() {
  if (!$t('view-matter')) return;
  if (!matter.running) matter.steps = matterPlan();
  paintMatterPlan();
}

function paintMatterPlan() {
  const list = $t('matter-plan');
  if (!matter.steps.length) {
    list.innerHTML = '<li class="matter-step">Nothing is selected.</li>';
    return;
  }
  list.innerHTML = matter.steps.map((step) => {
    const state = step.state || '';
    const outcome = step.outcome;
    let line = '';
    if (outcome) {
      line = '<span class="matter-outcome ' + (outcome.ok ? 'ok' : 'bad') + '">' +
        esc(outcome.text) + '</span>' +
        (outcome.caseName ? '<span class="matter-case">Case: ' + esc(outcome.caseName) + '</span>' : '');
    } else if (step.error) {
      line = '<span class="matter-outcome bad">' + esc(step.error) + '</span>';
    } else if (step.detail) {
      line = '<span class="matter-detail">' + esc(step.detail) + '</span>';
    }
    return '<li class="matter-step ' + state + '">' +
      '<span class="matter-phase">' + esc(step.phase) + '</span>' +
      '<span class="matter-label">' + esc(step.label) + '</span>' + line +
      '</li>';
  }).join('');
}

async function chooseMatterFolder() {
  const result = await window.api.tenantChooseFolder();
  if (result.canceled) return false;
  if (!result.ok) {
    setStatus(result.error, true);
    return false;
  }
  matter.folder = result.folder;
  $t('matter-folder-path').textContent = result.folder;
  return true;
}

async function runMatter() {
  renderMatterPlan();
  const steps = matter.steps;
  if (!steps.length) {
    setStatus('Select at least one step.', true);
    return;
  }
  const broken = steps.filter((step) => step.error);
  if (broken.length) {
    setStatus(broken[0].label + ': ' + broken[0].error, true);
    return;
  }
  const needsFolder = steps.some((step) => step.phase === 'Collection');
  if (needsFolder && !matter.folder && !(await chooseMatterFolder())) return;

  const holds = steps.filter((step) => step.phase === 'Preservation').length;
  const collections = steps.length - holds;
  const question = 'Run this matter against ' + ($t('tenant-conn').textContent || 'this tenant') + '?\n\n' +
    holds + ' preservation hold' + (holds === 1 ? '' : 's') + ' and ' +
    collections + ' collection' + (collections === 1 ? '' : 's') + '.\n\n' +
    steps.map((step, i) => (i + 1) + '. ' + step.label + (step.detail ? ' — ' + step.detail : '')).join('\n') +
    '\n\nEach step creates an eDiscovery case that is left in Purview. Holds stay until released. Collections can take hours.';
  if (!window.confirm(question)) return;

  steps.forEach((step) => { step.state = ''; step.outcome = null; });
  // Snapshot everything the report quotes. Editing a field after the run must
  // not change what the report says was done.
  matter.ran = {
    startedAt: new Date().toISOString(),
    finishedAt: '',
    folder: matter.folder,
    name: $t('matter-name').value.trim(),
    reference: $t('matter-ref').value.trim(),
    tenant: $t('tenant-conn').textContent || '',
    account: $t('tenant-account').textContent || '',
    mailboxCount: tenant.mailboxes.length,
    dateFrom: $t('matter-date-from').value,
    dateTo: $t('matter-date-to').value,
    steps: [],
  };
  matter.running = true;
  setBusy(true);
  try {
    for (let i = 0; i < steps.length; i++) {
      const step = steps[i];
      step.state = 'running';
      paintMatterPlan();
      setStatus('Step ' + (i + 1) + ' of ' + steps.length + ' · ' + step.label + '…');
      try {
        step.outcome = step.read(await step.run());
      } catch (e) {
        step.outcome = { ok: false, confirmed: false, text: e.message, caseName: '' };
      }
      step.state = step.outcome.ok ? 'done' : 'failed';
      paintMatterPlan();
    }
  } finally {
    matter.running = false;
    setBusy(false);
  }
  matter.ran.finishedAt = new Date().toISOString();
  matter.ran.steps = steps.map((step) => ({
    phase: step.phase,
    label: step.label,
    detail: step.detail,
    outcome: step.outcome || { ok: false, confirmed: false, text: 'Not run.', caseName: '' },
  }));
  const failed = steps.filter((step) => step.outcome && !step.outcome.ok);
  const unconfirmed = steps.filter((step) => step.outcome && step.outcome.ok && !step.outcome.confirmed);
  let summary = steps.length - failed.length + ' of ' + steps.length + ' steps completed';
  if (unconfirmed.length) summary += ', ' + unconfirmed.length + ' not yet confirmed by Purview';
  if (failed.length) summary += ', ' + failed.length + ' failed';
  summary += '.';
  // Name the failures here: editing the form repaints the plan from the form,
  // and the report is the only other place that still knows which step failed.
  failed.forEach((step) => { summary += '\nFAILED · ' + step.label + ' · ' + step.outcome.text; });
  unconfirmed.forEach((step) => { summary += '\nNot confirmed · ' + step.label; });
  summary += '\nSave report… writes the confirmation and the limitations.';
  $t('matter-status').textContent = summary;
  setStatus(summary, failed.length > 0);
}

/** The confirmation and limitations the request asks for, as plain text. */
function matterReportText() {
  const ran = matter.ran;
  if (!ran) return '';
  const steps = ran.steps;
  const loaded = ran.mailboxCount;
  const lines = [];
  const rule = '='.repeat(64);
  lines.push('PRESERVATION AND COLLECTION REPORT', rule);
  lines.push('Matter:     ' + (ran.name || '(unnamed)'));
  if (ran.reference) lines.push('Reference:  ' + ran.reference);
  lines.push('Tenant:     ' + ran.tenant);
  lines.push('Run by:     ' + ran.account);
  lines.push('Started:    ' + ran.startedAt + ' (UTC)');
  lines.push('Finished:   ' + ran.finishedAt + ' (UTC)');
  const span = !ran.dateFrom && !ran.dateTo
    ? 'no date restriction, every item at any date'
    : (ran.dateFrom || 'no start') + ' to ' + (ran.dateTo || 'no end');
  lines.push('Collected:  ' + span);
  if (ran.folder) lines.push('Exports in: ' + ran.folder);
  lines.push('');

  ['Preservation', 'Collection'].forEach((phase) => {
    const group = steps.filter((step) => step.phase === phase);
    if (!group.length) return;
    lines.push(phase.toUpperCase(), '-'.repeat(64));
    group.forEach((step, i) => {
      const outcome = step.outcome || { text: 'Not run.', ok: false, confirmed: false, caseName: '' };
      lines.push((i + 1) + '. ' + step.label);
      if (step.detail) lines.push('   Query/targets: ' + step.detail);
      lines.push('   Result:        ' + (outcome.ok ? (outcome.confirmed ? 'CONFIRMED' : 'COMPLETED, NOT CONFIRMED') : 'FAILED'));
      lines.push('   Detail:        ' + outcome.text);
      if (outcome.caseName) lines.push('   Purview case:  ' + outcome.caseName);
      lines.push('');
    });
  });

  lines.push('LIMITATIONS AND NOTES', '-'.repeat(64));
  const notes = [
    'Holds remain in place until they are released in Purview. Nothing here releases them.',
    'Purview has no tenant-wide scope for a hold policy, so the organization-wide keyword hold names its mailboxes explicitly. It covers the ' + loaded + ' mailbox(es) loaded when it ran. A mailbox created after that time is NOT covered; re-run the hold to add it.',
    'Every hold was placed as a mailbox source on a Purview hold policy. No custodian was created, so a shared, room, equipment or disabled mailbox is held exactly as a user mailbox is — and no OneDrive or SharePoint location was preserved by these holds. Mail in the mailbox is preserved, Teams chats among it.',
    ran.dateFrom || ran.dateTo
      ? 'The collection date range (' + span + ') limited what was collected. It did not limit what was preserved: the holds cover matching mail at any date.'
      : 'No date restriction was applied to any collection.',
    'Collections searched every tenant mailbox where the tenant allows that scope; where it was refused, the loaded mailbox list was used instead. Mailboxes not loaded were not searched.',
    'Exports include online archive mailboxes and attachment content, with no date restriction, and include partially indexed items.',
    'COMPLETED, NOT CONFIRMED means Purview accepted the step but had not finished distributing it when this report was written. Check the case in Purview before relying on it.',
    'Inactive mailboxes are only included when they were loaded on the Mailboxes tab before the run.',
    'Release holds... in this app only finds cases whose name starts with "Rubix Forensics".',
  ];
  // Only claim the coverage that Purview actually gave this run.
  const allKinds = {};
  steps.forEach((step) => {
    const kinds = step.outcome && step.outcome.kinds;
    if (!kinds) return;
    Object.keys(kinds).forEach((kind) => { allKinds[kind] = (allKinds[kind] || 0) + kinds[kind]; });
  });
  if (allKinds.custodian) {
    notes.push('A location held as a custodian covers that person\'s Exchange mailbox and their OneDrive. Teams chats are preserved because they live in the mailbox.');
  }
  if (allKinds.mailbox || allKinds.inactive) {
    notes.push('A location held as a mailbox — a shared, room, equipment or inactive mailbox — is preserved as the mailbox only. It has no OneDrive of its own, and no OneDrive was preserved for it.');
  }
  const failed = steps.filter((step) => step.outcome && !step.outcome.ok);
  failed.forEach((step) => notes.push('ISSUE: ' + step.label + ' did not complete. ' + step.outcome.text));
  const partial = steps.filter((step) => step.outcome && step.outcome.ok && !step.outcome.confirmed);
  partial.forEach((step) => notes.push('UNCONFIRMED: ' + step.label + '. ' + step.outcome.text));
  notes.forEach((note) => lines.push('- ' + note));
  lines.push('');
  lines.push('Written by Rubix Forensics ' + new Date().toISOString() + ' (UTC).');
  return lines.join('\n');
}

async function saveMatterReport() {
  if (!matter.ran) {
    setStatus('Run the matter before saving its report.', true);
    return;
  }
  const result = await window.api.tenantWriteReport({
    text: matterReportText(),
    folder: matter.folder,
    fileName: 'matter-report.txt',
  });
  if (result.canceled) return;
  if (!result.ok) {
    setStatus(result.error, true);
    return;
  }
  setStatus('Report written to ' + result.filePath + '.');
  window.api.showInFolder(result.filePath);
}

function bindTenant() {
  $t('welcome-tenant').onclick = () => showTenant();
  $t('tenant-open').onclick = () => showTenant();
  $t('tenant-back').onclick = () => leaveTenant();
  $t('tab-mailboxes').onclick = () => showTab('mailboxes');
  $t('tab-search').onclick = () => {
    showTab('search');
    syncSearchFields();
    loadCollections(null, true);
  };
  $t('tab-matter').onclick = () => {
    showTab('matter');
    renderMatterPlan();
  };
  $t('tab-trace').onclick = () => {
    showTab('trace');
    defaultTraceRange();
  };
  $t('tenant-settings').onclick = () => openConnection();
  $t('conn-cancel').onclick = () => { $t('tenant-conn-modal').hidden = true; };
  $t('conn-go').onclick = () => connect();
  $t('conn-setup').onclick = () => openSetup();
  $t('setup-cancel').onclick = () => { $t('setup-modal').hidden = true; };
  $t('setup-go').onclick = () => runSetup();
  $t('setup-remove').onclick = () => removeSetup();
  $t('tenant-disconnect').onclick = async () => {
    const result = await window.api.tenantDisconnect();
    if (!result.ok) {
      setStatus(result.error, true);
      return;
    }
    applyStatus(result.status);
    tenant.mailboxes = [];
    tenant.selected.clear();
    renderMailboxes();
    setStatus('Disconnected.');
  };
  $t('tenant-cancel').onclick = () => window.api.tenantCancel();
  const radios = document.querySelectorAll('input[name="conn-mode"]');
  for (let i = 0; i < radios.length; i++) radios[i].onchange = () => syncSecretField();

  $t('mbx-search').oninput = () => renderMailboxes();
  $t('mbx-refresh').onclick = () => loadMailboxes();
  $t('mbx-inactive').onclick = () => loadInactive();
  $t('mbx-hold-on').onclick = () => openHold(true);
  $t('mbx-hold-off').onclick = () => openHold(false);
  $t('mbx-ediscovery').onclick = () => openEdiscovery();
  $t('mbx-release').onclick = () => openRelease();
  $t('mbx-eml').onclick = () => exportEml();
  $t('mbx-pst').onclick = () => openPst();
  $t('mbx-all').onchange = () => {
    const rows = filteredMailboxes();
    if ($t('mbx-all').checked) rows.forEach((box) => tenant.selected.add(box.email.toLowerCase()));
    else rows.forEach((box) => tenant.selected.delete(box.email.toLowerCase()));
    renderMailboxes();
  };
  $t('mbx-body').onclick = (event) => {
    const row = event.target.closest('tr');
    if (!row) return;
    const email = row.getAttribute('data-email');
    if (!email) return;
    if (tenant.selected.has(email)) tenant.selected.delete(email);
    else tenant.selected.add(email);
    renderMailboxes();
  };

  $t('hold-cancel').onclick = () => { $t('hold-modal').hidden = true; };
  $t('hold-go').onclick = () => applyHold();
  $t('ediscovery-cancel').onclick = () => { $t('ediscovery-modal').hidden = true; };
  $t('ediscovery-go').onclick = () => placeEdiscovery();
  $t('release-all').onchange = () => { $t('release-name').disabled = $t('release-all').checked; };
  $t('release-cancel').onclick = () => { $t('release-modal').hidden = true; };
  $t('release-go').onclick = () => releaseHolds();
  $t('pst-cancel').onclick = () => { $t('pst-modal').hidden = true; };
  $t('pst-go').onclick = () => exportPst();

  $t('search-mode').onchange = () => syncSearchFields();
  $t('search-scope').onchange = () => syncSearchFields();
  ['search-terms', 'search-people', 'search-keyword', 'search-kql'].forEach((id) => {
    $t(id).oninput = () => syncSearchFields();
  });
  ['search-date-from', 'search-date-to'].forEach((id) => {
    $t(id).onchange = () => syncSearchFields();
    $t(id).oninput = () => syncSearchFields();
  });
  $t('search-email-only').onchange = () => syncSearchFields();
  $t('search-export').onclick = () => runSearchExport();
  $t('search-hold').onclick = () => openQueryHold();
  $t('search-continue').onclick = () => resumeCase(false);
  $t('search-download').onclick = () => resumeCase(true);
  $t('search-delete').onclick = () => deleteSearchCase();
  $t('search-cases-refresh').onclick = () => loadCollections(null, false);
  $t('search-case-name').onchange = () => refreshActivity();
  $t('qhold-cancel').onclick = () => { $t('qhold-modal').hidden = true; };
  $t('qhold-go').onclick = () => placeQueryHold();

  ['matter-name', 'matter-ref', 'matter-mailboxes', 'matter-hold-keyword',
    'matter-terms', 'matter-terms-keyword'].forEach((id) => {
    $t(id).oninput = () => renderMatterPlan();
  });
  ['matter-date-from', 'matter-date-to'].forEach((id) => {
    $t(id).onchange = () => renderMatterPlan();
    $t(id).oninput = () => renderMatterPlan();
  });
  ['step-hold-mailbox', 'step-hold-query', 'step-export-mailbox',
    'step-export-terms', 'step-export-terms-keyword'].forEach((id) => {
    $t(id).onchange = () => renderMatterPlan();
  });
  $t('matter-folder').onclick = () => chooseMatterFolder();
  $t('matter-run').onclick = () => runMatter();
  $t('matter-report').onclick = () => saveMatterReport();

  $t('trace-search').onclick = () => searchTrace();
  $t('trace-export').onclick = () => exportTrace();
  $t('trace-body').onclick = (event) => {
    const row = event.target.closest('tr');
    if (!row) return;
    openTraceDetail(Number(row.getAttribute('data-index')));
  };
  $t('trace-detail-close').onclick = () => { $t('trace-detail').hidden = true; };

  window.api.onTenantProgress((payload) => {
    if (!payload) return;
    if (payload.type === 'status' && payload.text) {
      if (payload.lane === 'search') setSearchStatus(payload.text);
      else setStatus(payload.text);
      if (payload.packageSize) showPackageSize(payload.packageSize);
      showCancelForIdle();
    }
    if (payload.type === 'setup-log' && payload.text) {
      const log = $t('setup-log');
      log.textContent = (log.textContent ? log.textContent + '\n' : '') + payload.text;
      log.scrollTop = log.scrollHeight;
    }
    if (payload.type === 'device-code-done') {
      $t('device-code-box').hidden = true;
      $t('setup-code-box').hidden = true;
    }
    if (payload.type === 'device-code') {
      const setupOpen = $t('setup-modal').hidden === false;
      if (setupOpen) {
        showDeviceCode(payload, 'setup-code-message', 'setup-code', 'setup-code-url', 'setup-code-box');
      } else {
        showDeviceCode(payload, 'device-code-message', 'device-code', 'device-code-url', 'device-code-box');
        $t('tenant-conn-modal').hidden = false;
      }
    }
  });

  window.api.onMenu('menu:tenant', () => showTenant());
  window.api.onMenu('menu:tenant-connection', () => {
    showTenant();
    openConnection();
  });

  syncSearchFields();
  renderMatterPlan();
}

bindTenant();
