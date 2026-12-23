'use strict';

// The detections panel. Loaded before app.js so these declarations exist when
// app.js wires the toolbar, and sharing its globals (`state`, `$`, `toast`,
// `applyFilters`, `buildFacets`), which are only touched once a file is open.

/** Refresh the toolbar badge from the current findings. */
function renderDetectionBadge() {
  const badge = $('detections-badge');
  const d = state.detections;
  if (!d || !d.total) {
    badge.hidden = true;
    $('detections-btn').title = 'Nothing flagged in this file (Ctrl+D)';
    return;
  }
  // The badge shows the most serious count, since that is what decides whether
  // anyone opens the panel at all.
  const level = d.counts.high ? 'high' : (d.counts.medium ? 'medium' : 'low');
  badge.hidden = false;
  badge.className = 'sev-badge ' + level;
  badge.textContent = String(d.counts[level]);
  $('detections-btn').title = d.counts.high + ' high, ' + d.counts.medium +
    ' medium, ' + d.counts.low + ' low (Ctrl+D)';
}

async function refreshDetections() {
  state.detections = await window.api.detections();
  renderDetectionBadge();
}

function openDetections() {
  if (!state.detections) return;
  renderDetections();
  $('detections-modal').hidden = false;
}

function renderDetections() {
  const d = state.detections;
  const list = $('detections-list');
  list.textContent = '';

  // The travel rules are only as good as this, so it is stated up front.
  const geo = $('geo-status');
  if (d.geo.loaded) {
    geo.className = 'geo-status';
    geo.textContent = 'IP coordinates loaded from ' + d.geo.source + ' (' +
      d.geo.entries.toLocaleString() + ' entries). Travel is measured as real distance over time.';
  } else {
    geo.className = 'geo-status warn';
    geo.textContent = 'No IP coordinates are loaded, so distances cannot be measured and nothing ' +
      'is reported as impossible travel; unfamiliar networks are still flagged. Export the IP ' +
      'list, add latitude and longitude columns, and load it back to enable travel analysis.';
  }

  // Severity tabs.
  const tabs = $('detect-filters');
  tabs.textContent = '';
  const options = [
    ['all', 'All (' + d.total + ')'],
    ['high', 'High (' + d.counts.high + ')'],
    ['medium', 'Medium (' + d.counts.medium + ')'],
    ['low', 'Low (' + d.counts.low + ')'],
  ];
  for (const [key, label] of options) {
    const btn = document.createElement('button');
    btn.className = 'btn btn-sm' + (state.detectSeverity === key ? ' active' : '');
    btn.textContent = label;
    btn.onclick = () => {
      state.detectSeverity = key;
      renderDetections();
    };
    tabs.appendChild(btn);
  }

  const shown = d.findings.filter(
    (f) => state.detectSeverity === 'all' || f.severity === state.detectSeverity
  );
  if (!shown.length) {
    const empty = document.createElement('div');
    empty.className = 'detect-empty';
    empty.textContent = d.total ? 'No findings at this severity.' : 'Nothing flagged in this file.';
    list.appendChild(empty);
  }
  for (const f of shown) list.appendChild(renderFinding(f));

  // Say which addresses were set aside, so the exclusion is auditable.
  const events = d.excludedIps.reduce((sum, e) => sum + e.events, 0);
  $('detect-footnote').textContent = d.excludedIps.length
    ? d.excludedIps.length + ' addresses (' + events.toLocaleString() + ' events) were treated as ' +
      'Microsoft service infrastructure rather than user locations: ' +
      d.excludedIps.slice(0, 4).map((e) => e.addr).join(', ') +
      (d.excludedIps.length > 4 ? ', …' : '') + '.'
    : '';
}

function renderFinding(f) {
  const card = document.createElement('div');
  card.className = 'finding ' + f.severity;

  const head = document.createElement('div');
  head.className = 'finding-head';
  const sev = document.createElement('span');
  sev.className = 'sev-badge ' + f.severity;
  sev.textContent = f.severity.toUpperCase();
  const title = document.createElement('div');
  title.className = 'finding-title';
  title.textContent = f.title;
  const rule = document.createElement('span');
  rule.className = 'finding-rule';
  rule.textContent = f.ruleLabel;
  head.append(sev, title, rule);
  card.appendChild(head);

  const summary = document.createElement('div');
  summary.className = 'finding-summary';
  summary.textContent = f.summary;
  card.appendChild(summary);

  const ev = document.createElement('div');
  ev.className = 'finding-ev';
  for (const item of f.evidence) {
    if (!item.value) continue;
    const row = document.createElement('div');
    row.className = 'dfield';
    const k = document.createElement('div');
    k.className = 'k';
    k.textContent = item.label;
    const v = document.createElement('div');
    v.className = 'v';
    v.textContent = item.value;
    row.append(k, v);
    ev.appendChild(row);
  }
  card.appendChild(ev);

  const foot = document.createElement('div');
  foot.className = 'finding-foot';
  const show = document.createElement('button');
  show.className = 'btn btn-sm';
  show.textContent = 'Show ' + f.rowIndices.length + ' record' + (f.rowIndices.length === 1 ? '' : 's');
  show.onclick = () => showFindingRecords(f);
  const when = document.createElement('span');
  when.className = 'finding-when';
  when.textContent = f.firstSeen === f.lastSeen ? f.firstSeen : f.firstSeen + ' → ' + f.lastSeen;
  foot.append(show, when);
  card.appendChild(foot);

  return card;
}

/** Close the panel and filter the table down to one finding's records. */
function showFindingRecords(f) {
  state.filters = {};
  state.search = '';
  state.timeFrom = null;
  state.timeTo = null;
  $('search').value = '';
  $('time-from').value = '';
  $('time-to').value = '';
  state.rowFilter = new Set(f.rowIndices);
  state.rowFilterLabel = f.id + ': ' + f.ruleLabel;
  $('detections-modal').hidden = true;
  buildFacets();
  applyFilters();
  toast('Showing the ' + f.rowIndices.length + ' record' +
    (f.rowIndices.length === 1 ? '' : 's') + ' behind ' + f.id + '.');
}

async function loadGeoFile() {
  const res = await window.api.loadGeo();
  if (res.canceled) return;
  if (!res.ok) {
    toast(res.error, true);
    return;
  }
  state.detections = res.detections;
  renderDetectionBadge();
  if (!$('detections-modal').hidden) renderDetections();
  toast('Loaded ' + res.entries.toLocaleString() + ' IP locations from ' + res.source +
    '. ' + res.detections.total + ' findings.');
}

async function exportFindings() {
  const res = await window.api.exportFindings();
  if (res.canceled) return;
  if (!res.ok) {
    toast(res.error, true);
    return;
  }
  toastAction('Exported ' + res.rowCount + ' findings.', 'Show file',
    () => window.api.showInFolder(res.filePath));
}

async function exportIpList() {
  const res = await window.api.exportIpList();
  if (res.canceled) return;
  if (!res.ok) {
    toast(res.error, true);
    return;
  }
  toastAction('Exported ' + res.rowCount + ' addresses. Fill in latitude and longitude, then ' +
    'load it back to enable travel analysis.', 'Show file',
  () => window.api.showInFolder(res.filePath));
}

/** Called from app.js once the DOM handlers are being attached. */
function wireDetections() {
  $('detections-btn').onclick = () => openDetections();
  $('detections-close').onclick = () => { $('detections-modal').hidden = true; };
  $('geo-btn').onclick = () => loadGeoFile();
  $('ips-btn').onclick = () => exportIpList();
  $('findings-btn').onclick = () => exportFindings();
}
