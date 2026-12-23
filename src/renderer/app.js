'use strict';

// Renderer: all filtering and sorting happens here over the flat cell values
// handed over by the main process, so typing in the search box never waits on
// IPC. The main process keeps the authoritative copy for export.

const $ = (id) => document.getElementById(id);

const state = {
  columns: [],          // column metadata from the main process
  colIndex: {},         // key -> position in a row array
  rows: [],             // string[][]
  facets: {},           // key -> [{value, count}]
  meta: null,
  visible: [],          // ordered column keys shown in the table
  widths: {},           // key -> px
  filters: {},          // key -> Set of selected values
  facetOpen: {},        // key -> bool
  facetSearch: {},      // key -> string
  facetLimit: {},       // key -> number shown
  search: '',
  searchRegex: false,
  timeFrom: null,       // epoch ms
  timeTo: null,
  minimal: [],          // column keys in the "Minimal" export preset
  sortKey: 'timestamp',
  sortDir: 1,
  localTime: false,
  detections: null,     // findings from the main process
  detectSeverity: 'all',// severity tab in the detections panel
  rowFilter: null,      // Set of row indices, set by 'show records' on a finding
  rowFilterLabel: '',
  view: [],             // filtered+sorted row indices
  selected: -1,
  rowHeight: 26,
};

// ---------------------------------------------------------------- utilities

function debounce(fn, ms) {
  let t;
  return (...args) => {
    clearTimeout(t);
    t = setTimeout(() => fn(...args), ms);
  };
}

function escapeHtml(s) {
  return String(s).replace(/[&<>"']/g, (c) => (
    { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]
  ));
}

function formatBytes(n) {
  if (n < 1024) return n + ' B';
  if (n < 1024 * 1024) return (n / 1024).toFixed(1) + ' KB';
  return (n / 1024 / 1024).toFixed(1) + ' MB';
}

/** Render an ISO timestamp for display, in UTC or local per the toggle. */
function displayTime(iso) {
  if (!iso) return '';
  const d = new Date(iso);
  if (Number.isNaN(d.getTime())) return iso;
  if (!state.localTime) return iso.replace('T', ' ').replace(/\.\d+Z$/, 'Z');
  const p = (n) => String(n).padStart(2, '0');
  return d.getFullYear() + '-' + p(d.getMonth() + 1) + '-' + p(d.getDate()) + ' ' +
         p(d.getHours()) + ':' + p(d.getMinutes()) + ':' + p(d.getSeconds());
}

function toast(message, isError) {
  const el = $('toast');
  el.textContent = message;
  el.className = 'toast' + (isError ? ' error' : '');
  el.hidden = false;
  clearTimeout(toast._t);
  toast._t = setTimeout(() => { el.hidden = true; }, isError ? 7000 : 3500);
}

/** Toast with an extra action button (used to reveal an exported file). */
function toastAction(message, label, onClick) {
  const el = $('toast');
  el.className = 'toast';
  el.textContent = message + ' ';
  const btn = document.createElement('button');
  btn.className = 'btn btn-sm';
  btn.textContent = label;
  btn.onclick = () => { el.hidden = true; onClick(); };
  el.appendChild(btn);
  el.hidden = false;
  clearTimeout(toast._t);
  toast._t = setTimeout(() => { el.hidden = true; }, 12000);
}

// ---------------------------------------------------------------- loading

async function openPath(filePath) {
  if (!filePath) return;
  $('loading').hidden = false;
  $('loading-msg').textContent = 'Reading ' + filePath.split(/[\\/]/).pop() + '…';
  $('loading-bar').style.width = '0%';

  const res = await window.api.load(filePath);
  $('loading').hidden = true;

  if (!res.ok) {
    if ($('app').hidden) {
      $('welcome-error').textContent = res.error;
      $('welcome-error').hidden = false;
    }
    toast(res.error, true);
    return;
  }

  state.rows = res.rows;
  state.facets = res.facets;
  state.meta = res.meta;
  state.selected = -1;
  state.filters = {};
  state.facetSearch = {};
  state.facetLimit = {};
  state.search = '';
  state.timeFrom = null;
  state.timeTo = null;
  $('search').value = '';
  $('time-from').value = '';
  $('time-to').value = '';
  $('detail').hidden = true;

  // Default visible columns, minus any that are entirely empty in this file.
  state.visible = state.columns
    .filter((c) => c.isDefault && countPopulated(c.key) > 0)
    .map((c) => c.key);
  if (!state.visible.length) state.visible = state.columns.filter((c) => c.isDefault).map((c) => c.key);
  state.widths = {};
  state.columns.forEach((c) => { state.widths[c.key] = c.width; });

  $('welcome').hidden = true;
  $('welcome-error').hidden = true;
  $('tenant').hidden = true;
  $('app').hidden = false;
  document.body.dataset.csv = '1';

  $('file-name').textContent = res.meta.name;
  $('file-name').title = res.meta.path;
  const span = timeSpan();
  $('file-stats').textContent =
    res.meta.rowCount.toLocaleString() + ' records · ' + formatBytes(res.meta.size) +
    (span ? ' · ' + span : '');

  buildHeader();
  buildFacets();
  applyFilters();
  refreshDetections();

  if (res.meta.problems && res.meta.problems.length) {
    toast(res.meta.problems.length + ' record(s) had unreadable AuditData; they are still listed.', true);
  }
}

/** Earliest–latest timestamp in the loaded file, for the header line. */
function timeSpan() {
  const i = state.colIndex.timestamp;
  let min = '', max = '';
  for (const row of state.rows) {
    const v = row[i];
    if (!v) continue;
    if (!min || v < min) min = v;
    if (!max || v > max) max = v;
  }
  if (!min) return '';
  return min.slice(0, 16).replace('T', ' ') + ' → ' + max.slice(0, 16).replace('T', ' ') + ' UTC';
}

function countPopulated(key) {
  const i = state.colIndex[key];
  let n = 0;
  for (const row of state.rows) if (row[i] !== '') n++;
  return n;
}

// ---------------------------------------------------------------- filtering

function applyFilters() {
  const rows = state.rows;
  const tsIdx = state.colIndex.timestamp;

  // Pre-resolve the active facet filters to [columnIndex, Set] pairs.
  const facetPairs = [];
  for (const key of Object.keys(state.filters)) {
    const set = state.filters[key];
    if (set && set.size) facetPairs.push([state.colIndex[key], set]);
  }

  // The search box scans every column, not just the visible ones, so a value
  // hidden behind the column chooser still matches.
  let matcher = null;
  if (state.search) {
    if (state.searchRegex) {
      try {
        const re = new RegExp(state.search, 'i');
        matcher = (row) => row.some((v) => v && re.test(v));
        $('search').style.borderColor = '';
      } catch (e) {
        $('search').style.borderColor = 'var(--danger)';
        matcher = null;
      }
    } else {
      const needle = state.search.toLowerCase();
      matcher = (row) => {
        for (let i = 0; i < row.length; i++) {
          const v = row[i];
          if (v && v.toLowerCase().indexOf(needle) !== -1) return true;
        }
        return false;
      };
    }
  }

  const from = state.timeFrom;
  const to = state.timeTo;
  const view = [];

  const rowFilter = state.rowFilter;

  outer:
  for (let r = 0; r < rows.length; r++) {
    if (rowFilter && !rowFilter.has(r)) continue;
    const row = rows[r];

    for (let f = 0; f < facetPairs.length; f++) {
      if (!facetPairs[f][1].has(row[facetPairs[f][0]])) continue outer;
    }

    if (from !== null || to !== null) {
      const t = Date.parse(row[tsIdx]);
      if (Number.isNaN(t)) continue;
      if (from !== null && t < from) continue;
      if (to !== null && t > to) continue;
    }

    if (matcher && !matcher(row)) continue;

    view.push(r);
  }

  sortView(view);
  state.view = view;
  renderCount();
  renderChips();
  renderRows(true);
  refreshFacetCounts();
}

function sortView(view) {
  const idx = state.colIndex[state.sortKey];
  if (idx === undefined) return;
  const col = state.columns[idx];
  const dir = state.sortDir;
  const rows = state.rows;

  if (col.type === 'number') {
    view.sort((a, b) => {
      const x = parseFloat(rows[a][idx]);
      const y = parseFloat(rows[b][idx]);
      const xn = Number.isNaN(x), yn = Number.isNaN(y);
      if (xn && yn) return a - b;
      if (xn) return 1;
      if (yn) return -1;
      return (x - y) * dir || a - b;
    });
  } else {
    // ISO timestamps sort correctly as plain strings.
    view.sort((a, b) => {
      const x = rows[a][idx], y = rows[b][idx];
      if (x === y) return a - b;
      if (x === '') return 1;
      if (y === '') return -1;
      return (x < y ? -1 : 1) * dir;
    });
  }
}

function renderCount() {
  const total = state.rows.length;
  const shown = state.view.length;
  $('result-count').innerHTML = shown === total
    ? '<b>' + total.toLocaleString() + '</b> records'
    : '<b>' + shown.toLocaleString() + '</b> of ' + total.toLocaleString() + ' records';
  $('empty-msg').hidden = shown > 0;
}

function renderChips() {
  const box = $('active-filters');
  box.textContent = '';
  const add = (label, onClear) => {
    const chip = document.createElement('span');
    chip.className = 'chip';
    chip.textContent = label + ' ✕';
    chip.title = 'Remove this filter';
    chip.onclick = onClear;
    box.appendChild(chip);
  };

  for (const key of Object.keys(state.filters)) {
    const set = state.filters[key];
    if (!set || !set.size) continue;
    const col = state.columns[state.colIndex[key]];
    const values = [...set];
    const label = col.label + ': ' + (values.length > 2
      ? values.length + ' selected'
      : values.map((v) => v === '' ? '(blank)' : v).join(', '));
    add(label, () => {
      delete state.filters[key];
      buildFacets();
      applyFilters();
    });
  }
  if (state.rowFilter) {
    add(state.rowFilterLabel, () => {
      state.rowFilter = null;
      state.rowFilterLabel = '';
      buildFacets();
      applyFilters();
    });
  }
  if (state.timeFrom !== null || state.timeTo !== null) {
    add('Time range', () => {
      state.timeFrom = state.timeTo = null;
      $('time-from').value = '';
      $('time-to').value = '';
      applyFilters();
    });
  }
  if (state.search) {
    add('Search: ' + state.search, () => {
      state.search = '';
      $('search').value = '';
      applyFilters();
    });
  }
}

function clearFilters() {
  state.filters = {};
  state.rowFilter = null;
  state.rowFilterLabel = '';
  state.search = '';
  state.timeFrom = state.timeTo = null;
  $('search').value = '';
  $('time-from').value = '';
  $('time-to').value = '';
  buildFacets();
  applyFilters();
}

// ---------------------------------------------------------------- facets

function buildFacets() {
  const box = $('facets');
  box.textContent = '';

  for (const col of state.columns) {
    if (!col.facet) continue;
    const values = state.facets[col.key] || [];
    const nonEmpty = values.filter((v) => v.value !== '');
    // A facet with nothing in it, or one value covering everything, is noise.
    if (nonEmpty.length === 0) continue;
    if (values.length === 1) continue;

    const selected = state.filters[col.key];
    const open = state.facetOpen[col.key] !== undefined
      ? state.facetOpen[col.key]
      : (selected && selected.size > 0) || box.children.length < 4;

    const wrap = document.createElement('div');
    wrap.className = 'facet';

    const head = document.createElement('div');
    head.className = 'facet-head';
    head.innerHTML =
      '<h3><span class="caret">' + (open ? '▾' : '▸') + '</span>' + escapeHtml(col.label) +
      '</h3>' + (selected && selected.size
        ? '<span class="badge">' + selected.size + '</span>'
        : '<span class="facet-total">' + values.length + '</span>');
    head.onclick = () => {
      state.facetOpen[col.key] = !open;
      buildFacets();
    };
    wrap.appendChild(head);

    if (open) {
      const body = document.createElement('div');
      body.className = 'facet-body';

      if (values.length > 12) {
        const search = document.createElement('input');
        search.className = 'facet-filter';
        search.type = 'search';
        search.placeholder = 'Filter ' + col.label.toLowerCase() + '…';
        search.value = state.facetSearch[col.key] || '';
        search.oninput = () => {
          state.facetSearch[col.key] = search.value;
          const list = body.querySelector('.facet-values');
          renderFacetValues(col, list);
        };
        body.appendChild(search);
      }

      const list = document.createElement('div');
      list.className = 'facet-values';
      body.appendChild(list);
      renderFacetValues(col, list);
      wrap.appendChild(body);
    }

    box.appendChild(wrap);
  }

  // The counts just rendered are whole-file totals; bring them in line with
  // the current view so callers never have to sequence these two by hand.
  refreshFacetCounts();
}

function renderFacetValues(col, list) {
  list.textContent = '';
  const needle = (state.facetSearch[col.key] || '').toLowerCase();
  const all = state.facets[col.key] || [];
  const shown = needle
    ? all.filter((v) => String(v.value).toLowerCase().indexOf(needle) !== -1)
    : all;
  const limit = state.facetLimit[col.key] || 15;
  const slice = shown.slice(0, limit);
  const selected = state.filters[col.key];

  for (const item of slice) {
    const row = document.createElement('label');
    row.className = 'facet-value' + (item.value === '' ? ' blank' : '');

    const cb = document.createElement('input');
    cb.type = 'checkbox';
    cb.checked = !!(selected && selected.has(item.value));
    cb.onchange = () => {
      if (!state.filters[col.key]) state.filters[col.key] = new Set();
      const set = state.filters[col.key];
      if (cb.checked) set.add(item.value);
      else set.delete(item.value);
      if (!set.size) delete state.filters[col.key];
      applyFilters();
      buildFacets();
    };

    const label = document.createElement('span');
    label.className = 'label';
    label.textContent = item.value === '' ? '(blank)' : item.value;
    label.title = item.value === '' ? '(blank)' : item.value;

    const count = document.createElement('span');
    count.className = 'count';
    count.dataset.facetKey = col.key;
    count.dataset.facetValue = item.value;
    count.textContent = item.count.toLocaleString();

    row.append(cb, label, count);
    list.appendChild(row);
  }

  if (shown.length > slice.length) {
    const more = document.createElement('div');
    more.className = 'facet-more';
    more.textContent = 'Show ' + (shown.length - slice.length) + ' more…';
    more.onclick = () => {
      state.facetLimit[col.key] = limit + 50;
      renderFacetValues(col, list);
    };
    list.appendChild(more);
  }
}

/**
 * Recount each facet value against the current view so the sidebar shows what
 * is reachable given the other filters, not the whole-file totals.
 */
function refreshFacetCounts() {
  const nodes = document.querySelectorAll('[data-facet-key]');
  if (!nodes.length) return;

  const needed = new Map(); // colKey -> Map(value -> count)
  nodes.forEach((n) => {
    const key = n.dataset.facetKey;
    if (!needed.has(key)) needed.set(key, new Map());
  });

  for (const key of needed.keys()) {
    const idx = state.colIndex[key];
    const counts = needed.get(key);
    // Count against the view as filtered by everything *except* this facet,
    // which is what makes multi-select within one facet behave as an OR.
    const view = key in state.filters ? viewExcluding(key) : state.view;
    for (const r of view) {
      const v = state.rows[r][idx];
      counts.set(v, (counts.get(v) || 0) + 1);
    }
  }

  nodes.forEach((n) => {
    const c = needed.get(n.dataset.facetKey).get(n.dataset.facetValue) || 0;
    n.textContent = c.toLocaleString();
    n.style.opacity = c === 0 ? '0.4' : '1';
  });
}

/** Row indices passing every filter except the named facet. */
function viewExcluding(skipKey) {
  const rows = state.rows;
  const tsIdx = state.colIndex.timestamp;
  const pairs = [];
  for (const key of Object.keys(state.filters)) {
    if (key === skipKey) continue;
    const set = state.filters[key];
    if (set && set.size) pairs.push([state.colIndex[key], set]);
  }

  let matcher = null;
  if (state.search) {
    if (state.searchRegex) {
      try {
        const re = new RegExp(state.search, 'i');
        matcher = (row) => row.some((v) => v && re.test(v));
      } catch (e) { matcher = null; }
    } else {
      const needle = state.search.toLowerCase();
      matcher = (row) => row.some((v) => v && v.toLowerCase().indexOf(needle) !== -1);
    }
  }

  const out = [];
  outer:
  for (let r = 0; r < rows.length; r++) {
    if (state.rowFilter && !state.rowFilter.has(r)) continue;
    const row = rows[r];
    for (let f = 0; f < pairs.length; f++) {
      if (!pairs[f][1].has(row[pairs[f][0]])) continue outer;
    }
    if (state.timeFrom !== null || state.timeTo !== null) {
      const t = Date.parse(row[tsIdx]);
      if (Number.isNaN(t)) continue;
      if (state.timeFrom !== null && t < state.timeFrom) continue;
      if (state.timeTo !== null && t > state.timeTo) continue;
    }
    if (matcher && !matcher(row)) continue;
    out.push(r);
  }
  return out;
}

// ---------------------------------------------------------------- table

function buildHeader() {
  const head = $('header-row');
  head.textContent = '';
  for (const key of state.visible) {
    const col = state.columns[state.colIndex[key]];
    const th = document.createElement('div');
    th.className = 'th';
    th.style.width = state.widths[key] + 'px';
    th.title = col.label + ' — click to sort, drag the right edge to resize';
    th.textContent = col.label;

    if (state.sortKey === key) {
      const arrow = document.createElement('span');
      arrow.className = 'sort';
      arrow.textContent = state.sortDir === 1 ? '▲' : '▼';
      th.appendChild(arrow);
    }

    th.onclick = (e) => {
      if (e.target.classList.contains('grip')) return;
      if (state.sortKey === key) state.sortDir = -state.sortDir;
      else { state.sortKey = key; state.sortDir = 1; }
      buildHeader();
      sortView(state.view);
      renderRows(true);
    };

    const grip = document.createElement('div');
    grip.className = 'grip';
    grip.onmousedown = (e) => startResize(e, key, th);
    th.appendChild(grip);

    head.appendChild(th);
  }
  syncHeaderScroll();
}

function startResize(e, key, th) {
  e.preventDefault();
  e.stopPropagation();
  const startX = e.clientX;
  const startW = state.widths[key];
  const onMove = (ev) => {
    const w = Math.max(50, startW + (ev.clientX - startX));
    state.widths[key] = w;
    th.style.width = w + 'px';
    const i = state.visible.indexOf(key);
    document.querySelectorAll('.tr').forEach((tr) => {
      if (tr.children[i]) tr.children[i].style.width = w + 'px';
    });
  };
  const onUp = () => {
    document.removeEventListener('mousemove', onMove);
    document.removeEventListener('mouseup', onUp);
  };
  document.addEventListener('mousemove', onMove);
  document.addEventListener('mouseup', onUp);
}

function syncHeaderScroll() {
  $('header-row').scrollLeft = $('scroller').scrollLeft;
}

/** Windowed rendering: only the rows near the viewport exist in the DOM. */
function renderRows(resetScroll) {
  const scroller = $('scroller');
  const rowsEl = $('rows');
  const spacer = $('spacer');

  if (resetScroll) scroller.scrollTop = 0;

  const totalWidth = state.visible.reduce((sum, k) => sum + state.widths[k], 0);
  spacer.style.height = (state.view.length * state.rowHeight) + 'px';
  spacer.style.width = totalWidth + 'px';

  const viewportH = scroller.clientHeight || 600;
  const first = Math.max(0, Math.floor(scroller.scrollTop / state.rowHeight) - 8);
  const count = Math.ceil(viewportH / state.rowHeight) + 16;
  const last = Math.min(state.view.length, first + count);

  rowsEl.style.transform = 'translateY(' + (first * state.rowHeight) + 'px)';
  rowsEl.textContent = '';

  const tsIdx = state.colIndex.timestamp;
  const needle = state.search && !state.searchRegex ? state.search.toLowerCase() : '';

  const frag = document.createDocumentFragment();
  for (let i = first; i < last; i++) {
    const rowIndex = state.view[i];
    const row = state.rows[rowIndex];
    const tr = document.createElement('div');
    tr.className = 'tr' + (i % 2 ? ' odd' : '') + (rowIndex === state.selected ? ' selected' : '');
    tr.dataset.index = rowIndex;

    for (const key of state.visible) {
      const ci = state.colIndex[key];
      const col = state.columns[ci];
      const td = document.createElement('div');
      td.className = 'td' + (col.type === 'datetime' || key === 'clientIp' ? ' mono' : '');
      td.style.width = state.widths[key] + 'px';

      let text = row[ci];
      if (ci === tsIdx) text = displayTime(text);

      if (key === 'result' && text) {
        td.className += text === 'Failed' ? ' badge-fail' : ' badge-ok';
      }

      td.title = text;
      if (needle && text && text.toLowerCase().indexOf(needle) !== -1) {
        td.innerHTML = highlight(text, needle);
      } else {
        td.textContent = text;
      }
      tr.appendChild(td);
    }

    tr.onclick = () => selectRow(rowIndex);
    frag.appendChild(tr);
  }
  rowsEl.appendChild(frag);
}

function highlight(text, needle) {
  const lower = text.toLowerCase();
  let out = '';
  let i = 0;
  while (true) {
    const at = lower.indexOf(needle, i);
    if (at === -1) { out += escapeHtml(text.slice(i)); break; }
    out += escapeHtml(text.slice(i, at)) +
           '<span class="hl">' + escapeHtml(text.slice(at, at + needle.length)) + '</span>';
    i = at + needle.length;
  }
  return out;
}

async function selectRow(rowIndex) {
  state.selected = rowIndex;
  document.querySelectorAll('.tr').forEach((tr) => {
    tr.classList.toggle('selected', Number(tr.dataset.index) === rowIndex);
  });

  const detail = await window.api.rowDetail(rowIndex);
  if (!detail) return;

  $('detail').hidden = false;
  const fields = $('detail-fields');
  fields.textContent = '';
  for (const f of detail.fields) {
    const div = document.createElement('div');
    div.className = 'dfield';
    const k = document.createElement('div');
    k.className = 'k';
    k.textContent = f.label;
    const v = document.createElement('div');
    v.className = 'v';
    v.textContent = f.key === 'timestamp' ? displayTime(f.value) : f.value;
    div.append(k, v);
    fields.appendChild(div);
  }
  $('detail-json').textContent = detail.json;
  $('detail-json').dataset.raw = detail.json;
}

/** Move the selection with the arrow keys. */
function moveSelection(delta) {
  if (!state.view.length) return;
  const pos = state.view.indexOf(state.selected);
  let next = pos === -1 ? 0 : pos + delta;
  next = Math.max(0, Math.min(state.view.length - 1, next));
  const rowIndex = state.view[next];
  selectRow(rowIndex);

  const scroller = $('scroller');
  const top = next * state.rowHeight;
  if (top < scroller.scrollTop) scroller.scrollTop = top;
  else if (top + state.rowHeight > scroller.scrollTop + scroller.clientHeight) {
    scroller.scrollTop = top + state.rowHeight - scroller.clientHeight;
  }
  renderRows(false);
}

// ---------------------------------------------------------------- columns modal

function openColumnsModal() {
  const list = $('columns-list');
  list.textContent = '';
  for (const col of state.columns) {
    const populated = countPopulated(col.key);
    const label = document.createElement('label');
    if (!populated) label.className = 'empty';
    const cb = document.createElement('input');
    cb.type = 'checkbox';
    cb.checked = state.visible.includes(col.key);
    cb.dataset.key = col.key;
    const span = document.createElement('span');
    span.textContent = col.label + (populated ? '' : ' (empty)');
    span.title = col.label + ' — ' + populated.toLocaleString() + ' populated';
    label.append(cb, span);
    list.appendChild(label);
  }
  $('columns-modal').hidden = false;
}

function applyColumnsModal() {
  const checks = $('columns-list').querySelectorAll('input[type=checkbox]');
  const chosen = [];
  checks.forEach((cb) => { if (cb.checked) chosen.push(cb.dataset.key); });
  if (!chosen.length) {
    toast('Pick at least one column.', true);
    return false;
  }
  // Keep the canonical column order rather than click order.
  state.visible = state.columns.map((c) => c.key).filter((k) => chosen.includes(k));
  if (!state.visible.includes(state.sortKey)) {
    state.sortKey = state.visible[0];
    state.sortDir = 1;
    sortView(state.view);
  }
  buildHeader();
  renderRows(false);
  return true;
}

// ---------------------------------------------------------------- export modal

function openExportModal() {
  const list = $('export-columns');
  list.textContent = '';
  const minimal = state.minimal;
  for (const col of state.columns) {
    const populated = countPopulated(col.key);
    const label = document.createElement('label');
    if (!populated) label.className = 'empty';
    const cb = document.createElement('input');
    cb.type = 'checkbox';
    cb.checked = minimal.includes(col.key);
    cb.dataset.key = col.key;
    const span = document.createElement('span');
    span.textContent = col.label + (populated ? '' : ' (empty)');
    label.append(cb, span);
    list.appendChild(label);
  }
  $('scope-filtered').textContent = 'Filtered rows (' + state.view.length.toLocaleString() + ')';
  $('scope-all').textContent = 'All rows (' + state.rows.length.toLocaleString() + ')';
  $('export-status').textContent = '';
  $('export-modal').hidden = false;
}

function setExportColumns(which) {
  const minimal = state.minimal;
  $('export-columns').querySelectorAll('input[type=checkbox]').forEach((cb) => {
    const key = cb.dataset.key;
    if (which === 'minimal') cb.checked = minimal.includes(key);
    else if (which === 'visible') cb.checked = state.visible.includes(key);
    else if (which === 'all') cb.checked = true;
    else cb.checked = false;
  });
}

async function doExport() {
  const keys = [];
  $('export-columns').querySelectorAll('input[type=checkbox]').forEach((cb) => {
    if (cb.checked) keys.push(cb.dataset.key);
  });
  if (!keys.length) {
    $('export-status').textContent = 'Select at least one column.';
    return;
  }

  const scope = document.querySelector('input[name=export-scope]:checked').value;
  const timeFormat = document.querySelector('input[name=export-time]:checked').value;
  const indices = scope === 'all'
    ? state.rows.map((_, i) => i)
    : state.view.slice();

  const base = (state.meta.name || 'audit').replace(/\.csv$/i, '');
  const stamp = new Date().toISOString().slice(0, 10);
  const defaultName = base + (scope === 'all' ? '-export-' : '-filtered-') + stamp + '.csv';

  $('export-status').textContent = 'Writing ' + indices.length.toLocaleString() + ' rows…';
  const res = await window.api.exportCsv({ indices, columnKeys: keys, timeFormat, defaultName });

  if (res.canceled) { $('export-status').textContent = ''; return; }
  if (!res.ok) { $('export-status').textContent = res.error; return; }

  $('export-modal').hidden = true;
  toastAction(
    'Exported ' + res.rowCount.toLocaleString() + ' rows × ' + res.columnCount + ' columns.',
    'Show file',
    () => window.api.showInFolder(res.filePath)
  );
}

// ---------------------------------------------------------------- wiring

function parseLocalDateTime(value) {
  // <input type="datetime-local"> has no zone; the sidebar is labelled UTC, so
  // read the entered value as UTC to match the timestamps in the table.
  if (!value) return null;
  const ms = Date.parse(value + (value.length === 16 ? ':00' : '') + 'Z');
  return Number.isNaN(ms) ? null : ms;
}

async function openAiSettings() {
  const saved = await window.api.aiSettings();
  $('ai-url').value = saved.baseUrl || '';
  $('ai-model').value = saved.model || '';
  $('ai-key').value = '';
  $('ai-key').placeholder = saved.hasKey ? 'Saved on this computer' : 'API key';
  $('ai-clear').checked = false;
  $('ai-clear-wrap').hidden = !saved.hasKey;
  $('ai-settings-status').textContent = '';
  $('ai-settings-modal').hidden = false;
  $('ai-url').focus();
}

async function saveAiSettings() {
  $('ai-settings-status').textContent = 'Saving…';
  const result = await window.api.saveAiSettings({
    baseUrl: $('ai-url').value,
    model: $('ai-model').value,
    apiKey: $('ai-key').value,
    clearKey: $('ai-clear').checked,
  });
  if (!result.ok) {
    $('ai-settings-status').textContent = result.error;
    return;
  }
  $('ai-settings-modal').hidden = false;
  $('ai-key').value = '';
  $('ai-key').placeholder = result.settings.hasKey ? 'Saved on this computer' : 'API key';
  $('ai-clear').checked = false;
  $('ai-clear-wrap').hidden = !result.settings.hasKey;
  $('ai-settings-status').textContent = 'Saved.';
  if (!$('ask-modal').hidden) fillAskConfig(result.settings);
}

async function testAiSettings() {
  $('ai-settings-status').textContent = 'Saving…';
  const saved = await window.api.saveAiSettings({
    baseUrl: $('ai-url').value,
    model: $('ai-model').value,
    apiKey: $('ai-key').value,
    clearKey: $('ai-clear').checked,
  });
  if (!saved.ok) {
    $('ai-settings-status').textContent = saved.error;
    return;
  }
  $('ai-key').value = '';
  $('ai-key').placeholder = saved.settings.hasKey ? 'Saved on this computer' : 'API key';
  $('ai-clear').checked = false;
  $('ai-clear-wrap').hidden = !saved.settings.hasKey;
  $('ai-settings-status').textContent = 'Asking Open WebUI…';
  const result = await window.api.testAi();
  $('ai-settings-status').textContent = result.ok ? 'Connected. ' + result.text : result.error;
}

function fillAskConfig(settings) {
  $('ask-config').textContent = settings && settings.baseUrl
    ? settings.baseUrl + (settings.model ? ' · ' + settings.model : '')
    : 'Open WebUI is not configured. Open Settings and enter the server, key, and model.';
}

async function openAsk() {
  if ($('app').hidden) {
    toast('Open a CSV first.', true);
    return;
  }
  const saved = await window.api.aiSettings();
  fillAskConfig(saved);
  if ($('ask-modal').hidden) {
    $('ask-answer').hidden = true;
    $('ask-answer').textContent = '';
    $('ask-copy').hidden = true;
  }
  $('ask-status').textContent = state.view.length.toLocaleString() + ' rows match the current filters.';
  $('ask-modal').hidden = false;
  $('ask-question').focus();
}

async function runAsk(question) {
  $('ask-status').textContent = 'Asking Open WebUI…';
  $('ask-go').disabled = true;
  $('ask-summarize').disabled = true;
  try {
    const result = await window.api.askAi({ question: question || '', indices: state.view });
    if (!result.ok) {
      $('ask-status').textContent = result.error;
      return;
    }
    $('ask-answer').hidden = false;
    $('ask-answer').textContent = result.text;
    $('ask-copy').hidden = false;
    $('ask-status').textContent = result.note || '';
  } finally {
    $('ask-go').disabled = false;
    $('ask-summarize').disabled = false;
  }
}

function init() {
  window.api.columns().then(async (cols) => {
    state.columns = cols;
    cols.forEach((c, i) => { state.colIndex[c.key] = i; });
    state.minimal = await window.api.minimalColumns();

    const pending = await window.api.pendingOpen();
    if (pending) openPath(pending);
  });

  $('welcome-open').onclick = async () => {
    const p = await window.api.openDialog();
    if (p) openPath(p);
  };
  $('open-btn').onclick = async () => {
    const p = await window.api.openDialog();
    if (p) openPath(p);
  };

  const onSearch = debounce(() => {
    state.search = $('search').value.trim();
    applyFilters();
  }, 150);
  $('search').oninput = onSearch;
  $('search-regex').onchange = () => {
    state.searchRegex = $('search-regex').checked;
    applyFilters();
  };

  $('tz-local').onchange = () => {
    state.localTime = $('tz-local').checked;
    renderRows(false);
    if (state.selected >= 0) selectRow(state.selected);
  };

  $('time-from').onchange = () => {
    state.timeFrom = parseLocalDateTime($('time-from').value);
    applyFilters();
  };
  $('time-to').onchange = () => {
    state.timeTo = parseLocalDateTime($('time-to').value);
    applyFilters();
  };
  document.querySelectorAll('[data-range]').forEach((btn) => {
    btn.onclick = () => {
      const r = btn.dataset.range;
      if (r === 'all') {
        state.timeFrom = state.timeTo = null;
        $('time-from').value = '';
        $('time-to').value = '';
      } else {
        // Relative to the newest record, so it works on an old export too.
        const tsIdx = state.colIndex.timestamp;
        let max = 0;
        for (const row of state.rows) {
          const t = Date.parse(row[tsIdx]);
          if (!Number.isNaN(t) && t > max) max = t;
        }
        if (!max) return;
        state.timeTo = max;
        state.timeFrom = max - Number(r) * 3600 * 1000;
        $('time-from').value = new Date(state.timeFrom).toISOString().slice(0, 19);
        $('time-to').value = new Date(state.timeTo).toISOString().slice(0, 19);
      }
      applyFilters();
    };
  });

  $('clear-btn').onclick = clearFilters;
  wireDetections(); // defined in detections.js, which is loaded before this file
  $('columns-btn').onclick = openColumnsModal;
  $('columns-done').onclick = () => { if (applyColumnsModal()) $('columns-modal').hidden = true; };
  document.querySelectorAll('[data-cols]').forEach((btn) => {
    btn.onclick = () => {
      const which = btn.dataset.cols;
      $('columns-list').querySelectorAll('input[type=checkbox]').forEach((cb) => {
        const col = state.columns[state.colIndex[cb.dataset.key]];
        if (which === 'default') cb.checked = col.isDefault;
        else if (which === 'all') cb.checked = true;
        else if (which === 'none') cb.checked = false;
        else if (which === 'populated') cb.checked = countPopulated(col.key) > 0;
      });
    };
  });

  $('export-btn').onclick = openExportModal;
  $('export-cancel').onclick = () => { $('export-modal').hidden = true; };
  $('export-go').onclick = doExport;
  document.querySelectorAll('[data-export-cols]').forEach((btn) => {
    btn.onclick = () => setExportColumns(btn.dataset.exportCols);
  });

  $('detail-close').onclick = () => { $('detail').hidden = true; };
  $('detail-copy').onclick = async () => {
    await window.api.copy($('detail-json').dataset.raw || '');
    toast('AuditData JSON copied to clipboard.');
  };
  document.querySelectorAll('.tab').forEach((tab) => {
    tab.onclick = () => {
      document.querySelectorAll('.tab').forEach((t) => t.classList.remove('active'));
      tab.classList.add('active');
      const showJson = tab.dataset.tab === 'json';
      $('detail-fields').hidden = showJson;
      $('detail-json').hidden = !showJson;
    };
  });

  const scroller = $('scroller');
  scroller.addEventListener('scroll', () => {
    syncHeaderScroll();
    renderRows(false);
  }, { passive: true });
  window.addEventListener('resize', () => renderRows(false));

  // Drag and drop anywhere in the window.
  let dragDepth = 0;
  window.addEventListener('dragenter', (e) => {
    e.preventDefault();
    dragDepth++;
    $('drop-overlay').hidden = false;
  });
  window.addEventListener('dragover', (e) => e.preventDefault());
  window.addEventListener('dragleave', (e) => {
    e.preventDefault();
    if (--dragDepth <= 0) { dragDepth = 0; $('drop-overlay').hidden = true; }
  });
  window.addEventListener('drop', (e) => {
    e.preventDefault();
    dragDepth = 0;
    $('drop-overlay').hidden = true;
    const file = e.dataTransfer.files && e.dataTransfer.files[0];
    if (!file) return;
    const p = window.api.pathForFile(file);
    if (p) openPath(p);
    else toast('Could not resolve the dropped file path.', true);
  });

  document.addEventListener('keydown', (e) => {
    if (e.key === 'Escape') {
      if (!$('ai-settings-modal').hidden) { $('ai-settings-modal').hidden = true; return; }
      if (!$('ask-modal').hidden) { $('ask-modal').hidden = true; return; }
      if (!$('detections-modal').hidden) { $('detections-modal').hidden = true; return; }
      if (!$('columns-modal').hidden) { $('columns-modal').hidden = true; return; }
      if (!$('export-modal').hidden) { $('export-modal').hidden = true; return; }
      if (!$('detail').hidden) { $('detail').hidden = true; return; }
    }
    if (document.activeElement && /input|textarea/i.test(document.activeElement.tagName)) return;
    if (e.key === 'ArrowDown') { e.preventDefault(); moveSelection(1); }
    if (e.key === 'ArrowUp') { e.preventDefault(); moveSelection(-1); }
  });

  window.api.onProgress((p) => {
    const pct = p.total ? Math.round((p.bytes / p.total) * 100) : 0;
    $('loading-bar').style.width = pct + '%';
    $('loading-msg').textContent = 'Parsing… ' + p.rows.toLocaleString() + ' records';
  });

  window.api.onMenu('menu:open-path', (p) => openPath(p));
  window.api.onMenu('menu:export', () => { if (!$('app').hidden) openExportModal(); });
  window.api.onMenu('menu:focus-search', () => $('search').focus());
  window.api.onMenu('menu:clear-filters', () => { if (!$('app').hidden) clearFilters(); });
  window.api.onMenu('menu:detections', () => { if (!$('app').hidden) openDetections(); });
  window.api.onMenu('menu:load-geo', () => { if (!$('app').hidden) loadGeoFile(); });
  window.api.onMenu('menu:export-findings', () => { if (!$('app').hidden) exportFindings(); });
  window.api.onMenu('menu:export-ips', () => { if (!$('app').hidden) exportIpList(); });
  window.api.onMenu('menu:ask', () => openAsk());
  window.api.onMenu('menu:ai-settings', () => openAiSettings());
  window.api.onMenu('menu:check-updates', () => window.Updater && window.Updater.check());
  window.api.onMenu('menu:report-bug', () => window.TelemetryUI && window.TelemetryUI.open());
  $('welcome-ai').onclick = () => openAiSettings();
  $('ask-btn').onclick = () => openAsk();
  $('ai-settings-cancel').onclick = () => { $('ai-settings-modal').hidden = true; };
  $('ai-settings-save').onclick = saveAiSettings;
  $('ai-test').onclick = testAiSettings;
  $('ask-close').onclick = () => { $('ask-modal').hidden = true; };
  $('ask-settings').onclick = () => openAiSettings();
  $('ask-summarize').onclick = () => runAsk('');
  $('ask-go').onclick = () => runAsk($('ask-question').value);
  $('ask-copy').onclick = async () => {
    await window.api.copy($('ask-answer').textContent || '');
    toast('Answer copied.');
  };
  window.api.onMenu('menu:close-file', () => {
    state.rows = [];
    state.view = [];
    $('ask-modal').hidden = true;
    $('app').hidden = true;
    delete document.body.dataset.csv;
    if ($('tenant').hidden) $('welcome').hidden = false;
    document.title = 'Rubix Forensics';
  });
}

init();
