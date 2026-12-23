'use strict';

const { contextBridge, ipcRenderer, webUtils } = require('electron');
const hold = require('../shared/ediscovery-hold');
const pst = require('../shared/pst-export');

/**
 * Builds the KQL for the search screen with the same module the main process
 * validates with, so the preview and the error text match what Purview is sent.
 * Pure string work; it makes no call and reaches no token.
 */
function buildSearchQuery(input) {
  const spec = input || {};
  try {
    if (spec.mode === 'people') {
      return { ok: true, query: pst.correspondenceQuery(spec.people, spec.keyword) };
    }
    if (spec.mode === 'termsKeyword') {
      return { ok: true, query: pst.termsWithKeywordQuery(spec.terms, spec.keyword) };
    }
    if (spec.mode === 'kql') {
      const query = String(spec.kql || '').trim();
      if (!query) throw new Error('Enter a search query.');
      if (query.length > 2000) throw new Error('The search is too long.');
      return { ok: true, query };
    }
    return { ok: true, query: pst.anyTermsQuery(spec.terms) };
  } catch (e) {
    return { ok: false, error: e.message };
  }
}

// The renderer has no Node access; everything it can do is listed here.
contextBridge.exposeInMainWorld('api', {
  columns: () => ipcRenderer.invoke('columns'),
  minimalColumns: () => ipcRenderer.invoke('minimal-columns'),
  openDialog: () => ipcRenderer.invoke('open-dialog'),
  load: (filePath) => ipcRenderer.invoke('load', filePath),
  rowDetail: (index) => ipcRenderer.invoke('row-detail', index),
  exportCsv: (req) => ipcRenderer.invoke('export', req),
  copy: (text) => ipcRenderer.invoke('copy', text),
  showInFolder: (filePath) => ipcRenderer.invoke('show-in-folder', filePath),
  detections: () => ipcRenderer.invoke('detections'),
  loadGeo: () => ipcRenderer.invoke('load-geo'),
  clearGeo: () => ipcRenderer.invoke('clear-geo'),
  exportFindings: () => ipcRenderer.invoke('export-findings'),
  exportIpList: () => ipcRenderer.invoke('export-ip-list'),
  pendingOpen: () => ipcRenderer.invoke('pending-open'),
  aiSettings: () => ipcRenderer.invoke('ai-settings-get'),
  saveAiSettings: (input) => ipcRenderer.invoke('ai-settings-save', input),
  testAi: () => ipcRenderer.invoke('ai-test'),
  askAi: (req) => ipcRenderer.invoke('ai-ask', req),
  tenantStatus: () => ipcRenderer.invoke('tenant:status'),
  tenantSave: (input) => ipcRenderer.invoke('tenant:save', input),
  tenantConnect: () => ipcRenderer.invoke('tenant:connect'),
  tenantSetup: (input) => ipcRenderer.invoke('tenant:setup', input),
  tenantRemoveSetup: () => ipcRenderer.invoke('tenant:remove-setup'),
  tenantDisconnect: () => ipcRenderer.invoke('tenant:disconnect'),
  tenantCancel: () => ipcRenderer.invoke('tenant:cancel'),
  tenantListMailboxes: () => ipcRenderer.invoke('tenant:list-mailboxes'),
  tenantListInactive: () => ipcRenderer.invoke('tenant:list-inactive'),
  tenantSetHold: (input) => ipcRenderer.invoke('tenant:set-hold', input),
  tenantEdiscoveryHold: (input) => ipcRenderer.invoke('tenant:ediscovery-hold', input),
  tenantLegalHolds: (input) => ipcRenderer.invoke('tenant:legal-holds', input),
  tenantFillLegalHold: (input) => ipcRenderer.invoke('tenant:fill-legal-hold', input),
  tenantReleaseHolds: (input) => ipcRenderer.invoke('tenant:release-holds', input),
  holdExportNote: (result) => hold.holdExportNote(result),
  buildSearchQuery: (input) => buildSearchQuery(input),
  buildDateRange: (from, to) => {
    try {
      return { ok: true, query: pst.dateRangeQuery(from, to) };
    } catch (e) {
      return { ok: false, error: e.message };
    }
  },
  tenantExportEml: (input) => ipcRenderer.invoke('tenant:export-eml', input),
  tenantExportPst: (input) => ipcRenderer.invoke('tenant:export-pst', input),
  tenantSubmitSearch: (input) => ipcRenderer.invoke('tenant:submit-search', input),
  tenantExportQueryPst: (input) => ipcRenderer.invoke('tenant:export-query-pst', input),
  tenantChooseFolder: () => ipcRenderer.invoke('tenant:choose-folder'),
  tenantWriteReport: (input) => ipcRenderer.invoke('tenant:write-report', input),
  tenantContinuePstCase: (input) => ipcRenderer.invoke('tenant:continue-pst-case', input),
  tenantGrantDownloadRole: () => ipcRenderer.invoke('tenant:grant-download-role'),
  tenantDownloadPstCase: (input) => ipcRenderer.invoke('tenant:download-pst-case', input),
  tenantDeleteCase: (input) => ipcRenderer.invoke('tenant:delete-case', input),
  tenantCaseProgress: (input) => ipcRenderer.invoke('tenant:case-progress', input),
  tenantListCases: () => ipcRenderer.invoke('tenant:list-cases'),
  tenantTrace: (input) => ipcRenderer.invoke('tenant:trace', input),
  tenantTraceDetail: (input) => ipcRenderer.invoke('tenant:trace-detail', input),
  tenantExportTrace: (rows) => ipcRenderer.invoke('tenant:export-trace', rows),
  telemetryStatus: () => ipcRenderer.invoke('telemetry:status'),
  reportError: (info) => ipcRenderer.invoke('telemetry:renderer-error', info),
  reportBug: (report) => ipcRenderer.invoke('telemetry:report-bug', report),
  appInfo: () => ipcRenderer.invoke('app:info'),
  checkForUpdates: () => ipcRenderer.invoke('update:check'),
  downloadUpdate: () => ipcRenderer.invoke('update:download'),
  installUpdate: () => ipcRenderer.invoke('update:install'),
  onUpdate: (event, handler) => {
    const allowed = ['checking', 'available', 'not-available', 'progress', 'downloaded', 'error'];
    if (!allowed.includes(event)) return;
    ipcRenderer.on('update:' + event, (e, payload) => handler(payload));
  },

  // Electron 32 removed File.path; this is the supported replacement for
  // resolving a dropped file to a path on disk.
  pathForFile: (file) => {
    try {
      return webUtils.getPathForFile(file);
    } catch (e) {
      return '';
    }
  },

  onProgress: (cb) => ipcRenderer.on('load:progress', (e, p) => cb(p)),
  onTenantProgress: (cb) => ipcRenderer.on('tenant:progress', (e, p) => cb(p)),
  onMenu: (channel, cb) => {
    const allowed = ['menu:open-path', 'menu:export', 'menu:close-file', 'menu:focus-search',
      'menu:clear-filters', 'menu:detections', 'menu:load-geo', 'menu:export-findings', 'menu:export-ips',
      'menu:ask', 'menu:ai-settings', 'menu:tenant', 'menu:tenant-connection',
      'menu:check-updates', 'menu:report-bug'];
    if (!allowed.includes(channel)) return;
    ipcRenderer.on(channel, (e, arg) => cb(arg));
  },
});
