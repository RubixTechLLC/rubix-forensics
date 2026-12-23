'use strict';

// A PST of someone else's mailbox is produced by Purview eDiscovery, not by
// writing a PST locally. These are the request bodies for that job.
// A blank content query is how a collection takes every item in the locations.

const CASE_PREFIX = 'Rubix Forensics mailbox export';

function caseBody(displayName) {
  return {
    displayName: String(displayName || CASE_PREFIX).slice(0, 200),
    description: 'Created by Rubix Forensics to export mailbox content.',
  };
}

function mailboxSourceBody(email) {
  const address = String(email || '').trim();
  if (!address || address.indexOf('@') === -1) throw new Error('Choose a mailbox address.');
  return {
    dataSource: {
      '@odata.type': 'microsoft.graph.security.userSource',
      email: address,
      includedSources: 'mailbox',
    },
  };
}

function additionalMailboxSource(email) {
  return mailboxSourceBody(email).dataSource;
}

function searchBody(displayName) {
  // Standard eDiscovery rejects custodian and non-custodial bindings.
  // The mailboxes are added afterwards with additionalSources.
  return {
    displayName: String(displayName || 'Whole mailbox').slice(0, 200),
    description: 'Entire mailbox.',
    contentQuery: '',
    dataSourceScopes: 'none',
  };
}

function kqlPhrase(value) {
  const text = String(value || '').trim();
  if (!text) throw new Error('Enter a search term.');
  if (text.length > 200) throw new Error('A search term must be 200 characters or fewer.');
  if (/["\u0000-\u001f]/.test(text)) throw new Error('A search term cannot contain quotes or line breaks.');
  return '"' + text + '"';
}

function anyTermsQuery(terms) {
  const source = Array.isArray(terms) ? terms : String(terms || '').split(/\r?\n/);
  const list = [];
  const seen = new Set();
  for (let i = 0; i < source.length; i++) {
    const text = String(source[i] || '').trim();
    if (!text) continue;
    const key = text.toLowerCase();
    if (seen.has(key)) continue;
    seen.add(key);
    list.push(kqlPhrase(text));
  }
  if (!list.length) throw new Error('Enter at least one search term.');
  if (list.length > 20) throw new Error('Use 20 search terms or fewer.');
  return list.join(' OR ');
}

/** Mail to or from these people that also contains the keyword. No date limit. */
function correspondenceQuery(identities, keyword) {
  const source = Array.isArray(identities) ? identities : [];
  const people = [];
  const seen = new Set();
  for (let i = 0; i < source.length; i++) {
    const text = String(source[i] || '').trim();
    if (!text) continue;
    if (text.indexOf('@') !== -1 && (/\s/.test(text) || text.length > 320)) {
      throw new Error('A correspondent needs an email address.');
    }
    const key = text.toLowerCase();
    if (seen.has(key)) continue;
    seen.add(key);
    people.push('participants:' + kqlPhrase(text));
  }
  if (!people.length) throw new Error('Enter at least one correspondent.');
  if (people.length > 50) throw new Error('Use 50 correspondents or fewer.');
  return '(' + people.join(' OR ') + ') AND ' + kqlPhrase(keyword);
}

/**
 * Mail mentioning any of these terms that also contains the keyword. The terms
 * are matched as text anywhere in the item — sender, recipient, subject, body
 * or an attachment — so a person named in the body counts. Use this rather than
 * correspondenceQuery when the request names people but gives no mailboxes:
 * participants: only matches a resolved sender or recipient, and would miss
 * every message that merely talks about them.
 */
function termsWithKeywordQuery(terms, keyword) {
  return '(' + anyTermsQuery(terms) + ') AND ' + kqlPhrase(keyword);
}

const ISO_DATE = /^\d{4}-\d{2}-\d{2}$/;

function checkDate(value, label) {
  const text = String(value || '').trim();
  if (!text) return '';
  if (!ISO_DATE.test(text)) throw new Error('Enter the ' + label + ' date as YYYY-MM-DD.');
  const parsed = new Date(text + 'T00:00:00Z');
  if (Number.isNaN(parsed.getTime()) || parsed.toISOString().slice(0, 10) !== text) {
    throw new Error('That ' + label + ' date is not a real date.');
  }
  return text;
}

/**
 * KQL date bounds on the received date. Either end may be left out, and two
 * blanks mean no date restriction at all, which is what a request that asks
 * for every item needs: an empty string, so no clause is added.
 */
function dateRangeQuery(from, to) {
  const start = checkDate(from, 'start');
  const end = checkDate(to, 'end');
  if (start && end && start > end) throw new Error('The start date is after the end date.');
  const parts = [];
  if (start) parts.push('received>=' + start);
  if (end) parts.push('received<=' + end);
  if (!parts.length) return '';
  return parts.length === 1 ? parts[0] : '(' + parts.join(' AND ') + ')';
}

/**
 * Narrows a content query to a date range. A blank query with a range
 * collects every item in that range; a blank query with no range is left
 * blank, which is how a collection takes the whole mailbox.
 */
function withDateRange(contentQuery, from, to) {
  const range = dateRangeQuery(from, to);
  const query = String(contentQuery || '').trim();
  if (!range) return query;
  if (!query) return range;
  return '(' + query + ') AND ' + range;
}

/**
 * allTenantMailboxes searches every Exchange mailbox, including online archives.
 * A standard case that rejects that scope is retried with explicit mailboxes.
 */
function querySearchBody(displayName, contentQuery, scope) {
  const query = String(contentQuery || '').trim();
  if (!query) throw new Error('Enter a search query.');
  if (query.length > 2000) throw new Error('The search is too long.');
  const tenantWide = scope === 'allTenantMailboxes';
  const dated = /received[<>]=/.test(query);
  const limit = dated ? 'Limited to the received dates in the query.' : 'No date limit.';
  return {
    displayName: String(displayName || 'Mailbox search').slice(0, 200),
    description: tenantWide
      ? 'Every tenant mailbox, including online archives. Attachments are included. ' + limit
      : 'Mailbox search, including online archives and attachments. ' + limit,
    contentQuery: query,
    dataSourceScopes: tenantWide ? 'allTenantMailboxes' : 'none',
  };
}

/**
 * splitSource asks for one PST per mailbox. Partially indexed items are
 * included because a legal export that drops them is incomplete.
 * advancedIndexing is Premium-only, and a standard case rejects the export.
 */
function pstExportBody(displayName) {
  return {
    displayName: String(displayName || 'PST export').slice(0, 200),
    description: 'PST export from Rubix Forensics.',
    exportCriteria: 'searchHits, partiallyIndexed',
    exportLocation: 'responsiveLocations, nonresponsiveLocations',
    exportFormat: 'pst',
    additionalOptions: 'splitSource, includeFolderAndPath, condensePaths, friendlyName, includeReport',
  };
}

/**
 * Indexed search hits only. Partially indexed items are not matches, and
 * including them from every location that had a hit turns a small search
 * into a multi-gigabyte package.
 */
function searchHitExportBody(displayName) {
  return {
    displayName: String(displayName || 'PST export').slice(0, 200),
    description: 'PST export of indexed search hits from Rubix Forensics.',
    exportCriteria: 'searchHits',
    exportLocation: 'responsiveLocations',
    exportFormat: 'pst',
    additionalOptions: 'includeFolderAndPath, condensePaths, friendlyName, includeReport',
  };
}

function operationUrl(location, fallbackCaseId) {
  const value = String(location || '').trim();
  if (!value) {
    if (!fallbackCaseId) return '';
    return '';
  }
  if (/^https:\/\/graph\.microsoft\.com\//i.test(value)) return value;
  if (value.charAt(0) === '/') return 'https://graph.microsoft.com/v1.0' + value;
  return '';
}

function operationState(operation) {
  const op = operation || {};
  const err = op.error;
  let message = '';
  if (err && typeof err === 'object') message = err.message || err.code || '';
  else if (typeof err === 'string') message = err;
  return {
    status: String(op.status || ''),
    percent: op.percentProgress == null || op.percentProgress === '' ? null : Number(op.percentProgress),
    error: message,
  };
}

/**
 * A running Purview job often stays at 0% until the package is ready.
 * Say that the status check succeeded so the wait does not look frozen.
 */
function operationStatusText(label, state) {
  const status = String((state && state.status) || 'running');
  const percent = state && state.percent != null && !Number.isNaN(Number(state.percent))
    ? Number(state.percent)
    : null;
  if (status === 'running' || status === 'notStarted') {
    const reported = percent == null ? 'no progress percent yet' : percent + '%';
    return label + ' is running.\n' +
      'Purview answered the status check and reports ' + reported + '.\n' +
      'The check is healthy. A long stay at 0% is normal. The file is saved when the export finishes.';
  }
  return label + ': ' + status + (percent == null ? '' : ' (' + percent + '%)');
}

function formatBytes(bytes) {
  const n = Math.max(0, Number(bytes) || 0);
  if (n < 1024) return Math.round(n) + ' B';
  const units = ['KB', 'MB', 'GB', 'TB'];
  let value = n / 1024;
  let unit = 0;
  while (value >= 1024 && unit < units.length - 1) {
    value /= 1024;
    unit += 1;
  }
  const rounded = value >= 100 ? Math.round(value) : Math.round(value * 10) / 10;
  return rounded + ' ' + units[unit];
}

/** Sum of the sizes Purview reported for an export package. */
function packageSize(files) {
  const list = Array.isArray(files) ? files : [];
  let bytes = 0;
  for (let i = 0; i < list.length; i++) {
    bytes += Math.max(0, Number(list[i] && list[i].size) || 0);
  }
  return { files: list.length, bytes };
}

function packageSummary(files) {
  const total = packageSize(files);
  if (!total.files) return '';
  const label = total.files + (total.files === 1 ? ' file' : ' files');
  if (!total.bytes) return label;
  return label + ', ' + formatBytes(total.bytes);
}

function exportFiles(operation) {
  const list = (operation && (operation.exportFileMetadata || operation.files)) || [];
  if (!Array.isArray(list)) return [];
  const out = [];
  for (let i = 0; i < list.length; i++) {
    const file = list[i] || {};
    const downloadUrl = file.downloadUrl || file.downloadLink || file.url || '';
    if (!downloadUrl) continue;
    out.push({
      fileName: String(file.fileName || file.name || 'export.pst'),
      downloadUrl: String(downloadUrl),
      size: Number(file.size) || 0,
    });
  }
  return out;
}

/** True when the signed-in account is not already listed on the export case. */
function caseMemberMissing(members, upn) {
  const want = String(upn || '').trim().toLowerCase();
  if (!want || want.indexOf('@') === -1) return false;
  const list = Array.isArray(members) ? members : [];
  for (let i = 0; i < list.length; i++) {
    const smtp = String(list[i] && list[i].smtpAddress || '').trim().toLowerCase();
    if (smtp === want) return false;
  }
  return true;
}

function safeDownloadName(name, used) {
  const base = String(name || 'export.pst')
    .replace(/[<>:"/\\|?*\u0000-\u001f]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    .replace(/^[. ]+|[. ]+$/g, '');
  const file = (base || 'export.pst').slice(-180);
  let candidate = file;
  let n = 2;
  while (used.has(candidate.toLowerCase())) {
    const dot = file.lastIndexOf('.');
    candidate = dot > 0 ? file.slice(0, dot) + ' (' + n + ')' + file.slice(dot) : file + ' (' + n + ')';
    n++;
  }
  used.add(candidate.toLowerCase());
  return candidate;
}

module.exports = {
  CASE_PREFIX,
  caseBody,
  mailboxSourceBody,
  additionalMailboxSource,
  searchBody,
  kqlPhrase,
  anyTermsQuery,
  correspondenceQuery,
  termsWithKeywordQuery,
  dateRangeQuery,
  withDateRange,
  querySearchBody,
  pstExportBody,
  searchHitExportBody,
  operationUrl,
  operationState,
  operationStatusText,
  exportFiles,
  formatBytes,
  packageSize,
  packageSummary,
  caseMemberMissing,
  safeDownloadName,
};
