'use strict';

// Purview eDiscovery hold request bodies. A blank query is not used: the hold
// is the locations themselves, so every item in those locations is preserved.
// "mailbox, site" is the Graph sourceType flag pair. For a person, mailbox is
// Exchange (Teams chats live there) and site is their OneDrive. For a group,
// mailbox is the group mailbox and site is the SharePoint site behind the team.

const RUBIX_CASE_PREFIX = 'Rubix Forensics';
const MAX_MAILBOXES = 200;
const MAX_GROUPS = 100;
const MAX_SITES = 50;
const USER_SOURCES = 'mailbox, site';
const GROUP_SOURCES = 'mailbox, site';
const GUID = /^[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}$/;
const SHAREPOINT_HOST = /^[a-z0-9-]+(?:\.[a-z0-9-]+)*\.sharepoint\.com$/;
const CUSTODIAL_TYPES = new Set(['', 'User', 'UserMailbox', 'LinkedMailbox']);

function matterName(name) {
  const raw = String(name || '').trim();
  if (/[\u0000-\u001f]/.test(raw)) throw new Error('The matter name cannot contain line breaks.');
  const value = raw.replace(/ +/g, ' ');
  if (!value) throw new Error('Enter a matter name. It becomes the eDiscovery case name.');
  if (value.length > 200) throw new Error('The matter name must be 200 characters or fewer.');
  return value;
}

function caseBody(name, comment) {
  const displayName = matterName(name);
  const note = String(comment || '').trim();
  if (note.length > 900) throw new Error('The comment must be 900 characters or fewer.');
  return {
    displayName,
    description: (note ? note + ' ' : '') + 'Created by Rubix Forensics to place an eDiscovery hold.',
  };
}

function requireAddress(email) {
  const address = String(email || '').trim();
  if (!address || address.length > 320 || address.indexOf('@') === -1 || /\s/.test(address) || /[()]/.test(address)) {
    throw new Error('Choose a mailbox address.');
  }
  return address;
}

function custodianBody(email) {
  return { email: requireAddress(email) };
}

function userSourceBody(email) {
  return { email: requireAddress(email), includedSources: USER_SOURCES };
}

function mailboxOnlyBody(email) {
  return { email: requireAddress(email), includedSources: 'mailbox' };
}

function groupSourceBody(group) {
  const source = group || {};
  const id = String(source.id || '');
  const mail = String(source.mail || '').trim();
  if (GUID.test(id)) {
    return {
      'group@odata.bind': 'https://graph.microsoft.com/v1.0/groups/' + id,
      includedSources: GROUP_SOURCES,
    };
  }
  if (mail && mail.indexOf('@') !== -1 && !/\s/.test(mail)) {
    return {
      group: { mail },
      includedSources: GROUP_SOURCES,
    };
  }
  return null;
}

function noncustodialUserBody(email) {
  return {
    dataSource: {
      '@odata.type': 'microsoft.graph.security.userSource',
      email: requireAddress(email),
      includedSources: 'mailbox',
    },
  };
}

function oneSite(value) {
  const text = String(value || '').trim();
  if (!text) return '';
  let parsed;
  try {
    parsed = new URL(text);
  } catch (e) {
    throw new Error(text + ' is not a SharePoint site URL.');
  }
  if (parsed.protocol !== 'https:' || parsed.username || parsed.password) {
    throw new Error(text + ' is not a SharePoint site URL.');
  }
  const host = parsed.hostname.toLowerCase();
  if (!SHAREPOINT_HOST.test(host)) {
    throw new Error(text + ' is not a SharePoint site URL. Use https://tenant.sharepoint.com/...');
  }
  let path = parsed.pathname || '/';
  if (path.length > 1 && path.charAt(path.length - 1) === '/') path = path.slice(0, -1);
  return 'https://' + host + path;
}

function parseSiteUrls(value) {
  const lines = Array.isArray(value) ? value : String(value || '').split(/\r?\n/);
  const out = [];
  const seen = new Set();
  for (let i = 0; i < lines.length; i++) {
    const url = oneSite(lines[i]);
    if (!url) continue;
    if (seen.has(url)) continue;
    seen.add(url);
    out.push(url);
  }
  if (out.length > MAX_SITES) throw new Error('Add 50 SharePoint sites or fewer.');
  return out;
}

function noncustodialSiteBody(webUrl) {
  return {
    dataSource: {
      '@odata.type': 'microsoft.graph.security.siteSource',
      site: { webUrl: oneSite(webUrl) },
    },
  };
}

/**
 * A blank query holds every item in the mailboxes added to the policy.
 * A query holds only the matching mail. The case is left in Purview.
 */
function legalHoldBody(name, comment, contentQuery) {
  const displayName = matterName(name);
  const note = String(comment || '').trim();
  if (note.length > 900) throw new Error('The comment must be 900 characters or fewer.');
  const query = String(contentQuery || '').trim();
  if (query.length > 2000) throw new Error('The hold query must be 2000 characters or fewer.');
  const body = {
    displayName,
    description: (note ? note + ' ' : '') + 'Created by Rubix Forensics. Leave this hold in place until it is released in Purview.',
  };
  if (query) body.contentQuery = query;
  return body;
}

function holdMailboxSource(email) {
  return { email: requireAddress(email), includedSources: 'mailbox' };
}

/** Relative Graph path for one JSON batch of mailbox holds. */
function graphBatchPath(absoluteUrl) {
  let parsed;
  try {
    parsed = new URL(String(absoluteUrl || ''));
  } catch (e) {
    throw new Error('Refused a link that was not Microsoft Graph.');
  }
  if (parsed.protocol !== 'https:' || parsed.hostname !== 'graph.microsoft.com') {
    throw new Error('Refused a link that was not Microsoft Graph.');
  }
  let path = parsed.pathname || '';
  if (path.indexOf('/v1.0/') === 0) path = path.slice('/v1.0'.length);
  if (!/^\/security\/cases\/ediscoveryCases\/[^/]+\/legalHolds\/[^/]+\/userSources$/.test(path)) {
    throw new Error('Refused a hold link that was not a mailbox hold.');
  }
  return path;
}

/** One Graph $batch body. Each request is one mailbox, up to 20. */
function holdBatchBody(path, emails) {
  const list = Array.isArray(emails) ? emails : [];
  if (!list.length || list.length > 20) throw new Error('A hold batch must contain 1 to 20 mailboxes.');
  const requests = [];
  for (let i = 0; i < list.length; i++) {
    requests.push({
      id: String(i + 1),
      method: 'POST',
      url: path,
      headers: { 'Content-Type': 'application/json' },
      body: holdMailboxSource(list[i]),
    });
  }
  return { requests };
}

/** placed, retry, or failed for one response inside a Graph batch. */
function classifyHoldStatus(status, message) {
  const code = Number(status) || 0;
  const text = String(message || '');
  if (code >= 200 && code < 300) return 'placed';
  if (code === 409 || /already exist|already added|conflict|duplicate/i.test(text)) return 'placed';
  if (holdErrorRetryable(code, text)) return 'retry';
  return 'failed';
}

/** One line of hold progress for the tenant status area. */
function holdProgressText(label, counts) {
  const info = counts || {};
  const finished = Number(info.finished) || 0;
  const total = Number(info.total) || 0;
  const placed = Number(info.placed) || 0;
  const failed = Number(info.failed) || 0;
  let text = 'Hold "' + label + '" is running.\n' +
    finished + ' of ' + total + ' finished. ' + placed + ' placed, ' + failed + ' failed.';
  const detail = String(info.detail || '').replace(/\s+/g, ' ').trim();
  if (detail) text += '\n' + detail.slice(0, 180);
  return text;
}

function policyVerdict(status) {
  const value = String(status || '').replace(/\s/g, '').toLowerCase();
  if (value === 'success' || value === 'applied') return 'applied';
  if (value === 'pending' || value === 'applying') return 'applying';
  if (value === 'error' || value === 'failed') return 'error';
  return 'unknown';
}

/** Cases this app creates. Release will not touch a case outside this name. */
function isRubixCaseName(name) {
  const value = String(name || '').trim();
  return value === RUBIX_CASE_PREFIX || value.startsWith(RUBIX_CASE_PREFIX + ' ');
}

/** Newest Purview collection first. Blank and repeated names are dropped. */
function collectionList(rows) {
  const seen = new Set();
  const out = [];
  const list = Array.isArray(rows) ? rows : [];
  for (let i = 0; i < list.length; i++) {
    const row = list[i] || {};
    const name = String(row.displayName || '').trim();
    if (!name || seen.has(name)) continue;
    seen.add(name);
    out.push({
      name,
      created: String(row.createdDateTime || ''),
      status: String(row.status || ''),
    });
  }
  out.sort((a, b) => String(b.created).localeCompare(String(a.created)) || a.name.localeCompare(b.name));
  return out;
}

/** Purview often returns 500 when several adds hit one hold at the same time. */
function holdErrorRetryable(status, message) {
  const code = Number(status) || 0;
  if (code === 429 || code === 500 || code === 502 || code === 503 || code === 504) return true;
  return /InternalServerError|unexpected error|timed out|temporar|timeout|could not reach|ENOTFOUND|ECONNRESET|ETIMEDOUT|EAI_AGAIN/i.test(String(message || ''));
}

function applyHoldBody(ids) {
  const list = [];
  for (let i = 0; i < (ids || []).length; i++) {
    const id = String(ids[i] || '').trim();
    if (id) list.push(id);
  }
  if (!list.length) throw new Error('There is no custodian to place on hold.');
  return { ids: list };
}

function memberGroups(records) {
  const out = [];
  const seen = new Set();
  const list = records || [];
  for (let i = 0; i < list.length; i++) {
    const raw = list[i];
    if (!raw || typeof raw !== 'object') continue;
    const types = raw.groupTypes || [];
    if (!Array.isArray(types) || types.indexOf('Unified') === -1) continue;
    const id = GUID.test(String(raw.id || '')) ? String(raw.id) : '';
    const mail = String(raw.mail || '').trim();
    if (!id && !mail) continue;
    const key = (id || mail).toLowerCase();
    if (seen.has(key)) continue;
    seen.add(key);
    out.push({
      id,
      mail,
      displayName: String(raw.displayName || mail || id),
    });
  }
  out.sort((a, b) => a.displayName.localeCompare(b.displayName) || a.mail.localeCompare(b.mail));
  return out;
}

function limitGroups(groups) {
  const list = groups || [];
  if (list.length <= MAX_GROUPS) return { groups: list, omitted: 0 };
  return { groups: list.slice(0, MAX_GROUPS), omitted: list.length - MAX_GROUPS };
}

function holdVerdict(status) {
  const value = String(status || '').replace(/\s/g, '').toLowerCase();
  if (value === 'applied' || value === 'success') return 'applied';
  if (value === 'applying' || value === 'pending') return 'applying';
  if (value === 'partial') return 'partial';
  if (value === 'error' || value === 'failed') return 'error';
  if (value === 'notapplied') return 'notApplied';
  return 'unknown';
}

function locationSummary(sources) {
  const parts = [];
  const list = sources || [];
  for (let i = 0; i < list.length && parts.length < 8; i++) {
    const source = list[i] || {};
    const name = String(source.displayName || source.email || source.siteWebUrl || 'source');
    parts.push(name + ' (' + holdVerdict(source.holdStatus) + ')');
  }
  if (list.length > parts.length) parts.push((list.length - parts.length) + ' more');
  return parts.join(', ');
}

function groupListHint(message) {
  const text = String(message || '');
  if (/403|authorization|privilege|access denied|insufficient/i.test(text)) {
    return text + ' Grant GroupMember.Read.All and connect again.';
  }
  return text;
}

function isCustodial(row) {
  if (row && row.inactive) return false;
  const type = String((row && row.type) || '');
  return CUSTODIAL_TYPES.has(type);
}

function prepare(input) {
  const source = input || {};
  const comment = String(source.comment || '').trim();
  const body = caseBody(source.name, comment);
  const includeGroups = source.includeGroups !== false;
  const sites = parseSiteUrls(source.sites);
  const rows = Array.isArray(source.mailboxes) ? source.mailboxes : [];
  if (!rows.length) throw new Error('Select at least one mailbox.');
  if (rows.length > MAX_MAILBOXES) {
    throw new Error('Place an eDiscovery hold on 200 mailboxes or fewer at a time.');
  }
  const custodians = [];
  const mailboxes = [];
  const seen = new Set();
  for (let i = 0; i < rows.length; i++) {
    const row = typeof rows[i] === 'string' ? { email: rows[i] } : (rows[i] || {});
    const email = requireAddress(row.email);
    const key = email.toLowerCase();
    if (seen.has(key)) continue;
    seen.add(key);
    if (isCustodial(row)) custodians.push({ email, type: String(row.type || '') });
    else mailboxes.push({ email, type: String(row.type || ''), inactive: Boolean(row.inactive) });
  }
  return { caseBody: body, includeGroups, custodians, mailboxes, sites };
}

/**
 * A standard or unlicensed tenant cannot place an eDiscovery hold.
 * That limit must not stop a mailbox export.
 */
function holdIsUnsupported(message) {
  const text = String(message || '').toLowerCase();
  const markers = [
    'license',
    'not supported',
    'notsupported',
    'methodnotallowed',
    'does not permit',
    "doesn't permit",
    'not permitted',
    'standard case',
    'standard ediscovery',
  ];
  for (let i = 0; i < markers.length; i++) {
    if (text.indexOf(markers[i]) !== -1) return true;
  }
  return false;
}

/**
 * A PST export continues when the optional eDiscovery hold cannot be placed.
 * Cancel stops the export. A license or standard-case refusal is a note.
 */
function holdExportNote(result) {
  if (result && result.canceled) return { continueExport: false, note: '', canceled: true };
  const error = String((result && result.error) || '');
  if (result && !result.ok && (error === 'Canceled.' || /\bcanceled\b/i.test(error))) {
    return { continueExport: false, note: '', canceled: true };
  }
  if (!result || !result.ok) {
    const unsupported = Boolean(result && result.unsupported) || holdIsUnsupported(error);
    const lead = unsupported
      ? 'This tenant cannot place an eDiscovery hold, so that step was skipped. The export is continuing.'
      : 'The eDiscovery hold was not placed. The export is continuing.';
    return { continueExport: true, note: error ? lead + ' ' + error : lead, canceled: false };
  }
  const info = result.result || {};
  const rows = Array.isArray(info.results) ? info.results : [];
  const failed = rows.filter((row) => row && !row.ok);
  let note = 'eDiscovery hold case "' + String(info.caseName || '') + '" was left in Purview.';
  if (failed.length) {
    note += ' ' + failed.length + ' location' + (failed.length === 1 ? ' was' : 's were') + ' not held.';
    if (failed[0] && failed[0].error) note += ' ' + failed[0].error;
  }
  return { continueExport: true, note, canceled: false };
}

module.exports = {
  MAX_MAILBOXES,
  MAX_GROUPS,
  MAX_SITES,
  USER_SOURCES,
  matterName,
  caseBody,
  custodianBody,
  userSourceBody,
  mailboxOnlyBody,
  groupSourceBody,
  noncustodialUserBody,
  noncustodialSiteBody,
  parseSiteUrls,
  legalHoldBody,
  holdMailboxSource,
  graphBatchPath,
  holdBatchBody,
  classifyHoldStatus,
  holdProgressText,
  policyVerdict,
  RUBIX_CASE_PREFIX,
  isRubixCaseName,
  collectionList,
  holdErrorRetryable,
  applyHoldBody,
  memberGroups,
  limitGroups,
  holdVerdict,
  locationSummary,
  groupListHint,
  prepare,
  holdIsUnsupported,
  holdExportNote,
};
