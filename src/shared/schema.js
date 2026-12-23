'use strict';

// Flattens a Purview unified-audit-log record into a flat row.
//
// Every record carries a JSON `AuditData` blob whose shape varies by workload,
// so each column below knows how to find its value across the several places
// Microsoft puts the same concept (client IP, user agent, session id, ...).

const RECORD_TYPES = {
  1: 'ExchangeAdmin',
  2: 'ExchangeItem',
  3: 'ExchangeItemGroup',
  4: 'SharePoint',
  6: 'SharePointFileOperation',
  8: 'AzureActiveDirectory',
  9: 'AzureActiveDirectoryAccountLogon',
  10: 'DataCenterSecurityCmdlet',
  11: 'ComplianceDLPSharePoint',
  13: 'ComplianceDLPExchange',
  14: 'SharePointSharingOperation',
  15: 'AzureActiveDirectoryStsLogon',
  18: 'SecurityComplianceCenterEOPCmdlet',
  20: 'PowerBIAudit',
  22: 'Yammer',
  24: 'Discovery',
  25: 'MicrosoftTeams',
  28: 'ThreatIntelligence',
  30: 'MicrosoftFlow',
  32: 'MicrosoftStream',
  36: 'SharePointListOperation',
  40: 'SecurityComplianceAlerts',
  50: 'ExchangeItemAggregated',
  61: 'HygieneEvent',
  68: 'PowerAppsPlan',
  78: 'MicrosoftForms',
  90: 'MicrosoftTeamsAdmin',
};

// ---------------------------------------------------------------- helpers

/** Look up a Name/Value pair list such as ExtendedProperties or Parameters. */
function nvLookup(list, name) {
  if (!Array.isArray(list)) return '';
  for (const entry of list) {
    if (entry && entry.Name === name) return entry.Value == null ? '' : String(entry.Value);
  }
  return '';
}

/** Render a Name/Value pair list as "a=1; b=2". */
function nvJoin(list) {
  if (!Array.isArray(list)) return '';
  return list
    .filter((e) => e && e.Name)
    .map((e) => e.Name + '=' + (e.Value == null ? '' : e.Value))
    .join('; ');
}

function uniqueJoin(values, sep) {
  const out = [];
  for (const v of values) {
    if (v === null || v === undefined || v === '') continue;
    const s = String(v);
    if (out.indexOf(s) === -1) out.push(s);
  }
  return out.join(sep || '; ');
}

/** Strip the :port suffix and [] brackets M365 sometimes appends to an IP. */
function cleanIp(value) {
  if (!value) return '';
  const ip = String(value).trim();
  if (ip.startsWith('[')) {
    const close = ip.indexOf(']');
    if (close > 0) return ip.slice(1, close);
  }
  // IPv4 with a port: 1.2.3.4:5678. IPv6 has many colons, so leave it alone.
  const parts = ip.split(':');
  if (parts.length === 2 && /^\d{1,3}(\.\d{1,3}){3}$/.test(parts[0])) return parts[0];
  return ip;
}

/** Every mail item referenced by a record, wherever it is nested. */
function mailItems(d) {
  const items = [];
  if (d.Item) items.push(d.Item);
  if (Array.isArray(d.AffectedItems)) items.push.apply(items, d.AffectedItems);
  if (Array.isArray(d.Folders)) {
    for (const f of d.Folders) if (f && Array.isArray(f.FolderItems)) items.push.apply(items, f.FolderItems);
  }
  return items;
}

/** Folder paths touched by a record. */
function folderPaths(d) {
  const paths = [];
  if (d.Item && d.Item.ParentFolder && d.Item.ParentFolder.Path) paths.push(d.Item.ParentFolder.Path);
  if (d.Folder && d.Folder.Path) paths.push(d.Folder.Path);
  if (d.DestFolder && d.DestFolder.Path) paths.push(d.DestFolder.Path);
  if (Array.isArray(d.Folders)) for (const f of d.Folders) if (f && f.Path) paths.push(f.Path);
  if (Array.isArray(d.AffectedItems)) {
    for (const it of d.AffectedItems) if (it && it.ParentFolder && it.ParentFolder.Path) paths.push(it.ParentFolder.Path);
  }
  return uniqueJoin(paths);
}

/** ActorInfoString packs client details as "Client=ActiveSync;UserAgent=..." */
function actorInfo(d, key) {
  const s = d.ActorInfoString;
  if (!s) return '';
  const m = new RegExp('(?:^|;)' + key + '=([^;]*)').exec(s);
  return m ? m[1] : '';
}

/** Normalize a timestamp to an ISO-8601 UTC string. */
function normalizeTimestamp(raw, auditData) {
  const value = String(raw || '').trim() || (auditData && auditData.CreationTime) || '';
  if (!value) return '';
  const hasZone = /[zZ]$|[+-]\d{2}:?\d{2}$/.test(value);
  const parsed = Date.parse(hasZone ? value : value + 'Z');
  return Number.isNaN(parsed) ? value : new Date(parsed).toISOString();
}

// ---------------------------------------------------------------- columns

// `get(d, row)` receives the parsed AuditData and the raw CSV row object.
// `facet: true` gives the column a checkbox filter list in the sidebar.
// `default: true` puts the column in the table on first open.
const COLUMNS = [
  {
    key: 'timestamp', label: 'Timestamp (UTC)', width: 180, type: 'datetime', default: true,
    get: (d, row) => normalizeTimestamp(row.CreationDate, d),
  },
  {
    key: 'operation', label: 'Operation', width: 175, facet: true, default: true,
    get: (d, row) => d.Operation || row.Operation || '',
  },
  {
    key: 'workload', label: 'Workload', width: 130, facet: true, default: true,
    get: (d) => d.Workload || '',
  },
  {
    key: 'recordType', label: 'Record Type', width: 200, facet: true,
    get: (d, row) => {
      const n = d.RecordType != null ? d.RecordType : row.RecordType;
      if (n === '' || n == null) return '';
      return RECORD_TYPES[n] ? RECORD_TYPES[n] + ' (' + n + ')' : 'Type ' + n;
    },
  },
  {
    key: 'userId', label: 'User', width: 225, facet: true, default: true,
    get: (d, row) => d.UserId || row.UserId || '',
  },
  {
    key: 'result', label: 'Result', width: 100, facet: true, default: true,
    get: (d) => {
      const status = d.ResultStatus == null ? '' : String(d.ResultStatus);
      if (d.Operation === 'UserLoginFailed') return 'Failed';
      // Workloads disagree on spelling: Exchange writes Succeeded/Failed,
      // Azure AD writes Success, cmdlet records write True/False. Collapse
      // them so the Result facet has one entry per outcome.
      if (status === 'True' || status === 'Success') return 'Succeeded';
      if (status === 'False' || status === 'Failure') return 'Failed';
      if (status === 'PartiallySucceeded') return 'Partially succeeded';
      return status;
    },
  },
  {
    key: 'clientIp', label: 'Client IP', width: 155, facet: true, default: true,
    get: (d) => cleanIp(d.ClientIP || d.ClientIPAddress || d.ActorIpAddress || ''),
  },
  {
    key: 'app', label: 'App / Client', width: 160, facet: true, default: true,
    get: (d) => {
      if (d.ApplicationDisplayName) return d.ApplicationDisplayName;
      const ctxApp = d.AppAccessContext && d.AppAccessContext.ClientAppName;
      if (ctxApp) return ctxApp;
      if (d.ClientProcessName) return d.ClientProcessName;
      const client = actorInfo(d, 'Client');
      if (client) return client;
      if (d.ClientInfoString) {
        const m = /Client=([^;]*)/.exec(d.ClientInfoString);
        return m && m[1] ? m[1] : d.ClientInfoString;
      }
      // Entra ID sign-in records name no application, but they do say which
      // browser was used, which is what a reviewer wants in this column.
      return nvLookup(d.DeviceProperties, 'BrowserType') || d.BrowserName || '';
    },
  },
  {
    key: 'target', label: 'Target', width: 330, default: true,
    get: (d) => {
      const subjects = uniqueJoin(mailItems(d).map((i) => i && i.Subject));
      if (subjects) return subjects;
      if (d.SourceFileName) return d.SourceFileName;
      return d.ObjectId || '';
    },
  },
  {
    key: 'platform', label: 'Platform', width: 120, facet: true,
    get: (d) => d.Platform || nvLookup(d.DeviceProperties, 'OS') || '',
  },
  {
    key: 'device', label: 'Device', width: 175, facet: true,
    get: (d) => nvLookup(d.DeviceProperties, 'DisplayName') || d.DeviceDisplayName || '',
  },
  {
    key: 'userAgent', label: 'User Agent', width: 330,
    get: (d) => d.UserAgent || nvLookup(d.ExtendedProperties, 'UserAgent') || actorInfo(d, 'UserAgent') || '',
  },
  {
    key: 'browser', label: 'Browser', width: 145, facet: true,
    get: (d) => {
      const name = d.BrowserName || nvLookup(d.DeviceProperties, 'BrowserType');
      if (!name) return '';
      return d.BrowserVersion ? name + ' ' + d.BrowserVersion : name;
    },
  },
  {
    key: 'folder', label: 'Folder', width: 170, facet: true,
    get: (d) => folderPaths(d),
  },
  {
    key: 'recipients', label: 'Recipients', width: 265,
    get: (d) => {
      const addrs = [];
      for (const item of mailItems(d)) {
        if (item && Array.isArray(item.Recipients)) {
          for (const r of item.Recipients) if (r) addrs.push(r.Address || r.Name);
        }
      }
      return uniqueJoin(addrs, ', ');
    },
  },
  {
    key: 'attachments', label: 'Attachments', width: 220,
    get: (d) => uniqueJoin(mailItems(d).map((i) => i && i.Attachments)),
  },
  {
    key: 'internetMessageId', label: 'Internet Message Id', width: 265,
    get: (d) => uniqueJoin(mailItems(d).map((i) => i && i.InternetMessageId)),
  },
  {
    key: 'mailAccessType', label: 'Mail Access', width: 110, facet: true,
    get: (d) => nvLookup(d.OperationProperties, 'MailAccessType')
      || nvLookup(d.OperationProperties, 'AttachmentAccessType') || '',
  },
  {
    key: 'itemCount', label: 'Items', width: 70, type: 'number',
    get: (d) => {
      if (d.OperationCount != null) return d.OperationCount;
      return mailItems(d).length || '';
    },
  },
  {
    key: 'sizeBytes', label: 'Size (bytes)', width: 110, type: 'number',
    get: (d) => {
      if (d.FileSizeBytes != null) return d.FileSizeBytes;
      if (d.FileSyncBytesCommitted != null) return d.FileSyncBytesCommitted;
      let total = 0;
      for (const item of mailItems(d)) {
        if (item && typeof item.SizeInBytes === 'number') total += item.SizeInBytes;
      }
      return total || '';
    },
  },
  { key: 'fileName', label: 'File Name', width: 245, get: (d) => d.SourceFileName || '' },
  { key: 'fileExt', label: 'Ext', width: 70, facet: true, get: (d) => d.SourceFileExtension || '' },
  { key: 'siteUrl', label: 'Site URL', width: 285, facet: true, get: (d) => d.SiteUrl || '' },
  { key: 'relativeUrl', label: 'Relative URL', width: 330, get: (d) => d.SourceRelativeUrl || '' },
  { key: 'objectId', label: 'Object Id', width: 345, get: (d) => d.ObjectId || '' },
  { key: 'itemType', label: 'Item Type', width: 110, facet: true, get: (d) => d.ItemType || '' },
  {
    key: 'sharing', label: 'Sharing', width: 150,
    get: (d) => uniqueJoin([d.Permission, d.SharingLinkScope], ' / '),
  },
  {
    key: 'mailboxOwner', label: 'Mailbox Owner', width: 225, facet: true,
    get: (d) => d.MailboxOwnerUPN || '',
  },
  {
    key: 'externalAccess', label: 'External Access', width: 120, facet: true,
    get: (d) => (d.ExternalAccess == null ? '' : String(d.ExternalAccess)),
  },
  { key: 'geo', label: 'Geo', width: 80, facet: true, get: (d) => d.GeoLocation || '' },
  {
    key: 'managedDevice', label: 'Managed Device', width: 125, facet: true,
    get: (d) => (d.IsManagedDevice == null ? '' : String(d.IsManagedDevice)),
  },
  {
    key: 'authType', label: 'Auth Type', width: 155, facet: true,
    get: (d) => d.AuthenticationType || nvLookup(d.ExtendedProperties, 'RequestType') || '',
  },
  {
    key: 'error', label: 'Error', width: 185,
    get: (d) => {
      const num = d.ErrorNumber && String(d.ErrorNumber) !== '0' ? String(d.ErrorNumber) : '';
      return uniqueJoin([d.LogonError, num], ' ');
    },
  },
  { key: 'parameters', label: 'Parameters', width: 390, get: (d) => nvJoin(d.Parameters) },
  {
    key: 'modifiedProperties', label: 'Modified Properties', width: 265,
    get: (d) => {
      const mp = d.ModifiedProperties;
      if (!Array.isArray(mp) || mp.length === 0) return '';
      if (typeof mp[0] === 'string') return mp.join('; ');
      return nvJoin(mp);
    },
  },
  {
    key: 'sessionId', label: 'Session Id', width: 285, facet: true,
    get: (d) => {
      const ctx = d.AppAccessContext || {};
      return d.SessionId || ctx.AADSessionId || nvLookup(d.DeviceProperties, 'SessionId') || '';
    },
  },
  {
    key: 'appId', label: 'App Id', width: 285, facet: true,
    get: (d) => d.ApplicationId || d.AppId || d.ClientAppId || '',
  },
  {
    key: 'correlationId', label: 'Correlation Id', width: 285,
    get: (d) => d.CorrelationId || d.CorrelationID
      || (d.AppAccessContext && d.AppAccessContext.CorrelationId) || '',
  },
  {
    key: 'originatingServer', label: 'Originating Server', width: 225,
    get: (d) => String(d.OriginatingServer || '').trim(),
  },
  {
    key: 'organization', label: 'Organization', width: 205, facet: true,
    get: (d) => d.OrganizationName || '',
  },
  {
    key: 'adminUnits', label: 'Admin Units', width: 185,
    get: (d, row) => row.AssociatedAdminUnitsNames || '',
  },
  { key: 'recordId', label: 'Record Id', width: 305, get: (d, row) => row.RecordId || d.Id || '' },
];

const COLUMN_KEYS = COLUMNS.map((c) => c.key);

// Columns written by the "Minimal" export preset: the who / when / where / what
// a reviewer actually reads.
const MINIMAL_EXPORT = ['timestamp', 'operation', 'userId', 'clientIp', 'app', 'target', 'result'];

/**
 * Turn one raw CSV row object into a flat array of cell values ordered to match
 * COLUMNS. Returns `{ values, auditData, error }`.
 */
function normalizeRow(row) {
  let auditData = {};
  let error = '';
  if (row.AuditData) {
    try {
      auditData = JSON.parse(row.AuditData);
      if (auditData === null || typeof auditData !== 'object') auditData = {};
    } catch (e) {
      error = 'AuditData is not valid JSON: ' + e.message;
      auditData = {};
    }
  }
  const values = COLUMNS.map((col) => {
    let v;
    try {
      v = col.get(auditData, row);
    } catch (e) {
      v = '';
    }
    if (v === null || v === undefined) return '';
    return typeof v === 'string' ? v : String(v);
  });
  return { values, auditData, error };
}

/** Column metadata safe to send to the renderer (no functions). */
function columnMeta() {
  return COLUMNS.map((c) => ({
    key: c.key,
    label: c.label,
    width: c.width,
    type: c.type || 'text',
    facet: !!c.facet,
    isDefault: !!c.default,
  }));
}

module.exports = {
  COLUMNS,
  COLUMN_KEYS,
  MINIMAL_EXPORT,
  RECORD_TYPES,
  normalizeRow,
  columnMeta,
  cleanIp,
  nvLookup,
  nvJoin,
  folderPaths,
  normalizeTimestamp,
};
