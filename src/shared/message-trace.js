'use strict';

// Exchange message trace is the delivery log: who sent, who received, and
// what Exchange did with the message. It is not the message body. One request
// can cover at most 10 days, and nothing older than 90 days.

const MS_DAY = 24 * 60 * 60 * 1000;
const MAX_WINDOW = 10 * MS_DAY - 60 * 1000;
const MAX_AGE = 90 * MS_DAY;
const SKEW = 5 * 60 * 1000;

const TRACE_STATUSES = [
  '',
  'delivered',
  'failed',
  'pending',
  'expanded',
  'quarantined',
  'filteredasspam',
  'gettingstatus',
];

function odataString(value) {
  return "'" + String(value).replace(/'/g, "''") + "'";
}

function isoSeconds(ms) {
  return new Date(ms).toISOString().replace(/\.\d{3}Z$/, 'Z');
}

function traceWindows(startIso, endIso, nowMs) {
  const start = Date.parse(startIso);
  const end = Date.parse(endIso);
  if (Number.isNaN(start) || Number.isNaN(end)) throw new Error('Enter a start and an end time.');
  if (end <= start) throw new Error('The end time has to be after the start time.');
  const now = nowMs == null ? Date.now() : nowMs;
  if (start < now - MAX_AGE - SKEW) throw new Error('Message trace only covers the last 90 days.');
  if (end > now + SKEW) throw new Error('The end time is in the future.');
  const windows = [];
  let cursor = start;
  while (cursor < end) {
    const next = Math.min(cursor + MAX_WINDOW, end);
    windows.push({ start: isoSeconds(cursor), end: isoSeconds(next) });
    if (next <= cursor) break;
    cursor = next;
  }
  return windows;
}

function checkAddress(value, label) {
  const text = String(value || '').trim();
  if (!text) return '';
  if (text.length > 320 || /\s/.test(text) || text.indexOf('@') === -1 || /[()]/.test(text)) {
    throw new Error(label + ' must be an email address.');
  }
  return text;
}

function normalizeQuery(input) {
  const query = {
    sender: checkAddress(input && input.sender, 'Sender'),
    recipient: checkAddress(input && input.recipient, 'Recipient'),
    subject: String((input && input.subject) || '').replace(/[\u0000-\u001f]/g, '').trim(),
    status: String((input && input.status) || '').trim().toLowerCase(),
    messageId: String((input && input.messageId) || '').trim(),
    start: input && input.start,
    end: input && input.end,
  };
  if (query.subject.length > 200) throw new Error('Subject text must be 200 characters or fewer.');
  if (query.messageId.length > 500) throw new Error('That message id is too long.');
  if (query.messageId && /[\u0000-\u001f]/.test(query.messageId)) {
    throw new Error('The message id contains a control character.');
  }
  if (TRACE_STATUSES.indexOf(query.status) === -1) throw new Error('That delivery status is not recognized.');
  return query;
}

function traceFilter(window, query) {
  const parts = [
    'receivedDateTime ge ' + window.start,
    'receivedDateTime le ' + window.end,
  ];
  if (query.sender) parts.push('senderAddress eq ' + odataString(query.sender));
  if (query.recipient) parts.push('recipientAddress eq ' + odataString(query.recipient));
  if (query.subject) parts.push('contains(subject, ' + odataString(query.subject) + ')');
  if (query.status) parts.push('status eq ' + odataString(query.status));
  if (query.messageId) parts.push('messageId eq ' + odataString(query.messageId));
  return parts.join(' and ');
}

function traceUrl(filter, top) {
  const url = new URL('https://graph.microsoft.com/beta/admin/exchange/tracing/messageTraces');
  if (filter) url.searchParams.set('$filter', filter);
  const size = Number(top) || 1000;
  url.searchParams.set('$top', String(Math.min(5000, Math.max(1, size))));
  return url.toString();
}

function detailUrl(id, recipient) {
  const traceId = String(id || '').trim();
  if (!/^[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}$/.test(traceId)) {
    throw new Error('That trace id is not valid.');
  }
  const address = checkAddress(recipient, 'Recipient');
  if (!address) throw new Error('Enter the recipient address for this trace.');
  return 'https://graph.microsoft.com/beta/admin/exchange/tracing/messageTraces/' +
    traceId + "/getDetailsByRecipient(recipientAddress='" + address.replace(/'/g, "''") + "')";
}

function normalizeTrace(row) {
  if (!row || typeof row !== 'object') return null;
  const received = row.receivedDateTime ? new Date(row.receivedDateTime) : null;
  return {
    id: String(row.id || ''),
    sender: String(row.senderAddress || ''),
    recipient: String(row.recipientAddress || ''),
    messageId: String(row.messageId || ''),
    received: received && !Number.isNaN(received.getTime()) ? received.toISOString() : '',
    subject: String(row.subject || ''),
    size: Number(row.size) || 0,
    fromIp: String(row.fromIP || row.fromIp || ''),
    toIp: String(row.toIP || row.toIp || ''),
    status: String(row.status || ''),
  };
}

function normalizeDetail(row) {
  if (!row || typeof row !== 'object') return null;
  const when = row.dateTime ? new Date(row.dateTime) : null;
  return {
    dateTime: when && !Number.isNaN(when.getTime()) ? when.toISOString() : '',
    event: String(row.event || ''),
    action: String(row.action || ''),
    description: String(row.description || ''),
    data: String(row.data || ''),
  };
}

function traceErrorHint(message) {
  const text = String(message || '');
  if (text.indexOf('8bd644d1-64a1-4d4b-ae52-2e0cbf64e373') !== -1 || /service principal/i.test(text)) {
    return text + ' Message trace needs application permission ExchangeMessageTrace.Read.All, and a service principal for app 8bd644d1-64a1-4d4b-ae52-2e0cbf64e373 in this tenant. Provisioning can take several hours.';
  }
  return text;
}

module.exports = {
  TRACE_STATUSES,
  odataString,
  traceWindows,
  normalizeQuery,
  traceFilter,
  traceUrl,
  detailUrl,
  normalizeTrace,
  normalizeDetail,
  traceErrorHint,
};
