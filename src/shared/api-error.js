'use strict';

function cmdletSentence(text) {
  const value = String(text || '').replace(/\s+/g, ' ').trim();
  const match = value.match(/^Ex\d+\|[^|]+\|(.+)$/);
  return (match ? match[1] : value).trim();
}

/**
 * Cmdlet and Graph failures often put the useful sentence in details or
 * innererror, while the outer message only says "Error executing cmdlet".
 * A repeated copy of that outer message must not hide the detail.
 */
function errorParts(err) {
  if (!err || typeof err !== 'object') return [];
  const parts = [];
  const push = (value) => {
    const text = cmdletSentence(value);
    if (text && parts.indexOf(text) === -1) parts.push(text);
  };
  const details = err.details || err.Details;
  if (Array.isArray(details)) {
    for (let i = 0; i < details.length; i++) {
      const item = details[i];
      if (item && typeof item === 'object') push(item.message || item.Message);
      else push(item);
    }
  }
  const inner = err.innererror || err.innerError || err.InnerError;
  if (inner && typeof inner === 'object') push(inner.message || inner.Message);
  return parts;
}

function joinError(message, err) {
  let detail = String(message || '').replace(/\s+/g, ' ').trim();
  const parts = errorParts(err);
  for (let i = 0; i < parts.length; i++) {
    const part = parts[i];
    if (!part || part === detail || (detail && detail.indexOf(part) !== -1)) continue;
    detail = detail ? detail + ' ' + part : part;
  }
  return detail;
}

/** Turn a Microsoft Graph or Entra error body into one short sentence. */
function apiMessage(status, text) {
  const body = String(text || '').trim();
  let detail = '';
  if (body) {
    try {
      const parsed = JSON.parse(body);
      const err = parsed.error || parsed.Error || parsed;
      const message = err && (err.message || err.Message || err.error_description);
      const code = err && (err.code || err.Code);
      const description = parsed.error_description;
      detail = joinError(message || description || '', err);
      if (code && detail && String(detail).indexOf(String(code)) !== 0) detail = code + ': ' + detail;
      else if (code && !detail) detail = String(code);
    } catch (e) {
      detail = body.replace(/\s+/g, ' ');
    }
  }
  if (!detail) detail = 'HTTP ' + status;
  if (detail.length > 800) detail = detail.slice(0, 800) + '…';
  return detail;
}

module.exports = { apiMessage, joinError };
