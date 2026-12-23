'use strict';

const fs = require('fs');

// Export downloads must stay on Microsoft hosts. A SAS link is common for
// Purview PST packages; anything else is refused before a byte is written.
const HOST_SUFFIXES = [
  'microsoft.com',
  'microsoftonline.com',
  'office.com',
  'office365.com',
  'outlook.com',
  'windows.net',
  'azure.com',
  'sharepoint.com',
  'microsoftusercontent.com',
  'cloud.microsoft',
];

function allowedDownloadHost(hostname) {
  const host = String(hostname || '').toLowerCase().replace(/\.$/, '');
  if (!host || host.indexOf('@') !== -1) return false;
  for (let i = 0; i < HOST_SUFFIXES.length; i++) {
    const suffix = HOST_SUFFIXES[i];
    if (host === suffix || host.endsWith('.' + suffix)) return true;
  }
  return false;
}

function assertDownloadUrl(urlString) {
  let url;
  try {
    url = new URL(String(urlString || ''));
  } catch (e) {
    throw new Error('The export link was not a valid URL.');
  }
  if (url.protocol !== 'https:') throw new Error('The export link was not https.');
  if (url.username || url.password) throw new Error('The export link must not contain credentials.');
  if (!allowedDownloadHost(url.hostname)) {
    throw new Error('The export link host is not a Microsoft host: ' + url.hostname);
  }
  return url;
}

/** A SAS link already carries its own access. Sending a bearer token with it makes the download fail. */
function linkCarriesSas(url) {
  return url.searchParams.has('sig');
}

function isSignInHost(hostname) {
  const host = String(hostname || '').toLowerCase().replace(/\.$/, '');
  return host === 'login.microsoftonline.com' ||
    host === 'login.microsoft.com' ||
    host === 'login.windows.net' ||
    host === 'login.live.com' ||
    host.endsWith('.login.microsoftonline.com');
}

function isEdiscoveryProxy(hostname) {
  const host = String(hostname || '').toLowerCase().replace(/\.$/, '');
  return host.indexOf('proxyservice.ediscovery') !== -1 && allowedDownloadHost(host);
}

function isSignInFailure(err) {
  return Boolean(err && (err.code === 'signin' || /sign-in page/i.test(err.message)));
}

/** Names and true/false flags from an export link. String values are omitted. */
function safeLinkFacts(url) {
  const keys = [];
  url.searchParams.forEach((value, key) => keys.push(String(key).slice(0, 40)));
  let flags = '';
  const match = String(url.pathname || '').match(/\(([^)]+)\)/);
  if (match) {
    try {
      const pad = match[1].replace(/-/g, '+').replace(/_/g, '/');
      const json = JSON.parse(Buffer.from(pad, 'base64').toString('utf8'));
      const bits = [];
      if (json && typeof json === 'object') {
        Object.keys(json).forEach((key) => {
          const name = String(key).slice(0, 40);
          const value = json[key];
          if (typeof value === 'boolean' || typeof value === 'number') bits.push(name + '=' + value);
          else bits.push(name);
        });
      }
      flags = bits.join(',');
    } catch (e) {
      flags = 'unreadable';
    }
  }
  return ('Link query ' + (keys.join(',') || 'none') + '. Payload ' + (flags || 'none') + '.').slice(0, 300);
}

/** A finished ZIP has an end-of-central-directory record at the end of the file. */
function zipFileComplete(filePath) {
  let stat;
  try {
    stat = fs.statSync(filePath);
  } catch (e) {
    return false;
  }
  if (!stat.isFile() || stat.size < 22) return false;
  const len = Math.min(stat.size, 65557);
  const buf = Buffer.alloc(len);
  const fd = fs.openSync(filePath, 'r');
  try {
    fs.readSync(fd, buf, 0, len, stat.size - len);
  } catch (e) {
    return false;
  } finally {
    fs.closeSync(fd);
  }
  for (let i = buf.length - 22; i >= 0; i--) {
    if (buf[i] !== 0x50 || buf[i + 1] !== 0x4b || buf[i + 2] !== 0x05 || buf[i + 3] !== 0x06) continue;
    const comment = buf.readUInt16LE(i + 20);
    if (i + 22 + comment === buf.length) return true;
  }
  return false;
}

/** A partial file is kept. The next download continues it, including after an expired token. */
function keepPartialFile(bytesKept) {
  return Number(bytesKept) > 0;
}

/** HTTP 416 means this server rejected Range. One full rewrite is allowed. */
function refuseByteRange(status, rangeFrom, alreadyRetried) {
  return status === 416 && Number(rangeFrom) > 0 && !alreadyRetried;
}

/** Headers for one export file. A SAS link stays anonymous. The eDiscovery proxy needs its own token marker. */
function pstDownloadHeaders(url, token) {
  const headers = {};
  if (linkCarriesSas(url)) return headers;
  if (!token) throw new Error('Connect to the tenant before downloading the export.');
  headers.Authorization = 'Bearer ' + token;
  if (isEdiscoveryProxy(url.hostname)) headers['X-AllowWithAADToken'] = 'true';
  return headers;
}

module.exports = {
  allowedDownloadHost,
  assertDownloadUrl,
  linkCarriesSas,
  isSignInHost,
  isEdiscoveryProxy,
  isSignInFailure,
  safeLinkFacts,
  zipFileComplete,
  keepPartialFile,
  refuseByteRange,
  pstDownloadHeaders,
};
