'use strict';

const fs = require('fs');
const http = require('http');
const https = require('https');

const { apiMessage } = require('../shared/api-error');
const { assertDownloadUrl, isSignInHost, refuseByteRange } = require('../shared/download');

function openStream(options) {
  const url = new URL(options.url);
  if (url.protocol !== 'https:' && url.protocol !== 'http:') {
    return Promise.reject(new Error('Unsupported URL.'));
  }
  const lib = url.protocol === 'https:' ? https : http;
  const body = options.body == null
    ? null
    : (Buffer.isBuffer(options.body) ? options.body : Buffer.from(options.body));
  const headers = Object.assign({}, options.headers || {});
  if (body && headers['Content-Length'] == null && headers['content-length'] == null) {
    headers['Content-Length'] = body.length;
  }
  const timeout = options.timeout == null ? 120000 : options.timeout;
  return new Promise((resolve, reject) => {
    const req = lib.request({
      protocol: url.protocol,
      hostname: url.hostname,
      port: url.port || undefined,
      path: url.pathname + url.search,
      method: options.method || 'GET',
      headers,
    }, (res) => resolve(res));
    if (timeout) {
      req.setTimeout(timeout, () => {
        req.destroy();
        reject(new Error('The request timed out.'));
      });
    }
    req.on('error', (err) => reject(new Error('Could not reach Microsoft 365. ' + err.message)));
    if (body) req.write(body);
    req.end();
  });
}

function readBody(res, maxBytes) {
  return new Promise((resolve, reject) => {
    const chunks = [];
    let total = 0;
    let failed = false;
    res.on('data', (chunk) => {
      if (failed) return;
      total += chunk.length;
      if (maxBytes && total > maxBytes) {
        failed = true;
        chunks.length = 0;
        res.destroy();
        const err = new Error('The response is larger than ' + maxBytes + ' bytes.');
        err.code = 'ETOOBIG';
        err.size = total;
        reject(err);
        return;
      }
      chunks.push(chunk);
    });
    res.on('end', () => {
      if (!failed) resolve(Buffer.concat(chunks));
    });
    res.on('error', (err) => {
      if (!failed) reject(new Error('Could not reach Microsoft 365. ' + err.message));
    });
  });
}

async function requestBuffer(options) {
  const res = await openStream(options);
  const body = await readBody(res, options.maxBytes);
  return { status: res.statusCode, headers: res.headers, body };
}

/** Follow Microsoft redirects, then return the body. Used for message MIME. */
async function requestBufferFollow(options) {
  let current = assertDownloadUrl(options.url).toString();
  const hdrs = Object.assign({}, options.headers || {});
  let originalHost = new URL(current).host;
  for (let hop = 0; hop < 6; hop++) {
    const res = await openStream({
      method: options.method || 'GET',
      url: current,
      headers: hdrs,
      timeout: options.timeout,
    });
    const status = res.statusCode || 0;
    if ([301, 302, 303, 307, 308].indexOf(status) !== -1 && res.headers.location) {
      res.resume();
      const next = assertDownloadUrl(new URL(res.headers.location, current)).toString();
      if (new URL(next).host !== originalHost) {
        delete hdrs.Authorization;
        delete hdrs.authorization;
        originalHost = new URL(next).host;
      }
      current = next;
      continue;
    }
    const body = await readBody(res, options.maxBytes);
    return { status, headers: res.headers, body };
  }
  throw new Error('The link redirected too many times.');
}

async function requestJson(options) {
  const res = await requestBuffer(options);
  const text = res.body.toString('utf8');
  if (res.status < 200 || res.status >= 300) {
    const err = new Error(apiMessage(res.status, text));
    err.status = res.status;
    throw err;
  }
  if (!text.trim()) return { status: res.status, headers: res.headers, json: null };
  try {
    return { status: res.status, headers: res.headers, json: JSON.parse(text) };
  } catch (e) {
    throw new Error('Microsoft 365 returned a response that was not JSON.');
  }
}

async function postForm(url, body, timeout) {
  const res = await requestBuffer({
    method: 'POST',
    url,
    timeout: timeout || 60000,
    headers: {
      'Content-Type': 'application/x-www-form-urlencoded',
      Accept: 'application/json',
    },
    body,
  });
  const text = res.body.toString('utf8');
  let json = null;
  try {
    json = text ? JSON.parse(text) : null;
  } catch (e) {
    json = null;
  }
  return { status: res.status, json, text };
}

/**
 * Download an export file. Redirects stay on Microsoft hosts. Authorization is
 * dropped when the host changes, so a bearer token is not sent to a blob SAS.
 */
function cookieHeader(setCookie) {
  const list = Array.isArray(setCookie) ? setCookie : (setCookie ? [setCookie] : []);
  const pairs = [];
  list.forEach((line) => {
    const pair = String(line || '').split(';')[0].trim();
    if (pair && pair.indexOf('=') !== -1) pairs.push(pair);
  });
  return pairs.join('; ');
}

async function downloadToFile(urlString, filePath, headers, resumeAt, shouldStop) {
  let current = assertDownloadUrl(urlString).toString();
  let rangeFrom = Number(resumeAt) > 0 ? Number(resumeAt) : 0;
  const hdrs = Object.assign({ Accept: '*/*', 'User-Agent': 'RubixForensics' }, headers || {});
  if (rangeFrom) hdrs.Range = 'bytes=' + rangeFrom + '-';
  let originalHost = new URL(current).host;
  let usedCookie = false;
  let rangeRetried = false;
  for (let hop = 0; hop < 6; hop++) {
    const res = await openStream({ method: 'GET', url: current, headers: hdrs, timeout: 10 * 60 * 1000 });
    const status = res.statusCode || 0;
    if ([301, 302, 303, 307, 308].indexOf(status) !== -1 && res.headers.location) {
      res.resume();
      const nextUrl = assertDownloadUrl(new URL(res.headers.location, current));
      if (isSignInHost(nextUrl.hostname)) {
        const err = new Error('The export link opened a Microsoft sign-in page instead of the file.');
        err.code = 'signin';
        throw err;
      }
      const next = nextUrl.toString();
      if (nextUrl.host !== originalHost) {
        delete hdrs.Authorization;
        delete hdrs.authorization;
        originalHost = nextUrl.host;
      }
      current = next;
      continue;
    }
    const contentType = String(res.headers['content-type'] || '').toLowerCase();
    if (contentType.indexOf('text/html') !== -1) {
      res.resume();
      const err = new Error('The export link returned a web page instead of the file.');
      err.code = 'signin';
      throw err;
    }
    if (status === 401 && !usedCookie && res.headers['set-cookie']) {
      const cookie = cookieHeader(res.headers['set-cookie']);
      res.resume();
      if (cookie) {
        hdrs.Cookie = cookie;
        usedCookie = true;
        continue;
      }
    }
    if (refuseByteRange(status, rangeFrom, rangeRetried)) {
      res.resume();
      delete hdrs.Range;
      rangeFrom = 0;
      rangeRetried = true;
      continue;
    }
    if (status === 206 && rangeFrom) {
      const range = String(res.headers['content-range'] || '');
      const match = /^bytes (\d+)-/i.exec(range);
      if (!match || Number(match[1]) !== rangeFrom) {
        res.resume();
        throw new Error('The download server resumed at the wrong position.');
      }
    }
    if (status < 200 || status >= 300) {
      const body = await readBody(res, 1000000);
      const challenge = String(res.headers['www-authenticate'] || '').replace(/\s+/g, ' ').slice(0, 180);
      const headerNames = Object.keys(res.headers || {}).join(',');
      const cache = String(res.headers['x-cache'] || '').slice(0, 80);
      const err = new Error(apiMessage(status, body.toString('utf8')) +
        (challenge ? ' ' + challenge : '') +
        ' Response ' + (res.headers['content-type'] || 'no-type') +
        ' bytes ' + body.length +
        (cache ? ' cache ' + cache : '') +
        ' headers ' + headerNames + '.');
      err.status = status;
      throw err;
    }
    await new Promise((resolve, reject) => {
      const out = fs.createWriteStream(filePath, { flags: status === 206 ? 'a' : 'w' });
      let settled = false;
      const fail = (err) => {
        if (settled) return;
        settled = true;
        clearInterval(watch);
        res.destroy();
        out.destroy();
        reject(err);
      };
      const watch = setInterval(() => {
        if (typeof shouldStop === 'function' && shouldStop()) {
          const err = new Error('Canceled.');
          err.code = 'canceled';
          fail(err);
        }
      }, 500);
      res.on('error', (err) => fail(new Error('Could not reach Microsoft 365. ' + err.message)));
      out.on('error', fail);
      out.on('finish', () => {
        if (settled) return;
        settled = true;
        clearInterval(watch);
        resolve();
      });
      res.pipe(out);
    });
    return;
  }
  throw new Error('The export link redirected too many times.');
}

module.exports = {
  requestBuffer,
  requestBufferFollow,
  requestJson,
  postForm,
  downloadToFile,
  readBody,
  openStream,
};
