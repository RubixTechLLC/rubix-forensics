'use strict';

const fs = require('fs');
const http = require('http');
const https = require('https');
const path = require('path');
const { app } = require('electron');
const { chatUrl, checkSettings, errorText, readReply, requestBody } = require('../shared/openwebui');

const TIMEOUT_MS = 90000;

function settingsPath() {
  return path.join(app.getPath('userData'), 'openwebui.json');
}

function readSettings() {
  try {
    const parsed = JSON.parse(fs.readFileSync(settingsPath(), 'utf8'));
    return {
      baseUrl: String(parsed.baseUrl || ''),
      model: String(parsed.model || ''),
      apiKey: String(parsed.apiKey || ''),
    };
  } catch (e) {
    return { baseUrl: '', model: '', apiKey: '' };
  }
}

function publicSettings(saved) {
  return {
    baseUrl: saved.baseUrl,
    model: saved.model,
    hasKey: Boolean(saved.apiKey),
  };
}

function writeSettings(next) {
  const file = settingsPath();
  fs.mkdirSync(path.dirname(file), { recursive: true });
  const body = JSON.stringify({
    baseUrl: next.baseUrl,
    model: next.model,
    apiKey: next.apiKey,
  });
  fs.writeFileSync(file, body, { encoding: 'utf8', mode: 0o600 });
  return publicSettings(next);
}

function saveSettings(input) {
  const current = readSettings();
  const baseUrl = String((input && input.baseUrl) || '').trim();
  const model = String((input && input.model) || '').trim();
  let apiKey = current.apiKey;
  const posted = String((input && input.apiKey) || '');
  if (posted.trim()) apiKey = posted.trim();
  else if (input && input.clearKey) apiKey = '';
  if (!baseUrl && !model && !apiKey) return writeSettings({ baseUrl: '', model: '', apiKey: '' });
  return writeSettings(checkSettings({ baseUrl, model, apiKey }));
}

function postJson(urlString, body, apiKey) {
  const url = new URL(urlString);
  const lib = url.protocol === 'https:' ? https : http;
  const data = Buffer.from(body, 'utf8');
  const headers = {
    'Content-Type': 'application/json',
    'Content-Length': data.length,
    Accept: 'application/json',
  };
  if (apiKey) headers.Authorization = 'Bearer ' + apiKey;
  return new Promise((resolve, reject) => {
    const req = lib.request({
      protocol: url.protocol,
      hostname: url.hostname,
      port: url.port || undefined,
      path: url.pathname + url.search,
      method: 'POST',
      headers,
      timeout: TIMEOUT_MS,
    }, (res) => {
      const chunks = [];
      res.on('data', (chunk) => chunks.push(chunk));
      res.on('end', () => {
        const text = Buffer.concat(chunks).toString('utf8');
        if (res.statusCode < 200 || res.statusCode >= 300) {
          reject(new Error(errorText(text, res.statusCode)));
          return;
        }
        resolve(text);
      });
    });
    req.on('timeout', () => {
      req.destroy();
      reject(new Error('Open WebUI did not answer in time.'));
    });
    req.on('error', (err) => reject(new Error('Could not reach Open WebUI. ' + err.message)));
    req.write(data);
    req.end();
  });
}

async function complete(userPrompt) {
  const saved = checkSettings(readSettings());
  const url = chatUrl(saved.baseUrl);
  const body = await postJson(url, requestBody(saved.model, userPrompt), saved.apiKey);
  return readReply(body);
}

module.exports = {
  readSettings,
  publicSettings,
  saveSettings,
  complete,
};
