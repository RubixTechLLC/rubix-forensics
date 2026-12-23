'use strict';

// Builds the Open WebUI request for the rows the user has filtered.
// The HTTP call stays in the main process. This module only decides the URL,
// which rows fit in the prompt, and how to read the reply.

const FIELDS = ['timestamp', 'operation', 'userId', 'clientIp', 'app', 'target', 'result'];
const ROW_LIMIT = 180;
const CELL_LIMIT = 160;
const STOP = new Set([
  'the', 'and', 'for', 'with', 'from', 'that', 'this', 'what', 'when', 'where', 'who',
  'how', 'are', 'was', 'were', 'show', 'find', 'list', 'any', 'all', 'about', 'into',
  'have', 'has', 'had', 'not', 'but', 'you', 'your', 'logs', 'log', 'rows', 'row',
  'audit', 'purview', 'please', 'summarize', 'summary', 'search',
]);

const SYSTEM = [
  'You answer questions about a Microsoft Purview unified audit log.',
  'Use only the counts and rows in the user message.',
  'Do not invent events, users, addresses, or times.',
  'If the rows do not contain the answer, say that.',
  'When you name an event, include its timestamp, user, operation, and client IP when those fields are present.',
  'Plain sentences. No markdown headings.',
].join(' ');

function chatUrl(endpoint) {
  const raw = String(endpoint || '').trim();
  let url;
  try {
    url = new URL(raw);
  } catch (e) {
    throw new Error('The Open WebUI address must start with http:// or https://.');
  }
  if (url.protocol !== 'http:' && url.protocol !== 'https:') {
    throw new Error('The Open WebUI address must start with http:// or https://.');
  }
  if (url.username || url.password) {
    throw new Error('Put the API key in the key field, not in the address.');
  }
  let path = url.pathname.replace(/\/+$/, '');
  if (/\/chat\/completions$/i.test(path) || /\/api\/chat$/i.test(path)) {
    url.pathname = path;
  } else {
    url.pathname = (path || '') + '/api/chat/completions';
  }
  url.hash = '';
  return url.toString();
}

function tokens(question) {
  return String(question || '')
    .toLowerCase()
    .split(/[^a-z0-9.@:_-]+/)
    .filter((word) => word.length > 2 && !STOP.has(word));
}

function cell(value) {
  return String(value || '').replace(/[\r\n|]+/g, ' ').replace(/\s+/g, ' ').trim().slice(0, CELL_LIMIT);
}

function line(row, indexes) {
  return indexes.map((i) => cell(row[i])).join(' | ');
}

function blob(row) {
  return row.join('\n').toLowerCase();
}

/** Evenly spaced sample that always keeps the first and last item. */
function sample(items, limit) {
  if (items.length <= limit) return items.slice();
  const out = [];
  const seen = new Set();
  const step = (items.length - 1) / (limit - 1);
  for (let i = 0; i < limit; i++) {
    const at = Math.round(i * step);
    if (seen.has(at)) continue;
    seen.add(at);
    out.push(items[at]);
  }
  return out;
}

function topCounts(rows, index, n) {
  const counts = new Map();
  for (const row of rows) {
    const value = cell(row[index]) || '(blank)';
    counts.set(value, (counts.get(value) || 0) + 1);
  }
  return [...counts.entries()].sort((a, b) => b[1] - a[1] || a[0].localeCompare(b[0])).slice(0, n);
}

function countBlock(label, pairs) {
  if (!pairs.length) return label + ': none';
  return label + ': ' + pairs.map(([name, count]) => name + ' ' + count).join(', ');
}

/**
 * @param {string[][]} rows flat rows for the whole file
 * @param {Record<string, number>} colIndex
 * @param {number[]} indices filtered row indexes
 * @param {string} question empty means summarize
 * @param {number} [limit]
 */
function buildDigest(rows, colIndex, indices, question, limit) {
  const cap = limit || ROW_LIMIT;
  const indexes = FIELDS.map((key) => colIndex[key]);
  const matched = [];
  for (const index of indices || []) {
    if (index >= 0 && index < rows.length) matched.push(rows[index]);
  }
  const words = tokens(question);
  let chosen = matched;
  let how = 'These rows are a spread across the current filters.';
  if (words.length) {
    const hits = matched.filter((row) => {
      const text = blob(row);
      return words.some((word) => text.includes(word));
    });
    if (hits.length) {
      chosen = hits;
      how = hits.length.toLocaleString() + ' filtered rows contain the words in the question.';
    } else {
      how = 'No filtered row contains those words. These rows are a spread across the current filters.';
    }
  }
  const shown = sample(chosen, cap);
  const counts = [
    countBlock('Operations', topCounts(matched, colIndex.operation, 8)),
    countBlock('Users', topCounts(matched, colIndex.userId, 8)),
    countBlock('Results', topCounts(matched, colIndex.result, 6)),
    countBlock('Client IPs', topCounts(matched, colIndex.clientIp, 8)),
  ].join('\n');
  const asked = String(question || '').trim()
    || 'Summarize these records for an administrator. Name the people, operations, and addresses that matter, and say what looks unusual.';
  const prompt = [
    'Question: ' + asked,
    'Rows matching the current filters: ' + matched.length.toLocaleString() + '.',
    how,
    'Rows included below: ' + shown.length.toLocaleString() + '.',
    '',
    counts,
    '',
    FIELDS.join(' | '),
    shown.map((row) => line(row, indexes)).join('\n'),
  ].join('\n');
  return {
    filtered: matched.length,
    included: shown.length,
    matchedWords: words.length ? chosen.length : 0,
    note: matched.length.toLocaleString() + ' rows match the current filters. ' +
      shown.length.toLocaleString() + ' of them are in the question sent to Open WebUI.',
    prompt,
  };
}

function requestBody(model, user) {
  return JSON.stringify({
    model,
    temperature: 0.2,
    messages: [
      { role: 'system', content: SYSTEM },
      { role: 'user', content: user },
    ],
  });
}

function errorText(body, status) {
  let detail = '';
  try {
    const parsed = JSON.parse(body);
    detail = (parsed.error && (parsed.error.message || parsed.error)) || parsed.detail || parsed.message || '';
    if (typeof detail !== 'string') detail = JSON.stringify(detail);
  } catch (e) {
    detail = String(body || '').replace(/\s+/g, ' ').trim();
  }
  detail = detail.slice(0, 300);
  return 'Open WebUI returned ' + status + (detail ? ': ' + detail : '.');
}

function readReply(body) {
  let parsed;
  try {
    parsed = JSON.parse(body);
  } catch (e) {
    throw new Error('Open WebUI did not return JSON.');
  }
  const choice = parsed.choices && parsed.choices[0];
  const content = choice && choice.message && choice.message.content;
  if (typeof content === 'string' && content.trim()) return content.trim();
  if (Array.isArray(content)) {
    const text = content.map((part) => (part && part.text) || '').join('\n').trim();
    if (text) return text;
  }
  throw new Error('Open WebUI returned no text.');
}

function checkSettings(settings) {
  chatUrl(settings && settings.baseUrl);
  const model = String((settings && settings.model) || '').trim();
  if (!model) throw new Error('Enter the model id shown in Open WebUI.');
  if (model.length > 120) throw new Error('The model id is too long.');
  return { baseUrl: String(settings.baseUrl).trim(), model, apiKey: String((settings && settings.apiKey) || '') };
}

module.exports = {
  FIELDS,
  ROW_LIMIT,
  SYSTEM,
  chatUrl,
  tokens,
  sample,
  buildDigest,
  requestBody,
  errorText,
  readReply,
  checkSettings,
};
