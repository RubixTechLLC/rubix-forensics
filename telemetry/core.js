'use strict';

/*
 * App Telemetry payload building, privacy scrubbing, and sending. Plain Node
 * with no Electron imports, so the tests can drive it directly.
 *
 * Wire format (Rubix.AppTelemetry, camelCase JSON, camelCase string enums):
 *   POST {endpoint}/api/v1/ingest/events   fatal errors
 *   POST {endpoint}/api/v1/ingest/reports  a person-initiated bug report
 *   header X-Telemetry-Key
 *
 * The picture bytes on a report are not scrubbed by the service. The capture
 * has to hide the log, mailbox list, and connection dialog before it is taken.
 * Nothing here reads the audit log, a mailbox, or the tenant secret.
 */

const LIMITS = {
  message: 8000,
  frames: 80,
  recentErrors: 20,
  whatHappened: 8000,
  screenshotBytes: 500000,
  screenshots: 3,
};

const SEND_TIMEOUT_MS = 8000;

/**
 * Make free text safe to send. Paths, document names, addresses, quoted
 * text, credentials, and ids that could be a tenant are replaced.
 */
function scrubText(value, max = LIMITS.message) {
  if (value === undefined || value === null) return null;
  let s = String(value);
  s = s.replace(/-----BEGIN [^-]+-----[\s\S]*?-----END [^-]+-----/g, '<redacted>');
  s = s.replace(/\beyJ[A-Za-z0-9_-]{10,}\.[A-Za-z0-9_-]{10,}\.[A-Za-z0-9_-]{10,}/g, '<redacted>');
  s = s.replace(/\bBearer\s+\S+/gi, 'Bearer <redacted>');
  s = s.replace(/\b(password|pwd|token|api_key|apikey|secret|key)\s*[=:]\s*\S+/gi, '$1=<redacted>');
  s = s.replace(/[A-Za-z][A-Za-z0-9+.-]*:\/\/[^\s'"`)]+/g, (url) => {
    if (/^file:/i.test(url)) return '<path>';
    const m = /^([a-z][a-z0-9+.-]*:\/\/)(?:[^@/]*@)?([^/?#]+)/i.exec(url);
    return m ? `${m[1]}${m[2]}` : '<url>';
  });
  s = s.replace(/[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}/g, '<email>');
  s = s.replace(/'[^'\n]*'|"[^"\n]*"|`[^`\n]*`|‘[^’\n]*’|“[^”\n]*”/g, '<text>');
  s = s.replace(/(?:(?<![A-Za-z0-9])[A-Za-z]:[\\/]|\\\\)[^\s:*?"<>|]*(?:[\\/][^\s:*?"<>|]*)*/g, '<path>');
  s = s.replace(/(?:^|(?<=[\s(=]))\/(?:[^\s/]+\/)+[^\s/]*/g, '<path>');
  s = s.replace(/\S*\\\S*/g, '<path>');
  // Bare names of logs, mailbox exports, and pictures. Up to four words
  // before the extension go too, because a name often contains spaces.
  s = s.replace(/(?:[^\s\\/<>:,;()]+ ){0,4}[^\s\\/<>]+\.(?:pdf|png|jpe?g|gif|webp|bmp|tiff?|csv|eml|pst|zip)\b/gi, '<file>');
  s = s.replace(/\b[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}\b/gi, '<id>');
  if (s.length > max) s = s.slice(0, max);
  return s;
}

/**
 * Reduce a stack-frame file to an app-relative path. Anything outside the
 * app becomes <external>, so a user folder never leaves the machine.
 */
function appRelative(file) {
  if (!file) return null;
  const norm = String(file).replace(/\\/g, '/').replace(/^file:\/+/, '/');
  const m = /(?:^|\/)((?:src|vendor|telemetry|test)\/[^?#]+|main\.js|preload\.js)$/.exec(norm);
  if (m) return m[1];
  if (/^node:/.test(norm) || /^electron/.test(norm)) return norm;
  return '<external>';
}

const FRAME_RE = /^\s*at\s+(?:(.*?)\s+\()?(.+?):(\d+):(\d+)\)?\s*$/;

function parseStack(stack) {
  if (!stack) return [];
  const frames = [];
  for (const line of String(stack).split('\n')) {
    const m = FRAME_RE.exec(line);
    if (!m) continue;
    const file = appRelative(m[2]);
    frames.push({
      module: null,
      function: m[1] ? scrubText(m[1], 200) : null,
      file,
      line: Number(m[3]),
      inApp: file !== '<external>' && !/^node:|^electron/.test(file),
    });
    if (frames.length >= LIMITS.frames) break;
  }
  return frames;
}

function describeError(err) {
  const e = err && typeof err === 'object' ? err : { message: String(err) };
  const type = scrubText(e.name || (e.constructor && e.constructor.name) || 'Error', 200);
  return {
    type,
    message: scrubText(e.message || String(err)),
    frames: parseStack(e.stack),
  };
}

function buildFatalEvent(err, { release, environment, surface, tags } = {}, now = () => new Date()) {
  const d = describeError(err);
  return {
    occurredUtc: now().toISOString(),
    kind: 'error',
    // Fatal opens the issue at Critical priority.
    level: 'fatal',
    message: d.message,
    exceptionType: d.type,
    release: release || null,
    environment: environment || null,
    stackFrames: d.frames,
    tags: { 'app.surface': surface || 'main', ...(tags || {}) },
  };
}

function buildReport(input, { release, environment, system, recentErrors, tags } = {}) {
  const note = scrubText(String(input.whatHappened || '').trim(), LIMITS.whatHappened);
  const report = {
    whatHappened: note,
    release: release || null,
    environment: environment || null,
    system: system || null,
    recentErrors: (recentErrors || []).slice(-LIMITS.recentErrors),
    tags: { 'app.surface': 'report', ...(tags || {}) },
    screenshots: [],
  };
  if (input.screenshot && input.screenshot.length && input.screenshot.length <= LIMITS.screenshotBytes) {
    const type = input.screenshotType || 'image/png';
    report.screenshots.push({
      fileName: type === 'image/jpeg' ? 'window.jpg' : 'window.png',
      contentType: type,
      dataBase64: Buffer.from(input.screenshot).toString('base64'),
    });
  }
  return report;
}

/** Non-identifying process facts only. No machine name, user name, or environment block. */
function systemSnapshot({ os, proc, startedAt }) {
  let timeZone = null;
  let culture = null;
  try {
    const opts = Intl.DateTimeFormat().resolvedOptions();
    timeZone = opts.timeZone || null;
    culture = opts.locale || null;
  } catch { /* leave null */ }
  const mem = proc.memoryUsage ? proc.memoryUsage() : {};
  return {
    osDescription: `${os.type()} ${os.release()}`,
    osArchitecture: os.arch(),
    processArchitecture: proc.arch,
    frameworkDescription: proc.versions && proc.versions.electron
      ? `Electron ${proc.versions.electron} (Chrome ${proc.versions.chrome})` : `Node ${proc.version}`,
    runtimeVersion: proc.versions ? proc.versions.node : null,
    processorCount: os.cpus().length,
    managedMemoryBytes: mem.heapUsed || null,
    workingSetBytes: mem.rss || null,
    processStartUtc: (startedAt || new Date()).toISOString(),
    processId: proc.pid,
    timeZone,
    culture,
    is64BitProcess: /64/.test(proc.arch),
  };
}

function createClient({ config, fetch: fetchImpl = globalThis.fetch, environment = null, now } = {}) {
  const cfg = config || {};
  const endpoint = typeof cfg.endpoint === 'string' ? cfg.endpoint.replace(/\/+$/, '') : '';
  const key = typeof cfg.ingestKey === 'string' && cfg.ingestKey.trim() ? cfg.ingestKey.trim() : null;
  const enabled = Boolean(key && /^https:\/\//i.test(endpoint) && typeof fetchImpl === 'function');
  const recent = [];

  async function post(route, body) {
    if (!enabled) return { sent: false, reason: 'disabled' };
    const controller = typeof AbortController === 'function' ? new AbortController() : null;
    const timer = controller ? setTimeout(() => controller.abort(), SEND_TIMEOUT_MS) : null;
    try {
      const response = await fetchImpl(`${endpoint}/${route}`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json', 'X-Telemetry-Key': key },
        body: JSON.stringify(body),
        signal: controller ? controller.signal : undefined,
      });
      if (!response || !response.ok) return { sent: false, reason: `HTTP ${response ? response.status : 'none'}` };
      return { sent: true };
    } catch (err) {
      return { sent: false, reason: err && err.name === 'AbortError' ? 'timeout' : 'network' };
    } finally {
      if (timer) clearTimeout(timer);
    }
  }

  function remember(event) {
    recent.push({
      occurredUtc: event.occurredUtc,
      exceptionType: event.exceptionType,
      message: event.message,
      stackFrames: event.stackFrames,
    });
    if (recent.length > LIMITS.recentErrors) recent.shift();
  }

  return {
    enabled,
    async captureFatal(err, context = {}) {
      try {
        const event = buildFatalEvent(err, { release: cfg.release, environment, ...context }, now);
        remember(event);
        return await post('api/v1/ingest/events', event);
      } catch {
        return { sent: false, reason: 'error' };
      }
    },
    async submitReport(input, context = {}) {
      try {
        if (!enabled) return { sent: false, reason: 'disabled' };
        if (!String(input && input.whatHappened || '').trim()) return { sent: false, reason: 'empty' };
        const body = buildReport(input, { release: cfg.release, environment, recentErrors: recent, ...context });
        const result = await post('api/v1/ingest/reports', body);
        if (result.sent) recent.length = 0;
        return result;
      } catch {
        return { sent: false, reason: 'error' };
      }
    },
  };
}

module.exports = {
  LIMITS,
  scrubText,
  appRelative,
  parseStack,
  describeError,
  buildFatalEvent,
  buildReport,
  systemSnapshot,
  createClient,
};
