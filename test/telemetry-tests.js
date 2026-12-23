'use strict';

const assert = require('assert');
const fs = require('fs');
const os = require('os');
const path = require('path');

const core = require('../telemetry/core');
const telemetryMain = require('../telemetry/main');
const { generate } = require('../scripts/gen-telemetry-config');
const { scrubUpdateMessage } = require('../src/main/updates');

const FAKE_KEY = 'test-only-not-a-real-key';
const CONFIG = { endpoint: 'https://telemetry.example/', ingestKey: FAKE_KEY, release: '1.0.0' };
const TENANT = '11111111-2222-3333-4444-555555555555';
const CSV_PATH = 'C:\\Users\\alice\\Downloads\\Contoso Audit.csv';
const PST_NAME = 'mailbox export.pst';
const EMAIL = 'alice@contoso.example';

function fakeFetch(status = 200) {
  const calls = [];
  const fn = async (url, init) => {
    calls.push({ url, init, body: JSON.parse(init.body) });
    return { ok: status >= 200 && status < 300, status };
  };
  fn.calls = calls;
  return fn;
}

function leakyError() {
  const err = new TypeError(`read AuditLog.csv and ${CSV_PATH} for ${EMAIL} tenant ${TENANT} secret=hunter2 "${PST_NAME}"`);
  err.stack = [
    err.message,
    '    at loadFile (file:///C:/Program%20Files/Purview%20Log%20Viewer/resources/app.asar/src/main/loader.js:40:3)',
    '    at open (C:\\Users\\alice\\Downloads\\Contoso Audit.csv:1:1)',
    '    at process.processTicksAndRejections (node:internal/process/task_queues:105:5)',
  ].join('\n');
  return err;
}

function assertNoLeak(body) {
  const json = JSON.stringify(body);
  for (const secret of [CSV_PATH, 'Contoso Audit', PST_NAME, EMAIL, 'alice', TENANT, 'hunter2', FAKE_KEY]) {
    assert.ok(!json.includes(secret), 'payload leaks ' + secret);
  }
}

function fakeElectron() {
  const handlers = {};
  const appEvents = {};
  return {
    handlers,
    appEvents,
    app: { isPackaged: true, getVersion: () => '1.0.0', on: (n, f) => { appEvents[n] = f; } },
    ipcMain: { handle: (n, f) => { handlers[n] = f; } },
  };
}

function addTelemetryTests(tests, test) {
  tests.push(() => test('telemetry stays off without a key and does not call the network', async () => {
    for (const config of [{}, { endpoint: 'https://telemetry.example' }, { endpoint: 'https://t', ingestKey: '   ' }, null]) {
      const fetch = fakeFetch();
      const client = core.createClient({ config, fetch });
      assert.strictEqual(client.enabled, false);
      assert.deepStrictEqual(await client.captureFatal(new Error('x')), { sent: false, reason: 'disabled' });
      assert.deepStrictEqual(await client.submitReport({ whatHappened: 'x' }), { sent: false, reason: 'disabled' });
      assert.strictEqual(fetch.calls.length, 0);
    }
    const http = core.createClient({ config: { endpoint: 'http://telemetry.example', ingestKey: FAKE_KEY }, fetch: fakeFetch() });
    assert.strictEqual(http.enabled, false);
  }));

  tests.push(() => test('a fatal error is posted with the ingest key and scrubbed', async () => {
    const fetch = fakeFetch();
    const client = core.createClient({ config: CONFIG, fetch, environment: 'production' });
    const result = await client.captureFatal(leakyError(), { surface: 'renderer' });
    assert.deepStrictEqual(result, { sent: true });
    const { url, init, body } = fetch.calls[0];
    assert.strictEqual(url, 'https://telemetry.example/api/v1/ingest/events');
    assert.strictEqual(init.headers['X-Telemetry-Key'], FAKE_KEY);
    assert.strictEqual(body.kind, 'error');
    assert.strictEqual(body.level, 'fatal');
    assert.strictEqual(body.exceptionType, 'TypeError');
    assert.strictEqual(body.release, '1.0.0');
    assert.strictEqual(body.environment, 'production');
    assert.strictEqual(body.tags['app.surface'], 'renderer');
    assertNoLeak(body);
    assert.ok(body.message.includes('<file>'));
    assert.ok(body.message.includes('<email>'));
    assert.ok(body.message.includes('<id>'));
    assert.ok(body.message.includes('secret=<redacted>'));
  }));

  tests.push(() => test('stack frames keep only app-relative files', () => {
    const frames = core.parseStack(leakyError().stack);
    assert.deepStrictEqual(frames.map((f) => f.file), ['src/main/loader.js', '<external>', 'node:internal/process/task_queues']);
    assert.deepStrictEqual(frames.map((f) => f.inApp), [true, false, false]);
    assert.strictEqual(frames[0].line, 40);
  }));

  tests.push(() => test('a failed send, including 401, does not throw or retry', async () => {
    const fetch = fakeFetch(401);
    const client = core.createClient({ config: CONFIG, fetch });
    assert.deepStrictEqual(await client.captureFatal(new Error('x')), { sent: false, reason: 'HTTP 401' });
    assert.strictEqual(fetch.calls.length, 1);
    const boom = async () => { throw new Error('offline'); };
    const down = core.createClient({ config: CONFIG, fetch: boom });
    assert.deepStrictEqual(await down.submitReport({ whatHappened: 'x' }), { sent: false, reason: 'network' });
    assert.deepStrictEqual(await down.submitReport({ whatHappened: '   ' }), { sent: false, reason: 'empty' });
  }));

  tests.push(() => test('a bug report keeps the note scrubbed and drops an oversized picture', async () => {
    const fetch = fakeFetch();
    const client = core.createClient({ config: CONFIG, fetch, environment: 'production' });
    const big = Buffer.alloc(core.LIMITS.screenshotBytes + 1);
    const result = await client.submitReport({
      whatHappened: `Opened ${CSV_PATH} for ${EMAIL}`,
      screenshot: big,
      screenshotType: 'image/png',
    }, { system: core.systemSnapshot({ os, proc: process, startedAt: new Date() }) });
    assert.deepStrictEqual(result, { sent: true });
    const body = fetch.calls[0].body;
    assert.strictEqual(body.screenshots.length, 0);
    assertNoLeak(body);
    assert.ok(body.system.osDescription);
    assert.strictEqual(body.system.hostname, undefined);
    assert.strictEqual(body.system.username, undefined);
    const names = Object.keys(body.system);
    assert.ok(!names.includes('env'));
  }));

  tests.push(() => test('crash reports default on, and Report a bug still sends when they are off', async () => {
    assert.strictEqual(telemetryMain.crashReportsEnabled(undefined), true);
    assert.strictEqual(telemetryMain.crashReportsEnabled({ sendCrashReports: false }), false);
    const keepMonitor = process.listeners('uncaughtExceptionMonitor').slice();
    const keepRejection = process.listeners('unhandledRejection').slice();
    function restoreListeners() {
      for (const listener of process.listeners('uncaughtExceptionMonitor')) {
        if (!keepMonitor.includes(listener)) process.removeListener('uncaughtExceptionMonitor', listener);
      }
      for (const listener of process.listeners('unhandledRejection')) {
        if (!keepRejection.includes(listener)) process.removeListener('unhandledRejection', listener);
      }
    }
    const fx = fakeElectron();
    const fetch = fakeFetch();
    const client = telemetryMain.install({
      ...fx,
      config: CONFIG,
      fetch,
      getSettings: () => ({ sendCrashReports: false }),
    });
    restoreListeners();
    assert.strictEqual(client.menuItem().visible, true);
    assert.strictEqual(client.menuItem().checked, false);
    assert.deepStrictEqual(
      await fx.handlers['telemetry:renderer-error']({}, { name: 'Error', message: CSV_PATH, stack: '' }),
      { sent: false, reason: 'off' }
    );
    const report = await fx.handlers['telemetry:report-bug']({ sender: {} }, { whatHappened: 'The hold dialog froze', includeScreenshot: false });
    assert.deepStrictEqual(report, { sent: true });
    assert.strictEqual(fetch.calls.length, 1);
    assert.strictEqual(fetch.calls[0].url, 'https://telemetry.example/api/v1/ingest/reports');
    assertNoLeak(fetch.calls[0].body);
    const off = fakeElectron();
    const quiet = fakeFetch();
    telemetryMain.install({ ...off, config: {}, fetch: quiet });
    restoreListeners();
    assert.deepStrictEqual(
      await off.handlers['telemetry:report-bug']({ sender: {} }, { whatHappened: 'x', includeScreenshot: true }),
      { sent: false, reason: 'disabled' }
    );
    assert.strictEqual(quiet.calls.length, 0);
  }));

  tests.push(() => test('the release config writer fails closed and never logs the key', () => {
    const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'purview-telemetry-'));
    const out = path.join(dir, 'generated-config.json');
    const missing = generate({ env: {}, argv: ['--release'], out });
    assert.strictEqual(missing.ok, false);
    assert.match(missing.message, /APPTELEMETRY_INGEST_KEY_PURVIEWLOGVIEWER/);
    assert.strictEqual(fs.existsSync(out), false);

    const http = generate({ env: { APPTELEMETRY_ENDPOINT: 'http://telemetry.example', APPTELEMETRY_INGEST_KEY_PURVIEWLOGVIEWER: FAKE_KEY }, argv: [], out });
    assert.strictEqual(http.ok, false);

    const dev = generate({ env: {}, argv: [], out });
    assert.strictEqual(dev.ok, true);
    assert.strictEqual(dev.supplied, false);
    assert.strictEqual(JSON.parse(fs.readFileSync(out, 'utf8')).ingestKey, null);

    const release = generate({
      env: { APPTELEMETRY_INGEST_KEY_PURVIEWLOGVIEWER: FAKE_KEY, NODE_ENV: 'production' },
      argv: ['--release'],
      out,
    });
    assert.strictEqual(release.ok, true);
    assert.strictEqual(release.supplied, true);
    assert.ok(!release.message.includes(FAKE_KEY));
    assert.strictEqual(JSON.parse(fs.readFileSync(out, 'utf8')).ingestKey, FAKE_KEY);
    assert.strictEqual(JSON.parse(fs.readFileSync(out, 'utf8')).endpoint, 'https://telemetry.rubixtech.io');
    fs.rmSync(dir, { recursive: true, force: true });
  }));

  tests.push(() => test('the Hub feed slug is set', () => {
    const pkg = require('../package.json');
    assert.strictEqual(pkg.build.publish[0].url, 'https://hub.rubixtechnology.com/api/updates/purviewlogviewer/stable/');
    assert.match(pkg.scripts.dist, /gen-telemetry-config\.js --release/);
    assert.ok(pkg.build.files.includes('telemetry/**/*'));
    const ignore = fs.readFileSync(path.join(__dirname, '..', '.gitignore'), 'utf8');
    assert.match(ignore, /telemetry\/generated-config\.json/);
    assert.strictEqual(scrubUpdateMessage(new Error('https://cdn.example/file?sig=abc')), 'Update failed.');
    assert.strictEqual(scrubUpdateMessage(new Error('net::ERR_FAILED')), 'net::ERR_FAILED');
  }));
}

module.exports = { addTelemetryTests };
