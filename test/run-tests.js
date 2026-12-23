'use strict';

// Headless checks for everything that does not need Electron: the CSV parser,
// the AuditData flattener, the loader and the CSV writer used by export.
//
//   npm test                     runs against the bundled fixture
//   node test/run-tests.js FILE  additionally loads a real export

const assert = require('assert');
const fs = require('fs');
const os = require('os');
const path = require('path');

const { parseCsv, toCsv, csvEscape, CsvParser } = require('../src/shared/csv');
const schema = require('../src/shared/schema');
const { loadFile, buildFacets } = require('../src/main/loader');
const openwebui = require('../src/shared/openwebui');
const { addTenantTests } = require('./tenant-tests');
const { addTelemetryTests } = require('./telemetry-tests');
const { addSignTests } = require('./sign-tests');

let passed = 0;
let failed = 0;

function test(name, fn) {
  try {
    const r = fn();
    if (r && typeof r.then === 'function') {
      return r.then(
        () => { passed++; console.log('  ok  ' + name); },
        (e) => { failed++; console.log('FAIL  ' + name + '\n      ' + e.message); }
      );
    }
    passed++;
    console.log('  ok  ' + name);
  } catch (e) {
    failed++;
    console.log('FAIL  ' + name + '\n      ' + e.message);
  }
  return Promise.resolve();
}

// ------------------------------------------------------------------ csv

const tests = [];

tests.push(() => test('parses quoted fields, escaped quotes and embedded newlines', () => {
  const rows = parseCsv('a,b,c\r\n1,"he said ""hi"", ok","multi\nline"\r\n');
  assert.deepStrictEqual(rows[1], ['1', 'he said "hi", ok', 'multi\nline']);
}));

tests.push(() => test('keeps empty fields and trailing empties', () => {
  const rows = parseCsv('a,b,c\r\n,,\r\nx,,z\r\n');
  assert.deepStrictEqual(rows[1], ['', '', '']);
  assert.deepStrictEqual(rows[2], ['x', '', 'z']);
}));

tests.push(() => test('strips a UTF-8 BOM', () => {
  const rows = parseCsv('﻿RecordId,Operation\r\n1,Send\r\n');
  assert.strictEqual(rows[0][0], 'RecordId');
}));

tests.push(() => test('ignores a blank trailing line', () => {
  assert.strictEqual(parseCsv('a,b\r\n1,2\r\n').length, 2);
  assert.strictEqual(parseCsv('a,b\r\n1,2').length, 2);
}));

tests.push(() => test('produces the same result across chunk boundaries', () => {
  const text = 'a,b\r\n"x""y",\"line1\nline2\"\r\n2,3\r\n';
  const whole = parseCsv(text);
  for (const size of [1, 2, 3, 5, 7, 13]) {
    const rows = [];
    const p = new CsvParser((r) => rows.push(r));
    for (let i = 0; i < text.length; i += size) p.push(text.slice(i, i + size));
    p.end();
    assert.deepStrictEqual(rows, whole, 'chunk size ' + size);
  }
}));

tests.push(() => test('quotes only what needs quoting on write', () => {
  assert.strictEqual(csvEscape('plain'), 'plain');
  assert.strictEqual(csvEscape('a,b'), '"a,b"');
  assert.strictEqual(csvEscape('say "hi"'), '"say ""hi"""');
  assert.strictEqual(csvEscape('line\nbreak'), '"line\nbreak"');
  assert.strictEqual(csvEscape(null), '');
}));

tests.push(() => test('written CSV round-trips back through the parser', () => {
  const rows = [['2026-09-22T11:27:10.000Z', 'Send', 'RE: a, b "quoted"'], ['x', '', 'line\nbreak']];
  assert.deepStrictEqual(parseCsv(toCsv(['t', 'op', 'target'], rows)).slice(1), rows);
}));

// ------------------------------------------------------------------ schema

const ki = (key) => schema.COLUMN_KEYS.indexOf(key);

function normalize(auditData, extra) {
  return schema.normalizeRow(Object.assign({
    RecordId: 'r1',
    CreationDate: '2026-09-22T11:27:10.0000000Z ',
    AuditData: JSON.stringify(auditData),
  }, extra || {}));
}

tests.push(() => test('normalizes the trailing-space timestamp to ISO UTC', () => {
  const n = normalize({ Operation: 'Send' });
  assert.strictEqual(n.values[ki('timestamp')], '2026-09-22T11:27:10.000Z');
}));

tests.push(() => test('treats a zoneless CreationTime as UTC', () => {
  assert.strictEqual(schema.normalizeTimestamp('', { CreationTime: '2026-09-22T11:27:10' }),
    '2026-09-22T11:27:10.000Z');
}));

tests.push(() => test('strips the port from an IPv4 client address', () => {
  assert.strictEqual(schema.cleanIp('69.167.30.6:13536'), '69.167.30.6');
  assert.strictEqual(schema.cleanIp('[2607:fb91::1]:443'), '2607:fb91::1');
  assert.strictEqual(schema.cleanIp('2607:fb91:1770:4ff8:40c0:942c:4afe:afd6'),
    '2607:fb91:1770:4ff8:40c0:942c:4afe:afd6');
  assert.strictEqual(schema.cleanIp(''), '');
}));

tests.push(() => test('falls back across the IP fields', () => {
  assert.strictEqual(normalize({ ClientIPAddress: '10.0.0.1' }).values[ki('clientIp')], '10.0.0.1');
  assert.strictEqual(normalize({ ActorIpAddress: '10.0.0.2' }).values[ki('clientIp')], '10.0.0.2');
}));

tests.push(() => test('pulls the subject out of Item, AffectedItems and Folders', () => {
  assert.strictEqual(normalize({ Item: { Subject: 'RE: one' } }).values[ki('target')], 'RE: one');
  assert.strictEqual(normalize({ AffectedItems: [{ Subject: 'deleted' }] }).values[ki('target')], 'deleted');
  assert.strictEqual(
    normalize({ Folders: [{ Path: '\\Inbox', FolderItems: [{ Subject: 'a' }, { Subject: 'b' }] }] }).values[ki('target')],
    'a; b');
}));

tests.push(() => test('de-duplicates repeated subjects', () => {
  const n = normalize({ Folders: [{ FolderItems: [{ Subject: 'same' }, { Subject: 'same' }] }] });
  assert.strictEqual(n.values[ki('target')], 'same');
}));

tests.push(() => test('falls back to file name then ObjectId for the target', () => {
  assert.strictEqual(normalize({ SourceFileName: 'a.xlsx', ObjectId: 'https://x' }).values[ki('target')], 'a.xlsx');
  assert.strictEqual(normalize({ ObjectId: 'https://x' }).values[ki('target')], 'https://x');
}));

tests.push(() => test('collects folder paths from every shape', () => {
  assert.strictEqual(schema.folderPaths({ Item: { ParentFolder: { Path: '\\Outbox' } } }), '\\Outbox');
  assert.strictEqual(schema.folderPaths({ Folder: { Path: '\\Drafts' } }), '\\Drafts');
  assert.strictEqual(
    schema.folderPaths({ Folders: [{ Path: '\\Inbox' }, { Path: '\\Sent Items' }] }),
    '\\Inbox; \\Sent Items');
}));

tests.push(() => test('reads the app name from each of its hiding places', () => {
  assert.strictEqual(normalize({ ApplicationDisplayName: 'excel' }).values[ki('app')], 'excel');
  assert.strictEqual(normalize({ AppAccessContext: { ClientAppName: 'Browser' } }).values[ki('app')], 'Browser');
  assert.strictEqual(normalize({ ClientProcessName: 'OUTLOOK.EXE' }).values[ki('app')], 'OUTLOOK.EXE');
  assert.strictEqual(normalize({ ActorInfoString: 'Client=ActiveSync;UserAgent=x' }).values[ki('app')], 'ActiveSync');
  assert.strictEqual(normalize({ ClientInfoString: 'Client=MSExchangeRPC' }).values[ki('app')], 'MSExchangeRPC');
}));

tests.push(() => test('falls back to the browser when a sign-in names no app', () => {
  const n = normalize({ Operation: 'UserLoginFailed',
    DeviceProperties: [{ Name: 'BrowserType', Value: 'Chrome' }] });
  assert.strictEqual(n.values[ki('app')], 'Chrome');
}));

tests.push(() => test('reads the user agent from ExtendedProperties and ActorInfoString', () => {
  assert.strictEqual(
    normalize({ ExtendedProperties: [{ Name: 'UserAgent', Value: 'Mozilla/5.0' }] }).values[ki('userAgent')],
    'Mozilla/5.0');
  assert.strictEqual(
    normalize({ ActorInfoString: 'Client=ActiveSync;UserAgent=Apple-iPhone15C4/2208.352;Version=161' }).values[ki('userAgent')],
    'Apple-iPhone15C4/2208.352');
}));

tests.push(() => test('marks UserLoginFailed as Failed regardless of ResultStatus', () => {
  // AAD writes ResultStatus "Success" on a failed logon; the operation is the truth.
  const n = normalize({ Operation: 'UserLoginFailed', ResultStatus: 'Success' });
  assert.strictEqual(n.values[ki('result')], 'Failed');
}));

tests.push(() => test('collapses the per-workload result spellings', () => {
  assert.strictEqual(normalize({ Operation: 'UserLoggedIn', ResultStatus: 'Success' }).values[ki('result')], 'Succeeded');
  assert.strictEqual(normalize({ ResultStatus: 'Failure' }).values[ki('result')], 'Failed');
  assert.strictEqual(normalize({ ResultStatus: 'Succeeded' }).values[ki('result')], 'Succeeded');
}));

tests.push(() => test('maps the cmdlet True/False result to Succeeded/Failed', () => {
  assert.strictEqual(normalize({ Operation: 'New-InboxRule', ResultStatus: 'True' }).values[ki('result')], 'Succeeded');
  assert.strictEqual(normalize({ Operation: 'New-InboxRule', ResultStatus: 'False' }).values[ki('result')], 'Failed');
}));

tests.push(() => test('flattens cmdlet Parameters to name=value pairs', () => {
  const n = normalize({ Parameters: [{ Name: 'MoveToFolder', Value: 'Archive' }, { Name: 'Name', Value: 'news' }] });
  assert.strictEqual(n.values[ki('parameters')], 'MoveToFolder=Archive; Name=news');
}));

tests.push(() => test('handles ModifiedProperties as strings or as pairs', () => {
  assert.strictEqual(normalize({ ModifiedProperties: ['A', 'B'] }).values[ki('modifiedProperties')], 'A; B');
  assert.strictEqual(
    normalize({ ModifiedProperties: [{ Name: 'X', Value: '1' }] }).values[ki('modifiedProperties')], 'X=1');
}));

tests.push(() => test('sums mail item sizes and counts recipients', () => {
  const n = normalize({ Item: { SizeInBytes: 100, Recipients: [{ Address: 'a@b.c' }, { Address: 'd@e.f' }] } });
  assert.strictEqual(n.values[ki('sizeBytes')], '100');
  assert.strictEqual(n.values[ki('recipients')], 'a@b.c, d@e.f');
}));

tests.push(() => test('names known record types and passes through unknown ones', () => {
  assert.strictEqual(normalize({ RecordType: 50 }).values[ki('recordType')], 'ExchangeItemAggregated (50)');
  assert.strictEqual(normalize({ RecordType: 999 }).values[ki('recordType')], 'Type 999');
}));

tests.push(() => test('survives malformed AuditData without losing the row', () => {
  const n = schema.normalizeRow({ RecordId: 'r', CreationDate: '2026-01-01T00:00:00Z', AuditData: '{not json' });
  assert.ok(n.error, 'expected an error to be reported');
  assert.strictEqual(n.values[ki('recordId')], 'r');
  assert.strictEqual(n.values[ki('timestamp')], '2026-01-01T00:00:00.000Z');
}));

tests.push(() => test('survives AuditData that is valid JSON but not an object', () => {
  const n = schema.normalizeRow({ RecordId: 'r', CreationDate: '', AuditData: '"a string"' });
  assert.strictEqual(n.values[ki('recordId')], 'r');
}));

tests.push(() => test('every column produces a string, never undefined', () => {
  const n = normalize({});
  assert.strictEqual(n.values.length, schema.COLUMNS.length);
  n.values.forEach((v, i) => assert.strictEqual(typeof v, 'string', schema.COLUMNS[i].key));
}));

tests.push(() => test('column keys are unique and metadata is serialisable', () => {
  assert.strictEqual(new Set(schema.COLUMN_KEYS).size, schema.COLUMN_KEYS.length);
  const meta = schema.columnMeta();
  assert.deepStrictEqual(JSON.parse(JSON.stringify(meta)), meta);
  for (const k of schema.MINIMAL_EXPORT) {
    assert.ok(schema.COLUMN_KEYS.includes(k), 'minimal column ' + k + ' exists');
  }
}));

// ------------------------------------------------------------------ loader

const FIXTURE = path.join(__dirname, 'fixture.csv');

tests.push(() => test('loads the fixture and builds facets', async () => {
  const { meta, rows } = await loadFile(FIXTURE);
  assert.strictEqual(meta.rowCount, 4);
  assert.strictEqual(rows.length, 4);
  assert.deepStrictEqual(meta.problems, []);

  const ops = rows.map((r) => r[ki('operation')]);
  assert.deepStrictEqual(ops, ['MailItemsAccessed', 'UserLoginFailed', 'New-InboxRule', 'FileAccessed']);

  const facets = buildFacets(rows);
  assert.strictEqual(facets.operation.length, 4);
  const workloads = facets.workload.map((f) => f.value).sort();
  assert.deepStrictEqual(workloads, ['AzureActiveDirectory', 'Exchange', 'SharePoint']);
  const exchange = facets.workload.find((f) => f.value === 'Exchange');
  assert.strictEqual(exchange.count, 2);
}));

tests.push(() => test('rejects a CSV that is not an audit log', async () => {
  const tmp = path.join(os.tmpdir(), 'not-audit-' + process.pid + '.csv');
  fs.writeFileSync(tmp, 'Name,Email\r\nAda,ada@example.com\r\n');
  await assert.rejects(() => loadFile(tmp), /Missing column\(s\)/);
  fs.unlinkSync(tmp);
}));

tests.push(() => test('reports a missing file clearly', async () => {
  await assert.rejects(() => loadFile(path.join(os.tmpdir(), 'nope-' + process.pid + '.csv')), /Could not open/);
}));

// ------------------------------------------------------------------ export

/** Mirrors the column/row selection the export IPC handler performs. */
function buildExport(rows, indices, keys) {
  const colIdx = keys.map((k) => ki(k)).filter((i) => i >= 0);
  const header = colIdx.map((i) => schema.COLUMNS[i].label);
  const out = indices.map((r) => colIdx.map((i) => rows[r][i]));
  return toCsv(header, out);
}

tests.push(() => test('exports only the chosen rows and columns', async () => {
  const { rows } = await loadFile(FIXTURE);
  const csv = buildExport(rows, [1, 2], schema.MINIMAL_EXPORT);
  const parsed = parseCsv(csv);
  assert.strictEqual(parsed.length, 3, 'header plus two rows');
  assert.strictEqual(parsed[0].length, schema.MINIMAL_EXPORT.length);
  assert.deepStrictEqual(parsed[0], ['Timestamp (UTC)', 'Operation', 'User', 'Client IP', 'App / Client', 'Target', 'Result']);
  assert.strictEqual(parsed[1][1], 'UserLoginFailed');
  assert.strictEqual(parsed[1][6], 'Failed');
  assert.strictEqual(parsed[2][1], 'New-InboxRule');
  // The AuditData blob must not leak into a minimal export.
  assert.ok(csv.indexOf('OrganizationId') === -1, 'raw JSON stayed out of the export');
}));

tests.push(() => test('export survives a subject containing commas and quotes', async () => {
  const { rows } = await loadFile(FIXTURE);
  const csv = buildExport(rows, [0], ['timestamp', 'target']);
  const parsed = parseCsv(csv);
  assert.strictEqual(parsed[1][1], 'RE: Gale, Michael "urgent"');
}));

// ------------------------------------------------------------------ detections

require('./detections-tests.js')(test, tests);

// ------------------------------------------------------------------ real file

const realFile = process.argv[2];
if (realFile) {
  tests.push(() => test('loads the supplied export: ' + path.basename(realFile), async () => {
    const t0 = Date.now();
    const { meta, rows, rawAuditData } = await loadFile(realFile);
    const ms = Date.now() - t0;
    assert.ok(rows.length > 0, 'got rows');
    assert.strictEqual(rawAuditData.length, rows.length);
    assert.deepStrictEqual(meta.problems, [], 'no unparseable AuditData');

    const facets = buildFacets(rows);
    console.log('        ' + rows.length.toLocaleString() + ' rows in ' + ms + ' ms; ' +
      facets.operation.length + ' operations, ' + facets.userId.length + ' users, ' +
      facets.clientIp.length + ' client IPs');

    // Every record must land on a timestamp and an operation, or filtering lies.
    rows.forEach((r, i) => {
      assert.ok(/^\d{4}-\d{2}-\d{2}T/.test(r[ki('timestamp')]), 'row ' + i + ' has an ISO timestamp');
      assert.ok(r[ki('operation')] !== '', 'row ' + i + ' has an operation');
    });

    const csv = buildExport(rows, rows.map((_, i) => i), schema.MINIMAL_EXPORT);
    const parsed = parseCsv(csv);
    assert.strictEqual(parsed.length, rows.length + 1, 'export round-trips row for row');
  }));
}

function flatRow(fields) {
  const row = schema.COLUMN_KEYS.map(() => '');
  for (const key of Object.keys(fields)) row[schema.COLUMN_KEYS.indexOf(key)] = fields[key];
  return row;
}

const colIndex = {};
schema.COLUMN_KEYS.forEach((key, index) => { colIndex[key] = index; });

tests.push(() => test('Open WebUI address becomes the chat completions URL', () => {
  assert.strictEqual(
    openwebui.chatUrl('https://chat.example.com'),
    'https://chat.example.com/api/chat/completions'
  );
  assert.strictEqual(
    openwebui.chatUrl('https://chat.example.com/api/chat/completions'),
    'https://chat.example.com/api/chat/completions'
  );
  assert.throws(() => openwebui.chatUrl('ftp://chat.example.com'), /http/);
  assert.throws(() => openwebui.chatUrl('https://user:secret@chat.example.com'), /API key/);
}));

tests.push(() => test('a question keeps the rows that contain its words', () => {
  const rows = [
    flatRow({ timestamp: '2026-09-01T00:00:00Z', operation: 'UserLoggedIn', userId: 'ada@contoso.example', clientIp: '203.0.113.5', result: 'Succeeded', sessionId: 'SECRET-SESSION' }),
    flatRow({ timestamp: '2026-09-01T01:00:00Z', operation: 'New-InboxRule', userId: 'ada@contoso.example', clientIp: '198.51.100.8', target: 'forward to elsewhere', result: 'Succeeded' }),
    flatRow({ timestamp: '2026-09-01T02:00:00Z', operation: 'MailItemsAccessed', userId: 'bob@contoso.example', clientIp: '203.0.113.5', result: 'Succeeded' }),
  ];
  const digest = openwebui.buildDigest(rows, colIndex, [0, 1, 2], 'forward mail');
  assert.ok(digest.prompt.includes('New-InboxRule'));
  assert.ok(digest.prompt.includes('contain the words'));
  assert.strictEqual(digest.included, 2);
  assert.ok(!digest.prompt.includes('SECRET-SESSION'));
  assert.ok(digest.note.includes('3 rows'));
}));

tests.push(() => test('a question with no hit spreads across the filter and says so', () => {
  const rows = [
    flatRow({ timestamp: '2026-09-01T00:00:00Z', operation: 'UserLoggedIn', userId: 'ada@contoso.example' }),
    flatRow({ timestamp: '2026-09-02T00:00:00Z', operation: 'UserLoggedIn', userId: 'bob@contoso.example' }),
  ];
  const digest = openwebui.buildDigest(rows, colIndex, [0, 1], 'zzzz-not-in-the-log');
  assert.ok(digest.prompt.includes('No filtered row contains those words'));
  assert.ok(digest.prompt.includes('ada@contoso.example'));
  assert.ok(digest.prompt.includes('bob@contoso.example'));
}));

tests.push(() => test('a summary keeps the first and last filtered row', () => {
  const rows = [];
  for (let i = 0; i < 10; i++) {
    rows.push(flatRow({
      timestamp: '2026-09-' + String(i + 1).padStart(2, '0') + 'T00:00:00Z',
      operation: 'UserLoggedIn',
      userId: 'person' + i + '@contoso.example',
    }));
  }
  const digest = openwebui.buildDigest(rows, colIndex, rows.map((_, i) => i), '', 3);
  assert.strictEqual(digest.included, 3);
  assert.ok(digest.prompt.includes('person0@contoso.example'));
  assert.ok(digest.prompt.includes('person9@contoso.example'));
  assert.ok(digest.prompt.includes('Summarize these records'));
}));

tests.push(() => test('reads the Open WebUI chat reply and its error', () => {
  assert.strictEqual(
    openwebui.readReply(JSON.stringify({ choices: [{ message: { content: '  Two forwards.  ' } }] })),
    'Two forwards.'
  );
  assert.ok(openwebui.errorText('{"detail":"model not found"}', 404).includes('model not found'));
}));

addTenantTests(tests, test);
addTelemetryTests(tests, test);
addSignTests(tests, test);

(async () => {
  console.log('');
  for (const t of tests) await t();
  console.log('\n' + passed + ' passed, ' + failed + ' failed\n');
  process.exit(failed ? 1 : 0);
})();
