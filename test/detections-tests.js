'use strict';

// Tests for the detection rules. Exported as a function so run-tests.js can
// append them to its own list and report one total.

const assert = require('assert');

const schema = require('../src/shared/schema');
const detect = require('../src/shared/detections');
const ipinfo = require('../src/shared/ipinfo');
const { parseCsv } = require('../src/shared/csv');

const ki = (key) => schema.COLUMN_KEYS.indexOf(key);

/** Build a normalized row from an AuditData object, as the loader would. */
function row(auditData, overrides) {
  const base = {
    RecordId: auditData.Id || 'r',
    CreationDate: (auditData.CreationTime || '2026-09-22T12:00:00') + 'Z',
    AuditData: JSON.stringify(auditData),
  };
  return schema.normalizeRow(Object.assign(base, overrides || {})).values;
}

/** Run the detections over a list of AuditData objects. */
function run(auditDataList, config) {
  const rows = auditDataList.map((d) => row(d));
  const get = (i) => auditDataList[i];
  return detect.runDetections(rows, get, config);
}

function evt(over) {
  return Object.assign({
    Operation: 'FileAccessed',
    Workload: 'SharePoint',
    UserId: 'a@contoso.test',
    ClientIP: '10.1.0.1',
    ApplicationDisplayName: 'Browser',
    CreationTime: '2026-09-22T12:00:00',
  }, over);
}

/** N ordinary events from one address, one minute apart, to form a baseline. */
function baseline(n, addr, startHour) {
  const out = [];
  for (let i = 0; i < n; i++) {
    const mm = String(i % 60).padStart(2, '0');
    const hh = String((startHour || 8) + Math.floor(i / 60)).padStart(2, '0');
    out.push(evt({ ClientIP: addr, CreationTime: '2026-09-22T' + hh + ':' + mm + ':00' }));
  }
  return out;
}

function inboxRule(params, over) {
  return Object.assign({
    Operation: 'New-InboxRule',
    Workload: 'Exchange',
    RecordType: 1,
    UserId: 'a@contoso.test',
    ClientIP: '10.1.0.1',
    ResultStatus: 'True',
    CreationTime: '2026-09-22T12:00:00',
    Parameters: Object.keys(params).map((k) => ({ Name: k, Value: params[k] })),
  }, over || {});
}

const geoFrom = (text) => {
  const t = ipinfo.parseGeoFile(text, parseCsv);
  t.source = 'test';
  return t;
};

module.exports = function register(test, tests) {
  // ------------------------------------------------------------ ip parsing

  tests.push(() => test('parses IPv4 and IPv6, including compressed and mapped forms', () => {
    assert.deepStrictEqual([...ipinfo.ipToBytes('1.2.3.4')], [1, 2, 3, 4]);
    assert.strictEqual(ipinfo.ipToBytes('2603:10b6:5:26b::12').length, 16);
    assert.deepStrictEqual([...ipinfo.ipToBytes('::1')].slice(-2), [0, 1]);
    assert.deepStrictEqual([...ipinfo.ipToBytes('::ffff:1.2.3.4')].slice(-4), [1, 2, 3, 4]);
    assert.strictEqual(ipinfo.ipToBytes('nonsense'), null);
    assert.strictEqual(ipinfo.ipToBytes('1.2.3.999'), null);
    assert.strictEqual(ipinfo.ipToBytes(''), null);
  }));

  tests.push(() => test('matches CIDR ranges on non-byte boundaries', () => {
    const b = (s) => ipinfo.ipToBytes(s);
    assert.ok(ipinfo.inCidr(b('20.190.161.25'), '20.190.128.0', 18));
    assert.ok(!ipinfo.inCidr(b('20.190.200.1'), '20.190.128.0', 18));
    assert.ok(ipinfo.inCidr(b('2603:10b6:5:26b::12'), '2603:1000::', 24));
    assert.ok(!ipinfo.inCidr(b('2607:fb91::1'), '2603:1000::', 24));
    // A v4 address must never match a v6 prefix.
    assert.ok(!ipinfo.inCidr(b('1.2.3.4'), '2603:1000::', 24));
  }));

  tests.push(() => test('recognises Microsoft service ranges and clients', () => {
    assert.ok(ipinfo.isServiceIp('2603:10b6:5:26b::12'));
    assert.ok(ipinfo.isServiceIp('20.190.161.25'));
    assert.ok(!ipinfo.isServiceIp('64.136.244.98'));
    assert.ok(!ipinfo.isServiceIp('2607:fb91:1770::1'));
    assert.ok(ipinfo.isServiceApp('REST'));
    assert.ok(ipinfo.isServiceApp('MSOCSExcel'));
    assert.ok(!ipinfo.isServiceApp('OUTLOOK.EXE'));
  }));

  tests.push(() => test('groups addresses into networks', () => {
    assert.strictEqual(ipinfo.networkKey('64.136.244.98'), '64.136.0.0/16');
    assert.ok(ipinfo.sameNetwork('64.136.244.98', '64.136.1.1'));
    assert.ok(!ipinfo.sameNetwork('64.136.244.98', '69.167.30.6'));
    assert.ok(ipinfo.sameNetwork('2607:fb91:1770::1', '2607:fb91:aaaa::2'));
    assert.ok(!ipinfo.sameNetwork('2607:fb91::1', '2607:fb90::1'));
  }));

  tests.push(() => test('measures great-circle distance', () => {
    // Battle Creek MI to Singapore, about 15,000 km.
    const d = ipinfo.haversineKm(42.3211, -85.1797, 1.3521, 103.8198);
    assert.ok(d > 14500 && d < 15500, String(Math.round(d)));
    assert.strictEqual(Math.round(ipinfo.haversineKm(10, 20, 10, 20)), 0);
  }));

  // ------------------------------------------------------------ geo loading

  tests.push(() => test('loads geolocation from CSV and JSON, and from CIDR entries', () => {
    const csv = geoFrom('ip,city,country,latitude,longitude\r\n1.2.3.4,Oslo,NO,59.91,10.75\r\n');
    assert.strictEqual(csv.lookup('1.2.3.4').city, 'Oslo');
    assert.strictEqual(csv.lookup('1.2.3.4').label, 'Oslo, NO');
    assert.strictEqual(csv.lookup('9.9.9.9'), null);

    const json = geoFrom(JSON.stringify([{ ip: '5.6.7.8', lat: 1, lon: 2, city: 'X' }]));
    assert.strictEqual(json.lookup('5.6.7.8').lat, 1);

    const keyed = geoFrom(JSON.stringify({ '5.6.7.9': { latitude: 3, longitude: 4 } }));
    assert.strictEqual(keyed.lookup('5.6.7.9').lon, 4);

    const cidr = geoFrom('network,latitude,longitude,city\r\n10.0.0.0/8,1,2,Net\r\n');
    assert.strictEqual(cidr.lookup('10.4.5.6').city, 'Net');
    assert.strictEqual(cidr.lookup('11.4.5.6'), null);
  }));

  tests.push(() => test('ignores geolocation rows without usable coordinates', () => {
    const t = geoFrom('ip,latitude,longitude\r\n1.2.3.4,,\r\n5.6.7.8,999,999\r\nbad,1,2\r\n9.9.9.9,1,2\r\n');
    assert.strictEqual(t.count, 1);
    assert.ok(t.lookup('9.9.9.9'));
  }));

  // ------------------------------------------------------------ mailbox rules

  tests.push(() => test('flags a rule that hides mail in a low-visibility folder', () => {
    const r = run([inboxRule({ Name: 'news', MoveToFolder: 'Archive', MarkAsRead: 'True' })]);
    assert.strictEqual(r.findings.length, 1);
    const f = r.findings[0];
    assert.strictEqual(f.rule, 'inbox-rule');
    assert.strictEqual(f.severity, 'high');
    assert.ok(/Archive/.test(f.summary));
    assert.ok(/marked as read/.test(f.summary));
    assert.deepStrictEqual(f.rowIndices, [0]);
  }));

  tests.push(() => test('flags deletion and external forwarding as high', () => {
    const del = run([inboxRule({ Name: 'x', DeleteMessage: 'True' })]);
    assert.strictEqual(del.findings[0].severity, 'high');
    assert.ok(/deletes matching mail/.test(del.findings[0].summary));

    const fwd = run([inboxRule({ Name: 'x', ForwardTo: 'Bad Guy [SMTP:attacker@evil.test]' })]);
    assert.strictEqual(fwd.findings[0].severity, 'high');
    assert.ok(/attacker@evil.test/.test(fwd.findings[0].summary));
  }));

  tests.push(() => test('treats forwarding inside the tenant as less serious than outside', () => {
    const internal = run([inboxRule({ Name: 'x', ForwardTo: 'Colleague [SMTP:b@contoso.test]' })]);
    assert.strictEqual(internal.findings[0].severity, 'medium');
  }));

  tests.push(() => test('flags a rule keyed on payment terms', () => {
    const r = run([inboxRule({ Name: 'x', SubjectContainsWords: 'invoice;wire transfer', MoveToFolder: 'Inbox' })]);
    assert.strictEqual(r.findings[0].severity, 'high');
    assert.ok(/finance or security terms/.test(r.findings[0].summary));
  }));

  tests.push(() => test('flags a rule named to be overlooked', () => {
    const r = run([inboxRule({ Name: '.', MoveToFolder: 'Archive' })]);
    assert.ok(/single character or punctuation/.test(r.findings[0].summary));
  }));

  tests.push(() => test('leaves ordinary filing rules alone', () => {
    // A move to a normal folder, with no concealment, is housekeeping.
    const r = run([inboxRule({ Name: 'Newsletters', MoveToFolder: 'Newsletters' })]);
    assert.strictEqual(r.findings.length, 0);
    // And a rule record with no interesting parameters at all.
    const q = run([inboxRule({ Name: 'Quiet', Force: 'False' })]);
    assert.strictEqual(q.findings.length, 0);
  }));

  tests.push(() => test('reads rule settings from OperationProperties too', () => {
    const d = inboxRule({});
    delete d.Parameters;
    d.OperationProperties = [{ Name: 'MoveToFolder', Value: 'Deleted Items' }, { Name: 'MarkAsRead', Value: 'True' }];
    const r = run([d]);
    assert.strictEqual(r.findings.length, 1);
    assert.strictEqual(r.findings[0].severity, 'high');
  }));

  tests.push(() => test('flags mailbox-level forwarding separately from inbox rules', () => {
    const r = run([{
      Operation: 'Set-Mailbox',
      Workload: 'Exchange',
      UserId: 'a@contoso.test',
      ClientIP: '10.1.0.1',
      CreationTime: '2026-09-22T12:00:00',
      Parameters: [
        { Name: 'ForwardingSmtpAddress', Value: 'smtp:attacker@evil.test' },
        { Name: 'DeliverToMailboxAndForward', Value: 'False' },
      ],
    }]);
    assert.strictEqual(r.findings.length, 1);
    assert.strictEqual(r.findings[0].rule, 'mailbox-forwarding');
    assert.strictEqual(r.findings[0].severity, 'high');
    assert.ok(/without being kept in the mailbox/.test(r.findings[0].summary));
  }));

  tests.push(() => test('ignores Set-Mailbox calls that set no forwarding', () => {
    const r = run([{
      Operation: 'Set-Mailbox',
      Workload: 'Exchange',
      UserId: 'a@contoso.test',
      CreationTime: '2026-09-22T12:00:00',
      Parameters: [{ Name: 'Identity', Value: 'a@contoso.test' }],
    }]);
    assert.strictEqual(r.findings.length, 0);
  }));

  // ------------------------------------------------------------ travel

  tests.push(() => test('reports impossible travel once coordinates are available', () => {
    const geo = geoFrom([
      'ip,city,country,latitude,longitude',
      '10.1.0.1,Battle Creek,US,42.3211,-85.1797',
      '10.2.0.1,Singapore,SG,1.3521,103.8198',
    ].join('\r\n'));

    const events = baseline(25, '10.1.0.1')
      .concat([evt({ ClientIP: '10.2.0.1', CreationTime: '2026-09-22T08:30:00', Operation: 'UserLoggedIn', ResultStatus: 'Success' })]);

    const r = run(events, { geo });
    const travel = r.findings.filter((f) => f.rule === 'impossible-travel');
    assert.ok(travel.length >= 1, 'expected an impossible-travel finding');
    assert.strictEqual(travel[0].severity, 'high');
    assert.ok(/km\/h/.test(travel[0].summary));
    // The record set is the boundary, not every event in the preceding run.
    assert.ok(travel[0].rowIndices.length <= 6, String(travel[0].rowIndices.length));
  }));

  tests.push(() => test('does not report travel that is merely fast enough to be real', () => {
    const geo = geoFrom([
      'ip,city,latitude,longitude',
      '10.1.0.1,A,42.3211,-85.1797',
      '10.2.0.1,B,41.8781,-87.6298', // ~220 km away
    ].join('\r\n'));
    // Same two cities, but eight hours apart: an easy drive.
    const events = baseline(25, '10.1.0.1')
      .concat([evt({ ClientIP: '10.2.0.1', CreationTime: '2026-09-22T18:00:00' })]);
    const r = run(events, { geo });
    assert.strictEqual(r.findings.filter((f) => f.rule === 'impossible-travel').length, 0);
  }));

  tests.push(() => test('reports no travel at all without coordinates', () => {
    const events = baseline(25, '10.1.0.1')
      .concat([evt({ ClientIP: '10.2.0.1', CreationTime: '2026-09-22T08:30:00' })]);
    const r = run(events);
    assert.strictEqual(r.findings.filter((f) => f.rule === 'impossible-travel').length, 0);
    assert.strictEqual(r.geo.loaded, false);
  }));

  tests.push(() => test('ignores Microsoft service addresses when judging movement', () => {
    const geo = geoFrom([
      'ip,city,latitude,longitude',
      '10.1.0.1,A,42.3211,-85.1797',
      '2603:10b6:5:26b::12,Azure,47.6062,-122.3321',
    ].join('\r\n'));
    const events = baseline(25, '10.1.0.1').concat([
      evt({ ClientIP: '2603:10b6:5:26b::12', CreationTime: '2026-09-22T08:30:00', ApplicationDisplayName: '' }),
    ]);
    const r = run(events, { geo });
    assert.strictEqual(r.findings.filter((f) => f.rule === 'impossible-travel').length, 0);
    assert.ok(r.excludedIps.some((e) => e.addr === '2603:10b6:5:26b::12'));
  }));

  // ------------------------------------------------------------ networks

  tests.push(() => test('flags an unfamiliar network that produced a failed sign-in', () => {
    const events = baseline(40, '10.1.0.1').concat([
      evt({
        ClientIP: '198.51.100.7',
        CreationTime: '2026-09-22T09:05:00',
        Operation: 'UserLoginFailed',
        Workload: 'AzureActiveDirectory',
        ResultStatus: 'Success',
      }),
    ]);
    const r = run(events);
    const net = r.findings.filter((f) => f.rule === 'unfamiliar-network' && f.severity === 'high');
    assert.strictEqual(net.length, 1);
    assert.ok(/failed sign-in/.test(net[0].summary));
    assert.ok(/198.51.100/.test(net[0].evidence.map((e) => e.value).join(' ')));
  }));

  tests.push(() => test('does not treat a routine network as unfamiliar', () => {
    // Two addresses, both heavily used: normal multi-device behaviour.
    const events = baseline(30, '10.1.0.1').concat(baseline(30, '10.2.0.1', 10));
    const r = run(events);
    assert.strictEqual(r.findings.filter((f) => f.rule === 'unfamiliar-network').length, 0);
  }));

  tests.push(() => test('rolls quiet low-volume networks into one entry', () => {
    const events = baseline(60, '10.1.0.1').concat([
      evt({ ClientIP: '10.9.0.1', CreationTime: '2026-09-22T09:10:00' }),
      evt({ ClientIP: '10.8.0.1', CreationTime: '2026-09-22T09:11:00' }),
    ]);
    const r = run(events);
    const net = r.findings.filter((f) => f.rule === 'unfamiliar-network');
    assert.strictEqual(net.length, 1, 'one rolled-up finding, not one per network');
    assert.strictEqual(net[0].severity, 'low');
    assert.ok(/2 other low-volume networks/.test(net[0].title));
  }));

  tests.push(() => test('skips network profiling when there is too little history', () => {
    // Three events total says nothing about what is normal for the account.
    const r = run([
      evt({ ClientIP: '10.1.0.1', CreationTime: '2026-09-22T08:00:00' }),
      evt({ ClientIP: '10.2.0.1', CreationTime: '2026-09-22T08:01:00' }),
      evt({ ClientIP: '10.3.0.1', CreationTime: '2026-09-22T08:02:00' }),
    ]);
    assert.strictEqual(r.findings.filter((f) => f.rule === 'unfamiliar-network').length, 0);
  }));

  tests.push(() => test('escalates a network that a mailbox rule was created from', () => {
    const events = baseline(40, '10.1.0.1').concat([
      inboxRule({ Name: 'x', MoveToFolder: 'Archive', MarkAsRead: 'True' },
        { ClientIP: '198.51.100.7', CreationTime: '2026-09-22T09:05:00' }),
    ]);
    const r = run(events);
    const net = r.findings.filter((f) => f.rule === 'unfamiliar-network');
    assert.strictEqual(net.length, 1);
    assert.strictEqual(net[0].severity, 'high');
    assert.ok(/mailbox rule or forwarding change/.test(net[0].summary));
  }));

  // ------------------------------------------------------------ concurrency

  tests.push(() => test('reports alternating sessions when one network is unfamiliar', () => {
    const events = baseline(60, '10.1.0.1');
    // Interleave a rare address through the day. Three events against sixty
    // keeps it under the 5% share that makes a network unfamiliar; at four it
    // would be 6.25% and count as routine, which is the intended behaviour.
    for (let i = 0; i < 3; i++) {
      const mm = String(10 + i * 4).padStart(2, '0');
      events.push(evt({ ClientIP: '198.51.100.7', CreationTime: '2026-09-22T08:' + mm + ':30' }));
    }
    const r = run(events);
    const conc = r.findings.filter((f) => f.rule === 'concurrent-sessions');
    assert.strictEqual(conc.length, 1);
    assert.strictEqual(conc[0].severity, 'high');
    assert.ok(/switches/.test(conc[0].title));
  }));

  tests.push(() => test('a network above the share threshold counts as routine', () => {
    const events = baseline(60, '10.1.0.1');
    for (let i = 0; i < 4; i++) { // 4/64 = 6.25%, over the 5% threshold
      const mm = String(10 + i * 4).padStart(2, '0');
      events.push(evt({ ClientIP: '198.51.100.7', CreationTime: '2026-09-22T08:' + mm + ':30' }));
    }
    const r = run(events);
    assert.strictEqual(r.findings.filter((f) => f.rule === 'concurrent-sessions').length, 0);
    assert.strictEqual(r.findings.filter((f) => f.rule === 'unfamiliar-network').length, 0);
  }));

  tests.push(() => test('stays quiet when a laptop and a phone alternate normally', () => {
    // Both networks are routine for the account, so the alternation is expected.
    const events = [];
    for (let i = 0; i < 40; i++) {
      const mm = String(i).padStart(2, '0');
      events.push(evt({ ClientIP: i % 2 ? '10.1.0.1' : '10.2.0.1', CreationTime: '2026-09-22T08:' + mm + ':00' }));
    }
    const r = run(events);
    assert.strictEqual(r.findings.filter((f) => f.rule === 'concurrent-sessions').length, 0);
  }));

  // ------------------------------------------------------------ output shape

  tests.push(() => test('findings are ordered by severity and serialisable', () => {
    const events = baseline(40, '10.1.0.1').concat([
      evt({ ClientIP: '198.51.100.7', CreationTime: '2026-09-22T09:05:00', Operation: 'UserLoginFailed', ResultStatus: 'Success' }),
      inboxRule({ Name: 'x', MoveToFolder: 'Archive', MarkAsRead: 'True' }, { CreationTime: '2026-09-22T09:06:00' }),
      evt({ ClientIP: '10.7.0.1', CreationTime: '2026-09-22T09:07:00' }),
    ]);
    const r = run(events);
    const order = { high: 0, medium: 1, low: 2 };
    for (let i = 1; i < r.findings.length; i++) {
      assert.ok(order[r.findings[i - 1].severity] <= order[r.findings[i].severity], 'sorted by severity');
    }
    assert.strictEqual(r.counts.high + r.counts.medium + r.counts.low, r.total);
    assert.deepStrictEqual(JSON.parse(JSON.stringify(r.findings)), r.findings);
    for (const f of r.findings) {
      assert.ok(f.id && f.rule && f.title && f.summary, 'finding is fully populated');
      assert.ok(Array.isArray(f.rowIndices) && f.rowIndices.length, f.id + ' names its records');
      for (const idx of f.rowIndices) {
        assert.ok(idx >= 0 && idx < events.length, 'row index is in range');
      }
    }
  }));

  tests.push(() => test('survives an empty log and unparseable AuditData', () => {
    const empty = detect.runDetections([], () => null);
    assert.strictEqual(empty.total, 0);
    assert.strictEqual(empty.counts.high, 0);

    const rows = [row(inboxRule({ Name: 'x', MoveToFolder: 'Archive', MarkAsRead: 'True' }))];
    const broken = detect.runDetections(rows, () => null);
    assert.strictEqual(broken.total, 0, 'no crash when AuditData will not parse');
  }));
};
