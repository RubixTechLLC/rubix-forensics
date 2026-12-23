'use strict';

// Detections over a loaded audit log.
//
// Two families, both aimed at business-email-compromise triage:
//
//   Mailbox rules  — a rule that hides, deletes or forwards mail is the most
//                    common post-compromise persistence step, and it is fully
//                    visible in the audit record's cmdlet parameters.
//   Session travel — one account used from somewhere it could not have reached,
//                    or from a network that is not normal for it.
//
// The aim is a short list a human will actually read. An account legitimately
// moves between an office, a home connection and a phone all day, so a rule
// that fires on every network change buries the few events that matter. What
// earns a finding here is a network that is *unusual for that account*, a
// distance that cannot be covered in the time available, or a mailbox rule
// whose settings only make sense if someone is hiding mail.
//
// Nothing here is authoritative. Every finding names the rows behind it so the
// UI can filter to them and a person can judge.

const { COLUMN_KEYS } = require('./schema');
const ip = require('./ipinfo');

const K = {};
COLUMN_KEYS.forEach((key, i) => { K[key] = i; });

const DEFAULTS = {
  // Travel faster than this is treated as impossible: a commercial airliner
  // plus airport overhead, the usual industry figure.
  maxSpeedKmh: 900,
  // Below this, geolocation error dominates and the speed figure is noise.
  minDistanceKm: 100,
  // A network carrying less than this share of an account's activity is
  // treated as unfamiliar for that account.
  rareNetworkShare: 0.05,
  // ... but only when the account has enough history for a share to mean
  // anything.
  minEventsForProfile: 20,
  // Two networks an account bounces between at least this many times are
  // reported as concurrent use rather than movement.
  minAlternations: 3,
  // How close in time two runs must be to count as interleaved.
  concurrencyWindowMs: 30 * 60 * 1000,
};

// Operations that establish (or attempt) an interactive session. Activity from
// an unfamiliar network matters much more when someone signed in from it.
const AUTH_OPERATIONS = [
  'UserLoggedIn', 'UserLoginFailed', 'SignInEvent', 'TeamsSessionStarted',
  'MailboxLogin', 'UserStartedApplication',
];

// Folders a rule moves mail into to get it out of sight.
const HIDING_FOLDERS = [
  'archive', 'deleted items', 'deleteditems', 'junk email', 'junk e-mail', 'junk',
  'rss feeds', 'rss subscriptions', 'conversation history', 'notes', 'sync issues',
  'trash', 'spam',
];

// Rule conditions keying on these suggest interception of payment traffic.
const FRAUD_KEYWORDS = [
  'invoice', 'payment', 'wire', 'wiring', 'bank', 'banking', 'ach', 'remittance',
  'routing', 'account number', 'direct deposit', 'payroll', 'w-2', 'w2',
  'purchase order', 'statement', 'swift', 'iban', 'password', 'security alert',
  'phish', 'suspicious', 'verify your', 'quarantine',
];

const RULE_OPERATIONS = [
  'New-InboxRule', 'Set-InboxRule', 'Enable-InboxRule', 'Disable-InboxRule',
  'Remove-InboxRule', 'UpdateInboxRules', 'New-TransportRule', 'Set-TransportRule',
];

const FORWARDING_OPERATIONS = ['Set-Mailbox', 'Set-MailUser'];

const SEVERITY_ORDER = { high: 0, medium: 1, low: 2 };

// ---------------------------------------------------------------- helpers

/** Merge every name/value list a record might carry its rule settings in. */
function collectParams(d) {
  const out = [];
  const push = (list) => {
    if (!Array.isArray(list)) return;
    for (const e of list) {
      if (e && e.Name) out.push({ name: String(e.Name), value: e.Value == null ? '' : String(e.Value) });
    }
  };
  push(d.Parameters);
  push(d.OperationProperties);
  push(d.ExtendedProperties);
  return out;
}

function paramValue(params, name) {
  const lower = name.toLowerCase();
  for (const p of params) if (p.name.toLowerCase() === lower) return p.value;
  return '';
}

function isTruthy(value) {
  const v = String(value).trim().toLowerCase();
  return v === 'true' || v === '$true' || v === 'yes' || v === '1';
}

/** Email addresses inside a parameter value such as "Name [SMTP:a@b.com]". */
function extractAddresses(value) {
  if (!value) return [];
  const found = String(value).match(/[\w.!#$%&'*+/=?^`{|}~-]+@[\w-]+(?:\.[\w-]+)+/g);
  return found ? found.map((a) => a.toLowerCase()) : [];
}

function domainOf(address) {
  const at = String(address).lastIndexOf('@');
  return at === -1 ? '' : String(address).slice(at + 1).toLowerCase();
}

function worst(a, b) {
  return SEVERITY_ORDER[a] <= SEVERITY_ORDER[b] ? a : b;
}

function fmtWhen(ms) {
  return new Date(ms).toISOString().replace('.000Z', 'Z');
}

function fmtDuration(ms) {
  const mins = Math.round(ms / 60000);
  if (mins < 1) return 'under a minute';
  if (mins < 60) return mins + ' min';
  const hours = ms / 3600000;
  if (hours < 24) return (Math.round(hours * 10) / 10) + ' h';
  return (Math.round((hours / 24) * 10) / 10) + ' days';
}

function pct(n) {
  return (n * 100 < 0.1 ? '<0.1' : (n * 100).toFixed(1)) + '%';
}

// ---------------------------------------------------------------- mailbox rules

/**
 * Score one mailbox-rule record. Returns null when nothing about the rule is
 * noteworthy, so ordinary user housekeeping stays out of the list.
 */
function scoreRule(d, params, internalDomains) {
  const reasons = [];
  let severity = 'low';
  const raise = (level, text) => {
    severity = worst(severity, level);
    reasons.push(text);
  };

  // Forwarding or redirecting mail off the mailbox.
  for (const key of ['ForwardTo', 'ForwardAsAttachmentTo', 'RedirectTo']) {
    const value = paramValue(params, key);
    if (!value) continue;
    const addresses = extractAddresses(value);
    const external = addresses.filter((a) => !internalDomains.has(domainOf(a)));
    if (external.length) raise('high', key + ' sends mail to an external address: ' + external.join(', '));
    else raise('medium', key + ' sends mail to ' + (addresses.join(', ') || value));
  }

  if (isTruthy(paramValue(params, 'DeleteMessage'))) {
    raise('high', 'The rule deletes matching mail');
  }

  // Moving mail somewhere the owner will not look.
  const moveTo = paramValue(params, 'MoveToFolder') || paramValue(params, 'CopyToFolder');
  if (moveTo) {
    const folder = moveTo.toLowerCase().replace(/^\\+/, '');
    if (HIDING_FOLDERS.some((f) => folder === f || folder.endsWith('\\' + f))) {
      raise('high', 'Mail is moved to "' + moveTo + '", where the owner is unlikely to see it');
    } else {
      raise('low', 'Mail is moved to "' + moveTo + '"');
    }
  }

  if (isTruthy(paramValue(params, 'MarkAsRead'))) {
    raise('medium', 'Matching mail is marked as read, so no unread badge appears');
  }
  if (isTruthy(paramValue(params, 'StopProcessingRules'))) {
    raise('low', 'Rule processing stops here, which can mask later rules');
  }

  // Conditions aimed at payment or security traffic.
  const matched = new Set();
  for (const key of ['SubjectContainsWords', 'BodyContainsWords', 'SubjectOrBodyContainsWords',
    'FromAddressContainsWords', 'HeaderContainsWords']) {
    const value = paramValue(params, key).toLowerCase();
    if (!value) continue;
    for (const word of FRAUD_KEYWORDS) if (value.indexOf(word) !== -1) matched.add(word);
  }
  if (matched.size) raise('high', 'Rule keys on finance or security terms: ' + [...matched].join(', '));

  // A rule named to be overlooked.
  const name = paramValue(params, 'Name');
  if (name !== '' && (name.trim().length <= 1 || /^[.\s_-]+$/.test(name))) {
    raise('medium', 'The rule name ("' + name + '") is a single character or punctuation, a common way to make it easy to miss');
  }

  if (!reasons.length) return null;
  // A move on its own, with no concealment, is routine filing.
  if (severity === 'low' && reasons.length === 1) return null;

  return { severity, reasons, name };
}

function detectMailboxRules(rows, getAuditData, internalDomains, findings) {
  let ruleSeq = 0;
  let fwdSeq = 0;

  for (let i = 0; i < rows.length; i++) {
    const row = rows[i];
    const op = row[K.operation];
    const isRuleOp = RULE_OPERATIONS.indexOf(op) !== -1;
    const isFwdOp = FORWARDING_OPERATIONS.indexOf(op) !== -1;
    if (!isRuleOp && !isFwdOp) continue;

    const d = getAuditData(i);
    if (!d) continue;
    const params = collectParams(d);

    if (isFwdOp) {
      // Mailbox-level forwarding is a different mechanism from an inbox rule
      // but the same intent, so it is reported alongside.
      const fwd = paramValue(params, 'ForwardingSmtpAddress') || paramValue(params, 'ForwardingAddress');
      if (!fwd) continue;
      const addresses = extractAddresses(fwd);
      const external = addresses.filter((a) => !internalDomains.has(domainOf(a)));
      const alsoDeliver = paramValue(params, 'DeliverToMailboxAndForward');
      const reasons = ['Mailbox-level forwarding set to ' + (addresses.join(', ') || fwd)];
      if (external.length) reasons.push('The destination is outside the organisation');
      if (alsoDeliver && !isTruthy(alsoDeliver)) {
        reasons.push('Mail is forwarded without being kept in the mailbox, so the owner never sees it');
      }
      findings.push({
        id: 'FWD-' + (++fwdSeq),
        rule: 'mailbox-forwarding',
        ruleLabel: 'Mailbox forwarding',
        severity: external.length ? 'high' : 'medium',
        title: 'Mailbox forwarding configured on ' + (row[K.userId] || 'a mailbox'),
        summary: reasons.join('. ') + '.',
        user: row[K.userId],
        clientIp: row[K.clientIp],
        firstSeen: row[K.timestamp],
        lastSeen: row[K.timestamp],
        evidence: [
          { label: 'Operation', value: op },
          { label: 'Forwarding to', value: addresses.join(', ') || fwd },
          { label: 'Client IP', value: row[K.clientIp] },
          { label: 'Parameters', value: params.map((p) => p.name + '=' + p.value).join('; ') },
        ],
        rowIndices: [i],
      });
      continue;
    }

    const scored = scoreRule(d, params, internalDomains);
    if (!scored) continue;

    const ruleName = scored.name || paramValue(params, 'Identity') || '(unnamed)';
    findings.push({
      id: 'RULE-' + (++ruleSeq),
      rule: 'inbox-rule',
      ruleLabel: 'Suspicious mailbox rule',
      severity: scored.severity,
      title: op + ' — rule "' + ruleName + '" on ' + (row[K.userId] || 'a mailbox'),
      summary: scored.reasons.join('. ') + '.',
      user: row[K.userId],
      clientIp: row[K.clientIp],
      firstSeen: row[K.timestamp],
      lastSeen: row[K.timestamp],
      evidence: [
        { label: 'Operation', value: op },
        { label: 'Rule name', value: ruleName },
        { label: 'Client IP', value: row[K.clientIp] },
        { label: 'App / client', value: row[K.app] },
        { label: 'Parameters', value: params.map((p) => p.name + '=' + p.value).join('; ') },
      ],
      rowIndices: [i],
    });
  }
}

// ---------------------------------------------------------------- session travel

/** True when this address can be taken to reflect where the user actually was. */
function isLocatable(row) {
  const addr = row[K.clientIp];
  if (!addr) return false;
  return !ip.isServiceIp(addr) && !ip.isServiceApp(row[K.app]);
}

/**
 * Collapse a user's events into runs of consecutive activity from one address.
 * Runs are what movement is judged between.
 */
function buildRuns(rows, indices) {
  const runs = [];
  for (const i of indices) {
    const row = rows[i];
    if (!isLocatable(row)) continue;
    const t = Date.parse(row[K.timestamp]);
    if (Number.isNaN(t)) continue;
    const addr = row[K.clientIp];

    const last = runs[runs.length - 1];
    if (last && last.addr === addr) {
      last.endMs = Math.max(last.endMs, t);
      last.rowIndices.push(i);
      if (row[K.app]) last.apps.add(row[K.app]);
      if (row[K.result] === 'Failed') last.failed++;
      else last.succeeded++;
    } else {
      runs.push({
        addr,
        net: ip.networkKey(addr),
        startMs: t,
        endMs: t,
        rowIndices: [i],
        apps: new Set(row[K.app] ? [row[K.app]] : []),
        failed: row[K.result] === 'Failed' ? 1 : 0,
        succeeded: row[K.result] === 'Failed' ? 0 : 1,
      });
    }
  }
  return runs;
}

/**
 * How this account normally connects: one entry per network, with the counts
 * needed to decide whether a given network is routine for it.
 */
function profileNetworks(rows, indices) {
  const nets = new Map();
  let total = 0;
  for (const i of indices) {
    const row = rows[i];
    if (!isLocatable(row)) continue;
    const t = Date.parse(row[K.timestamp]);
    if (Number.isNaN(t)) continue;
    const key = ip.networkKey(row[K.clientIp]);
    if (!nets.has(key)) {
      nets.set(key, {
        key,
        events: 0,
        addrs: new Map(),
        apps: new Set(),
        operations: new Set(),
        firstMs: Infinity,
        lastMs: -Infinity,
        failedAuth: 0,
        auth: 0,
        rowIndices: [],
      });
    }
    const n = nets.get(key);
    n.events++;
    total++;
    n.addrs.set(row[K.clientIp], (n.addrs.get(row[K.clientIp]) || 0) + 1);
    if (row[K.app]) n.apps.add(row[K.app]);
    n.operations.add(row[K.operation]);
    n.firstMs = Math.min(n.firstMs, t);
    n.lastMs = Math.max(n.lastMs, t);
    n.rowIndices.push(i);
    if (AUTH_OPERATIONS.indexOf(row[K.operation]) !== -1) {
      n.auth++;
      if (row[K.result] === 'Failed') n.failedAuth++;
    }
  }
  return { nets, total };
}

/**
 * The records worth showing for a movement between two runs: the events on
 * either side of the boundary, not every event in a run that may span hours.
 */
function transitionRows(prev, next, context) {
  const n = context || 3;
  return prev.rowIndices.slice(-n).concat(next.rowIndices.slice(0, n));
}

/** Client names for a run, capped so a long run does not fill the panel. */
function appList(run, limit) {
  const apps = [...run.apps];
  const max = limit || 4;
  if (!apps.length) return '(none recorded)';
  return apps.length <= max
    ? apps.join(', ')
    : apps.slice(0, max).join(', ') + ' +' + (apps.length - max) + ' more';
}

function locationLabel(geo, addr) {
  const loc = geo ? geo.lookup(addr) : null;
  return loc ? loc.label : '';
}

function addrSummary(net) {
  return [...net.addrs.entries()]
    .sort((a, b) => b[1] - a[1])
    .map(([a, c]) => a + ' (' + c + ')')
    .join(', ');
}

function detectTravel(rows, byUser, geo, opts, findings, flaggedIps) {
  let travelSeq = 0;
  let netSeq = 0;
  let concSeq = 0;

  for (const user of Object.keys(byUser)) {
    const indices = byUser[user];
    const runs = buildRuns(rows, indices);
    const { nets, total } = profileNetworks(rows, indices);
    if (!total) continue;

    // --- which networks are unusual for this account -----------------------
    const unfamiliar = new Set();
    if (total >= opts.minEventsForProfile) {
      for (const [key, n] of nets) {
        if (n.events / total < opts.rareNetworkShare) unfamiliar.add(key);
      }
    }

    // --- impossible travel, and alternation bookkeeping --------------------
    const pairs = new Map();

    for (let r = 1; r < runs.length; r++) {
      const prev = runs[r - 1];
      const next = runs[r];
      if (prev.addr === next.addr) continue;

      const gapMs = Math.max(0, next.startMs - prev.endMs);

      if (prev.net !== next.net) {
        const pairKey = [prev.net, next.net].sort().join('  <->  ');
        if (!pairs.has(pairKey)) {
          pairs.set(pairKey, {
            nets: [prev.net, next.net],
            count: 0,
            addrs: new Set(),
            rowIndices: [],
            minGap: Infinity,
            firstMs: Infinity,
            lastMs: -Infinity,
          });
        }
        const p = pairs.get(pairKey);
        p.count++;
        p.addrs.add(prev.addr);
        p.addrs.add(next.addr);
        p.rowIndices.push(...prev.rowIndices, ...next.rowIndices);
        p.minGap = Math.min(p.minGap, gapMs);
        p.firstMs = Math.min(p.firstMs, prev.startMs);
        p.lastMs = Math.max(p.lastMs, next.endMs);
      }

      const fromLoc = geo ? geo.lookup(prev.addr) : null;
      const toLoc = geo ? geo.lookup(next.addr) : null;
      if (!fromLoc || !toLoc) continue;

      const distanceKm = ip.haversineKm(fromLoc.lat, fromLoc.lon, toLoc.lat, toLoc.lon);
      if (distanceKm < opts.minDistanceKm) continue;
      // A one-minute floor keeps two events in the same second from producing
      // an infinite speed.
      const hours = Math.max(gapMs, 60000) / 3600000;
      const speed = distanceKm / hours;
      if (speed <= opts.maxSpeedKmh) continue;

      const attemptOnly = prev.succeeded === 0 || next.succeeded === 0;
      findings.push({
        id: 'TRAVEL-' + (++travelSeq),
        rule: 'impossible-travel',
        ruleLabel: 'Impossible travel',
        severity: attemptOnly ? 'medium' : 'high',
        title: Math.round(distanceKm).toLocaleString() + ' km in ' + fmtDuration(gapMs) + ' — ' +
          (fromLoc.label || prev.addr) + ' → ' + (toLoc.label || next.addr),
        summary: user + ' was active at ' + prev.addr + ' (' + fromLoc.label + ') and then at ' +
          next.addr + ' (' + toLoc.label + ') ' + fmtDuration(gapMs) + ' later, which would require ' +
          Math.round(speed).toLocaleString() + ' km/h.' +
          (attemptOnly ? ' At least one end is a failed sign-in, so this shows an attempt rather than a session.' : ''),
        user,
        clientIp: next.addr,
        firstSeen: fmtWhen(prev.endMs),
        lastSeen: fmtWhen(next.startMs),
        evidence: [
          { label: 'From', value: prev.addr + ' — ' + fromLoc.label + ' at ' + fmtWhen(prev.endMs) },
          { label: 'To', value: next.addr + ' — ' + toLoc.label + ' at ' + fmtWhen(next.startMs) },
          { label: 'Distance', value: Math.round(distanceKm).toLocaleString() + ' km' },
          { label: 'Elapsed', value: fmtDuration(gapMs) },
          { label: 'Implied speed', value: Math.round(speed).toLocaleString() + ' km/h' },
          { label: 'Clients', value: appList(prev) + ' → ' + appList(next) },
        ],
        rowIndices: transitionRows(prev, next),
      });
    }

    // --- unfamiliar networks ----------------------------------------------
    // Reported individually when something raises them above background, and
    // rolled into one entry otherwise so a phone on a rare cell tower does not
    // generate a finding per network.
    const quiet = [];

    for (const key of unfamiliar) {
      const n = nets.get(key);
      const share = n.events / total;
      const label = locationLabel(geo, [...n.addrs.keys()][0]);
      const flagged = [...n.addrs.keys()].some((a) => flaggedIps.has(a));

      let severity = null;
      const why = [];
      if (n.failedAuth > 0) {
        severity = 'high';
        why.push(n.failedAuth + ' failed sign-in' + (n.failedAuth === 1 ? '' : 's') + ' came from it');
      }
      if (flagged) {
        severity = 'high';
        why.push('a mailbox rule or forwarding change was made from it');
      }
      if (!severity && n.auth > 0) {
        severity = 'medium';
        why.push('the account signed in from it');
      }

      if (!severity) {
        quiet.push({ net: n, share, label });
        continue;
      }

      findings.push({
        id: 'NET-' + (++netSeq),
        rule: 'unfamiliar-network',
        ruleLabel: 'Unfamiliar network',
        severity,
        title: user + ' active from ' + key + (label ? ' (' + label + ')' : '') +
          ' — ' + pct(share) + ' of its activity',
        summary: 'This network accounts for ' + n.events + ' of ' + total + ' locatable events (' +
          pct(share) + ') for ' + user + ', and ' + why.join(', ') + '. ' +
          (geo ? '' : 'No IP coordinates are loaded, so this has not been tested as impossible travel.'),
        user,
        clientIp: [...n.addrs.keys()][0],
        firstSeen: fmtWhen(n.firstMs),
        lastSeen: fmtWhen(n.lastMs),
        evidence: [
          { label: 'Network', value: key + (label ? ' — ' + label : '') },
          { label: 'Addresses', value: addrSummary(n) },
          { label: 'Share of activity', value: n.events + ' / ' + total + ' (' + pct(share) + ')' },
          { label: 'Sign-ins', value: n.auth + ' (' + n.failedAuth + ' failed)' },
          { label: 'Operations', value: [...n.operations].join(', ') },
          { label: 'Clients', value: [...n.apps].join(', ') || '(none recorded)' },
          { label: 'Window', value: fmtWhen(n.firstMs) + ' → ' + fmtWhen(n.lastMs) },
        ],
        rowIndices: n.rowIndices.slice(),
      });
    }

    if (quiet.length) {
      const rowIndices = [];
      for (const q of quiet) rowIndices.push(...q.net.rowIndices);
      findings.push({
        id: 'NET-' + (++netSeq),
        rule: 'unfamiliar-network',
        ruleLabel: 'Unfamiliar network',
        severity: 'low',
        title: user + ' also used ' + quiet.length + ' other low-volume network' +
          (quiet.length === 1 ? '' : 's'),
        summary: 'Background activity — no sign-in and no mailbox change — from ' + quiet.length +
          ' network' + (quiet.length === 1 ? '' : 's') + ' each carrying under ' +
          pct(opts.rareNetworkShare) + ' of this account\'s events. Typically a phone on mobile data; listed for completeness.',
        user,
        clientIp: '',
        firstSeen: fmtWhen(Math.min(...quiet.map((q) => q.net.firstMs))),
        lastSeen: fmtWhen(Math.max(...quiet.map((q) => q.net.lastMs))),
        evidence: quiet.map((q) => ({
          label: q.net.key + (q.label ? ' — ' + q.label : ''),
          value: q.net.events + ' events (' + pct(q.share) + '), ' + addrSummary(q.net) +
            ', clients: ' + ([...q.net.apps].join(', ') || 'none'),
        })),
        rowIndices,
      });
    }

    // --- concurrent sessions ----------------------------------------------
    // Bouncing between two networks is only interesting when one of them is not
    // routine for the account; otherwise it is a laptop and a phone.
    for (const [pairKey, p] of pairs) {
      if (p.count < opts.minAlternations) continue;
      if (p.minGap > opts.concurrencyWindowMs) continue;
      const involvesUnfamiliar = p.nets.some((n) => unfamiliar.has(n));
      let differentPlace = false;
      if (geo) {
        const locs = [...p.addrs].map((a) => geo.lookup(a)).filter(Boolean);
        differentPlace = locs.length > 1 && new Set(locs.map((l) => l.label)).size > 1;
      }
      if (!involvesUnfamiliar && !differentPlace) continue;

      const addrs = [...p.addrs].map((a) => {
        const l = locationLabel(geo, a);
        return l ? a + ' (' + l + ')' : a;
      });
      findings.push({
        id: 'CONC-' + (++concSeq),
        rule: 'concurrent-sessions',
        ruleLabel: 'Concurrent sessions',
        severity: 'high',
        title: user + ' alternates between ' + pairKey + ' (' + p.count + ' switches)',
        summary: 'Activity moves back and forth between these networks ' + p.count +
          ' times, the quickest switch taking ' + fmtDuration(p.minGap) +
          '. Repeated alternation fits two sessions running at once better than the account holder moving' +
          (involvesUnfamiliar ? ', and one of these networks is not routine for this account.' : '.'),
        user,
        clientIp: '',
        firstSeen: fmtWhen(p.firstMs),
        lastSeen: fmtWhen(p.lastMs),
        evidence: [
          { label: 'Networks', value: pairKey },
          { label: 'Addresses', value: addrs.join(', ') },
          { label: 'Switches', value: String(p.count) },
          { label: 'Shortest gap', value: fmtDuration(p.minGap) },
          { label: 'Window', value: fmtWhen(p.firstMs) + ' → ' + fmtWhen(p.lastMs) },
        ],
        rowIndices: [...new Set(p.rowIndices)],
      });
    }
  }
}

// ---------------------------------------------------------------- entry point

/**
 * Run every detection over the normalized rows.
 *
 * @param {string[][]} rows
 * @param {(index: number) => object|null} getAuditData parsed AuditData on demand
 * @param {{geo?: object, options?: object}} [config]
 */
function runDetections(rows, getAuditData, config) {
  const cfg = config || {};
  const opts = Object.assign({}, DEFAULTS, cfg.options || {});
  const geo = cfg.geo && cfg.geo.count ? cfg.geo : null;
  const findings = [];

  // Domains belonging to the tenant, so "external" means something.
  const internalDomains = new Set();
  for (const row of rows) {
    const d = domainOf(String(row[K.userId] || '').toLowerCase());
    if (d) internalDomains.add(d);
    const org = String(row[K.organization] || '').toLowerCase();
    if (org) internalDomains.add(org);
  }

  // Mailbox rules first: the addresses they came from raise the severity of the
  // network findings below.
  detectMailboxRules(rows, getAuditData, internalDomains, findings);
  const flaggedIps = new Set(findings.map((f) => f.clientIp).filter(Boolean));

  // Events per user, ordered in time.
  const byUser = {};
  for (let i = 0; i < rows.length; i++) {
    const user = rows[i][K.userId] || '(unknown)';
    (byUser[user] || (byUser[user] = [])).push(i);
  }
  for (const user of Object.keys(byUser)) {
    byUser[user].sort((a, b) => {
      const ta = rows[a][K.timestamp];
      const tb = rows[b][K.timestamp];
      return ta < tb ? -1 : ta > tb ? 1 : a - b;
    });
  }

  detectTravel(rows, byUser, geo, opts, findings, flaggedIps);

  findings.sort((a, b) => (SEVERITY_ORDER[a.severity] - SEVERITY_ORDER[b.severity]) ||
    (a.firstSeen < b.firstSeen ? -1 : a.firstSeen > b.firstSeen ? 1 : 0));

  // Addresses set aside before travel analysis, listed so the exclusion is
  // visible rather than silent.
  const excluded = new Map();
  for (const row of rows) {
    const addr = row[K.clientIp];
    if (!addr) continue;
    const serviceIp = ip.isServiceIp(addr);
    const serviceApp = ip.isServiceApp(row[K.app]);
    if (!serviceIp && !serviceApp) continue;
    if (!excluded.has(addr)) {
      excluded.set(addr, {
        addr,
        reason: serviceIp ? 'Microsoft service range' : 'server-side client (' + row[K.app] + ')',
        events: 0,
      });
    }
    excluded.get(addr).events++;
  }

  const counts = { high: 0, medium: 0, low: 0 };
  for (const f of findings) counts[f.severity]++;

  return {
    findings,
    counts,
    total: findings.length,
    geo: { loaded: !!geo, source: geo ? geo.source : '', entries: geo ? geo.count : 0 },
    excludedIps: [...excluded.values()].sort((a, b) => b.events - a.events),
    options: opts,
  };
}

module.exports = {
  runDetections,
  scoreRule,
  collectParams,
  paramValue,
  extractAddresses,
  domainOf,
  buildRuns,
  profileNetworks,
  isLocatable,
  DEFAULTS,
  AUTH_OPERATIONS,
  HIDING_FOLDERS,
  FRAUD_KEYWORDS,
  RULE_OPERATIONS,
};
