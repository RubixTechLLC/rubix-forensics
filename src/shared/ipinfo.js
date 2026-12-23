'use strict';

// IP parsing, classification and distance helpers used by the detections.
//
// The point of classification is that a client IP only tells you where the user
// was if it is actually the user's address. A large share of audit records carry
// a Microsoft datacenter address instead, because the action was performed by a
// service on the user's behalf (REST connectors, Office Online rendering). Those
// have to be set aside before any travel reasoning, or every mailbox looks like
// it teleports to Azure constantly.

// Microsoft-owned ranges seen carrying service-side audit traffic. Conservative
// on purpose: a range listed here suppresses findings, so a wrong entry hides
// evidence. Anything not listed stays treated as a user address.
const SERVICE_PREFIXES = [
  ['2603:1000::', 24],   // Azure / Exchange Online backbone (2603:10xx:)
  ['2a01:111::', 32],    // Microsoft / Exchange Online Protection
  ['2620:1ec::', 36],    // Microsoft
  ['20.190.128.0', 18],  // Entra ID (Azure AD) authentication
  ['40.126.0.0', 18],    // Entra ID (Azure AD) authentication
  ['40.92.0.0', 15],     // Exchange Online
  ['40.107.0.0', 16],    // Exchange Online
  ['52.96.0.0', 12],     // Exchange Online
];

// Client names that are Microsoft server-side components acting for the user
// rather than software running on the user's machine.
// MSOCSExcel / WebWord are the Office Online rendering services: the address
// on those records is Microsoft's, not the user's.
const SERVICE_APPS = ['REST', 'RESTSystem', 'MediaTA', 'MSOCSExcel', 'WebWord'];

// ---------------------------------------------------------------- parsing

/** Parse an IPv4 or IPv6 address into bytes. Returns null if unparseable. */
function ipToBytes(ip) {
  if (!ip) return null;
  const s = String(ip).trim();
  if (!s) return null;
  if (s.indexOf(':') === -1) return v4ToBytes(s);
  return v6ToBytes(s);
}

function v4ToBytes(s) {
  const parts = s.split('.');
  if (parts.length !== 4) return null;
  const out = new Uint8Array(4);
  for (let i = 0; i < 4; i++) {
    if (!/^\d{1,3}$/.test(parts[i])) return null;
    const n = Number(parts[i]);
    if (n > 255) return null;
    out[i] = n;
  }
  return out;
}

function v6ToBytes(s) {
  let str = s;

  // An IPv4-mapped tail (::ffff:1.2.3.4) is converted to two hextets first.
  const lastColon = str.lastIndexOf(':');
  const tail = str.slice(lastColon + 1);
  if (tail.indexOf('.') !== -1) {
    const v4 = v4ToBytes(tail);
    if (!v4) return null;
    const hex = (n) => n.toString(16).padStart(2, '0');
    str = str.slice(0, lastColon + 1) + hex(v4[0]) + hex(v4[1]) + ':' + hex(v4[2]) + hex(v4[3]);
  }

  const halves = str.split('::');
  if (halves.length > 2) return null;

  const parseGroups = (part) => {
    if (part === '') return [];
    const groups = part.split(':');
    const nums = [];
    for (const g of groups) {
      if (!/^[0-9a-fA-F]{1,4}$/.test(g)) return null;
      nums.push(parseInt(g, 16));
    }
    return nums;
  };

  const head = parseGroups(halves[0]);
  if (head === null) return null;
  let groups;
  if (halves.length === 2) {
    const tailGroups = parseGroups(halves[1]);
    if (tailGroups === null) return null;
    const fill = 8 - head.length - tailGroups.length;
    if (fill < 0) return null;
    groups = head.concat(new Array(fill).fill(0), tailGroups);
  } else {
    groups = head;
  }
  if (groups.length !== 8) return null;

  const out = new Uint8Array(16);
  for (let i = 0; i < 8; i++) {
    out[i * 2] = (groups[i] >> 8) & 0xff;
    out[i * 2 + 1] = groups[i] & 0xff;
  }
  return out;
}

/** True when `bytes` falls inside the CIDR given as an address and prefix length. */
function inCidr(bytes, cidrIp, prefixLen) {
  const net = ipToBytes(cidrIp);
  if (!bytes || !net || bytes.length !== net.length) return false;
  const fullBytes = prefixLen >> 3;
  for (let i = 0; i < fullBytes; i++) if (bytes[i] !== net[i]) return false;
  const rem = prefixLen & 7;
  if (rem === 0) return true;
  const mask = 0xff << (8 - rem) & 0xff;
  return (bytes[fullBytes] & mask) === (net[fullBytes] & mask);
}

// ---------------------------------------------------------------- classification

/** True when the address belongs to a known Microsoft service range. */
function isServiceIp(ip) {
  const bytes = ipToBytes(ip);
  if (!bytes) return false;
  for (const [net, len] of SERVICE_PREFIXES) {
    if (inCidr(bytes, net, len)) return true;
  }
  return false;
}

function isServiceApp(app) {
  return SERVICE_APPS.indexOf(app) !== -1;
}

/**
 * A coarse network identity for an address, used to tell "the user moved to a
 * different network" from "the user's address shifted within the same one".
 * IPv4 collapses to the /16 and IPv6 to the /32, which is roughly one ISP
 * allocation in each case.
 */
function networkKey(ip) {
  const bytes = ipToBytes(ip);
  if (!bytes) return '';
  if (bytes.length === 4) return bytes[0] + '.' + bytes[1] + '.0.0/16';
  const hex = (n) => n.toString(16);
  return hex((bytes[0] << 8) | bytes[1]) + ':' + hex((bytes[2] << 8) | bytes[3]) + '::/32';
}

function sameNetwork(a, b) {
  const ka = networkKey(a);
  return ka !== '' && ka === networkKey(b);
}

// ---------------------------------------------------------------- distance

const EARTH_RADIUS_KM = 6371;

/** Great-circle distance in kilometres. */
function haversineKm(lat1, lon1, lat2, lon2) {
  const toRad = (d) => (d * Math.PI) / 180;
  const dLat = toRad(lat2 - lat1);
  const dLon = toRad(lon2 - lon1);
  const a = Math.sin(dLat / 2) ** 2 +
    Math.cos(toRad(lat1)) * Math.cos(toRad(lat2)) * Math.sin(dLon / 2) ** 2;
  return 2 * EARTH_RADIUS_KM * Math.asin(Math.min(1, Math.sqrt(a)));
}

// ---------------------------------------------------------------- geo table

/**
 * A lookup from IP address to location, built from a file the user supplies —
 * there is no network access here, so coordinates have to come from somewhere.
 *
 * Accepts JSON (an array of entries, or an object keyed by IP) or CSV with a
 * header row. Recognised fields, case-insensitively: ip / address / network /
 * cidr, latitude / lat, longitude / lon / lng, city, region / state,
 * country / country_name. An entry may name a single address or a CIDR.
 */
class GeoTable {
  constructor() {
    this.exact = new Map();
    this.ranges = []; // [{ip, prefixLen, loc}]
    this.source = '';
    this.count = 0;
  }

  add(key, loc) {
    if (!key) return;
    const slash = key.indexOf('/');
    if (slash !== -1) {
      const addr = key.slice(0, slash);
      const len = Number(key.slice(slash + 1));
      if (ipToBytes(addr) && Number.isFinite(len)) {
        this.ranges.push({ ip: addr, prefixLen: len, loc });
        this.count++;
      }
      return;
    }
    if (!ipToBytes(key)) return;
    this.exact.set(key, loc);
    this.count++;
  }

  lookup(ip) {
    if (!ip) return null;
    const hit = this.exact.get(ip);
    if (hit) return hit;
    const bytes = ipToBytes(ip);
    if (!bytes) return null;
    // Most specific prefix wins.
    let best = null;
    for (const r of this.ranges) {
      if (inCidr(bytes, r.ip, r.prefixLen) && (!best || r.prefixLen > best.prefixLen)) best = r;
    }
    return best ? best.loc : null;
  }
}

function pick(obj, names) {
  for (const n of names) {
    for (const key of Object.keys(obj)) {
      if (key.toLowerCase().replace(/[\s_-]/g, '') === n) {
        const v = obj[key];
        if (v !== '' && v !== null && v !== undefined) return v;
      }
    }
  }
  return undefined;
}

/** Turn one record from the geo file into {key, loc}, or null if unusable. */
function geoEntry(obj) {
  const key = pick(obj, ['ip', 'ipaddress', 'address', 'network', 'cidr', 'prefix']);
  const lat = Number(pick(obj, ['latitude', 'lat']));
  const lon = Number(pick(obj, ['longitude', 'lon', 'lng', 'long']));
  if (!Number.isFinite(lat) || !Number.isFinite(lon)) return null;
  if (lat < -90 || lat > 90 || lon < -180 || lon > 180) return null;
  const city = pick(obj, ['city', 'cityname']);
  const region = pick(obj, ['region', 'state', 'regionname', 'subdivision']);
  const country = pick(obj, ['country', 'countryname', 'countrycode', 'countryisocode']);
  const label = [city, region, country].filter(Boolean).join(', ');
  return {
    key: key === undefined ? '' : String(key).trim(),
    loc: { lat, lon, city: city || '', region: region || '', country: country || '', label: label || 'unknown' },
  };
}

/**
 * Build a GeoTable from file text. `parseCsvText` is injected so this module
 * stays free of the CSV parser's own dependencies.
 */
function parseGeoFile(text, parseCsvText) {
  const table = new GeoTable();
  const trimmed = text.replace(/^﻿/, '').trim();
  if (!trimmed) return table;

  if (trimmed[0] === '{' || trimmed[0] === '[') {
    const data = JSON.parse(trimmed);
    if (Array.isArray(data)) {
      for (const item of data) {
        if (!item || typeof item !== 'object') continue;
        const e = geoEntry(item);
        if (e && e.key) table.add(e.key, e.loc);
      }
    } else if (data && typeof data === 'object') {
      // { "1.2.3.4": {lat, lon, city}, ... }
      for (const key of Object.keys(data)) {
        const value = data[key];
        if (!value || typeof value !== 'object') continue;
        const e = geoEntry(value);
        if (e) table.add(e.key || key, e.loc);
      }
    }
    return table;
  }

  const rows = parseCsvText(trimmed);
  if (!rows.length) return table;
  const header = rows[0];
  for (let i = 1; i < rows.length; i++) {
    const obj = {};
    header.forEach((h, j) => { obj[h] = rows[i][j]; });
    const e = geoEntry(obj);
    if (e && e.key) table.add(e.key, e.loc);
  }
  return table;
}

module.exports = {
  SERVICE_PREFIXES,
  SERVICE_APPS,
  ipToBytes,
  inCidr,
  isServiceIp,
  isServiceApp,
  networkKey,
  sameNetwork,
  haversineKm,
  GeoTable,
  parseGeoFile,
};
