'use strict';

// A small ZIP writer. Mailbox exports can pass 4 GB, so entries that do not
// fit the classic 32-bit fields are written as ZIP64. Names are UTF-8.

const fs = require('fs');
const zlib = require('zlib');

const MAX32 = 0xffffffff;
const CRC_TABLE = (() => {
  const table = new Uint32Array(256);
  for (let n = 0; n < 256; n++) {
    let c = n;
    for (let k = 0; k < 8; k++) c = (c & 1) ? (0xedb88320 ^ (c >>> 1)) : (c >>> 1);
    table[n] = c >>> 0;
  }
  return table;
})();

function crc32(buf) {
  let c = 0xffffffff;
  for (let i = 0; i < buf.length; i++) c = CRC_TABLE[(c ^ buf[i]) & 0xff] ^ (c >>> 8);
  return (c ^ 0xffffffff) >>> 0;
}

function writeUInt64LE(buf, value, offset) {
  const big = BigInt(value);
  buf.writeUInt32LE(Number(big & 0xffffffffn), offset);
  buf.writeUInt32LE(Number((big >> 32n) & 0xffffffffn), offset + 4);
}

function readUInt64LE(buf, offset) {
  const lo = buf.readUInt32LE(offset);
  const hi = buf.readUInt32LE(offset + 4);
  return Number((BigInt(hi) << 32n) + BigInt(lo));
}

function dosDateTime(date) {
  const d = date || new Date();
  let year = d.getFullYear();
  if (year < 1980) year = 1980;
  const time = (d.getHours() << 11) | (d.getMinutes() << 5) | Math.floor(d.getSeconds() / 2);
  const day = ((year - 1980) << 9) | ((d.getMonth() + 1) << 5) | d.getDate();
  return { time, day };
}

function checkName(name) {
  const text = String(name || '');
  if (!text || text.charAt(0) === '/' || text.indexOf('\\') !== -1) {
    throw new Error('ZIP entry name is not a relative path.');
  }
  const parts = text.split('/');
  for (let i = 0; i < parts.length; i++) {
    if (!parts[i] || parts[i] === '.' || parts[i] === '..') {
      throw new Error('ZIP entry name is not a relative path.');
    }
  }
  return text;
}

function zip64Extra(uncomp, comp, offset) {
  const includeOffset = offset != null;
  const dataLen = includeOffset ? 24 : 16;
  const extra = Buffer.alloc(4 + dataLen);
  extra.writeUInt16LE(0x0001, 0);
  extra.writeUInt16LE(dataLen, 2);
  writeUInt64LE(extra, uncomp, 4);
  writeUInt64LE(extra, comp, 12);
  if (includeOffset) writeUInt64LE(extra, offset, 20);
  return extra;
}

function parseZip64Extra(extra, needUncomp, needComp, needOffset) {
  let pos = 0;
  const found = {};
  while (pos + 4 <= extra.length) {
    const id = extra.readUInt16LE(pos);
    const size = extra.readUInt16LE(pos + 2);
    const start = pos + 4;
    if (start + size > extra.length) break;
    if (id === 0x0001) {
      let p = start;
      if (needUncomp && p + 8 <= start + size) { found.uncomp = readUInt64LE(extra, p); p += 8; }
      if (needComp && p + 8 <= start + size) { found.comp = readUInt64LE(extra, p); p += 8; }
      if (needOffset && p + 8 <= start + size) { found.offset = readUInt64LE(extra, p); }
    }
    pos = start + size;
  }
  return found;
}

class ZipWriter {
  constructor(filePath, options) {
    this.filePath = filePath;
    this.forceZip64 = Boolean(options && options.forceZip64);
    this.out = fs.createWriteStream(filePath);
    this.entries = [];
    this.offset = 0;
    this.closed = false;
  }

  write(buf) {
    const chunk = Buffer.isBuffer(buf) ? buf : Buffer.from(buf);
    this.offset += chunk.length;
    return new Promise((resolve, reject) => {
      this.out.write(chunk, (err) => (err ? reject(err) : resolve()));
    });
  }

  async add(name, data) {
    if (this.closed) throw new Error('The ZIP file is already closed.');
    const entryName = checkName(name);
    const buf = Buffer.isBuffer(data) ? data : Buffer.from(data);
    const nameBuf = Buffer.from(entryName, 'utf8');
    const crc = crc32(buf);
    const compressed = zlib.deflateRawSync(buf);
    const store = compressed.length >= buf.length;
    const payload = store ? buf : compressed;
    const method = store ? 0 : 8;
    const zip64 = this.forceZip64 || buf.length > MAX32 || payload.length > MAX32 || this.offset > MAX32;
    const extra = zip64 ? zip64Extra(buf.length, payload.length, null) : Buffer.alloc(0);
    const version = zip64 ? 45 : 20;
    const local = Buffer.alloc(30);
    const stamp = dosDateTime(new Date());
    local.writeUInt32LE(0x04034b50, 0);
    local.writeUInt16LE(version, 4);
    local.writeUInt16LE(0x0800, 6);
    local.writeUInt16LE(method, 8);
    local.writeUInt16LE(stamp.time, 10);
    local.writeUInt16LE(stamp.day, 12);
    local.writeUInt32LE(crc, 14);
    local.writeUInt32LE(zip64 ? MAX32 : payload.length, 18);
    local.writeUInt32LE(zip64 ? MAX32 : buf.length, 22);
    local.writeUInt16LE(nameBuf.length, 26);
    local.writeUInt16LE(extra.length, 28);
    const localOffset = this.offset;
    await this.write(local);
    await this.write(nameBuf);
    if (extra.length) await this.write(extra);
    await this.write(payload);
    this.entries.push({
      nameBuf, crc, method, version, stamp,
      compSize: payload.length,
      size: buf.length,
      offset: localOffset,
      zip64,
    });
  }

  async close() {
    if (this.closed) return;
    this.closed = true;
    const cdOffset = this.offset;
    for (let i = 0; i < this.entries.length; i++) {
      const entry = this.entries[i];
      const extra = entry.zip64 ? zip64Extra(entry.size, entry.compSize, entry.offset) : Buffer.alloc(0);
      const central = Buffer.alloc(46);
      central.writeUInt32LE(0x02014b50, 0);
      central.writeUInt16LE(entry.zip64 ? 45 : 20, 4);
      central.writeUInt16LE(entry.version, 6);
      central.writeUInt16LE(0x0800, 8);
      central.writeUInt16LE(entry.method, 10);
      central.writeUInt16LE(entry.stamp.time, 12);
      central.writeUInt16LE(entry.stamp.day, 14);
      central.writeUInt32LE(entry.crc, 16);
      central.writeUInt32LE(entry.zip64 ? MAX32 : entry.compSize, 20);
      central.writeUInt32LE(entry.zip64 ? MAX32 : entry.size, 24);
      central.writeUInt16LE(entry.nameBuf.length, 28);
      central.writeUInt16LE(extra.length, 30);
      central.writeUInt16LE(0, 32);
      central.writeUInt16LE(0, 34);
      central.writeUInt16LE(0, 36);
      central.writeUInt32LE(0, 38);
      central.writeUInt32LE(entry.zip64 ? MAX32 : entry.offset, 42);
      await this.write(central);
      await this.write(entry.nameBuf);
      if (extra.length) await this.write(extra);
    }
    const cdSize = this.offset - cdOffset;
    const count = this.entries.length;
    const eocdZip64 = this.forceZip64 || count > 0xffff || cdSize > MAX32 || cdOffset > MAX32;
    if (eocdZip64) {
      const z64Offset = this.offset;
      const z64 = Buffer.alloc(56);
      z64.writeUInt32LE(0x06064b50, 0);
      writeUInt64LE(z64, 44, 4);
      z64.writeUInt16LE(45, 12);
      z64.writeUInt16LE(45, 14);
      z64.writeUInt32LE(0, 16);
      z64.writeUInt32LE(0, 20);
      writeUInt64LE(z64, count, 24);
      writeUInt64LE(z64, count, 32);
      writeUInt64LE(z64, cdSize, 40);
      writeUInt64LE(z64, cdOffset, 48);
      await this.write(z64);
      const locator = Buffer.alloc(20);
      locator.writeUInt32LE(0x07064b50, 0);
      locator.writeUInt32LE(0, 4);
      writeUInt64LE(locator, z64Offset, 8);
      locator.writeUInt32LE(1, 16);
      await this.write(locator);
    }
    const eocd = Buffer.alloc(22);
    eocd.writeUInt32LE(0x06054b50, 0);
    eocd.writeUInt16LE(0, 4);
    eocd.writeUInt16LE(0, 6);
    eocd.writeUInt16LE(eocdZip64 || count > 0xffff ? 0xffff : count, 8);
    eocd.writeUInt16LE(eocdZip64 || count > 0xffff ? 0xffff : count, 10);
    eocd.writeUInt32LE(eocdZip64 || cdSize > MAX32 ? MAX32 : cdSize, 12);
    eocd.writeUInt32LE(eocdZip64 || cdOffset > MAX32 ? MAX32 : cdOffset, 16);
    eocd.writeUInt16LE(0, 20);
    await this.write(eocd);
    await new Promise((resolve, reject) => this.out.end((err) => (err ? reject(err) : resolve())));
  }
}

function findEocd(buf) {
  const min = Math.max(0, buf.length - (22 + 65535));
  for (let i = buf.length - 22; i >= min; i--) {
    if (buf.readUInt32LE(i) !== 0x06054b50) continue;
    const comment = buf.readUInt16LE(i + 20);
    if (i + 22 + comment === buf.length) return i;
  }
  throw new Error('ZIP end of central directory was not found.');
}

function readZip(buffer) {
  const buf = Buffer.isBuffer(buffer) ? buffer : Buffer.from(buffer);
  const eocdAt = findEocd(buf);
  let count = buf.readUInt16LE(eocdAt + 10);
  let cdOffset = buf.readUInt32LE(eocdAt + 16);
  if (count === 0xffff || cdOffset === MAX32) {
    const locator = eocdAt - 20;
    if (locator < 0 || buf.readUInt32LE(locator) !== 0x07064b50) {
      throw new Error('ZIP64 locator was not found.');
    }
    const z64 = readUInt64LE(buf, locator + 8);
    if (buf.readUInt32LE(z64) !== 0x06064b50) throw new Error('ZIP64 end of central directory was not found.');
    count = readUInt64LE(buf, z64 + 32);
    cdOffset = readUInt64LE(buf, z64 + 48);
  }
  const entries = [];
  let pos = cdOffset;
  for (let n = 0; n < count; n++) {
    if (buf.readUInt32LE(pos) !== 0x02014b50) throw new Error('ZIP central directory is truncated.');
    const method = buf.readUInt16LE(pos + 10);
    const crc = buf.readUInt32LE(pos + 16);
    let compSize = buf.readUInt32LE(pos + 20);
    let size = buf.readUInt32LE(pos + 24);
    const nameLen = buf.readUInt16LE(pos + 28);
    const extraLen = buf.readUInt16LE(pos + 30);
    const commentLen = buf.readUInt16LE(pos + 32);
    let localOffset = buf.readUInt32LE(pos + 42);
    const name = buf.slice(pos + 46, pos + 46 + nameLen).toString('utf8');
    const extra = buf.slice(pos + 46 + nameLen, pos + 46 + nameLen + extraLen);
    const zip64 = parseZip64Extra(extra, size === MAX32, compSize === MAX32, localOffset === MAX32);
    if (zip64.uncomp != null) size = zip64.uncomp;
    if (zip64.comp != null) compSize = zip64.comp;
    if (zip64.offset != null) localOffset = zip64.offset;
    if (buf.readUInt32LE(localOffset) !== 0x04034b50) throw new Error('ZIP local header is missing for ' + name);
    const localName = buf.readUInt16LE(localOffset + 26);
    const localExtra = buf.readUInt16LE(localOffset + 28);
    const dataStart = localOffset + 30 + localName + localExtra;
    const payload = buf.slice(dataStart, dataStart + compSize);
    const data = method === 0 ? payload : zlib.inflateRawSync(payload);
    if (crc32(data) !== crc) throw new Error('ZIP checksum failed for ' + name);
    entries.push({ name, data });
    pos += 46 + nameLen + extraLen + commentLen;
  }
  return entries;
}

module.exports = {
  crc32,
  ZipWriter,
  readZip,
};
