'use strict';

// Streaming RFC 4180 CSV parser.
//
// Purview exports put a whole JSON document in the AuditData column, so fields
// routinely contain commas, doubled quotes and CRLF sequences. Quoted runs are
// scanned with indexOf (they dominate the byte count); unquoted runs go
// character by character.

const QUOTE = 34; // "
const COMMA = 44; // ,
const CR = 13;
const LF = 10;

const S_START = 0;  // at the beginning of a field
const S_PLAIN = 1;  // inside an unquoted field
const S_QUOTED = 2; // inside a quoted field
const S_QUOTE = 3;  // just consumed a quote while inside a quoted field

class CsvParser {
  /** @param {(row: string[]) => void} onRow called once per record */
  constructor(onRow) {
    this.onRow = onRow;
    this.state = S_START;
    this.field = '';
    this.row = [];
    this.dirty = false; // the current row has at least one field started
    this.first = true;
  }

  push(chunk) {
    if (this.first) {
      this.first = false;
      if (chunk.charCodeAt(0) === 0xfeff) chunk = chunk.slice(1); // strip BOM
    }
    const n = chunk.length;
    let i = 0;

    while (i < n) {
      if (this.state === S_QUOTED) {
        const q = chunk.indexOf('"', i);
        if (q === -1) {
          this.field += chunk.slice(i);
          i = n;
        } else {
          this.field += chunk.slice(i, q);
          i = q + 1;
          this.state = S_QUOTE;
        }
        continue;
      }

      const c = chunk.charCodeAt(i);

      if (this.state === S_QUOTE) {
        i++;
        if (c === QUOTE) {
          this.field += '"';
          this.state = S_QUOTED;
        } else if (c === COMMA) {
          this._endField();
        } else if (c === LF) {
          this._endRow();
        } else if (c === CR) {
          // swallow: CRLF between records
        } else {
          // stray text after a closing quote; keep it rather than lose data
          this.field += chunk[i - 1];
          this.state = S_PLAIN;
        }
        continue;
      }

      // S_START or S_PLAIN
      if (c === QUOTE && this.state === S_START) {
        this.state = S_QUOTED;
        this.dirty = true;
        i++;
        continue;
      }
      if (c === COMMA) {
        this._endField();
        i++;
        continue;
      }
      if (c === LF) {
        this._endRow();
        i++;
        continue;
      }
      if (c === CR) {
        i++;
        continue;
      }

      // Run of ordinary characters: copy in one slice.
      let j = i;
      while (j < n) {
        const d = chunk.charCodeAt(j);
        if (d === COMMA || d === LF || d === CR) break;
        j++;
      }
      this.field += chunk.slice(i, j);
      this.state = S_PLAIN;
      this.dirty = true;
      i = j;
    }
  }

  end() {
    if (this.dirty || this.row.length > 0 || this.state !== S_START) this._endRow();
  }

  _endField() {
    this.row.push(this.field);
    this.field = '';
    this.state = S_START;
    this.dirty = true;
  }

  _endRow() {
    this.row.push(this.field);
    this.field = '';
    this.state = S_START;
    const row = this.row;
    this.row = [];
    this.dirty = false;
    // Ignore blank trailing lines.
    if (row.length === 1 && row[0] === '') return;
    this.onRow(row);
  }
}

/** Parse a complete CSV string into an array of rows. */
function parseCsv(text) {
  const rows = [];
  const p = new CsvParser((r) => rows.push(r));
  p.push(text);
  p.end();
  return rows;
}

/** Quote a single value for CSV output. */
function csvEscape(value) {
  const s = value === null || value === undefined ? '' : String(value);
  if (s === '') return '';
  if (/[",\r\n]/.test(s) || s !== s.trim()) return '"' + s.replace(/"/g, '""') + '"';
  return s;
}

/** Build a CSV document from a header array and row arrays. */
function toCsv(header, rows, eol = '\r\n') {
  const out = [header.map(csvEscape).join(',')];
  for (const row of rows) out.push(row.map(csvEscape).join(','));
  return out.join(eol) + eol;
}

module.exports = { CsvParser, parseCsv, csvEscape, toCsv };
