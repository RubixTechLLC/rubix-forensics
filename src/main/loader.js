'use strict';

const fs = require('fs');
const path = require('path');
const { CsvParser } = require('../shared/csv');
const { normalizeRow, COLUMNS, COLUMN_KEYS } = require('../shared/schema');

// Columns a Purview export must have for us to treat it as an audit log.
const REQUIRED = ['CreationDate', 'Operation', 'AuditData'];

/**
 * Read and normalize an audit-log CSV.
 *
 * Streams the file so a multi-hundred-megabyte export does not need to exist
 * twice in memory, and reports progress as a fraction of bytes read.
 *
 * Resolves to `{ meta, rows, rawAuditData }` where `rows` is an array of string
 * arrays ordered to match COLUMNS, and `rawAuditData` holds the original JSON
 * text per row for the detail pane.
 *
 * @param {string} filePath
 * @param {(progress: {bytes: number, total: number, rows: number}) => void} [onProgress]
 */
function loadFile(filePath, onProgress) {
  return new Promise((resolve, reject) => {
    let stat;
    try {
      stat = fs.statSync(filePath);
    } catch (e) {
      reject(new Error('Could not open ' + filePath + ': ' + e.message));
      return;
    }

    const rows = [];
    const rawAuditData = [];
    const problems = [];
    let header = null;
    let headerIndex = {};
    let bytesRead = 0;
    let lineNo = 0;
    let lastReport = 0;

    const parser = new CsvParser((fields) => {
      lineNo++;
      if (!header) {
        header = fields.map((h) => h.trim());
        headerIndex = {};
        header.forEach((h, i) => {
          headerIndex[h] = i;
        });
        const missing = REQUIRED.filter((c) => !(c in headerIndex));
        if (missing.length) {
          stream.destroy();
          reject(new Error(
            'This does not look like a Purview audit log export. Missing column(s): ' +
            missing.join(', ') + '.\nFound: ' + header.join(', ')
          ));
        }
        return;
      }

      // Tolerate short/long rows rather than dropping the record.
      const row = {};
      for (const key of Object.keys(headerIndex)) {
        const v = fields[headerIndex[key]];
        row[key] = v === undefined ? '' : v;
      }

      const norm = normalizeRow(row);
      if (norm.error && problems.length < 50) {
        problems.push({ line: lineNo, message: norm.error });
      }
      rows.push(norm.values);
      rawAuditData.push(row.AuditData || '');
    });

    const stream = fs.createReadStream(filePath, { encoding: 'utf8', highWaterMark: 1 << 20 });

    stream.on('data', (chunk) => {
      bytesRead += Buffer.byteLength(chunk, 'utf8');
      try {
        parser.push(chunk);
      } catch (e) {
        stream.destroy();
        reject(e);
        return;
      }
      if (onProgress && bytesRead - lastReport > (1 << 22)) {
        lastReport = bytesRead;
        onProgress({ bytes: bytesRead, total: stat.size, rows: rows.length });
      }
    });

    stream.on('error', (e) => reject(new Error('Could not read ' + filePath + ': ' + e.message)));

    stream.on('close', () => {
      if (!header) return; // rejected above
      try {
        parser.end();
      } catch (e) {
        reject(e);
        return;
      }
      resolve({
        meta: {
          path: filePath,
          name: path.basename(filePath),
          size: stat.size,
          modified: stat.mtime.toISOString(),
          rowCount: rows.length,
          sourceColumns: header,
          problems,
        },
        rows,
        rawAuditData,
      });
    });
  });
}

/** Distinct values with counts for every facet column, for the sidebar. */
function buildFacets(rows) {
  const facets = {};
  COLUMNS.forEach((col, i) => {
    if (!col.facet) return;
    const counts = new Map();
    for (const row of rows) {
      const v = row[i];
      counts.set(v, (counts.get(v) || 0) + 1);
    }
    const values = [];
    counts.forEach((count, value) => values.push({ value, count }));
    values.sort((a, b) => b.count - a.count || String(a.value).localeCompare(String(b.value)));
    facets[col.key] = values;
  });
  return facets;
}

module.exports = { loadFile, buildFacets, COLUMN_KEYS };
