'use strict';

/*
 * Writes telemetry/generated-config.json. The ingest key is write-only and
 * comes from APPTELEMETRY_INGEST_KEY_PURVIEWLOGVIEWER at build time. The file
 * is gitignored. With no key the app runs and telemetry stays off.
 *
 * APPTELEMETRY_ENDPOINT overrides the service address (https only).
 *
 * A release build must carry a key. A missing key is an error with --release,
 * with NODE_ENV=production, or with PURVIEWLOGVIEWER_RELEASE=1.
 */

const fs = require('fs');
const path = require('path');

const DEFAULT_ENDPOINT = 'https://telemetry.rubixtech.io';

function generate({ env = {}, argv = [], out } = {}) {
  const key = String(env.APPTELEMETRY_INGEST_KEY_PURVIEWLOGVIEWER || '').trim();
  const endpoint = String(env.APPTELEMETRY_ENDPOINT || DEFAULT_ENDPOINT).trim();
  const release = argv.includes('--release')
    || env.NODE_ENV === 'production'
    || env.PURVIEWLOGVIEWER_RELEASE === '1';

  if (release && !key) {
    return {
      ok: false,
      message: '[telemetry] release build: APPTELEMETRY_INGEST_KEY_PURVIEWLOGVIEWER is not set. Set it from the secret store, or build without --release / NODE_ENV=production for a dev build.',
    };
  }
  if (!/^https:\/\//i.test(endpoint)) {
    return { ok: false, message: '[telemetry] APPTELEMETRY_ENDPOINT must be an https:// URL' };
  }

  fs.mkdirSync(path.dirname(out), { recursive: true });
  fs.writeFileSync(out, JSON.stringify({ endpoint, ingestKey: key || null }, null, 2) + '\n');
  return {
    ok: true,
    supplied: Boolean(key),
    message: `[telemetry] ${key ? 'ingest key supplied' : 'no ingest key: telemetry off'}`,
  };
}

function main() {
  const root = path.join(__dirname, '..');
  const out = path.join(root, 'telemetry', 'generated-config.json');
  const result = generate({ env: process.env, argv: process.argv, out });
  if (!result.ok) {
    console.error(result.message);
    process.exit(1);
  }
  // Never print the key; say only whether one was supplied.
  console.log(`${result.message} (${path.relative(root, out)})`);
}

if (require.main === module) main();

module.exports = { generate };
