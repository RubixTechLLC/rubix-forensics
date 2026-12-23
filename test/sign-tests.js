'use strict';

/*
 * The Windows signing hook, without talking to Azure.
 *
 * A local unsigned build must not call SignTool, and a leftover sha1 pass
 * from electron-builder must not nested-sign an Artifact Signing certificate.
 */

const assert = require('assert');
const fs = require('fs');
const path = require('path');

const signHook = require(path.join(__dirname, '..', 'scripts', 'win-sign.js'));
const PUBLISHER = 'CN=Rubix Technology, O=Rubix Technology, L=Byron Center, S=Michigan, C=US';

function addSignTests(tests, test) {
  tests.push(() => test('RUBIX_SKIP_SIGN skips without needing a file', async () => {
    const prev = process.env.RUBIX_SKIP_SIGN;
    process.env.RUBIX_SKIP_SIGN = '1';
    try {
      assert.strictEqual(signHook.skipping(), 'RUBIX_SKIP_SIGN');
      await signHook({ path: path.join(__dirname, 'does-not-exist.exe'), hash: 'sha256' });
    } finally {
      if (prev === undefined) delete process.env.RUBIX_SKIP_SIGN;
      else process.env.RUBIX_SKIP_SIGN = prev;
    }
  }));

  tests.push(() => test('CSC_IDENTITY_AUTO_DISCOVERY=false skips signing', () => {
    const prevSkip = process.env.RUBIX_SKIP_SIGN;
    const prevCsc = process.env.CSC_IDENTITY_AUTO_DISCOVERY;
    delete process.env.RUBIX_SKIP_SIGN;
    process.env.CSC_IDENTITY_AUTO_DISCOVERY = 'false';
    try {
      assert.strictEqual(signHook.skipping(), 'CSC_IDENTITY_AUTO_DISCOVERY=false');
    } finally {
      if (prevSkip === undefined) delete process.env.RUBIX_SKIP_SIGN;
      else process.env.RUBIX_SKIP_SIGN = prevSkip;
      if (prevCsc === undefined) delete process.env.CSC_IDENTITY_AUTO_DISCOVERY;
      else process.env.CSC_IDENTITY_AUTO_DISCOVERY = prevCsc;
    }
  }));

  tests.push(() => test('a sha1 pass is ignored', async () => {
    const prevSkip = process.env.RUBIX_SKIP_SIGN;
    const prevCsc = process.env.CSC_IDENTITY_AUTO_DISCOVERY;
    delete process.env.RUBIX_SKIP_SIGN;
    delete process.env.CSC_IDENTITY_AUTO_DISCOVERY;
    try {
      await signHook({ path: path.join(__dirname, 'does-not-exist.exe'), hash: 'sha1' });
    } finally {
      if (prevSkip === undefined) delete process.env.RUBIX_SKIP_SIGN;
      else process.env.RUBIX_SKIP_SIGN = prevSkip;
      if (prevCsc === undefined) delete process.env.CSC_IDENTITY_AUTO_DISCOVERY;
      else process.env.CSC_IDENTITY_AUTO_DISCOVERY = prevCsc;
    }
  }));

  tests.push(() => test('the Windows build signs with the Rubix publisher', () => {
    const pkg = require('../package.json');
    const win = pkg.build.win;
    assert.strictEqual(win.signAndEditExecutable, undefined);
    assert.strictEqual(win.signtoolOptions.sign, './scripts/win-sign.js');
    assert.deepStrictEqual(win.signtoolOptions.signingHashAlgorithms, ['sha256']);
    assert.deepStrictEqual(win.signtoolOptions.publisherName, [PUBLISHER]);
    assert.strictEqual(pkg.build.nsis.artifactName, 'Rubix-Forensics-${version}-setup.${ext}');
    const hook = fs.readFileSync(path.join(__dirname, '..', 'scripts', 'win-sign.js'), 'utf8');
    assert.match(hook, /sign\.ps1/);
    assert.match(hook, /Rubix Forensics/);
  }));
}

module.exports = { addSignTests };
