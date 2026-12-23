'use strict';

/*
 * electron-builder Windows signing hook.
 *
 * Delegates to scripts/sign.ps1 (Azure Artifact Signing via SignTool + dlib),
 * the same path Rubix PDF Sign uses. electron-builder calls this for the
 * unpacked app exe, elevate.exe, the NSIS installer and the portable exe;
 * those calls can overlap, so signs are serialised — Artifact Signing does
 * not like concurrent SignTool/dlib invocations.
 *
 * Skip with RUBIX_SKIP_SIGN=1 or CSC_IDENTITY_AUTO_DISCOVERY=false. Signing is
 * SHA-256 only; a sha1 pass (electron-builder's default dual-hash) is ignored
 * so we never nested-sign an Artifact Signing certificate.
 */

const { spawn, spawnSync } = require('child_process');
const path = require('path');

const SIGN_PS1 = path.join(__dirname, 'sign.ps1');
const DESCRIPTION = 'Rubix Forensics';

function skipping() {
  const skip = process.env.RUBIX_SKIP_SIGN;
  if (skip && /^(1|true|yes)$/i.test(skip)) return 'RUBIX_SKIP_SIGN';
  if (process.env.CSC_IDENTITY_AUTO_DISCOVERY === 'false') return 'CSC_IDENTITY_AUTO_DISCOVERY=false';
  return null;
}

let powershellCmd = null;
function powershell() {
  if (powershellCmd) return powershellCmd;
  for (const cmd of ['pwsh.exe', 'powershell.exe']) {
    const r = spawnSync(cmd, ['-NoProfile', '-Command', 'exit 0'], { windowsHide: true });
    if (r.status === 0) {
      powershellCmd = cmd;
      return cmd;
    }
  }
  throw new Error('PowerShell was not found (pwsh.exe or powershell.exe).');
}

function run(cmd, args, timeoutMs = 120000) {
  return new Promise((resolve, reject) => {
    const child = spawn(cmd, args, { stdio: 'inherit', windowsHide: true });
    const timer = setTimeout(() => {
      child.kill();
      reject(new Error(`signing timed out after ${timeoutMs / 1000}s`));
    }, timeoutMs);
    child.on('error', (err) => {
      clearTimeout(timer);
      reject(err);
    });
    child.on('exit', (code) => {
      clearTimeout(timer);
      if (code === 0) resolve();
      else reject(new Error(`sign.ps1 exited ${code}`));
    });
  });
}

async function signOne(configuration) {
  const file = configuration && configuration.path;
  if (!file) throw new Error('win-sign: electron-builder passed no file path');

  const skipped = skipping();
  if (skipped) {
    console.log(`win-sign: skipping ${path.basename(file)} (${skipped})`);
    return;
  }

  // Artifact Signing is SHA-256; ignore a leftover sha1 nested-sign pass.
  const hash = configuration.hash && String(configuration.hash).toLowerCase();
  if (hash && hash !== 'sha256') {
    console.log(`win-sign: skipping ${path.basename(file)} (hash ${hash}; Artifact Signing is sha256 only)`);
    return;
  }

  if (process.platform !== 'win32') {
    throw new Error('Azure Artifact Signing for Windows binaries has to run on Windows. Set RUBIX_SKIP_SIGN=1 for an unsigned build.');
  }

  const cmd = powershell();
  const args = [
    '-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass',
    '-File', SIGN_PS1,
    '-Path', file,
    '-Description', DESCRIPTION,
  ];
  console.log(`win-sign: ${path.basename(file)}`);
  await run(cmd, args);
}

// Serialise. electron-builder can fire several files at once (app exe +
// elevate.exe, then installer + portable); the dlib is not safe concurrently.
let chain = Promise.resolve();
function sign(configuration) {
  const runSign = chain.then(() => signOne(configuration), () => signOne(configuration));
  chain = runSign.then(() => undefined, () => undefined);
  return runSign;
}

module.exports = sign;
module.exports.sign = sign;
module.exports.default = sign;
module.exports.skipping = skipping;
