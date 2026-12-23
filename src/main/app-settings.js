'use strict';

const fs = require('fs');
const path = require('path');

function file(app) {
  return path.join(app.getPath('userData'), 'app-settings.json');
}

function read(app) {
  try {
    return JSON.parse(fs.readFileSync(file(app), 'utf8'));
  } catch {
    return {};
  }
}

function write(app, patch) {
  const next = { ...read(app), ...patch };
  try {
    fs.mkdirSync(path.dirname(file(app)), { recursive: true });
    fs.writeFileSync(file(app), JSON.stringify(next, null, 2));
  } catch (err) {
    console.error('Could not persist settings:', err && err.message ? err.message : 'write failed');
  }
  return next;
}

module.exports = { read, write };
