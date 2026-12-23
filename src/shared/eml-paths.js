'use strict';

// File names inside an EML zip. Mailbox display names and subjects are not
// safe path segments, and two messages can share a subject.

function safeSegment(name, max) {
  const cleaned = String(name || '')
    .replace(/[<>:"/\\|?*\u0000-\u001f]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    .replace(/[. ]+$/g, '');
  const cut = cleaned.slice(0, max || 80);
  return cut || 'item';
}

function folderPath(folder, byId) {
  const names = [];
  const seen = new Set();
  let current = folder;
  while (current && !seen.has(current.id)) {
    seen.add(current.id);
    names.push(current.displayName || 'Folder');
    current = current.parentFolderId ? byId.get(current.parentFolderId) : null;
  }
  names.reverse();
  return names;
}

function emlEntryName(mailbox, folderNames, message, used) {
  const box = safeSegment(mailbox, 80);
  const folders = (folderNames || []).map((name) => safeSegment(name, 60));
  const when = String((message && message.receivedDateTime) || '').slice(0, 16).replace('T', ' ').replace(/:/g, '');
  const subject = safeSegment((message && message.subject) || 'message', 50);
  const rawTag = String((message && (message.internetMessageId || message.id)) || '').replace(/[<>]/g, '');
  const tag = safeSegment(rawTag, 24);
  const base = [when, subject, tag].filter(Boolean).join(' ');
  let file = base + '.eml';
  let rel = [box].concat(folders, [file]).join('/');
  let n = 2;
  while (used.has(rel.toLowerCase())) {
    file = base + ' (' + n + ').eml';
    rel = [box].concat(folders, [file]).join('/');
    n++;
  }
  used.add(rel.toLowerCase());
  return rel;
}

const RECOVERABLE_FOLDERS = [
  'recoverableitemsdeletions',
  'recoverableitemspurges',
  'recoverableitemsversions',
  'recoverableitemsdiscoveryholds',
  'recoverableitemssubstrateholds',
];

module.exports = {
  safeSegment,
  folderPath,
  emlEntryName,
  RECOVERABLE_FOLDERS,
};
