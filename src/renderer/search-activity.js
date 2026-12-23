'use strict';

// Turns Purview operations and status lines into the four search steps.
// The renderer paints this. It does not call the network.

function formatActivityBytes(bytes) {
  const n = Math.max(0, Number(bytes) || 0);
  if (n < 1024) return Math.round(n) + ' B';
  const units = ['KB', 'MB', 'GB', 'TB'];
  let value = n / 1024;
  let unit = 0;
  while (value >= 1024 && unit < units.length - 1) {
    value /= 1024;
    unit += 1;
  }
  const rounded = value >= 100 ? Math.round(value) : Math.round(value * 10) / 10;
  return rounded + ' ' + units[unit];
}

function countLine(counts) {
  const row = counts || {};
  const parts = [];
  if (row.indexedItemCount != null && row.indexedItemCount !== '') {
    const n = Number(row.indexedItemCount);
    parts.push(n + ' indexed item' + (n === 1 ? '' : 's'));
  }
  if (row.indexedItemsSize != null && row.indexedItemsSize !== '') {
    parts.push(formatActivityBytes(row.indexedItemsSize));
  }
  if (row.mailboxCount != null && row.mailboxCount !== '') {
    const n = Number(row.mailboxCount);
    parts.push(n + ' mailbox' + (n === 1 ? '' : 'es'));
  }
  if (Number(row.unindexedItemCount) > 0) {
    parts.push(Number(row.unindexedItemCount) + ' partially indexed');
  }
  return parts.join(', ');
}

function opState(status) {
  const value = String(status || '').toLowerCase();
  if (value === 'succeeded' || value === 'partiallysucceeded') return 'done';
  if (value === 'running' || value === 'notstarted') return 'run';
  if (value === 'failed') return 'error';
  return 'wait';
}

function latestOperation(operations, action) {
  const rows = (Array.isArray(operations) ? operations : []).filter((op) => {
    return op && String(op.action || '') === action;
  });
  rows.sort((a, b) => String(b.created || '').localeCompare(String(a.created || '')));
  return rows[0] || null;
}

function runningDetail(percent) {
  if (percent == null || percent === '' || Number.isNaN(Number(percent))) return 'Running';
  const n = Number(percent);
  if (n === 0) return 'Running, 0%. A long stay here is normal.';
  return 'Running, ' + n + '%';
}

function stepFromOp(op, idleDetail, doneDetail) {
  if (!op) return { state: 'wait', detail: idleDetail };
  const state = opState(op.status);
  if (state === 'done') {
    const detail = doneDetail(op);
    return { state: 'done', detail: detail || 'Finished' };
  }
  if (state === 'run') return { state: 'run', detail: runningDetail(op.percent) };
  if (state === 'error') return { state: 'error', detail: 'Failed' };
  return { state: 'wait', detail: String(op.status || idleDetail) };
}

function idlePhase() {
  return {
    query: { state: 'wait', detail: 'Write a query and choose Submit search' },
    collect: { state: 'wait', detail: 'Waiting' },
    export: { state: 'wait', detail: 'Not started' },
    download: { state: 'wait', detail: 'Not started' },
    badge: {
      state: 'wait',
      label: 'Idle',
      next: 'Write a query, then choose Submit search.',
    },
  };
}

/** What the selected collection has already done in Purview. */
function phaseFromOperations(operations) {
  const list = Array.isArray(operations) ? operations : [];
  const estimate = latestOperation(list, 'estimateStatistics');
  const exported = latestOperation(list, 'exportResult');
  const collect = stepFromOp(estimate, 'Not started', (op) => {
    return countLine(op.counts) || 'Finished';
  });
  const exportedStep = stepFromOp(exported, 'Not started', (op) => {
    if (String(op.status || '').toLowerCase() === 'partiallysucceeded') {
      return 'Package is ready. Some locations were not collected.';
    }
    return 'Package is ready';
  });
  let download = { state: 'wait', detail: 'Not started' };
  let badge = { state: 'wait', label: 'Idle', next: 'Choose a collection, or submit a search.' };
  if (!list.length) {
    return {
      query: { state: 'wait', detail: 'No search recorded yet' },
      collect,
      export: exportedStep,
      download,
      badge,
    };
  }
  if (exportedStep.state === 'run' || collect.state === 'run') {
    badge = { state: 'run', label: 'Running', next: 'Purview is working. The step stays here until it finishes.' };
  } else if (exportedStep.state === 'error' || collect.state === 'error') {
    badge = { state: 'error', label: 'Needs attention', next: 'The failed step is marked above.' };
  } else if (exportedStep.state === 'done') {
    download = { state: 'wait', detail: 'Ready. Export and download saves the PST.' };
    badge = {
      state: 'done',
      label: 'Ready to download',
      next: 'Next: Export and download. That saves the PST.',
    };
  } else if (collect.state === 'done') {
    badge = {
      state: 'done',
      label: 'Collection complete',
      next: 'The count is ready. Next: Export and download.',
    };
  }
  return {
    query: { state: 'done', detail: 'Saved with this collection' },
    collect,
    export: exportedStep,
    download,
    badge,
  };
}

function runningLine(text) {
  const match = String(text || '').match(/reports (\d+%|no progress percent yet)/);
  if (!match) return 'Running';
  if (match[1] === 'no progress percent yet') return 'Running. A long stay at 0% is normal.';
  if (match[1] === '0%') return 'Running, 0%. A long stay here is normal.';
  return 'Running, ' + match[1];
}

/**
 * A live status line from the search job. Returns only the steps that line
 * changes, so an unrelated message does not clear the others.
 */
function phaseFromStatus(text, isError) {
  const raw = String(text || '').replace(/\s+/g, ' ').trim();
  if (isError) {
    return { badge: { state: 'error', label: 'Needs attention', next: raw } };
  }
  if (/^Export canceled\b/.test(raw) || raw === 'Canceled.') {
    return { badge: { state: 'wait', label: 'Canceled', next: 'Canceled. The collection is still in Purview.' } };
  }
  if (/^Submitting\b/.test(raw)) {
    return {
      query: { state: 'run', detail: 'Sending the query to Purview' },
      badge: { state: 'run', label: 'Running', next: raw },
    };
  }
  if (/^Search submitted\b/.test(raw)) {
    return {
      query: { state: 'done', detail: 'Submitted' },
      collect: { state: 'run', detail: 'Purview is counting matches' },
      badge: { state: 'run', label: 'Running', next: 'The collection is running. The count appears here when it finishes.' },
    };
  }
  if (/already in Purview/.test(raw)) {
    return {
      query: { state: 'done', detail: 'Already submitted' },
      badge: { state: 'done', label: 'Already submitted', next: raw },
    };
  }
  if (/Collection is running/.test(raw)) {
    return {
      collect: { state: 'run', detail: runningLine(raw) },
      badge: { state: 'run', label: 'Running', next: 'The collection is running. The count appears here when it finishes.' },
    };
  }
  if (/^Collection: succeeded/.test(raw)) {
    return {
      collect: { state: 'done', detail: 'Finished' },
      badge: { state: 'done', label: 'Collection complete', next: 'The count is ready. Next: Export and download.' },
    };
  }
  if (/^Checking case\b/.test(raw) || /^Loading the finished export/.test(raw) || /^Looking for the finished export/.test(raw)) {
    return { badge: { state: 'run', label: 'Checking', next: raw } };
  }
  if (/Starting (the PST export|an export)\b/.test(raw)) {
    return {
      export: { state: 'run', detail: 'Asking Purview to build the PST' },
      badge: { state: 'run', label: 'Running', next: raw },
    };
  }
  if (/PST export is running/.test(raw)) {
    return {
      export: { state: 'run', detail: runningLine(raw) },
      badge: { state: 'run', label: 'Running', next: 'The PST export is running. The file is saved when it finishes.' },
    };
  }
  if (/^PST export: succeeded/.test(raw)) {
    return {
      export: { state: 'done', detail: 'Package is ready' },
      download: { state: 'run', detail: 'Saving the package' },
      badge: { state: 'run', label: 'Downloading', next: 'The export finished. The download follows.' },
    };
  }
  if (/^Downloading /.test(raw)) {
    return {
      download: { state: 'run', detail: raw },
      badge: { state: 'run', label: 'Downloading', next: raw },
    };
  }
  if (/^Downloaded /.test(raw)) {
    return {
      download: { state: 'done', detail: 'Saved' },
      badge: { state: 'done', label: 'Complete', next: 'Finished. The download step names the folder.' },
    };
  }
  if (/^Deleting case\b/.test(raw)) {
    return { badge: { state: 'run', label: 'Deleting', next: raw } };
  }
  if (/^Deleted case\b/.test(raw)) {
    return { badge: { state: 'done', label: 'Deleted', next: raw } };
  }
  return null;
}

const searchActivity = {
  formatActivityBytes,
  countLine,
  idlePhase,
  phaseFromOperations,
  phaseFromStatus,
};

if (typeof module === 'object' && module.exports) module.exports = searchActivity;
if (typeof window !== 'undefined') window.SearchActivity = searchActivity;
