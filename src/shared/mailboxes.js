'use strict';

// Mailbox list and litigation hold are Exchange cmdlets. The Admin API returns
// PascalCase; Graph user objects are camelCase. Both become one shape here.

const MAILBOX_TYPES = new Set([
  'UserMailbox',
  'SharedMailbox',
  'RoomMailbox',
  'EquipmentMailbox',
  'LinkedMailbox',
  'TeamMailbox',
]);

function smtp(value) {
  if (!value) return '';
  if (typeof value === 'string') return value.trim();
  if (typeof value === 'object') {
    return String(value.Address || value.address || value.SmtpAddress || value.smtpAddress || '').trim();
  }
  return '';
}

function boolOrNull(value) {
  if (value === true || value === 'True' || value === 'true') return true;
  if (value === false || value === 'False' || value === 'false') return false;
  return null;
}

function exoDate(value) {
  if (value == null || value === '') return '';
  if (typeof value === 'number' && Number.isFinite(value)) {
    const d = new Date(value);
    return Number.isNaN(d.getTime()) ? '' : d.toISOString();
  }
  const text = String(value);
  const wrapped = /\/Date\((-?\d+)\)\//.exec(text);
  if (wrapped) {
    const d = new Date(Number(wrapped[1]));
    return Number.isNaN(d.getTime()) ? '' : d.toISOString();
  }
  const parsed = new Date(text);
  if (!Number.isNaN(parsed.getTime())) return parsed.toISOString();
  return '';
}

/** "365.00:00:00" is how Exchange writes a day count. Blank means the hold has no end. */
function formatHoldDuration(value, holdEnabled) {
  if (holdEnabled !== true) return '';
  if (value == null || value === '' || value === 'Unlimited') return 'Unlimited';
  const text = String(value).trim();
  const span = /^(\d+)\.\d{2}:\d{2}:\d{2}$/.exec(text);
  if (span) {
    const days = Number(span[1]);
    return days === 0 ? 'Unlimited' : days + ' days';
  }
  if (/^\d+$/.test(text)) {
    const days = Number(text);
    return days === 0 ? 'Unlimited' : days + ' days';
  }
  return text;
}

function unwrapRecord(item) {
  if (typeof item === 'string') {
    try {
      const parsed = JSON.parse(item);
      return parsed && typeof parsed === 'object' ? parsed : null;
    } catch (e) {
      return null;
    }
  }
  return item && typeof item === 'object' ? item : null;
}

function recordsFromCommand(json) {
  if (!json) return [];
  if (Array.isArray(json)) return json.map(unwrapRecord).filter(Boolean);
  if (Array.isArray(json.value)) return json.value.map(unwrapRecord).filter(Boolean);
  if (json.value && typeof json.value === 'object') {
    const one = unwrapRecord(json.value);
    return one ? [one] : [];
  }
  if (json.PrimarySmtpAddress || json.DisplayName || json.Guid || json.ExchangeGuid) return [json];
  return [];
}

function nextLink(json) {
  if (!json || typeof json !== 'object') return '';
  return json['@odata.nextLink'] || json['@odata.nextlink'] || '';
}

function normalizeMailbox(raw) {
  if (!raw || typeof raw !== 'object') return null;
  const email = smtp(raw.PrimarySmtpAddress) || smtp(raw.WindowsEmailAddress) ||
    smtp(raw.mail) || smtp(raw.Mail) || '';
  if (!email || email.indexOf('@') === -1) return null;
  const type = String(raw.RecipientTypeDetails || raw.recipientTypeDetails || raw.RecipientType || '').trim();
  const hold = boolOrNull(raw.LitigationHoldEnabled != null ? raw.LitigationHoldEnabled : raw.litigationHoldEnabled);
  let enabled = null;
  if (raw.accountEnabled != null) enabled = Boolean(raw.accountEnabled);
  else if (raw.AccountEnabled != null) enabled = Boolean(raw.AccountEnabled);
  else if (raw.AccountDisabled != null) {
    const disabled = boolOrNull(raw.AccountDisabled);
    if (disabled != null) enabled = !disabled;
  }
  const id = String(raw.ExternalDirectoryObjectId || raw.ExchangeGuid || raw.Guid || raw.id || email);
  return {
    id,
    displayName: String(raw.DisplayName || raw.displayName || email),
    email,
    type: type || (raw.userType ? 'User' : ''),
    enabled,
    holdEnabled: hold,
    holdDuration: formatHoldDuration(
      raw.LitigationHoldDuration != null ? raw.LitigationHoldDuration : raw.litigationHoldDuration,
      hold
    ),
    holdSince: hold === true ? exoDate(raw.LitigationHoldDate || raw.litigationHoldDate) : '',
    holdOwner: hold === true ? String(raw.LitigationHoldOwner || raw.litigationHoldOwner || '') : '',
    source: raw.RecipientTypeDetails || raw.PrimarySmtpAddress || raw.ExchangeGuid ? 'exchange' : 'graph',
  };
}

function normalizeMailboxList(records) {
  const out = [];
  const seen = new Set();
  for (let i = 0; i < records.length; i++) {
    const box = normalizeMailbox(records[i]);
    if (!box) continue;
    if (box.source === 'exchange' && box.type && !MAILBOX_TYPES.has(box.type)) continue;
    if (box.source === 'graph' && records[i].userType && records[i].userType !== 'Member') continue;
    const key = box.email.toLowerCase();
    if (seen.has(key)) continue;
    seen.add(key);
    out.push(box);
  }
  out.sort((a, b) => a.displayName.localeCompare(b.displayName) || a.email.localeCompare(b.email));
  return out;
}

function getMailboxBody(parameters) {
  return {
    CmdletInput: {
      CmdletName: 'Get-Mailbox',
      Parameters: parameters || { ResultSize: 'Unlimited' },
    },
  };
}

/**
 * Litigation hold keeps deleted and edited items in Recoverable Items.
 * A blank duration is indefinite. The comment is RetentionComment, which is
 * the text Exchange shows for the hold.
 */
function holdParameters(input) {
  const on = Boolean(input && input.enabled);
  const parameters = { LitigationHoldEnabled: on };
  if (on) {
    // Always send the duration. Leaving it out would keep a previous time limit.
    if (input.durationDays != null && input.durationDays !== '') {
      const days = Number(input.durationDays);
      if (!Number.isInteger(days) || days < 1 || days > 36500) {
        throw new Error('Hold duration is a number of days from 1 to 36500, or blank for unlimited.');
      }
      parameters.LitigationHoldDuration = days;
    } else {
      parameters.LitigationHoldDuration = 'Unlimited';
    }
  }
  const comment = String((input && input.comment) || '').trim();
  if (comment) {
    if (comment.length > 1024) throw new Error('The hold comment must be 1024 characters or fewer.');
    parameters.RetentionComment = comment;
  }
  const owner = String((input && input.owner) || '').trim();
  if (on && owner) parameters.LitigationHoldOwner = owner;
  return parameters;
}

function setHoldBody(email, parameters) {
  const identity = String(email || '').trim();
  if (!identity || identity.indexOf('@') === -1) throw new Error('Choose a mailbox address.');
  return {
    CmdletInput: {
      CmdletName: 'Set-Mailbox',
      Parameters: Object.assign({ Identity: identity }, parameters),
    },
  };
}

module.exports = {
  MAILBOX_TYPES,
  smtp,
  boolOrNull,
  exoDate,
  formatHoldDuration,
  recordsFromCommand,
  nextLink,
  normalizeMailbox,
  normalizeMailboxList,
  getMailboxBody,
  holdParameters,
  setHoldBody,
};
