'use strict';

// Tenant features talk to Microsoft Graph and the Exchange Online Admin API.
// The CSV viewer never calls this. Tokens stay in the main process.

const { app, BrowserWindow, dialog, ipcMain, safeStorage, shell } = require('electron');
const { AsyncLocalStorage } = require('async_hooks');
const fs = require('fs');
const path = require('path');

const { toCsv } = require('../shared/csv');
const { apiMessage, joinError } = require('../shared/api-error');
const download = require('../shared/download');
const assertDownloadUrl = download.assertDownloadUrl;
const linkCarriesSas = download.linkCarriesSas;
const oauth = require('../shared/oauth');
const setupPlan = require('../shared/tenant-setup');
const tenantSetup = require('./tenant-setup');
const mailboxes = require('../shared/mailboxes');
const trace = require('../shared/message-trace');
const eml = require('../shared/eml-paths');
const pst = require('../shared/pst-export');
const hold = require('../shared/ediscovery-hold');
const { ZipWriter } = require('../shared/zip');
const http = require('./http');

const MAX_TRACE_ROWS = 20000;
const MAX_EML_BYTES = 100 * 1024 * 1024;
const MAX_LIST = 100000;

const cache = { graph: null, exchange: null, ediscovery: null };
const lanes = new AsyncLocalStorage();
const jobs = [];

function settingsPath() {
  return path.join(app.getPath('userData'), 'tenant.json');
}

function seal(text) {
  if (!text) return '';
  if (safeStorage.isEncryptionAvailable()) {
    return 'enc:' + safeStorage.encryptString(text).toString('base64');
  }
  return 'plain:' + text;
}

function openSecret(stored) {
  if (!stored) return '';
  if (stored.startsWith('enc:')) {
    return safeStorage.decryptString(Buffer.from(stored.slice(4), 'base64'));
  }
  if (stored.startsWith('plain:')) return stored.slice(6);
  return stored;
}

function readSettings() {
  try {
    const parsed = JSON.parse(fs.readFileSync(settingsPath(), 'utf8'));
    return {
      tenant: String(parsed.tenant || ''),
      clientId: String(parsed.clientId || ''),
      mode: parsed.mode === 'secret' ? 'secret' : 'device',
      secret: openSecret(parsed.secret),
      graphRefresh: openSecret(parsed.graphRefresh),
      exchangeRefresh: openSecret(parsed.exchangeRefresh),
      ediscoveryRefresh: openSecret(parsed.ediscoveryRefresh),
      account: String(parsed.account || ''),
      exchangeScopes: setupPlan.sanitizeExchangeScopes(parsed.exchangeScopes),
      graphScopes: setupPlan.sanitizeGraphScopes(parsed.graphScopes),
      setup: setupPlan.sanitizeSetup(parsed.setup),
    };
  } catch (e) {
    return {
      tenant: '', clientId: '', mode: 'device', secret: '',
      graphRefresh: '', exchangeRefresh: '', ediscoveryRefresh: '', account: '',
      exchangeScopes: '', graphScopes: '', setup: null,
    };
  }
}

function writeSettings(next) {
  const file = settingsPath();
  fs.mkdirSync(path.dirname(file), { recursive: true });
  const body = JSON.stringify({
    tenant: next.tenant,
    clientId: next.clientId,
    mode: next.mode,
    secret: seal(next.secret),
    graphRefresh: seal(next.graphRefresh),
    exchangeRefresh: seal(next.exchangeRefresh),
    ediscoveryRefresh: seal(next.ediscoveryRefresh),
    account: next.account || '',
    exchangeScopes: setupPlan.sanitizeExchangeScopes(next.exchangeScopes),
    graphScopes: setupPlan.sanitizeGraphScopes(next.graphScopes),
    setup: setupPlan.sanitizeSetup(next.setup),
  });
  fs.writeFileSync(file, body, { encoding: 'utf8', mode: 0o600 });
}

function publicStatus() {
  const saved = readSettings();
  const graph = Boolean(cache.graph && cache.graph.accessToken && cache.graph.expiresAt > Date.now());
  const exchange = Boolean(cache.exchange && cache.exchange.accessToken && cache.exchange.expiresAt > Date.now());
  return {
    tenant: saved.tenant,
    clientId: saved.clientId,
    mode: saved.mode,
    hasSecret: Boolean(saved.secret),
    account: saved.account,
    hasSetup: Boolean(saved.setup),
    connected: graph || exchange,
    graph,
    exchange,
    busy: jobs.length > 0,
  };
}

function rememberToken(resource, token, settings) {
  const accessToken = token.access_token;
  if (!accessToken) throw new Error('Microsoft Entra did not return an access token.');
  const refreshToken = token.refresh_token || '';
  cache[resource] = {
    accessToken,
    expiresAt: oauth.tokenExpiry(token.expires_in),
  };
  const saved = settings || readSettings();
  if (refreshToken) {
    if (resource === 'graph') saved.graphRefresh = refreshToken;
    else if (resource === 'exchange') saved.exchangeRefresh = refreshToken;
    else if (resource === 'ediscovery') saved.ediscoveryRefresh = refreshToken;
  }
  const label = oauth.accountLabel(token.id_token || accessToken, saved.clientId);
  if (label) saved.account = label;
  writeSettings(saved);
  return accessToken;
}

function browserWindow() {
  const wins = BrowserWindow.getAllWindows();
  return wins.length ? wins[0] : null;
}

function emit(payload) {
  const win = browserWindow();
  if (!win) return;
  const lane = lanes.getStore();
  const next = lane && payload && payload.type === 'status'
    ? Object.assign({}, payload, { lane })
    : payload;
  win.webContents.send('tenant:progress', next);
}

function beginJob() {
  if (jobs.length >= 2) throw new Error('Wait for the current tenant task to finish, or cancel it.');
  const current = { canceled: false };
  jobs.push(current);
  return current;
}

function endJob(current) {
  const index = jobs.indexOf(current);
  if (index !== -1) jobs.splice(index, 1);
  if (!jobs.length) emit({ type: 'device-code-done' });
}

function assertRunning(current) {
  if (current && current.canceled) throw new Error('Canceled.');
}

function sleep(ms, current) {
  return new Promise((resolve, reject) => {
    const step = Math.min(250, ms);
    let waited = 0;
    const timer = setInterval(() => {
      waited += step;
      if (current && current.canceled) {
        clearInterval(timer);
        reject(new Error('Canceled.'));
      } else if (waited >= ms) {
        clearInterval(timer);
        resolve();
      }
    }, step);
  });
}

async function withRetry(fn) {
  let last;
  for (let attempt = 0; attempt < 4; attempt++) {
    try {
      return await fn();
    } catch (e) {
      last = e;
      if ((e.status !== 429 && e.status !== 503) || attempt === 3) throw e;
      await sleep(Math.pow(2, attempt) * 1000);
    }
  }
  throw last;
}

function assertGraphUrl(url) {
  let parsed;
  try {
    parsed = new URL(url);
  } catch (e) {
    throw new Error('Refused a link that was not Microsoft Graph.');
  }
  if (parsed.protocol !== 'https:' || parsed.hostname !== 'graph.microsoft.com') {
    throw new Error('Refused a link that was not Microsoft Graph.');
  }
  return parsed.toString();
}

function assertExchangeUrl(url) {
  let parsed;
  try {
    parsed = new URL(url);
  } catch (e) {
    throw new Error('Refused a link that was not Exchange Online.');
  }
  if (parsed.protocol !== 'https:' || parsed.hostname !== 'outlook.office365.com') {
    throw new Error('Refused a link that was not Exchange Online.');
  }
  return parsed.toString();
}

async function graphJson(token, url, options) {
  const opts = options || {};
  const target = assertGraphUrl(url);
  return withRetry(() => http.requestJson({
    method: opts.method || 'GET',
    url: target,
    timeout: opts.timeout || 120000,
    headers: Object.assign({
      Authorization: 'Bearer ' + token,
      Accept: 'application/json',
    }, opts.body ? { 'Content-Type': 'application/json' } : {}, opts.headers || {}),
    body: opts.body ? JSON.stringify(opts.body) : undefined,
  }));
}

function commandError(json) {
  if (!json || json.error == null || json.error === false) return '';
  const err = json.error;
  if (typeof err === 'string') return err;
  const message = err.message || err.Message || err.code || 'Exchange returned an error.';
  return joinError(message, err);
}

async function exchangePost(token, url, anchor, body) {
  const result = await withRetry(() => http.requestJson({
    method: 'POST',
    url: assertExchangeUrl(url),
    timeout: 180000,
    headers: {
      Authorization: 'Bearer ' + token,
      'Content-Type': 'application/json',
      Accept: 'application/json',
      'X-AnchorMailbox': anchor,
      'X-ResponseFormat': 'json',
    },
    body: JSON.stringify(body),
  }));
  const message = commandError(result.json);
  if (message) {
    const err = new Error(message);
    err.status = result.status;
    throw err;
  }
  return result;
}

function assertComplianceUrl(url) {
  let parsed;
  try {
    parsed = new URL(url);
  } catch (e) {
    throw new Error('Refused a link that was not Purview compliance.');
  }
  if (parsed.protocol !== 'https:' || !setupPlan.allowedComplianceHost(parsed.hostname)) {
    throw new Error('Refused a link that was not Purview compliance.');
  }
  return parsed.toString();
}

/** POST a compliance cmdlet. Regional redirects stay on the compliance host and keep the bearer token. */
async function compliancePost(token, url, anchor, body) {
  let current = assertComplianceUrl(url);
  const payload = JSON.stringify(body);
  for (let hop = 0; hop < 4; hop++) {
    const result = await http.requestBuffer({
      method: 'POST',
      url: current,
      timeout: 180000,
      headers: {
        Authorization: 'Bearer ' + token,
        'Content-Type': 'application/json',
        Accept: 'application/json',
        'X-AnchorMailbox': anchor,
        'X-ResponseFormat': 'json',
      },
      body: payload,
    });
    const status = result.status || 0;
    const location = result.headers && result.headers.location;
    if ([301, 302, 303, 307, 308].indexOf(status) !== -1 && location) {
      const pointed = Array.isArray(location) ? location[0] : location;
      current = setupPlan.complianceFollowUrl(current, pointed);
      continue;
    }
    const text = result.body ? result.body.toString('utf8') : '';
    if (status < 200 || status >= 300) {
      const err = new Error(apiMessage(status, text));
      err.status = status;
      throw err;
    }
    if (!text.trim()) return { status, json: null };
    let json;
    try {
      json = JSON.parse(text);
    } catch (e) {
      throw new Error('Purview compliance returned a response that was not JSON.');
    }
    const message = commandError(json);
    if (message) {
      const err = new Error(message);
      err.status = status;
      throw err;
    }
    return { status, json };
  }
  throw new Error('Purview compliance redirected too many times.');
}

async function fetchClientCredentials(settings, resource) {
  const res = await http.postForm(
    oauth.tokenUrl(settings.tenant),
    oauth.clientCredentialsBody(settings.clientId, settings.secret, resource)
  );
  if (!res.json || !res.json.access_token) {
    throw new Error(apiMessage(res.status, res.text || (res.json && res.json.error_description) || ''));
  }
  rememberToken(resource, res.json, settings);
  return cache[resource];
}

async function fetchRefresh(settings, resource, refreshToken) {
  const res = await http.postForm(
    oauth.tokenUrl(settings.tenant),
    oauth.refreshBody(
      settings.clientId,
      refreshToken,
      resource,
      resource === 'graph' ? graphScopeString(settings) : ''
    )
  );
  if (!res.json || !res.json.access_token) {
    throw new Error(apiMessage(res.status, res.text || ''));
  }
  rememberToken(resource, res.json, settings);
  return cache[resource];
}

function exchangeScopeString(settings) {
  if (settings && settings.exchangeScopes) return 'offline_access ' + settings.exchangeScopes;
  return oauth.EXCHANGE_SCOPES;
}

/**
 * Sign-in asks for the Graph scopes this tenant's setup actually granted, so a
 * scope the tenant does not publish is never requested — asking for one fails
 * the whole sign-in. A connection made before the setup recorded them keeps
 * the built-in list, which is why message trace needs the setup run again.
 */
function graphScopeString(settings) {
  if (settings && settings.graphScopes) {
    return 'offline_access openid profile ' + settings.graphScopes;
  }
  return oauth.GRAPH_SCOPES;
}

async function pollDeviceCode(tenant, clientId, scope, label, current) {
  const started = await http.postForm(
    oauth.deviceCodeUrl(tenant),
    oauth.deviceCodeRequest(clientId, scope)
  );
  const code = started.json || {};
  if (!code.device_code) throw new Error(apiMessage(started.status, started.text || ''));
  const verification = oauth.safeVerificationUrl(code.verification_uri);
  emit({
    type: 'device-code',
    resource: label,
    userCode: code.user_code || '',
    verificationUrl: verification,
    message: 'Sign in to ' + label + '. ' + (code.message || 'Enter the code in the browser.'),
  });
  try {
    await shell.openExternal(verification);
  } catch (e) {
    // The code is on screen either way.
  }
  const expires = Date.now() + (Number(code.expires_in) || 900) * 1000;
  let wait = Math.max(Number(code.interval) || 5, 5);
  while (Date.now() < expires) {
    await sleep(wait * 1000, current);
    const polled = await http.postForm(
      oauth.tokenUrl(tenant),
      oauth.devicePollBody(clientId, code.device_code)
    );
    const body = polled.json || {};
    if (polled.status === 200 && body.access_token) {
      emit({ type: 'device-code-done', resource: label });
      return body;
    }
    if (body.error === 'authorization_pending') continue;
    if (body.error === 'slow_down') {
      wait += 5;
      continue;
    }
    if (body.error === 'authorization_declined') throw new Error('The sign-in was declined.');
    if (body.error === 'expired_token') throw new Error('The sign-in code expired. Connect again.');
    throw new Error(body.error_description || body.error || 'Sign-in failed.');
  }
  throw new Error('The sign-in code expired. Connect again.');
}

async function deviceCode(settings, resource, current) {
  const label = resource === 'exchange'
    ? 'Exchange Online'
    : resource === 'ediscovery'
      ? 'Purview eDiscovery download'
      : 'Microsoft Graph';
  const scope = resource === 'exchange'
    ? exchangeScopeString(settings)
    : resource === 'ediscovery'
      ? oauth.EDISCOVERY_DOWNLOAD_SCOPES
      : graphScopeString(settings);
  const body = await pollDeviceCode(settings.tenant, settings.clientId, scope, label, current);
  rememberToken(resource, body, settings);
  return cache[resource];
}

async function requireToken(resource) {
  const hit = cache[resource];
  if (hit && hit.accessToken && hit.expiresAt > Date.now()) return hit.accessToken;
  const settings = readSettings();
  if (!settings.tenant || !settings.clientId) throw new Error('Connect to the tenant first.');
  if (settings.mode === 'secret') {
    if (!settings.secret) throw new Error('Enter a client secret, or switch the connection to sign-in.');
    await fetchClientCredentials(settings, resource);
    return cache[resource].accessToken;
  }
  const refresh = resource === 'exchange'
    ? settings.exchangeRefresh
    : resource === 'ediscovery'
      ? settings.ediscoveryRefresh
      : settings.graphRefresh;
  if (!refresh) {
    if (resource === 'exchange' && (cache.graph || settings.graphRefresh)) {
      throw new Error('Exchange is not connected. Connect again and finish the Exchange sign-in to read or change litigation hold.');
    }
    if (resource === 'ediscovery') {
      throw new Error('Purview eDiscovery download is not signed in.');
    }
    throw new Error('Connect to the tenant first.');
  }
  try {
    await fetchRefresh(settings, resource, refresh);
  } catch (e) {
    throw new Error('The saved sign-in expired. Connect again. ' + e.message);
  }
  return cache[resource].accessToken;
}

async function connect(current) {
  const settings = readSettings();
  oauth.checkConnection(settings);
  const warnings = [];
  if (settings.mode === 'secret') {
    emit({ type: 'status', text: 'Requesting application tokens…' });
    await fetchClientCredentials(settings, 'graph');
    try {
      await fetchClientCredentials(readSettings(), 'exchange');
    } catch (e) {
      warnings.push('Exchange did not issue a token. Litigation hold and the Exchange mailbox list need Exchange.AdminAPI.ManageAsApp. ' + e.message);
    }
  } else {
    emit({ type: 'status', text: 'Sign in to Microsoft Graph…' });
    await deviceCode(settings, 'graph', current);
    emit({ type: 'status', text: 'Sign in to Exchange Online…' });
    try {
      await deviceCode(readSettings(), 'exchange', current);
    } catch (e) {
      warnings.push('Exchange sign-in did not finish. Mailbox list and message export can still use Microsoft Graph. Litigation hold needs Exchange. ' + e.message);
    }
  }
  const status = publicStatus();
  status.warning = warnings.join(' ');
  return status;
}

function connectionKeep(clientId) {
  const current = readSettings();
  const same = Boolean(current.clientId) && current.clientId === clientId;
  return {
    same,
    secret: same ? current.secret : '',
    graphRefresh: same ? current.graphRefresh : '',
    exchangeRefresh: same ? current.exchangeRefresh : '',
    ediscoveryRefresh: same ? current.ediscoveryRefresh : '',
    account: same ? current.account : '',
  };
}

async function complianceAccessToken(settings, current) {
  const scope = oauth.scopesFor('compliance');
  try {
    const body = await pollDeviceCode(settings.tenant, settings.clientId, scope, 'Purview compliance', current);
    return body.access_token || '';
  } catch (e) {
    if (!oauth.complianceScopeRejected(e.message)) throw e;
    emit({ type: 'setup-log', text: 'The app cannot request Purview compliance directly. Signing in through Microsoft Exchange PowerShell instead.' });
    const body = await pollDeviceCode(
      settings.tenant,
      oauth.COMPLIANCE_POWERSHELL_CLIENT_ID,
      scope,
      'Purview compliance',
      current
    );
    return body.access_token || '';
  }
}

async function runServicePrincipal(token, url, anchor, command) {
  try {
    await compliancePost(token, url, anchor, command.body);
    return '';
  } catch (e) {
    if (setupPlan.purviewRoleExists(e.message)) return '';
    const parameters = command.body.CmdletInput.Parameters;
    const appId = parameters.AppId;
    const objectId = parameters.ObjectId || parameters.ServiceId;
    const modes = [];
    if (setupPlan.wantsBothIds(e.message)) modes.push('both');
    else if (setupPlan.wantsServiceId(e.message)) modes.push('service');
    else return 'New-ServicePrincipal did not finish. ' + briefError(e);
    for (let i = 0; i < modes.length; i++) {
      try {
        await compliancePost(token, url, anchor, setupPlan.servicePrincipalBody(appId, objectId, modes[i]));
        return '';
      } catch (retryErr) {
        if (setupPlan.purviewRoleExists(retryErr.message)) return '';
        if (modes[i] === 'service' && setupPlan.wantsBothIds(retryErr.message)) {
          try {
            await compliancePost(token, url, anchor, setupPlan.servicePrincipalBody(appId, objectId, 'both'));
            return '';
          } catch (bothErr) {
            if (setupPlan.purviewRoleExists(bothErr.message)) return '';
            return 'New-ServicePrincipal did not finish. ' + briefError(bothErr);
          }
        }
        return 'New-ServicePrincipal did not finish. ' + briefError(retryErr);
      }
    }
    return 'New-ServicePrincipal did not finish. ' + briefError(e);
  }
}

async function runRoleCommand(token, url, anchor, command) {
  if (command.name === 'New-ServicePrincipal') return runServicePrincipal(token, url, anchor, command);
  try {
    await compliancePost(token, url, anchor, command.body);
    return '';
  } catch (e) {
    if (setupPlan.purviewRoleExists(e.message)) return '';
    if (command.name === 'Add-RoleGroupMember' && setupPlan.roleGroupMissing(e.message)) {
      const member = command.body.CmdletInput.Parameters.Member;
      try {
        await compliancePost(token, url, anchor, setupPlan.roleGroupMemberBody(member, 'eDiscovery Manager'));
        return '';
      } catch (retryErr) {
        if (setupPlan.purviewRoleExists(retryErr.message)) return '';
        return 'Add-RoleGroupMember did not finish. ' + briefError(retryErr);
      }
    }
    return command.name + ' did not finish. ' + briefError(e);
  }
}

/**
 * Grant the Purview eDiscovery Administrator role. The compliance token is not saved.
 * A cmdlet failure is a warning so the export download can still be retried.
 */
async function grantPurviewRoles(current) {
  const settings = readSettings();
  const record = settings.setup;
  if (!record || !record.appId || !record.servicePrincipalId) {
    return ['Purview role setup was skipped because the app registration was not recorded.'];
  }
  const warnings = [];
  emit({ type: 'status', text: 'Sign in to Purview compliance…' });
  emit({ type: 'setup-log', text: 'Signing in to Purview compliance to grant eDiscovery Administrator.' });
  let token = '';
  try {
    token = await complianceAccessToken(settings, current);
  } catch (e) {
    return ['Purview compliance sign-in did not finish. The download will still be tried. ' + briefError(e)];
  }
  if (!token) return ['Purview compliance did not return a token. The download will still be tried.'];
  let userId = '';
  try {
    const me = await graphJson(await requireToken('graph'), 'https://graph.microsoft.com/v1.0/me?$select=id,userPrincipalName');
    const meJson = me.json || {};
    userId = meJson.userPrincipalName || meJson.id || '';
  } catch (e) {
    warnings.push('Could not read the signed-in account for the Purview role. ' + briefError(e));
  }
  const anchor = oauth.anchorMailbox(token, settings.tenant);
  const url = setupPlan.complianceInvokeUrl(settings.tenant);
  const commands = setupPlan.purviewRoleCommands(record.appId, record.servicePrincipalId, userId);
  for (let i = 0; i < commands.length; i++) {
    assertRunning(current);
    emit({ type: 'setup-log', text: 'Running ' + commands[i].name + '…' });
    const warning = await runRoleCommand(token, url, anchor, commands[i]);
    if (warning) warnings.push(warning);
  }
  if (!warnings.length) {
    emit({ type: 'setup-log', text: 'Purview eDiscovery Administrator is recorded for the app and the signed-in account.' });
  }
  return warnings;
}

async function listExchange(token, tenant, anchor, current) {
  const first = 'https://outlook.office365.com/adminapi/beta/' + encodeURIComponent(tenant) + '/InvokeCommand';
  const second = 'https://outlook.office365.com/adminapi/v2.0/' + encodeURIComponent(tenant) + '/Mailbox';
  let page = null;
  let lastError = null;
  for (const url of [first, second]) {
    try {
      page = await exchangePost(token, url, anchor, mailboxes.getMailboxBody());
      lastError = null;
      break;
    } catch (e) {
      lastError = e;
      if (!/404|not found|not supported|cmdlet|InvokeCommand/i.test(e.message)) break;
    }
  }
  if (!page) throw lastError || new Error('Exchange did not return mailboxes.');
  const records = await drainExchange(token, anchor, page, current);
  return mailboxes.normalizeMailboxList(records);
}

async function drainExchange(token, anchor, page, current) {
  const records = [];
  let guard = 0;
  while (page && guard < 500) {
    assertRunning(current);
    records.push.apply(records, mailboxes.recordsFromCommand(page.json));
    if (records.length >= MAX_LIST) break;
    const link = mailboxes.nextLink(page.json);
    if (!link) break;
    let next;
    try {
      next = assertExchangeUrl(link);
    } catch (e) {
      break;
    }
    page = await withRetry(() => http.requestJson({
      method: 'GET',
      url: next,
      timeout: 180000,
      headers: {
        Authorization: 'Bearer ' + token,
        Accept: 'application/json',
        'X-AnchorMailbox': anchor,
        'X-ResponseFormat': 'json',
      },
    }));
    const message = commandError(page.json);
    if (message) throw new Error(message);
    guard++;
  }
  return records;
}

async function listInactive(current) {
  const settings = readSettings();
  const token = await requireToken('exchange');
  const anchor = oauth.anchorMailbox(token, settings.tenant);
  emit({ type: 'status', text: 'Loading inactive mailboxes from Exchange…' });
  const url = 'https://outlook.office365.com/adminapi/beta/' + encodeURIComponent(settings.tenant) + '/InvokeCommand';
  const page = await exchangePost(token, url, anchor, mailboxes.getMailboxBody({
    InactiveMailboxOnly: true,
    ResultSize: 'Unlimited',
  }));
  const records = await drainExchange(token, anchor, page, current);
  const listed = mailboxes.normalizeMailboxList(records);
  for (let i = 0; i < listed.length; i++) listed[i].inactive = true;
  return listed;
}

async function listGraph(token, current) {
  let url = 'https://graph.microsoft.com/v1.0/users?$select=id,displayName,mail,userPrincipalName,accountEnabled,userType&$top=999';
  const records = [];
  let guard = 0;
  while (url && guard < 500) {
    assertRunning(current);
    const page = await graphJson(token, url);
    const value = (page.json && page.json.value) || [];
    for (let i = 0; i < value.length; i++) {
      if (value[i] && value[i].mail) records.push(value[i]);
    }
    if (records.length >= MAX_LIST) break;
    url = page.json && page.json['@odata.nextLink'] ? assertGraphUrl(page.json['@odata.nextLink']) : '';
    guard++;
  }
  return mailboxes.normalizeMailboxList(records);
}

async function listMailboxes(current) {
  const settings = readSettings();
  let exchangeError = '';
  try {
    const token = await requireToken('exchange');
    const anchor = oauth.anchorMailbox(token, settings.tenant);
    emit({ type: 'status', text: 'Loading mailboxes from Exchange…' });
    const listed = await listExchange(token, settings.tenant, anchor, current);
    return { mailboxes: listed, warning: '' };
  } catch (e) {
    exchangeError = e.message;
  }
  emit({ type: 'status', text: 'Loading users from Microsoft Graph…' });
  const token = await requireToken('graph');
  const listed = await listGraph(token, current);
  const warning = 'Litigation hold status is not in this list. ' + exchangeError;
  return { mailboxes: listed, warning };
}

async function readMailbox(token, tenant, anchor, email) {
  const url = 'https://outlook.office365.com/adminapi/beta/' + encodeURIComponent(tenant) + '/InvokeCommand';
  const page = await exchangePost(token, url, anchor, mailboxes.getMailboxBody({ Identity: email }));
  const records = mailboxes.recordsFromCommand(page.json);
  const list = mailboxes.normalizeMailboxList(records);
  return list.length ? list[0] : (records.length ? mailboxes.normalizeMailbox(records[0]) : null);
}

async function setHold(emails, input, current) {
  const settings = readSettings();
  const parameters = mailboxes.holdParameters(input);
  const token = await requireToken('exchange');
  const anchor = oauth.anchorMailbox(token, settings.tenant);
  const url = 'https://outlook.office365.com/adminapi/beta/' + encodeURIComponent(settings.tenant) + '/InvokeCommand';
  const results = [];
  for (let i = 0; i < emails.length; i++) {
    assertRunning(current);
    const email = String(emails[i] || '').trim();
    emit({
      type: 'status',
      text: (parameters.LitigationHoldEnabled ? 'Enabling' : 'Removing') +
        ' litigation hold ' + (i + 1) + ' of ' + emails.length + ' · ' + email,
    });
    try {
      await exchangePost(token, url, anchor, mailboxes.setHoldBody(email, parameters));
      let mailbox = null;
      let verified = false;
      try {
        mailbox = await readMailbox(token, settings.tenant, anchor, email);
        if (mailbox && mailbox.holdEnabled != null) {
          verified = mailbox.holdEnabled === parameters.LitigationHoldEnabled;
          if (!verified) {
            throw new Error('Set-Mailbox was accepted, but ' + email + ' still shows litigation hold ' +
              (mailbox.holdEnabled ? 'on' : 'off') + '.');
          }
        }
      } catch (e) {
        if (e.message.indexOf('still shows litigation hold') !== -1) throw e;
        mailbox = null;
      }
      results.push({ email, ok: true, verified, mailbox });
    } catch (e) {
      results.push({ email, ok: false, error: e.message });
    }
  }
  return results;
}

async function graphPages(token, url, current) {
  const rows = [];
  let next = url;
  while (next) {
    assertRunning(current);
    const page = await graphJson(token, next);
    const value = (page.json && page.json.value) || [];
    for (let i = 0; i < value.length; i++) rows.push(value[i]);
    next = page.json && page.json['@odata.nextLink'] ? assertGraphUrl(page.json['@odata.nextLink']) : '';
  }
  return rows;
}

async function listFolders(token, userId, current) {
  const byId = new Map();
  const root = 'https://graph.microsoft.com/v1.0/users/' + encodeURIComponent(userId) + '/mailFolders';
  const top = await graphPages(
    token,
    root + '?includeHiddenFolders=true&$top=100&$select=id,displayName,parentFolderId',
    current
  );
  for (let i = 0; i < top.length; i++) if (top[i] && top[i].id) byId.set(top[i].id, top[i]);
  for (let i = 0; i < eml.RECOVERABLE_FOLDERS.length; i++) {
    const name = eml.RECOVERABLE_FOLDERS[i];
    try {
      const one = await graphJson(token, root + '/' + name + '?$select=id,displayName,parentFolderId');
      if (one.json && one.json.id && !byId.has(one.json.id)) byId.set(one.json.id, one.json);
    } catch (e) {
      // This token cannot see that hidden folder.
    }
  }
  const pending = Array.from(byId.keys());
  const walked = new Set();
  while (pending.length) {
    const id = pending.pop();
    if (walked.has(id)) continue;
    walked.add(id);
    let children = [];
    try {
      children = await graphPages(
        token,
        root + '/' + encodeURIComponent(id) + '/childFolders?$top=100&$select=id,displayName,parentFolderId',
        current
      );
    } catch (e) {
      children = [];
    }
    for (let i = 0; i < children.length; i++) {
      const folder = children[i];
      if (folder && folder.id && !byId.has(folder.id)) {
        byId.set(folder.id, folder);
        pending.push(folder.id);
      }
    }
  }
  return byId;
}

function fromAddress(message) {
  const from = message && message.from && message.from.emailAddress;
  return from ? String(from.address || from.name || '') : '';
}

async function exportOneEml(token, box, filePath, current) {
  const userId = box.email;
  emit({ type: 'status', text: 'Reading folders · ' + box.email });
  const byId = await listFolders(token, userId, current);
  const zip = new ZipWriter(filePath);
  const used = new Set();
  const manifest = [];
  const notes = [];
  let count = 0;
  try {
    const folders = Array.from(byId.values());
    for (let f = 0; f < folders.length; f++) {
      assertRunning(current);
      const folder = folders[f];
      const folderNames = eml.folderPath(folder, byId);
      const label = folderNames.join(' / ') || folder.displayName || 'Folder';
      let url = 'https://graph.microsoft.com/v1.0/users/' + encodeURIComponent(userId) +
        '/mailFolders/' + encodeURIComponent(folder.id) +
        '/messages?$top=50&$select=id,subject,receivedDateTime,internetMessageId,from';
      while (url) {
        assertRunning(current);
        let page;
        try {
          page = await graphJson(token, url);
        } catch (e) {
          notes.push(label + ': ' + e.message);
          break;
        }
        const messages = (page.json && page.json.value) || [];
        for (let m = 0; m < messages.length; m++) {
          assertRunning(current);
          const message = messages[m];
          if (!message || !message.id) continue;
          const mimeUrl = 'https://graph.microsoft.com/v1.0/users/' + encodeURIComponent(userId) +
            '/messages/' + encodeURIComponent(message.id) + '/$value';
          let mime;
          try {
            mime = await http.requestBufferFollow({
              url: mimeUrl,
              timeout: 180000,
              maxBytes: MAX_EML_BYTES,
              headers: { Authorization: 'Bearer ' + token, Accept: 'message/rfc822' },
            });
          } catch (e) {
            if (e.code === 'ETOOBIG') {
              notes.push(label + ' / ' + (message.subject || message.id) + ': larger than 100 MB, left out of the zip.');
            } else {
              notes.push(label + ' / ' + (message.subject || message.id) + ': ' + e.message);
            }
            continue;
          }
          if (mime.status < 200 || mime.status >= 300) {
            notes.push(label + ' / ' + (message.subject || message.id) + ': ' + apiMessage(mime.status, mime.body.toString('utf8')));
            continue;
          }
          const contentType = String(mime.headers['content-type'] || '');
          if (contentType.indexOf('json') !== -1) {
            notes.push(label + ' / ' + (message.subject || message.id) + ': ' + apiMessage(mime.status, mime.body.toString('utf8')));
            continue;
          }
          const entry = eml.emlEntryName(box.email, folderNames, message, used);
          await zip.add(entry, mime.body);
          count++;
          manifest.push([
            box.email,
            folderNames.join('/'),
            message.subject || '',
            fromAddress(message),
            message.receivedDateTime || '',
            message.internetMessageId || '',
            message.id,
            entry,
            String(mime.body.length),
          ]);
          if (count % 25 === 0) emit({ type: 'status', text: box.email + ' · ' + count + ' messages · ' + label });
        }
        url = page.json && page.json['@odata.nextLink'] ? assertGraphUrl(page.json['@odata.nextLink']) : '';
      }
    }
    await zip.add('manifest.csv', toCsv(
      ['Mailbox', 'Folder', 'Subject', 'From', 'Received (UTC)', 'Internet message id', 'Graph id', 'File', 'Bytes'],
      manifest
    ));
    if (notes.length) await zip.add('NOTES.txt', notes.join('\r\n') + '\r\n');
    await zip.close();
  } catch (e) {
    try { await zip.close(); } catch (closeError) { /* the original error is the one to report */ }
    try { fs.unlinkSync(filePath); } catch (unlinkError) { /* nothing was written */ }
    throw e;
  }
  return { filePath, count, skipped: notes.length };
}

async function exportEml(boxes, current) {
  const token = await requireToken('graph');
  const win = browserWindow();
  if (!win) throw new Error('No window.');
  const targets = [];
  if (boxes.length === 1) {
    const save = await dialog.showSaveDialog(win, {
      title: 'Export mailbox as EML zip',
      defaultPath: eml.safeSegment(boxes[0].email, 80) + '.zip',
      filters: [{ name: 'ZIP', extensions: ['zip'] }],
    });
    if (save.canceled || !save.filePath) return { canceled: true };
    targets.push({ box: boxes[0], filePath: save.filePath });
  } else {
    const dir = await dialog.showOpenDialog(win, {
      title: 'Choose a folder for the EML zip files',
      properties: ['openDirectory', 'createDirectory'],
    });
    if (dir.canceled || !dir.filePaths.length) return { canceled: true };
    const used = new Set();
    for (let i = 0; i < boxes.length; i++) {
      let name = eml.safeSegment(boxes[i].email, 80) + '.zip';
      while (used.has(name.toLowerCase())) name = eml.safeSegment(boxes[i].email, 60) + '-' + (i + 1) + '.zip';
      used.add(name.toLowerCase());
      targets.push({ box: boxes[i], filePath: path.join(dir.filePaths[0], name) });
    }
  }
  const results = [];
  for (let i = 0; i < targets.length; i++) {
    assertRunning(current);
    try {
      const written = await exportOneEml(token, targets[i].box, targets[i].filePath, current);
      results.push({ email: targets[i].box.email, ok: true, filePath: written.filePath, count: written.count, skipped: written.skipped });
    } catch (e) {
      results.push({ email: targets[i].box.email, ok: false, error: e.message });
    }
  }
  return { results };
}

function operationLocation(result, caseId) {
  const header = result && result.headers && (result.headers.location || result.headers.Location);
  const fromHeader = pst.operationUrl(Array.isArray(header) ? header[0] : header);
  if (fromHeader) return fromHeader;
  const id = result && result.json && result.json.id;
  if (id && caseId) {
    return 'https://graph.microsoft.com/v1.0/security/cases/ediscoveryCases/' +
      encodeURIComponent(caseId) + '/operations/' + encodeURIComponent(id);
  }
  return '';
}

async function pollOperation(url, current, label) {
  const deadline = Date.now() + 3 * 60 * 60 * 1000;
  while (Date.now() < deadline) {
    assertRunning(current);
    try {
      const token = await requireToken('graph');
      const page = await graphJson(token, url);
      const state = pst.operationState(page.json || {});
      emit({ type: 'status', text: pst.operationStatusText(label, state) });
      if (state.status === 'succeeded' || state.status === 'partiallySucceeded') return page.json || {};
      if (state.status === 'failed') throw new Error(state.error || 'The Purview operation failed.');
    } catch (e) {
      if (current && current.canceled) throw e;
      const message = e && e.message ? e.message : '';
      if (message.indexOf('The Purview operation failed') === 0) throw e;
      if (!hold.holdErrorRetryable(e && e.status, message)) throw e;
      emit({
        type: 'status',
        text: label + ' is running.\nThe last status check could not reach Microsoft. It will be tried again.',
      });
    }
    await sleep(15000, current);
  }
  throw new Error('The Purview operation did not finish within 3 hours. Check the eDiscovery case in Purview.');
}

function tokenAudience(token) {
  const claims = oauth.jwtPayload(token);
  return {
    aud: String(claims.aud || ''),
    appid: String(claims.appid || claims.azp || ''),
    roles: Array.isArray(claims.roles) ? claims.roles : [],
    scp: String(claims.scp || ''),
    credential: String(claims.appidacr || ''),
    version: String(claims.ver || ''),
    identity: String(claims.idtyp || (claims.scp ? 'user' : 'app')),
  };
}

function tokenSummary(token) {
  const info = tokenAudience(token);
  const roles = info.roles.length ? info.roles.join(',') : 'none';
  return 'Token audience ' + (info.aud || 'empty') +
    '. Version ' + (info.version || 'none') +
    '. Identity ' + (info.identity || 'none') +
    '. Roles ' + roles +
    '. Scopes ' + (info.scp || 'none') +
    '. Credential ' + (info.credential || 'none') + '.';
}

function briefError(err) {
  return String(err && err.message || err || 'unknown')
    .replace(/client_secret=[^&\s]+/gi, 'client_secret=[redacted]')
    .replace(/\s+/g, ' ')
    .slice(0, 180);
}

async function alternateDownloadTokens(settings, currentToken) {
  const current = tokenAudience(currentToken);
  const attempts = oauth.ediscoveryCredentialAttempts(settings.clientId, settings.secret);
  const found = [];
  for (let i = 0; i < attempts.length; i++) {
    const attempt = attempts[i];
    const url = attempt.version === 'v1' ? oauth.legacyTokenUrl(settings.tenant) : oauth.tokenUrl(settings.tenant);
    try {
      const res = await http.postForm(url, attempt.body);
      const access = res.json && res.json.access_token;
      if (!access || !oauth.downloadTokenAllows(access)) continue;
      const info = tokenAudience(access);
      if (info.aud === current.aud && info.version === current.version && info.credential === current.credential) continue;
      found.push(access);
    } catch (e) {
      // This audience was refused. The next shape may still be valid.
    }
  }
  return found;
}

async function userDownloadToken(settings) {
  if (!settings || !settings.secret) return { token: '', note: 'No client secret is available for a user download token.' };
  let graph;
  try {
    graph = await requireToken('graph');
  } catch (e) {
    return { token: '', note: 'No Graph sign-in is available for the download.' };
  }
  const scope = oauth.EDISCOVERY_DOWNLOAD_APP_ID + '/eDiscovery.Download.Read';
  let res;
  try {
    res = await http.postForm(
      oauth.tokenUrl(settings.tenant),
      oauth.onBehalfOfBody(settings.clientId, settings.secret, graph, scope)
    );
  } catch (e) {
    return { token: '', note: 'User download token was not issued (' + briefError(e) + ').' };
  }
  const access = res.json && res.json.access_token;
  if (!access || !oauth.downloadTokenAllows(access)) {
    const code = String(res.json && res.json.error || ('HTTP ' + res.status));
    const desc = String(res.json && res.json.error_description || '');
    const aad = (desc.match(/AADSTS\d+/) || [])[0] || '';
    const why = (code + (aad ? ' ' + aad : '')).slice(0, 80);
    const summary = access ? ' ' + tokenSummary(access) : '';
    return { token: '', note: 'User download token was not issued (' + why + ').' + summary };
  }
  return { token: access, note: '' };
}

function removeEmptyDownload(filePath) {
  try {
    if (!fs.existsSync(filePath)) return;
    if (download.keepPartialFile(fs.statSync(filePath).size)) return;
    fs.unlinkSync(filePath);
  } catch (e) {
    // A locked file can be resumed on the next download.
  }
}

async function retryAlternateDownloads(url, dest, failedToken, current, memberNote, resumeAt, shouldStop) {
  const settings = readSettings();
  if (!settings.secret) return false;
  const tokens = await alternateDownloadTokens(settings, failedToken);
  if (!tokens.length) return false;
  let last = null;
  for (let i = 0; i < tokens.length; i++) {
    assertRunning(current);
    try {
      await http.downloadToFile(url.toString(), dest, download.pstDownloadHeaders(url, tokens[i]), resumeAt, shouldStop);
      return true;
    } catch (next) {
      removeEmptyDownload(dest);
      last = next;
    }
  }
  const audiences = tokens.map((item) => {
    const info = tokenAudience(item);
    return (info.aud || 'empty') + ' v' + (info.version || '?');
  }).join(', ');
  const note = memberNote ? ' ' + memberNote : '';
  throw new Error((last && last.message || 'Download failed.') + ' Alternate tokens ' + audiences + '.' + note);
}

let lastDownloadTokenError = '';

/**
 * Microsoft's export download sample uses an application token for the
 * Purview eDiscovery resource. A delegated token can be refused while that
 * application token is accepted.
 */
async function downloadWithAppToken(url, dest, current, resumeAt, shouldStop) {
  const settings = readSettings();
  if (!settings.secret) {
    return { ok: false, note: 'No client secret is available for the application download token.' };
  }
  let note = '';
  try {
    const res = await http.postForm(
      oauth.tokenUrl(settings.tenant),
      oauth.clientCredentialsBody(settings.clientId, settings.secret, 'ediscovery')
    );
    const access = res.json && res.json.access_token;
    if (!access || !oauth.downloadTokenAllows(access)) {
      note = 'The application download token was not issued.';
    } else {
      try {
        await http.downloadToFile(url.toString(), dest, download.pstDownloadHeaders(url, access), resumeAt, shouldStop);
        return { ok: true, note: '' };
      } catch (e) {
        removeEmptyDownload(dest);
        note = 'Application token refused. ' + tokenSummary(access);
      }
    }
  } catch (e) {
    note = 'The application download token was not issued (' + briefError(e) + ').';
  }
  try {
    if (await retryAlternateDownloads(url, dest, '', current, '', resumeAt, shouldStop)) return { ok: true, note: '' };
  } catch (e) {
    note = (note + ' ' + briefError(e)).trim();
  }
  return { ok: false, note: note.slice(0, 300) };
}

async function tryDownloadToken(settings) {
  if (settings && settings.secret) {
    try {
      const got = await fetchClientCredentials(settings, 'ediscovery');
      if (oauth.downloadTokenAllows(got.accessToken)) return got.accessToken;
      const info = tokenAudience(got.accessToken);
      lastDownloadTokenError = 'The app token audience was ' + (info.aud || 'empty') + '. ' + tokenSummary(got.accessToken);
      cache.ediscovery = null;
    } catch (e) {
      cache.ediscovery = null;
      lastDownloadTokenError = String(e.message || '').replace(/client_secret=[^&\s]+/gi, 'client_secret=[redacted]');
    }
  }
  try {
    const token = await requireToken('ediscovery');
    if (oauth.downloadTokenAllows(token)) return token;
    cache.ediscovery = null;
  } catch (e) {
    cache.ediscovery = null;
  }
  return '';
}

async function ediscoveryDownloadToken(current) {
  const settings = readSettings();
  if (!settings.tenant || !settings.clientId) throw new Error('Connect to the tenant first.');
  let token = await tryDownloadToken(settings);
  if (token) return token;
  if (settings.mode === 'secret') {
    throw new Error('The client-secret sign-in cannot download this export until the app has Purview eDiscovery.Download.Read. Connect with an admin sign-in instead.');
  }
  await tenantSetup.ensureDownloadService({
    tenant: settings.tenant,
    clientId: settings.clientId,
    current,
    emit,
    graph: graphJson,
    pollDeviceCode,
    assertRunning,
    sleep,
  });
  token = await tryDownloadToken(readSettings());
  if (token) return token;
  emit({ type: 'status', text: 'Sign in once to allow the Purview export download.' });
  const got = await deviceCode(readSettings(), 'ediscovery', current);
  if (!oauth.downloadTokenAllows(got.accessToken)) {
    throw new Error('The sign-in did not include Purview eDiscovery.Download.Read. The export stays in Purview.');
  }
  return got.accessToken;
}

function downloadFailure(err, token, memberNote, url) {
  const summary = token ? ' ' + tokenSummary(token) : '';
  const note = memberNote ? ' ' + memberNote : '';
  let facts = '';
  try {
    if (url) facts = ' ' + download.safeLinkFacts(url);
  } catch (e) {
    facts = '';
  }
  const wrapped = new Error(String(err && err.message || err) + summary + facts + note);
  wrapped.status = err && err.status;
  return wrapped;
}

/**
 * The download proxy only serves a case member. The account that created the
 * case is added when Purview did not list it. A license or standard-case
 * refusal is reported and the download still runs.
 */
async function ensureExportCaseMember(caseId, current) {
  try {
    assertRunning(current);
    const token = await requireToken('graph');
    const me = await graphJson(token, 'https://graph.microsoft.com/v1.0/me?$select=userPrincipalName,mail');
    const upn = String((me.json && (me.json.userPrincipalName || me.json.mail)) || '').trim();
    let members = [];
    try {
      const listed = await graphJson(token, caseUrl(caseId) + '/caseMembers');
      members = (listed.json && listed.json.value) || [];
    } catch (e) {
      return 'Case members could not be read (' + briefError(e) + ').';
    }
    if (!upn) return 'The signed-in account could not be identified for case membership.';
    if (!pst.caseMemberMissing(members, upn)) return 'The signed-in account is already a member of the export case.';
    await graphJson(token, caseUrl(caseId) + '/caseMembers', {
      method: 'POST',
      body: { recipientType: 'user', smtpAddress: upn },
    });
    emit({ type: 'status', text: 'Added the signed-in account as a member of the export case.' });
    return 'The signed-in account was added as a member of the export case.';
  } catch (e) {
    const note = 'The signed-in account could not be added to the export case (' + briefError(e) + ').';
    emit({ type: 'status', text: note });
    return note;
  }
}

async function savePstFiles(files, directory, caseName, current, memberNote) {
  if (!files.length) {
    throw new Error('The export finished without download links. Open the case "' + caseName + '" in Purview.');
  }
  const folder = path.join(directory, eml.safeSegment(caseName, 80));
  fs.mkdirSync(folder, { recursive: true });
  const used = new Set();
  const saved = [];
  const summary = pst.packageSummary(files);
  let proxyToken = '';
  let proxyIsGraph = false;
  const stop = () => Boolean(current && current.canceled);
  emit({
    type: 'status',
    text: 'Package is ' + summary + '.',
    packageSize: summary,
  });
  async function headersFor(url) {
    if (linkCarriesSas(url)) return {};
    if (!download.isEdiscoveryProxy(url.hostname)) {
      return download.pstDownloadHeaders(url, await requireToken('graph'));
    }
    try {
      proxyToken = await requireToken('ediscovery');
      proxyIsGraph = false;
    } catch (e) {
      proxyToken = await requireToken('graph');
      proxyIsGraph = true;
    }
    return download.pstDownloadHeaders(url, proxyToken);
  }
  for (let i = 0; i < files.length; i++) {
    assertRunning(current);
    const name = pst.safeDownloadName(files[i].fileName, used);
    const dest = path.join(folder, name);
    let resumeAt = 0;
    try {
      if (fs.existsSync(dest) && download.zipFileComplete(dest)) {
        emit({ type: 'status', text: 'Already saved ' + name });
        saved.push(dest);
        continue;
      }
      if (fs.existsSync(dest)) resumeAt = fs.statSync(dest).size;
    } catch (e) {
      resumeAt = 0;
    }
    const action = resumeAt > 0 ? 'Resuming ' + name + ' from ' + resumeAt + ' bytes' : 'Downloading ' + name;
    emit({
      type: 'status',
      text: action + ' (' + (i + 1) + ' of ' + files.length + ', package ' + summary + ')',
      packageSize: summary,
    });
    const url = assertDownloadUrl(files[i].downloadUrl);
    const headers = await headersFor(url);
    try {
      await http.downloadToFile(url.toString(), dest, headers, resumeAt, stop);
    } catch (e) {
      if (e.code === 'canceled' || stop()) throw new Error('Canceled.');
      let kept = 0;
      try {
        if (fs.existsSync(dest)) kept = fs.statSync(dest).size;
      } catch (statErr) {
        kept = resumeAt;
      }
      const resumeNote = () => ' Saved ' + kept + ' bytes of ' + name + '. Run the download again to resume.';
      const networkDrop = !e.status && e.code !== 'signin';
      if (networkDrop && download.keepPartialFile(kept)) {
        throw new Error(e.message + resumeNote());
      }
      removeEmptyDownload(dest);
      let failure = e;
      let tokenUsed = proxyToken;
      const onProxy = download.isEdiscoveryProxy(url.hostname);
      if (onProxy && (failure.status === 401 || failure.status === 403)) {
        cache.ediscovery = null;
        proxyToken = '';
        try {
          const fresh = await headersFor(url);
          tokenUsed = proxyToken;
          await http.downloadToFile(url.toString(), dest, fresh, kept, stop);
          saved.push(dest);
          continue;
        } catch (retryErr) {
          try {
            if (fs.existsSync(dest)) kept = fs.statSync(dest).size;
          } catch (statErr) {
            kept = kept;
          }
          if (!retryErr.status && retryErr.code !== 'signin' && download.keepPartialFile(kept)) {
            throw new Error(retryErr.message + resumeNote());
          }
          removeEmptyDownload(dest);
          failure = retryErr;
        }
      }
      const proxyRejected = onProxy && proxyIsGraph &&
        (download.isSignInFailure(failure) || failure.status === 401 || failure.status === 403);
      if (proxyRejected) {
        proxyToken = await ediscoveryDownloadToken(current);
        proxyIsGraph = false;
        tokenUsed = proxyToken;
        try {
          await http.downloadToFile(url.toString(), dest, download.pstDownloadHeaders(url, proxyToken), kept, stop);
          saved.push(dest);
          continue;
        } catch (err) {
          removeEmptyDownload(dest);
          failure = err;
        }
      }
      if (onProxy && tokenUsed && (failure.status === 401 || failure.status === 403)) {
        const usedInfo = tokenAudience(tokenUsed);
        const usedUser = usedInfo.identity === 'user' || usedInfo.scp.indexOf('eDiscovery.Download.Read') !== -1;
        if (usedUser) {
          const appTry = await downloadWithAppToken(url, dest, current, kept, stop);
          if (appTry.ok) {
            saved.push(dest);
            continue;
          }
          const extra = appTry.note ? ' ' + appTry.note : '';
          throw downloadFailure(failure, tokenUsed, ((memberNote || '') + extra).trim(), url);
        }
        const userToken = await userDownloadToken(readSettings());
        if (userToken.token) {
          try {
            await http.downloadToFile(url.toString(), dest, download.pstDownloadHeaders(url, userToken.token), kept, stop);
            saved.push(dest);
            continue;
          } catch (userErr) {
            removeEmptyDownload(dest);
            failure = userErr;
            tokenUsed = userToken.token;
          }
        } else if (userToken.note) {
          memberNote = ((memberNote || '') + ' ' + userToken.note).trim();
        }
        if (!userToken.token && readSettings().mode !== 'secret') {
          emit({ type: 'status', text: 'Sign in once to allow the Purview export download.' });
          const got = await deviceCode(readSettings(), 'ediscovery', current);
          if (!oauth.downloadTokenAllows(got.accessToken)) {
            throw new Error('The sign-in did not include Purview eDiscovery.Download.Read. ' + (memberNote || ''));
          }
          proxyToken = got.accessToken;
          proxyIsGraph = false;
          tokenUsed = proxyToken;
          try {
            await http.downloadToFile(url.toString(), dest, download.pstDownloadHeaders(url, proxyToken), kept, stop);
            saved.push(dest);
            continue;
          } catch (userErr) {
            removeEmptyDownload(dest);
            failure = userErr;
          }
        }
        if (await retryAlternateDownloads(url, dest, tokenUsed, current, memberNote, kept, stop)) {
          saved.push(dest);
          continue;
        }
        const detail = lastDownloadTokenError ? ' ' + lastDownloadTokenError : '';
        throw downloadFailure(failure, tokenUsed, (memberNote || '') + detail);
      }
      if (headers.Authorization && (failure.status === 401 || failure.status === 403) && !onProxy) {
        await http.downloadToFile(url.toString(), dest, {}, kept, stop);
      } else {
        throw downloadFailure(failure, onProxy ? tokenUsed : '', memberNote);
      }
    }
    saved.push(dest);
  }
  return { folder, files: saved, packageSummary: summary };
}

async function findEdiscoveryCase(displayName) {
  const name = String(displayName || '').trim();
  if (!name || name.length > 200) throw new Error('Choose an eDiscovery case.');
  const filter = "displayName eq '" + name.replace(/'/g, "''") + "'";
  const listed = await graphJson(
    await requireToken('graph'),
    'https://graph.microsoft.com/v1.0/security/cases/ediscoveryCases?$filter=' + encodeURIComponent(filter)
  );
  const value = (listed.json && listed.json.value) || [];
  for (let i = 0; i < value.length; i++) {
    if (value[i] && value[i].displayName === name && value[i].id) return value[i];
  }
  throw new Error('The eDiscovery case "' + name + '" was not found.');
}

function publicOperation(op) {
  const row = op || {};
  const counts = {};
  ['indexedItemCount', 'indexedItemsSize', 'unindexedItemCount', 'unindexedItemsSize', 'mailboxCount'].forEach((key) => {
    if (row[key] == null || row[key] === '') return;
    const number = Number(row[key]);
    if (Number.isFinite(number)) counts[key] = number;
  });
  return {
    action: String(row.action || ''),
    status: String(row.status || ''),
    percent: row.percentProgress == null || row.percentProgress === '' ? null : Number(row.percentProgress),
    created: String(row.createdDateTime || ''),
    completed: String(row.completedDateTime || ''),
    counts,
  };
}

/** Lists collections. It does not start a search, an export, or a download. */
async function listCollectionCases() {
  const rows = await graphPages(
    await requireToken('graph'),
    'https://graph.microsoft.com/v1.0/security/cases/ediscoveryCases?$select=displayName,createdDateTime,status'
  );
  return { cases: hold.collectionList(rows) };
}

/** Reads a case. It does not start a search, an export, or a download. */
async function caseProgress(caseName) {
  const found = await findEdiscoveryCase(caseName);
  const token = await requireToken('graph');
  const listed = await graphJson(token, caseUrl(found.id) + '/operations');
  const rows = (listed.json && listed.json.value) || [];
  const operations = [];
  for (let i = 0; i < rows.length; i++) {
    const item = rows[i];
    if (!item || !item.id) continue;
    const page = await graphJson(
      await requireToken('graph'),
      caseUrl(found.id) + '/operations/' + encodeURIComponent(item.id)
    );
    operations.push(publicOperation(page.json || item));
  }
  return { caseName: found.displayName, operations };
}

async function filesFromCase(caseId) {
  const page = await graphJson(await requireToken('graph'), caseUrl(caseId) + '/operations');
  const ops = (page.json && page.json.value) || [];
  for (let i = ops.length - 1; i >= 0; i--) {
    const op = ops[i];
    if (!op || !op.id) continue;
    if (op.status && op.status !== 'succeeded' && op.status !== 'partiallySucceeded') continue;
    const full = await graphJson(
      await requireToken('graph'),
      caseUrl(caseId) + '/operations/' + encodeURIComponent(op.id)
    );
    const files = pst.exportFiles(full.json);
    if (files.length) return { operation: full.json || {}, files };
  }
  throw new Error('That case has no finished PST download.');
}

async function downloadPstCase(caseName, directory, current) {
  const found = await findEdiscoveryCase(caseName);
  emit({ type: 'status', text: 'Loading the finished export…' });
  const packed = await filesFromCase(found.id);
  let folder = String(directory || '').trim();
  if (!folder) {
    const win = browserWindow();
    if (!win) throw new Error('No window.');
    const dirPick = await dialog.showOpenDialog(win, {
      title: 'Choose a folder for the PST export',
      properties: ['openDirectory', 'createDirectory'],
    });
    if (dirPick.canceled || !dirPick.filePaths.length) return { canceled: true };
    folder = dirPick.filePaths[0];
  } else if (!path.isAbsolute(folder) || !fs.existsSync(folder) || !fs.statSync(folder).isDirectory()) {
    throw new Error('Choose a folder for the PST export.');
  }
  const memberNote = await ensureExportCaseMember(found.id, current);
  const saved = await savePstFiles(packed.files, folder, found.displayName || caseName, current, memberNote);
  const state = pst.operationState(packed.operation);
  return {
    caseName: found.displayName || caseName,
    caseId: found.id,
    folder: saved.folder,
    files: saved.files,
    packageSummary: saved.packageSummary,
    partial: state.status === 'partiallySucceeded',
  };
}

/** Exports indexed search hits from the case's latest search and downloads that package. */
async function exportSearchHits(found, folder, current) {
  const id = found.id;
  emit({ type: 'status', text: 'Starting an export of the search hits for "' + found.displayName + '"…' });
  const searches = await graphPages(
    await requireToken('graph'),
    caseUrl(id) + '/searches',
    current
  );
  const search = searches.length ? searches[searches.length - 1] : null;
  if (!search || !search.id) {
    throw new Error('The case has no search to export. The case is ' + found.displayName + '.');
  }
  const exported = await graphJson(
    await requireToken('graph'),
    caseUrl(id) + '/searches/' + encodeURIComponent(search.id) + '/exportResult',
    {
      method: 'POST',
      body: pst.searchHitExportBody(found.displayName),
      headers: { Prefer: 'include-unknown-enum-members' },
    }
  );
  const location = operationLocation(exported, id);
  if (!location) throw new Error('Purview did not return an export operation. The case is ' + found.displayName + '.');
  const operation = await pollOperation(location, current, 'PST export');
  const files = pst.exportFiles(operation);
  if (!files.length) throw new Error('Purview finished without a PST file. The case is ' + found.displayName + '.');
  const total = pst.packageSize(files);
  if (total.bytes > 1024 * 1024 * 1024) {
    throw new Error(
      'The search-hit package is ' + pst.packageSummary(files) +
      '. That is larger than this collection, so it was not downloaded. The case is ' + found.displayName + '.'
    );
  }
  const memberNote = await ensureExportCaseMember(id, current);
  const saved = await savePstFiles(files, folder, found.displayName, current, memberNote);
  const state = pst.operationState(operation);
  return {
    caseName: found.displayName,
    caseId: id,
    folder: saved.folder,
    files: saved.files,
    packageSummary: saved.packageSummary,
    partial: state.status.toLowerCase() === 'partiallysucceeded',
  };
}

/**
 * Continues a case that was left in Purview. A finished package is downloaded.
 * A package still running is watched. A collection with no package starts the export.
 * hitsOnly starts a new export of indexed search hits and does not download an
 * older package that also included partially indexed items.
 */
async function continuePstCase(caseName, directory, current, options) {
  const found = await findEdiscoveryCase(caseName);
  const folder = await chooseExportFolder(directory);
  if (!folder) return { canceled: true };
  const id = found.id;
  const hitsOnly = Boolean(options && options.hitsOnly);
  emit({ type: 'status', text: 'Checking case "' + found.displayName + '"…' });
  if (hitsOnly) {
    return exportSearchHits(found, folder, current);
  }
  const listed = await graphPages(
    await requireToken('graph'),
    caseUrl(id) + '/operations',
    current
  );
  let runningId = '';
  let finished = null;
  for (let i = listed.length - 1; i >= 0; i--) {
    assertRunning(current);
    const item = listed[i];
    if (!item || !item.id) continue;
    const full = await graphJson(
      await requireToken('graph'),
      caseUrl(id) + '/operations/' + encodeURIComponent(item.id)
    );
    const body = full.json || {};
    const state = pst.operationState(body);
    const status = state.status.toLowerCase();
    const files = pst.exportFiles(body);
    if (files.length && (status === 'succeeded' || status === 'partiallysucceeded')) {
      finished = body;
      break;
    }
    if (!runningId && (status === 'running' || status === 'notstarted' || status === '')) runningId = item.id;
  }
  let operation = finished;
  if (!operation && runningId) {
    operation = await pollOperation(
      caseUrl(id) + '/operations/' + encodeURIComponent(runningId),
      current,
      'PST export'
    );
  }
  let files = pst.exportFiles(operation || {});
  if (!files.length) {
    emit({ type: 'status', text: 'Starting the PST export for "' + found.displayName + '"…' });
    const searches = await graphPages(
      await requireToken('graph'),
      caseUrl(id) + '/searches',
      current
    );
    const search = searches.length ? searches[searches.length - 1] : null;
    if (!search || !search.id) {
      throw new Error('The case has no search to export. The case is ' + found.displayName + '.');
    }
    const exported = await graphJson(
      await requireToken('graph'),
      caseUrl(id) + '/searches/' + encodeURIComponent(search.id) + '/exportResult',
      {
        method: 'POST',
        body: pst.pstExportBody(found.displayName),
        headers: { Prefer: 'include-unknown-enum-members' },
      }
    );
    const location = operationLocation(exported, id);
    if (!location) throw new Error('Purview did not return an export operation. The case is ' + found.displayName + '.');
    operation = await pollOperation(location, current, 'PST export');
    files = pst.exportFiles(operation);
  }
  if (!files.length) throw new Error('Purview finished without a PST file. The case is ' + found.displayName + '.');
  const memberNote = await ensureExportCaseMember(id, current);
  const saved = await savePstFiles(files, folder, found.displayName, current, memberNote);
  const state = pst.operationState(operation);
  return {
    caseName: found.displayName,
    caseId: id,
    folder: saved.folder,
    files: saved.files,
    packageSummary: saved.packageSummary,
    partial: state.status.toLowerCase() === 'partiallysucceeded',
  };
}

async function chooseExportFolder(requested) {
  const folder = String(requested || '').trim();
  if (folder) {
    if (!path.isAbsolute(folder) || !fs.existsSync(folder) || !fs.statSync(folder).isDirectory()) {
      throw new Error('Choose a folder for the PST export.');
    }
    return folder;
  }
  const win = browserWindow();
  if (!win) throw new Error('No window.');
  const dirPick = await dialog.showOpenDialog(win, {
    title: 'Choose a folder for the PST export',
    properties: ['openDirectory', 'createDirectory'],
  });
  if (dirPick.canceled || !dirPick.filePaths.length) return '';
  return dirPick.filePaths[0];
}

function uniqueEmails(values) {
  const out = [];
  const seen = new Set();
  const list = Array.isArray(values) ? values : [];
  for (let i = 0; i < list.length; i++) {
    const email = String(list[i] || '').trim();
    if (!email || email.indexOf('@') === -1) continue;
    const key = email.toLowerCase();
    if (seen.has(key)) continue;
    seen.add(key);
    out.push(email);
  }
  return out;
}

/**
 * Posts the search and starts the collection on a case that already exists.
 * Returns when Purview has accepted that work. The PST download is later.
 */
async function startSubmittedSearch(caseId, caseName, requested, emails, tenantWide, contentQuery, current) {
  emit({ type: 'status', text: 'Submitting the search…' });
  const scopedQuery = pst.withDateRange(contentQuery, requested.dateFrom, requested.dateTo);
  let searchBody = pst.querySearchBody(caseName, scopedQuery, tenantWide ? 'allTenantMailboxes' : 'none');
  let search;
  const searchUrlBase = caseUrl(caseId) + '/searches';
  try {
    search = await graphJson(await requireToken('graph'), searchUrlBase, { method: 'POST', body: searchBody });
  } catch (e) {
    const scopeRejected = hold.holdIsUnsupported(e.message) ||
      /dataSourceScopes|allTenantMailboxes|not implemented|NotImplemented/i.test(e.message);
    if (!tenantWide || !scopeRejected) throw e;
    emit({ type: 'status', text: 'This tenant cannot search every mailbox at once. Adding each mailbox…' });
    searchBody = pst.querySearchBody(caseName, scopedQuery, 'none');
    search = await graphJson(await requireToken('graph'), searchUrlBase, { method: 'POST', body: searchBody });
    requested.fallbackMailboxes = true;
  }
  const searchId = search.json && search.json.id;
  if (!searchId) throw new Error('Purview did not return a search id. The case is ' + caseName + '.');
  const searchUrl = searchUrlBase + '/' + encodeURIComponent(searchId);
  if (!tenantWide || requested.fallbackMailboxes) await addSearchMailboxes(searchUrl, emails, current);
  emit({ type: 'status', text: 'Starting the collection for "' + caseName + '"…' });
  const estimate = await graphJson(
    await requireToken('graph'),
    searchUrl + '/estimateStatistics',
    { method: 'POST', body: {} }
  );
  if (!operationLocation(estimate, caseId)) {
    throw new Error('Purview did not return a collection operation. The case is ' + caseName + '.');
  }
  emit({
    type: 'status',
    text: 'Search submitted. Case "' + caseName + '" is in Purview. The collection has started.',
  });
  return { caseName, caseId, searchId, submitted: true };
}

/**
 * Creates the Purview case and search, and starts the collection.
 * A case name that already has a search is left as it is.
 */
async function submitSearch(spec, current) {
  const requested = spec || {};
  const emails = uniqueEmails(requested.emails);
  const tenantWide = requested.scope === 'allTenantMailboxes';
  const contentQuery = String(requested.contentQuery || '').trim();
  if (!contentQuery) throw new Error('Enter a search query.');
  if (!tenantWide && !emails.length) throw new Error('Select at least one mailbox.');
  const stamp = new Date().toISOString().replace(/[-:]/g, '').replace(/\.\d{3}Z$/, 'Z');
  const caseName = String(requested.caseName || ('Rubix Forensics search ' + stamp)).slice(0, 200);
  let existing = null;
  if (requested.caseName) {
    try {
      existing = await findEdiscoveryCase(caseName);
    } catch (e) {
      if (String(e.message).indexOf('was not found') === -1) throw e;
    }
  }
  if (existing) {
    const searches = await graphPages(
      await requireToken('graph'),
      caseUrl(existing.id) + '/searches',
      current
    );
    const search = searches.filter((item) => item && item.id).pop();
    if (search) {
      emit({
        type: 'status',
        text: 'Case "' + existing.displayName + '" is already in Purview. The search was not submitted again.',
      });
      return {
        caseName: existing.displayName,
        caseId: existing.id,
        searchId: search.id,
        already: true,
        submitted: true,
      };
    }
    try {
      return await startSubmittedSearch(
        existing.id, existing.displayName, requested, emails, tenantWide, contentQuery, current
      );
    } catch (err) {
      if (String(err.message).indexOf(existing.displayName) !== -1) throw err;
      throw new Error(err.message + ' The eDiscovery case "' + existing.displayName + '" was left in Purview.');
    }
  }
  emit({ type: 'status', text: 'Creating eDiscovery case…' });
  const created = await graphJson(await requireToken('graph'), 'https://graph.microsoft.com/v1.0/security/cases/ediscoveryCases', {
    method: 'POST',
    body: pst.caseBody(caseName),
  });
  const caseId = created.json && created.json.id;
  if (!caseId) throw new Error('Purview did not return an eDiscovery case id.');
  try {
    return await startSubmittedSearch(caseId, caseName, requested, emails, tenantWide, contentQuery, current);
  } catch (e) {
    if (String(e.message).indexOf(caseName) !== -1) throw e;
    throw new Error(e.message + ' The eDiscovery case "' + caseName + '" was left in Purview.');
  }
}

async function addSearchMailboxes(searchUrl, emails, current) {
  for (let i = 0; i < emails.length; i++) {
    assertRunning(current);
    emit({ type: 'status', text: 'Adding mailbox ' + (i + 1) + ' of ' + emails.length + ' · ' + emails[i] });
    await graphJson(
      await requireToken('graph'),
      searchUrl + '/additionalSources',
      { method: 'POST', body: pst.additionalMailboxSource(emails[i]) }
    );
  }
}

async function runPstExport(spec, current) {
  const requested = spec || {};
  const emails = uniqueEmails(requested.emails);
  const tenantWide = requested.scope === 'allTenantMailboxes';
  const contentQuery = String(requested.contentQuery || '').trim();
  if (!tenantWide && !emails.length) throw new Error('Select at least one mailbox.');
  if (tenantWide && !contentQuery) throw new Error('Enter a search query.');
  const folder = await chooseExportFolder(requested.folder);
  if (!folder) return { canceled: true };
  const token = await requireToken('graph');
  const stamp = new Date().toISOString().replace(/[-:]/g, '').replace(/\.\d{3}Z$/, 'Z');
  const caseName = String(requested.caseName || (pst.CASE_PREFIX + ' ' + stamp)).slice(0, 200);
  emit({ type: 'status', text: 'Creating eDiscovery case…' });
  const created = await graphJson(token, 'https://graph.microsoft.com/v1.0/security/cases/ediscoveryCases', {
    method: 'POST',
    body: pst.caseBody(caseName),
  });
  const caseId = created.json && created.json.id;
  if (!caseId) throw new Error('Purview did not return an eDiscovery case id.');
  try {
  emit({ type: 'status', text: 'Creating the collection…' });
  // A date range narrows whatever was asked for. With no range and no query
  // this stays blank, which is how a collection takes the whole mailbox.
  const scopedQuery = pst.withDateRange(contentQuery, requested.dateFrom, requested.dateTo);
  let searchBody = scopedQuery
    ? pst.querySearchBody(caseName, scopedQuery, tenantWide ? 'allTenantMailboxes' : 'none')
    : pst.searchBody(caseName);
  let search;
  try {
    search = await graphJson(
      await requireToken('graph'),
      'https://graph.microsoft.com/v1.0/security/cases/ediscoveryCases/' + encodeURIComponent(caseId) + '/searches',
      { method: 'POST', body: searchBody }
    );
  } catch (e) {
    const scopeRejected = hold.holdIsUnsupported(e.message) ||
      /dataSourceScopes|allTenantMailboxes|not implemented|NotImplemented/i.test(e.message);
    if (!tenantWide || !scopeRejected) throw e;
    emit({ type: 'status', text: 'This tenant cannot search every mailbox at once. Adding each mailbox…' });
    searchBody = pst.querySearchBody(caseName, scopedQuery, 'none');
    search = await graphJson(
      await requireToken('graph'),
      'https://graph.microsoft.com/v1.0/security/cases/ediscoveryCases/' + encodeURIComponent(caseId) + '/searches',
      { method: 'POST', body: searchBody }
    );
    requested.fallbackMailboxes = true;
  }
  const searchId = search.json && search.json.id;
  if (!searchId) throw new Error('Purview did not return a search id. The case is ' + caseName + '.');
  const searchUrl = 'https://graph.microsoft.com/v1.0/security/cases/ediscoveryCases/' +
    encodeURIComponent(caseId) + '/searches/' + encodeURIComponent(searchId);
  if (!tenantWide || requested.fallbackMailboxes) await addSearchMailboxes(searchUrl, emails, current);
  const caseUrl = 'https://graph.microsoft.com/v1.0/security/cases/ediscoveryCases/' + encodeURIComponent(caseId);
  const estimate = await graphJson(
    await requireToken('graph'),
    caseUrl + '/searches/' + encodeURIComponent(searchId) + '/estimateStatistics',
    { method: 'POST', body: {} }
  );
  const estimateLocation = operationLocation(estimate, caseId);
  if (!estimateLocation) throw new Error('Purview did not return a collection operation. The case is ' + caseName + '.');
  await pollOperation(estimateLocation, current, 'Collection');
  const exported = await graphJson(
    await requireToken('graph'),
    caseUrl + '/searches/' + encodeURIComponent(searchId) + '/exportResult',
    {
      method: 'POST',
      body: pst.pstExportBody(caseName),
      headers: { Prefer: 'include-unknown-enum-members' },
    }
  );
  const exportLocation = operationLocation(exported, caseId);
  if (!exportLocation) throw new Error('Purview did not return an export operation. The case is ' + caseName + '.');
  const operation = await pollOperation(exportLocation, current, 'PST export');
  const files = pst.exportFiles(operation);
  const memberNote = await ensureExportCaseMember(caseId, current);
  const saved = await savePstFiles(files, folder, caseName, current, memberNote);
  const state = pst.operationState(operation);
  return {
    caseName,
    caseId,
    folder: saved.folder,
    files: saved.files,
    packageSummary: saved.packageSummary,
    partial: state.status === 'partiallySucceeded',
  };
  } catch (e) {
    if (String(e.message).indexOf(caseName) !== -1) throw e;
    throw new Error(e.message + ' The eDiscovery case "' + caseName + '" was left in Purview.');
  }
}

function holdSourceAlready(message) {
  return /already exist|already added|conflict|duplicate/i.test(String(message || ''));
}

function delay(ms, current) {
  let timer;
  let beat;
  const promise = new Promise((resolve, reject) => {
    timer = setTimeout(() => {
      clearInterval(beat);
      resolve('timeout');
    }, ms);
    beat = setInterval(() => {
      if (current && current.canceled) {
        clearTimeout(timer);
        clearInterval(beat);
        reject(new Error('Canceled.'));
      }
    }, 250);
  });
  return {
    promise,
    cancel() {
      clearTimeout(timer);
      clearInterval(beat);
    },
  };
}

/**
 * One Purview call for a mailbox. The request stays in the main process.
 * A late response after the timer is ignored here; a later add treats
 * "already on the hold" as placed.
 */
async function postHoldMailbox(sourceUrl, email, current) {
  const gate = { done: false };
  const request = graphJson(await requireToken('graph'), sourceUrl, {
    method: 'POST',
    body: hold.holdMailboxSource(email),
    timeout: 120000,
  }).then(
    () => (gate.done ? 'late' : 'ok'),
    (err) => {
      if (gate.done) return 'late';
      throw err;
    }
  );
  const timer = delay(130000, current);
  try {
    const outcome = await Promise.race([request, timer.promise]);
    gate.done = true;
    timer.cancel();
    if (outcome === 'timeout') {
      return {
        placed: false,
        retryable: true,
        detail: email + ' timed out.',
        message: 'The hold request timed out.',
      };
    }
    return { placed: true, detail: email + ' placed.' };
  } catch (e) {
    gate.done = true;
    timer.cancel();
    if (current && current.canceled) throw e;
    if (holdSourceAlready(e.message)) {
      return { placed: true, detail: email + ' was already on the hold.' };
    }
    const message = briefError(e);
    return {
      placed: false,
      retryable: hold.holdErrorRetryable(e && e.status, message),
      detail: email + ' failed. ' + message,
      message,
    };
  }
}

function batchErrorMessage(body) {
  const err = body && body.error;
  if (!err) return '';
  if (typeof err === 'string') return err;
  const code = err.code ? String(err.code) : '';
  const message = err.message ? String(err.message) : '';
  if (code && message && message.indexOf(code) !== 0) return code + ': ' + message;
  return message || code;
}

/**
 * One Graph $batch of mailbox holds. Each mailbox comes back as its own
 * result. A late response after the timer is ignored and those mailboxes
 * are tried again.
 */
async function postHoldBatch(sourceUrl, emails, current) {
  const body = hold.holdBatchBody(hold.graphBatchPath(sourceUrl), emails);
  const gate = { done: false };
  const request = graphJson(await requireToken('graph'), 'https://graph.microsoft.com/v1.0/$batch', {
    method: 'POST',
    body,
    timeout: 180000,
  }).then(
    (page) => (gate.done ? null : page),
    (err) => {
      if (gate.done) return null;
      throw err;
    }
  );
  const timer = delay(200000, current);
  let page;
  try {
    page = await Promise.race([request, timer.promise]);
  } catch (e) {
    gate.done = true;
    timer.cancel();
    throw e;
  }
  gate.done = true;
  timer.cancel();
  if (page === 'timeout' || !page) {
    return emails.map((email) => ({
      email,
      placed: false,
      retryable: true,
      message: 'The hold request timed out.',
    }));
  }
  const responses = (page.json && page.json.responses) || [];
  const byId = new Map();
  for (let i = 0; i < responses.length; i++) {
    const item = responses[i];
    if (item && item.id != null) byId.set(String(item.id), item);
  }
  return emails.map((email, index) => {
    const item = byId.get(String(index + 1));
    if (!item) {
      return {
        email,
        placed: false,
        retryable: true,
        message: 'Purview did not return a result for this mailbox.',
      };
    }
    const message = batchErrorMessage(item.body);
    const kind = hold.classifyHoldStatus(item.status, message);
    if (kind === 'placed') {
      const already = Number(item.status) === 409 || holdSourceAlready(message);
      return { email, placed: true, detail: email + (already ? ' was already on the hold.' : ' placed.') };
    }
    return {
      email,
      placed: false,
      retryable: kind === 'retry',
      message: message || 'The hold request failed.',
    };
  });
}

/**
 * Mailbox holds go out in one Graph batch, off the window thread. Each
 * mailbox in the batch is reported on its own. A busy mailbox is tried
 * again. If most of a batch is rejected, the next batch is smaller, down
 * to one mailbox at a time.
 */
async function addHoldSources(sourceUrl, emails, label, current) {
  let added = 0;
  let failed = 0;
  let firstError = '';
  let finished = 0;
  let batchSize = Math.min(10, emails.length);
  let narrowed = false;
  const total = emails.length;
  const queue = emails.slice();
  const tries = new Map();
  function report(detail) {
    emit({
      type: 'status',
      text: hold.holdProgressText(label, {
        finished,
        total,
        placed: added,
        failed,
        detail,
      }),
    });
  }
  report('Sending mailbox holds in batches of ' + batchSize + '.');
  while (queue.length) {
    assertRunning(current);
    const size = narrowed ? 1 : Math.min(batchSize, queue.length);
    const chunk = queue.splice(0, size);
    report('Sending ' + chunk.length + ' mailbox hold' + (chunk.length === 1 ? '' : 's') + '.');
    let outcomes;
    try {
      outcomes = size === 1
        ? [Object.assign({ email: chunk[0] }, await postHoldMailbox(sourceUrl, chunk[0], current))]
        : await postHoldBatch(sourceUrl, chunk, current);
    } catch (e) {
      if (current && current.canceled) throw e;
      const message = briefError(e);
      outcomes = chunk.map((email) => ({
        email,
        placed: false,
        retryable: hold.holdErrorRetryable(e && e.status, message),
        message,
      }));
    }
    let placedNow = 0;
    let retries = 0;
    for (let i = 0; i < outcomes.length; i++) {
      const outcome = outcomes[i];
      const email = outcome.email || chunk[i];
      if (outcome.placed) {
        added++;
        finished++;
        placedNow++;
        report(outcome.detail || (email + ' placed.'));
        continue;
      }
      const count = (tries.get(email) || 0) + 1;
      tries.set(email, count);
      if (outcome.retryable && count < 3) {
        queue.push(email);
        retries++;
        report(email + ' will be tried again. Purview was still applying the hold.');
        continue;
      }
      failed++;
      finished++;
      if (!firstError) firstError = outcome.message || 'The hold request failed.';
      report(outcome.detail || (email + ' failed. ' + (outcome.message || '')));
    }
    if (!narrowed && retries === 0 && size > 1 && size === batchSize && batchSize < 20) {
      batchSize = Math.min(20, batchSize * 2);
      report('The last batch was accepted, so the next batch is ' + batchSize + ' mailboxes.');
    } else if (!narrowed && size > 1 && retries > placedNow) {
      batchSize = Math.max(1, Math.floor(size / 2));
      if (batchSize === 1) {
        narrowed = true;
        report('Bulk adds were rejected, so this hold continues one mailbox at a time.');
      } else {
        report('Bulk adds were partly rejected, so the next batch is ' + batchSize + ' mailboxes.');
      }
      await sleep(15000, current);
    }
  }
  return { added, failed, firstError };
}

async function pollLegalHold(caseId, holdId, current, waitMs) {
  const url = caseUrl(caseId) + '/legalHolds/' + encodeURIComponent(holdId);
  const wait = Number(waitMs);
  const deadline = Date.now() + (Number.isFinite(wait) && wait >= 0 ? wait : 10 * 60 * 1000);
  let last = {};
  while (Date.now() < deadline) {
    assertRunning(current);
    const page = await graphJson(await requireToken('graph'), url);
    last = page.json || {};
    const verdict = hold.policyVerdict(last.status);
    emit({
      type: 'status',
      text: 'Purview hold "' + (last.displayName || 'hold') + '" is ' + (last.status || 'pending') + '.',
    });
    if (verdict === 'applied' || verdict === 'error') return last;
    await sleep(8000, current);
  }
  return last;
}

function holdErrorText(json) {
  const list = json && json.errors;
  if (!Array.isArray(list)) return '';
  const parts = [];
  for (let i = 0; i < list.length && parts.length < 3; i++) {
    const item = list[i];
    const text = typeof item === 'string' ? item : (item && (item.message || item.code)) || '';
    if (text) parts.push(String(text));
  }
  return parts.join(' ').slice(0, 300);
}

/**
 * One eDiscovery case, one policy per request. A blank query holds the whole
 * mailbox. A query holds matching mail in every mailbox that is added.
 * The case stays in Purview.
 */
async function placeLegalHolds(input, current) {
  const source = input || {};
  const policies = Array.isArray(source.policies) ? source.policies : [];
  if (!policies.length) throw new Error('There is no hold to place.');
  const caseName = hold.matterName(source.name);
  emit({ type: 'status', text: 'Creating the preservation case…' });
  const created = await graphJson(
    await requireToken('graph'),
    'https://graph.microsoft.com/v1.0/security/cases/ediscoveryCases',
    { method: 'POST', body: hold.caseBody(caseName, source.comment) }
  );
  const caseId = created.json && created.json.id;
  if (!caseId) throw new Error('Purview did not return an eDiscovery case id.');
  const root = caseUrl(caseId);
  try {
    const results = [];
    for (let p = 0; p < policies.length; p++) {
      assertRunning(current);
      const policy = policies[p] || {};
      const emails = uniqueEmails(policy.emails);
      if (!emails.length) throw new Error('A hold needs at least one mailbox.');
      if (emails.length > 2000) throw new Error('A hold can list 2000 mailboxes or fewer.');
      const body = hold.legalHoldBody(policy.name, policy.comment || source.comment, policy.contentQuery);
      emit({ type: 'status', text: 'Creating hold "' + body.displayName + '"…' });
      const page = await graphJson(await requireToken('graph'), root + '/legalHolds', {
        method: 'POST',
        body,
      });
      const holdId = page.json && page.json.id;
      if (!holdId) throw new Error('Purview did not return a hold id. The case is "' + caseName + '".');
      const sourceUrl = root + '/legalHolds/' + encodeURIComponent(holdId) + '/userSources';
      const filled = await addHoldSources(sourceUrl, emails, body.displayName, current);
      const added = filled.added;
      const failed = filled.failed;
      const firstError = filled.firstError;
      if (!added) {
        throw new Error((firstError || 'Purview did not accept the mailboxes.') + ' The eDiscovery case "' + caseName + '" was left in Purview.');
      }
      const recorded = await pollLegalHold(caseId, holdId, current);
      const verdict = hold.policyVerdict(recorded.status);
      results.push({
        name: body.displayName,
        holdId,
        added,
        failed,
        query: body.contentQuery || '',
        status: recorded.status || '',
        verified: verdict === 'applied',
        error: verdict === 'error' ? (holdErrorText(recorded) || firstError || 'Purview reported an error applying the hold.') : firstError,
      });
    }
    return { caseName, caseId, results };
  } catch (e) {
    if (String(e.message).indexOf(caseName) !== -1) throw e;
    throw new Error(e.message + ' The eDiscovery case "' + caseName + '" was left in Purview.');
  }
}

async function fillLegalHold(input, current) {
  const posted = input || {};
  const caseName = String(posted.caseName || '').trim();
  const policyName = hold.matterName(posted.policyName);
  const found = await findEdiscoveryCase(caseName);
  const listed = await graphJson(await requireToken('graph'), caseUrl(found.id) + '/legalHolds');
  const policies = (listed.json && listed.json.value) || [];
  let policy = null;
  for (let i = 0; i < policies.length; i++) {
    if (policies[i] && policies[i].displayName === policyName && policies[i].id) policy = policies[i];
  }
  if (!policy) throw new Error('The hold "' + policyName + '" was not found on "' + caseName + '".');
  const rows = await graphPages(
    await requireToken('graph'),
    caseUrl(found.id) + '/legalHolds/' + encodeURIComponent(policy.id) + '/userSources?$select=email',
    current
  );
  const have = new Set();
  for (let i = 0; i < rows.length; i++) {
    const email = String(rows[i] && rows[i].email || '').trim().toLowerCase();
    if (email) have.add(email);
  }
  const emails = uniqueEmails(posted.emails).filter((email) => !have.has(email.toLowerCase()));
  emit({
    type: 'status',
    text: 'Hold "' + policyName + '" already includes ' + have.size + ' mailbox' + (have.size === 1 ? '' : 'es') + '. ' + emails.length + ' left to add.',
  });
  const sourceUrl = caseUrl(found.id) + '/legalHolds/' + encodeURIComponent(policy.id) + '/userSources';
  const filled = emails.length
    ? await addHoldSources(sourceUrl, emails, policyName, current)
    : { added: 0, failed: 0, firstError: '' };
  const recorded = await pollLegalHold(found.id, policy.id, current, posted.waitMs);
  const verdict = hold.policyVerdict(recorded.status);
  return {
    caseName,
    caseId: found.id,
    name: policyName,
    already: have.size,
    added: filled.added,
    failed: filled.failed,
    status: recorded.status || '',
    verified: verdict === 'applied',
    error: verdict === 'error' ? (holdErrorText(recorded) || filled.firstError) : filled.firstError,
  };
}

async function deleteGraph(url) {
  try {
    await graphJson(await requireToken('graph'), url, { method: 'DELETE', timeout: 120000 });
    return true;
  } catch (e) {
    if (e && e.status === 404) return false;
    throw e;
  }
}

/**
 * Releases Purview eDiscovery holds by deleting the hold policies.
 * Mail stays in the mailboxes. Exchange litigation hold is not changed.
 * Only cases named Rubix Forensics can be released here.
 */
async function releasePreservation(input, current) {
  const source = input || {};
  let targets = [];
  if (source.allRubix) {
    emit({ type: 'status', text: 'Listing Rubix Forensics eDiscovery cases…' });
    const rows = await graphPages(
      await requireToken('graph'),
      'https://graph.microsoft.com/v1.0/security/cases/ediscoveryCases?$select=id,displayName',
      current
    );
    for (let i = 0; i < rows.length; i++) {
      const row = rows[i];
      if (row && row.id && hold.isRubixCaseName(row.displayName)) targets.push(row);
    }
    if (!targets.length) throw new Error('No Rubix Forensics eDiscovery cases were found.');
  } else {
    const caseName = hold.matterName(source.caseName);
    if (!hold.isRubixCaseName(caseName)) {
      throw new Error('Release only removes a case named Rubix Forensics.');
    }
    targets = [await findEdiscoveryCase(caseName)];
  }
  const results = [];
  for (let i = 0; i < targets.length; i++) {
    assertRunning(current);
    const found = targets[i];
    const listed = await graphJson(
      await requireToken('graph'),
      caseUrl(found.id) + '/legalHolds?$select=id,displayName'
    );
    const policies = (listed.json && listed.json.value) || [];
    const released = [];
    for (let p = 0; p < policies.length; p++) {
      assertRunning(current);
      const policy = policies[p];
      if (!policy || !policy.id) continue;
      const label = policy.displayName || policy.id;
      emit({
        type: 'status',
        text: 'Releasing hold "' + label + '" on "' + found.displayName + '"…',
      });
      await deleteGraph(caseUrl(found.id) + '/legalHolds/' + encodeURIComponent(policy.id));
      released.push(label);
    }
    let deleted = false;
    if (source.deleteCase) {
      emit({ type: 'status', text: 'Deleting case "' + found.displayName + '"…' });
      deleted = await deleteGraph(caseUrl(found.id));
    }
    results.push({
      caseName: found.displayName,
      holds: released,
      deleted,
    });
  }
  return { results };
}

/**
 * Deletes one collection case. A case that still has a preservation hold is
 * refused, so releasing holds stays on the Mailboxes screen.
 */
async function deleteCollectionCase(caseName, current) {
  const name = String(caseName || '').trim();
  if (!name) throw new Error('Choose an eDiscovery case.');
  const found = await findEdiscoveryCase(name);
  assertRunning(current);
  const listed = await graphJson(
    await requireToken('graph'),
    caseUrl(found.id) + '/legalHolds?$select=id,displayName'
  );
  const policies = (listed.json && listed.json.value) || [];
  if (policies.length) {
    throw new Error('Case "' + found.displayName + '" still has a preservation hold. Release that hold before deleting the case.');
  }
  emit({ type: 'status', text: 'Deleting case "' + found.displayName + '"…' });
  const deleted = await deleteGraph(caseUrl(found.id));
  if (!deleted) throw new Error('Case "' + found.displayName + '" was already gone.');
  emit({ type: 'status', text: 'Deleted case "' + found.displayName + '".' });
  return { caseName: found.displayName, deleted: true };
}

async function searchTrace(input, current) {
  const query = trace.normalizeQuery(input);
  const windows = trace.traceWindows(query.start, query.end);
  const seen = new Set();
  const rows = [];
  let truncated = false;
  for (let w = 0; w < windows.length; w++) {
    assertRunning(current);
    emit({ type: 'status', text: 'Message trace ' + (w + 1) + ' of ' + windows.length + '…' });
    let url = trace.traceUrl(trace.traceFilter(windows[w], query), 1000);
    while (url) {
      assertRunning(current);
      const token = await requireToken('graph');
      let page;
      try {
        page = await graphJson(token, url, { timeout: 120000 });
      } catch (e) {
        throw new Error(trace.traceErrorHint(e.message));
      }
      const value = (page.json && page.json.value) || [];
      for (let i = 0; i < value.length; i++) {
        const row = trace.normalizeTrace(value[i]);
        if (!row || !row.id) continue;
        const key = row.id + '\n' + row.recipient;
        if (seen.has(key)) continue;
        seen.add(key);
        rows.push(row);
        if (rows.length >= MAX_TRACE_ROWS) {
          truncated = true;
          break;
        }
      }
      if (truncated) break;
      url = page.json && page.json['@odata.nextLink'] ? assertGraphUrl(page.json['@odata.nextLink']) : '';
    }
    if (truncated) break;
  }
  rows.sort((a, b) => (a.received < b.received ? 1 : a.received > b.received ? -1 : 0));
  return { rows, truncated, windows: windows.length };
}

async function traceDetail(id, recipient) {
  const url = trace.detailUrl(id, recipient);
  const token = await requireToken('graph');
  let page;
  try {
    page = await graphJson(token, url);
  } catch (e) {
    throw new Error(trace.traceErrorHint(e.message));
  }
  const value = (page.json && page.json.value) || [];
  return value.map(trace.normalizeDetail).filter(Boolean);
}

function caseUrl(caseId) {
  return 'https://graph.microsoft.com/v1.0/security/cases/ediscoveryCases/' + encodeURIComponent(caseId);
}

function pushNote(notes, text) {
  if (notes.length >= 30) {
    notes.overflow = (notes.overflow || 0) + 1;
    return;
  }
  notes.push(text);
}

async function listMemberGroups(email, current) {
  const url = 'https://graph.microsoft.com/v1.0/users/' + encodeURIComponent(email) +
    '/memberOf/microsoft.graph.group?$select=id,displayName,mail,groupTypes&$top=999';
  const token = await requireToken('graph');
  const rows = await graphPages(token, url, current);
  return hold.memberGroups(rows);
}

async function applyHoldIds(caseId, ids, kind, current) {
  const failed = new Map();
  const root = caseUrl(caseId);
  const collection = kind === 'custodian' ? '/custodians' : '/noncustodialDataSources';
  for (let i = 0; i < ids.length; i += 20) {
    assertRunning(current);
    const slice = ids.slice(i, i + 20);
    try {
      await graphJson(await requireToken('graph'), root + collection + '/applyHold', {
        method: 'POST',
        body: hold.applyHoldBody(slice),
      });
    } catch (e) {
      for (let j = 0; j < slice.length; j++) {
        assertRunning(current);
        try {
          await graphJson(
            await requireToken('graph'),
            root + collection + '/' + encodeURIComponent(slice[j]) + '/applyHold',
            { method: 'POST' }
          );
        } catch (oneError) {
          failed.set(slice[j], oneError.message);
        }
      }
    }
  }
  return failed;
}

async function pollHoldStatus(items, current, read) {
  const deadline = Date.now() + 2 * 60 * 60 * 1000;
  const waiting = items.slice();
  while (waiting.length) {
    assertRunning(current);
    for (let i = waiting.length - 1; i >= 0; i--) {
      assertRunning(current);
      const item = waiting[i];
      let status = '';
      try {
        status = await read(item);
      } catch (e) {
        item.readError = e.message;
        item.failures = (item.failures || 0) + 1;
        if (item.failures >= 3) waiting.splice(i, 1);
        continue;
      }
      item.failures = 0;
      item.readError = '';
      item.status = hold.holdVerdict(status);
      if (item.status === 'applied' || item.status === 'partial' || item.status === 'error') {
        waiting.splice(i, 1);
      }
    }
    if (!waiting.length || Date.now() >= deadline) break;
    emit({
      type: 'status',
      text: waiting.length + ' eDiscovery hold' + (waiting.length === 1 ? '' : 's') + ' still applying…',
    });
    await sleep(8000, current);
  }
}

function holdOutcome(item, summary) {
  if (item.applyError) {
    return { email: item.label, kind: item.kind, ok: false, verified: false, status: '', error: item.applyError };
  }
  if (item.status === 'applied') {
    return { email: item.label, kind: item.kind, ok: true, verified: true, status: 'applied', error: '' };
  }
  let error = 'Purview has not confirmed the hold.';
  if (item.status === 'partial') error = 'The hold is only partly applied.';
  else if (item.status === 'error') error = 'Purview reported an error applying the hold.';
  else if (item.status && item.status !== 'unknown') error = 'Purview has not confirmed the hold. Status: ' + item.status + '.';
  if (item.readError) error += ' ' + item.readError;
  if (summary) error += ' ' + summary;
  return {
    email: item.label,
    kind: item.kind,
    ok: true,
    verified: false,
    status: item.status || 'unknown',
    error,
  };
}

async function placeEdiscoveryHold(input, current) {
  const spec = hold.prepare(input);
  emit({ type: 'status', text: 'Creating eDiscovery case…' });
  const created = await graphJson(
    await requireToken('graph'),
    'https://graph.microsoft.com/v1.0/security/cases/ediscoveryCases',
    { method: 'POST', body: spec.caseBody }
  );
  const caseId = created.json && created.json.id;
  if (!caseId) throw new Error('Purview did not return an eDiscovery case id.');
  const caseName = spec.caseBody.displayName;
  const root = caseUrl(caseId);
  try {
    const notes = [];
    const results = [];
    const custodians = [];
    for (let i = 0; i < spec.custodians.length; i++) {
      assertRunning(current);
      const email = spec.custodians[i].email;
      emit({ type: 'status', text: 'Adding custodian ' + (i + 1) + ' of ' + spec.custodians.length + ' · ' + email });
      let custodianId = '';
      try {
        const page = await graphJson(await requireToken('graph'), root + '/custodians', {
          method: 'POST',
          body: hold.custodianBody(email),
        });
        custodianId = page.json && page.json.id;
      } catch (e) {
        results.push({ email, kind: 'custodian', ok: false, verified: false, status: '', error: e.message });
        continue;
      }
      if (!custodianId) {
        results.push({
          email,
          kind: 'custodian',
          ok: false,
          verified: false,
          status: '',
          error: 'Purview did not return a custodian id.',
        });
        continue;
      }
      const sourceUrl = root + '/custodians/' + encodeURIComponent(custodianId) + '/userSources';
      try {
        await graphJson(await requireToken('graph'), sourceUrl, {
          method: 'POST',
          body: hold.userSourceBody(email),
        });
      } catch (e) {
        try {
          await graphJson(await requireToken('graph'), sourceUrl, {
            method: 'POST',
            body: hold.mailboxOnlyBody(email),
          });
          pushNote(notes, email + ': OneDrive was not added. ' + e.message);
        } catch (mailboxError) {
          results.push({
            email,
            kind: 'custodian',
            ok: false,
            verified: false,
            status: '',
            error: mailboxError.message,
          });
          continue;
        }
      }
      if (spec.includeGroups) {
        try {
          const groups = hold.limitGroups(await listMemberGroups(email, current));
          if (groups.omitted) {
            pushNote(notes, email + ': ' + groups.omitted + ' groups were left off the hold. The first ' + groups.groups.length + ' were added.');
          }
          for (let g = 0; g < groups.groups.length; g++) {
            assertRunning(current);
            const group = groups.groups[g];
            const body = hold.groupSourceBody(group);
            if (!body) continue;
            try {
              await graphJson(
                await requireToken('graph'),
                root + '/custodians/' + encodeURIComponent(custodianId) + '/unifiedGroupSources',
                { method: 'POST', body }
              );
            } catch (e) {
              pushNote(notes, (group.displayName || group.mail || email) + ': ' + e.message);
            }
          }
        } catch (e) {
          pushNote(notes, email + ': Teams and group sites were not listed. ' + hold.groupListHint(e.message));
        }
      }
      custodians.push({ id: custodianId, label: email, kind: 'custodian' });
    }

    const others = [];
    for (let i = 0; i < spec.mailboxes.length; i++) {
      assertRunning(current);
      const box = spec.mailboxes[i];
      emit({
        type: 'status',
        text: 'Adding mailbox ' + (i + 1) + ' of ' + spec.mailboxes.length + ' · ' + box.email,
      });
      try {
        const page = await graphJson(await requireToken('graph'), root + '/noncustodialDataSources', {
          method: 'POST',
          body: hold.noncustodialUserBody(box.email),
        });
        const id = page.json && page.json.id;
        if (!id) throw new Error('Purview did not return a data source id.');
        others.push({ id, label: box.email, kind: box.inactive ? 'inactive' : 'mailbox' });
      } catch (e) {
        results.push({ email: box.email, kind: 'mailbox', ok: false, verified: false, status: '', error: e.message });
      }
    }
    for (let i = 0; i < spec.sites.length; i++) {
      assertRunning(current);
      const site = spec.sites[i];
      emit({ type: 'status', text: 'Adding SharePoint site ' + (i + 1) + ' of ' + spec.sites.length });
      try {
        const page = await graphJson(await requireToken('graph'), root + '/noncustodialDataSources', {
          method: 'POST',
          body: hold.noncustodialSiteBody(site),
        });
        const id = page.json && page.json.id;
        if (!id) throw new Error('Purview did not return a data source id.');
        others.push({ id, label: site, kind: 'site' });
      } catch (e) {
        results.push({ email: site, kind: 'site', ok: false, verified: false, status: '', error: e.message });
      }
    }

    if (!custodians.length && !others.length) {
      const first = results.length ? results[0].error : 'Nothing was placed on hold.';
      throw new Error(first + ' The eDiscovery case "' + caseName + '" was left in Purview.');
    }

    emit({ type: 'status', text: 'Applying the eDiscovery hold…' });
    const custodianFailed = custodians.length
      ? await applyHoldIds(caseId, custodians.map((item) => item.id), 'custodian', current)
      : new Map();
    const otherFailed = others.length
      ? await applyHoldIds(caseId, others.map((item) => item.id), 'noncustodial', current)
      : new Map();
    custodians.forEach((item) => { if (custodianFailed.has(item.id)) item.applyError = custodianFailed.get(item.id); });
    others.forEach((item) => { if (otherFailed.has(item.id)) item.applyError = otherFailed.get(item.id); });

    const pendingCustodians = custodians.filter((item) => !item.applyError);
    const pendingOthers = others.filter((item) => !item.applyError);
    await pollHoldStatus(pendingCustodians, current, async (item) => {
      const page = await graphJson(
        await requireToken('graph'),
        root + '/custodians/' + encodeURIComponent(item.id)
      );
      return page.json && page.json.holdStatus;
    });
    await pollHoldStatus(pendingOthers, current, async (item) => {
      const page = await graphJson(
        await requireToken('graph'),
        root + '/noncustodialDataSources/' + encodeURIComponent(item.id)
      );
      const json = page.json || {};
      return json.holdStatus || (json.dataSource && json.dataSource.holdStatus) || '';
    });

    for (let i = 0; i < custodians.length; i++) {
      const item = custodians[i];
      let summary = '';
      if (!item.applyError && item.status !== 'applied') {
        try {
          const token = await requireToken('graph');
          const base = root + '/custodians/' + encodeURIComponent(item.id);
          const users = await graphPages(token, base + '/userSources?$select=displayName,email,includedSources,holdStatus,siteWebUrl', current);
          const groups = await graphPages(token, base + '/unifiedGroupSources?$select=displayName,includedSources,holdStatus', current);
          summary = hold.locationSummary(users.concat(groups));
        } catch (e) {
          summary = '';
        }
      }
      results.push(holdOutcome(item, summary));
    }
    for (let i = 0; i < others.length; i++) results.push(holdOutcome(others[i], ''));
    if (notes.overflow) notes.push(notes.overflow + ' more locations were skipped.');
    return { caseName, caseId, results, notes: notes.slice() };
  } catch (e) {
    if (String(e.message).indexOf(caseName) !== -1) throw e;
    throw new Error(e.message + ' The eDiscovery case "' + caseName + '" was left in Purview.');
  }
}

function install() {
  ipcMain.handle('tenant:status', () => publicStatus());

  ipcMain.handle('tenant:save', (event, input) => {
    try {
      const current = readSettings();
      const postedSecret = String((input && input.secret) || '');
      const next = oauth.checkConnection({
        tenant: input && input.tenant,
        clientId: input && input.clientId,
        mode: input && input.mode,
        secret: input && input.mode === 'secret'
          ? (postedSecret.trim() || (input.clearSecret ? '' : current.secret))
          : 'unused',
      });
      if (next.mode !== 'secret') next.secret = '';
      else if (!postedSecret.trim()) next.secret = input && input.clearSecret ? '' : current.secret;
      if (next.mode === 'secret' && !next.secret) {
        throw new Error('Enter the client secret, or use sign-in instead.');
      }
      const sameApp = next.tenant === current.tenant && next.clientId === current.clientId && next.mode === current.mode;
      const keptSecret = next.mode === 'secret'
        ? next.secret
        : (input && input.clearSecret ? '' : current.secret);
      const keptSetup = current.setup && current.setup.appId === next.clientId ? current.setup : null;
      writeSettings({
        tenant: next.tenant,
        clientId: next.clientId,
        mode: next.mode,
        secret: keptSecret,
        graphRefresh: sameApp ? current.graphRefresh : '',
        exchangeRefresh: sameApp ? current.exchangeRefresh : '',
        ediscoveryRefresh: sameApp ? current.ediscoveryRefresh : '',
        account: sameApp ? current.account : '',
        exchangeScopes: keptSetup ? current.exchangeScopes : '',
        graphScopes: keptSetup ? current.graphScopes : '',
        setup: keptSetup,
      });
      if (!sameApp || (next.mode === 'secret' && next.secret !== current.secret)) {
        cache.graph = null;
        cache.exchange = null;
        cache.ediscovery = null;
      }
      return { ok: true, status: publicStatus() };
    } catch (e) {
      return { ok: false, error: e.message };
    }
  });

  ipcMain.handle('tenant:connect', async () => {
    let current;
    try {
      current = beginJob();
      const status = await connect(current);
      return { ok: true, status };
    } catch (e) {
      return { ok: false, error: e.message, status: publicStatus() };
    } finally {
      endJob(current);
    }
  });

  ipcMain.handle('tenant:setup', async (event, input) => {
    let current;
    try {
      current = beginJob();
      const result = await tenantSetup.runSetup({
        tenant: input && input.tenant,
        existingSetup: readSettings().setup,
        current,
        emit,
        graph: graphJson,
        pollDeviceCode,
        assertRunning,
        sleep,
        persist: (partial) => {
          const kept = connectionKeep(partial.clientId);
          cache.graph = null;
          cache.exchange = null;
          cache.ediscovery = null;
          writeSettings({
            tenant: partial.tenant,
            clientId: partial.clientId,
            mode: 'device',
            secret: partial.secret || kept.secret,
            graphRefresh: kept.graphRefresh,
            exchangeRefresh: kept.exchangeRefresh,
            ediscoveryRefresh: kept.ediscoveryRefresh,
            account: kept.account,
            exchangeScopes: partial.exchangeScopes,
            graphScopes: partial.graphScopes,
            setup: partial.setup,
          });
        },
      });
      const kept = connectionKeep(result.clientId);
      cache.graph = null;
      cache.exchange = null;
      cache.ediscovery = null;
      writeSettings({
        tenant: result.tenant,
        clientId: result.clientId,
        mode: 'device',
        secret: result.secret || kept.secret,
        graphRefresh: kept.graphRefresh,
        exchangeRefresh: kept.exchangeRefresh,
        ediscoveryRefresh: kept.ediscoveryRefresh,
        account: kept.account,
        exchangeScopes: result.exchangeScopes,
        graphScopes: result.graphScopes,
        setup: result.setup,
      });
      emit({ type: 'setup-log', text: 'App registration saved. Sign in to Microsoft Graph with the new app…' });
      const status = await connect(current);
      const roleWarnings = await grantPurviewRoles(current);
      const notes = result.warnings.concat(status.warning || []).concat(roleWarnings).filter(Boolean);
      if (notes.length) status.warning = notes.join(' ');
      return { ok: true, status };
    } catch (e) {
      return { ok: false, error: e.message, status: publicStatus() };
    } finally {
      endJob(current);
    }
  });

  ipcMain.handle('tenant:remove-setup', async () => {
    let current;
    try {
      current = beginJob();
      const saved = readSettings();
      await tenantSetup.runRemoval({
        tenant: saved.tenant,
        setup: saved.setup,
        current,
        emit,
        graph: graphJson,
        pollDeviceCode,
        assertRunning,
      });
      cache.graph = null;
      cache.exchange = null;
      cache.ediscovery = null;
      writeSettings({
        tenant: saved.tenant,
        clientId: '',
        mode: 'device',
        secret: '',
        graphRefresh: '',
        exchangeRefresh: '',
        ediscoveryRefresh: '',
        account: '',
        exchangeScopes: '',
        graphScopes: '',
        setup: null,
      });
      emit({ type: 'setup-log', text: 'Removed the Rubix Forensics app registration. Litigation holds and eDiscovery cases were left in place.' });
      return { ok: true, status: publicStatus() };
    } catch (e) {
      return { ok: false, error: e.message, status: publicStatus() };
    } finally {
      endJob(current);
    }
  });

  ipcMain.handle('tenant:disconnect', () => {
    if (jobs.length) return { ok: false, error: 'Cancel the current task before disconnecting.' };
    cache.graph = null;
    cache.exchange = null;
    cache.ediscovery = null;
    const saved = readSettings();
    saved.graphRefresh = '';
    saved.exchangeRefresh = '';
    saved.ediscoveryRefresh = '';
    saved.account = '';
    writeSettings(saved);
    return { ok: true, status: publicStatus() };
  });

  ipcMain.handle('tenant:cancel', () => {
    for (let i = 0; i < jobs.length; i++) jobs[i].canceled = true;
    return { ok: true };
  });

  ipcMain.handle('tenant:list-mailboxes', async () => {
    let current;
    try {
      current = beginJob();
      const listed = await listMailboxes(current);
      return { ok: true, mailboxes: listed.mailboxes, warning: listed.warning };
    } catch (e) {
      return { ok: false, error: e.message };
    } finally {
      endJob(current);
    }
  });

  ipcMain.handle('tenant:list-inactive', async () => {
    let current;
    try {
      current = beginJob();
      const mailboxes = await listInactive(current);
      return { ok: true, mailboxes };
    } catch (e) {
      return { ok: false, error: e.message };
    } finally {
      endJob(current);
    }
  });

  ipcMain.handle('tenant:ediscovery-hold', async (event, input) => {
    let current;
    try {
      current = beginJob();
      const result = await placeEdiscoveryHold(input || {}, current);
      return { ok: true, result };
    } catch (e) {
      return { ok: false, error: e.message, unsupported: hold.holdIsUnsupported(e.message) };
    } finally {
      endJob(current);
    }
  });

  ipcMain.handle('tenant:fill-legal-hold', async (event, input) => {
    let current;
    try {
      current = beginJob();
      const result = await fillLegalHold(input || {}, current);
      return { ok: true, result };
    } catch (e) {
      return { ok: false, error: e.message };
    } finally {
      endJob(current);
    }
  });

  ipcMain.handle('tenant:release-holds', async (event, input) => {
    let current;
    try {
      current = beginJob();
      const result = await releasePreservation(input || {}, current);
      return { ok: true, result };
    } catch (e) {
      return { ok: false, error: e.message };
    } finally {
      endJob(current);
    }
  });

  ipcMain.handle('tenant:legal-holds', async (event, input) => {
    let current;
    try {
      current = beginJob();
      const result = await placeLegalHolds(input || {}, current);
      return { ok: true, result };
    } catch (e) {
      return { ok: false, error: e.message, unsupported: hold.holdIsUnsupported(e.message) };
    } finally {
      endJob(current);
    }
  });

  ipcMain.handle('tenant:set-hold', async (event, input) => {
    let current;
    try {
      const emails = (input && input.emails) || [];
      if (!emails.length) return { ok: false, error: 'Select at least one mailbox.' };
      current = beginJob();
      const results = await setHold(emails, input || {}, current);
      return { ok: true, results };
    } catch (e) {
      return { ok: false, error: e.message };
    } finally {
      endJob(current);
    }
  });

  ipcMain.handle('tenant:export-eml', async (event, input) => {
    let current;
    try {
      const boxes = (input && input.mailboxes) || [];
      if (!boxes.length) return { ok: false, error: 'Select at least one mailbox.' };
      current = beginJob();
      const result = await exportEml(boxes, current);
      if (result.canceled) return { ok: false, canceled: true };
      return { ok: true, results: result.results };
    } catch (e) {
      return { ok: false, error: e.message };
    } finally {
      endJob(current);
    }
  });

  ipcMain.handle('tenant:export-pst', async (event, input) => {
    let current;
    try {
      const posted = input || {};
      const emails = posted.emails || [];
      if (!emails.length) return { ok: false, error: 'Select at least one mailbox.' };
      current = beginJob();
      // folder and caseName let a matter run choose the folder once up front
      // instead of opening the save dialog on every step.
      const result = await lanes.run('search', () => runPstExport({
        emails,
        folder: posted.folder,
        caseName: posted.caseName,
      }, current));
      if (result.canceled) return { ok: false, canceled: true };
      return { ok: true, result };
    } catch (e) {
      return { ok: false, error: e.message };
    } finally {
      endJob(current);
    }
  });

  /** Pick the export folder once, before a run that writes several packages. */
  ipcMain.handle('tenant:choose-folder', async () => {
    const win = browserWindow();
    if (!win) return { ok: false, error: 'No window.' };
    const picked = await dialog.showOpenDialog(win, {
      title: 'Choose a folder for this matter',
      properties: ['openDirectory', 'createDirectory'],
    });
    if (picked.canceled || !picked.filePaths.length) return { ok: false, canceled: true };
    return { ok: true, folder: picked.filePaths[0] };
  });

  /** Writes the run's confirmations and limitations next to the exports. */
  ipcMain.handle('tenant:write-report', async (event, input) => {
    const win = browserWindow();
    if (!win) return { ok: false, error: 'No window.' };
    const text = String((input && input.text) || '');
    if (!text.trim()) return { ok: false, error: 'There is nothing to write.' };
    const suggested = String((input && input.fileName) || 'matter-report.txt');
    const folder = String((input && input.folder) || '').trim();
    const save = await dialog.showSaveDialog(win, {
      title: 'Save the matter report',
      defaultPath: folder && path.isAbsolute(folder)
        ? path.join(folder, eml.safeSegment(suggested, 120))
        : eml.safeSegment(suggested, 120),
      filters: [{ name: 'Text', extensions: ['txt'] }],
    });
    if (save.canceled || !save.filePath) return { ok: false, canceled: true };
    try {
      fs.writeFileSync(save.filePath, text, 'utf8');
    } catch (e) {
      return { ok: false, error: 'Could not write the report: ' + e.message };
    }
    return { ok: true, filePath: save.filePath };
  });

  ipcMain.handle('tenant:submit-search', async (event, input) => {
    let current;
    try {
      current = beginJob();
      const result = await lanes.run('search', () => submitSearch(input || {}, current));
      return { ok: true, result };
    } catch (e) {
      return { ok: false, error: e.message };
    } finally {
      endJob(current);
    }
  });

  ipcMain.handle('tenant:export-query-pst', async (event, input) => {
    let current;
    try {
      const posted = input || {};
      if (!String(posted.contentQuery || '').trim()) return { ok: false, error: 'Enter a search query.' };
      current = beginJob();
      const result = await lanes.run('search', () => runPstExport({
        contentQuery: posted.contentQuery,
        scope: posted.scope,
        emails: posted.emails,
        folder: posted.folder,
        caseName: posted.caseName,
        dateFrom: posted.dateFrom,
        dateTo: posted.dateTo,
      }, current));
      if (result.canceled) return { ok: false, canceled: true };
      return { ok: true, result };
    } catch (e) {
      return { ok: false, error: e.message };
    } finally {
      endJob(current);
    }
  });

  ipcMain.handle('tenant:continue-pst-case', async (event, input) => {
    let current;
    try {
      const posted = input || {};
      if (!String(posted.caseName || '').trim()) return { ok: false, error: 'Choose an eDiscovery case.' };
      current = beginJob();
      const result = await lanes.run('search', () => continuePstCase(posted.caseName, posted.folder, current, {
        hitsOnly: posted.hitsOnly === true,
      }));
      if (result.canceled) return { ok: false, canceled: true };
      return { ok: true, result };
    } catch (e) {
      return { ok: false, error: e.message };
    } finally {
      endJob(current);
    }
  });

  ipcMain.handle('tenant:grant-download-role', async () => {
    let current;
    try {
      current = beginJob();
      const warnings = await grantPurviewRoles(current);
      return { ok: true, warnings };
    } catch (e) {
      return { ok: false, error: e.message };
    } finally {
      endJob(current);
    }
  });

  ipcMain.handle('tenant:list-cases', async () => {
    try {
      return { ok: true, result: await listCollectionCases() };
    } catch (e) {
      return { ok: false, error: e.message };
    }
  });

  ipcMain.handle('tenant:case-progress', async (event, input) => {
    try {
      const result = await caseProgress(input && input.caseName);
      return { ok: true, result };
    } catch (e) {
      return { ok: false, error: e.message };
    }
  });

  ipcMain.handle('tenant:delete-case', async (event, input) => {
    let current;
    try {
      const caseName = input && input.caseName;
      current = beginJob();
      const result = await lanes.run('search', () => deleteCollectionCase(caseName, current));
      return { ok: true, result };
    } catch (e) {
      return { ok: false, error: e.message };
    } finally {
      endJob(current);
    }
  });

  ipcMain.handle('tenant:download-pst-case', async (event, input) => {
    let current;
    try {
      const caseName = input && input.caseName;
      current = beginJob();
      const result = await lanes.run('search', () => downloadPstCase(caseName, input && input.folder, current));
      if (result.canceled) return { ok: false, canceled: true };
      return { ok: true, result };
    } catch (e) {
      return { ok: false, error: e.message };
    } finally {
      endJob(current);
    }
  });

  ipcMain.handle('tenant:trace', async (event, input) => {
    let current;
    try {
      current = beginJob();
      const result = await searchTrace(input || {}, current);
      return { ok: true, rows: result.rows, truncated: result.truncated, windows: result.windows };
    } catch (e) {
      return { ok: false, error: e.message };
    } finally {
      endJob(current);
    }
  });

  ipcMain.handle('tenant:trace-detail', async (event, input) => {
    try {
      const events = await traceDetail(input && input.id, input && input.recipient);
      return { ok: true, events };
    } catch (e) {
      return { ok: false, error: e.message };
    }
  });

  ipcMain.handle('tenant:export-trace', async (event, rows) => {
    const win = browserWindow();
    if (!win) return { ok: false, error: 'No window.' };
    const list = Array.isArray(rows) ? rows : [];
    if (!list.length) return { ok: false, error: 'There are no trace rows to export.' };
    const save = await dialog.showSaveDialog(win, {
      title: 'Export message trace',
      defaultPath: 'message-trace.csv',
      filters: [{ name: 'CSV', extensions: ['csv'] }],
    });
    if (save.canceled || !save.filePath) return { ok: false, canceled: true };
    const header = ['Received (UTC)', 'Status', 'Sender', 'Recipient', 'Subject', 'Size', 'From IP', 'To IP', 'Message ID', 'Trace ID'];
    const out = list.map((row) => [
      row.received || '', row.status || '', row.sender || '', row.recipient || '',
      row.subject || '', String(row.size || ''), row.fromIp || '', row.toIp || '',
      row.messageId || '', row.id || '',
    ]);
    try {
      fs.writeFileSync(save.filePath, toCsv(header, out), 'utf8');
    } catch (e) {
      return { ok: false, error: 'Could not write file: ' + e.message };
    }
    return { ok: true, filePath: save.filePath, rowCount: out.length };
  });

}

module.exports = { install };
