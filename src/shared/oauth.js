'use strict';

// Microsoft identity platform requests, kept free of Electron so the rules can
// be tested. Graph and Exchange are different resources, so each gets its own
// token. One device-code request cannot ask for both.

const DEVICE_GRANT = 'urn:ietf:params:oauth:grant-type:device_code';

const GRAPH_SCOPES = [
  'offline_access',
  'openid',
  'profile',
  'User.Read',
  'User.Read.All',
  'GroupMember.Read.All',
  'Mail.Read',
  'eDiscovery.ReadWrite.All',
].join(' ');

const EXCHANGE_SCOPES = 'offline_access https://outlook.office365.com/Exchange.Manage https://outlook.office365.com/Exchange.AdminAPI.Manage';

// The export file lives on the Purview eDiscovery proxy, which does not accept a Graph token.
const EDISCOVERY_DOWNLOAD_APP_ID = 'b26e684c-5068-4120-a679-64a5d2c909d9';
const EDISCOVERY_DOWNLOAD_SCOPES = 'offline_access ' + EDISCOVERY_DOWNLOAD_APP_ID + '/eDiscovery.Download.Read';

// Purview role changes use the compliance admin API, a fourth resource.
const COMPLIANCE_SCOPES = 'offline_access https://ps.compliance.protection.outlook.com/.default';
// Public client used by Connect-IPPSSession when a custom app cannot request that resource.
const COMPLIANCE_POWERSHELL_CLIENT_ID = 'fb78d390-0c51-40cd-8e17-fdbfab77341b';

const GUID = /^[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}$/;

function formBody(fields) {
  return Object.keys(fields)
    .filter((key) => fields[key] != null && fields[key] !== '')
    .map((key) => encodeURIComponent(key) + '=' + encodeURIComponent(fields[key]))
    .join('&');
}

function authority(tenant) {
  const value = String(tenant || '').trim();
  const domain = /^(?=.{1,253}$)[A-Za-z0-9](?:[A-Za-z0-9-]{0,61}[A-Za-z0-9])?(?:\.[A-Za-z0-9](?:[A-Za-z0-9-]{0,61}[A-Za-z0-9])?)+$/;
  if (!GUID.test(value) && !domain.test(value)) {
    throw new Error('Enter a tenant id (GUID) or a domain such as contoso.onmicrosoft.com.');
  }
  return 'https://login.microsoftonline.com/' + value;
}

function deviceCodeUrl(tenant) {
  return authority(tenant) + '/oauth2/v2.0/devicecode';
}

function tokenUrl(tenant) {
  return authority(tenant) + '/oauth2/v2.0/token';
}

function scopesFor(resource) {
  if (resource === 'exchange') return EXCHANGE_SCOPES;
  if (resource === 'graph') return GRAPH_SCOPES;
  if (resource === 'ediscovery') return EDISCOVERY_DOWNLOAD_SCOPES;
  if (resource === 'compliance') return COMPLIANCE_SCOPES;
  throw new Error('Unknown token resource.');
}

function complianceScopeRejected(message) {
  return /AADSTS650053|AADSTS70011|AADSTS650057|AADSTS500011|AADSTS65002/i.test(String(message || ''));
}

function deviceCodeBody(clientId, resource) {
  return deviceCodeRequest(clientId, scopesFor(resource));
}

function deviceCodeRequest(clientId, scope) {
  return formBody({
    client_id: clientId,
    scope,
  });
}

function devicePollBody(clientId, deviceCode) {
  return formBody({
    grant_type: DEVICE_GRANT,
    client_id: clientId,
    device_code: deviceCode,
  });
}

/** scopeOverride is the scope set this tenant granted, when it is narrower or
 * wider than the built-in list. Without it the built-in list is refreshed. */
function refreshBody(clientId, refreshToken, resource, scopeOverride) {
  const scope = String(scopeOverride || '').trim();
  return formBody({
    grant_type: 'refresh_token',
    client_id: clientId,
    refresh_token: refreshToken,
    scope: scope || scopesFor(resource),
  });
}

function clientCredentialsBody(clientId, secret, resource) {
  let scope = 'https://graph.microsoft.com/.default';
  if (resource === 'exchange') scope = 'https://outlook.office365.com/.default';
  if (resource === 'ediscovery') scope = EDISCOVERY_DOWNLOAD_APP_ID + '/.default';
  return formBody({
    grant_type: 'client_credentials',
    client_id: clientId,
    client_secret: secret,
    scope,
  });
}

function legacyTokenUrl(tenant) {
  return authority(tenant) + '/oauth2/token';
}

/** Exchange the signed-in Graph token for a Purview download token. No new device code. */
function onBehalfOfBody(clientId, secret, assertion, scope) {
  return formBody({
    grant_type: 'urn:ietf:params:oauth:grant-type:jwt-bearer',
    client_id: clientId,
    client_secret: secret,
    assertion,
    requested_token_use: 'on_behalf_of',
    scope,
  });
}

/**
 * Other accepted shapes for the Purview download resource. The v2 scope
 * app-id/.default is requested first. These are only used after that token is
 * refused by the download proxy.
 */
function ediscoveryCredentialAttempts(clientId, secret) {
  const id = EDISCOVERY_DOWNLOAD_APP_ID;
  return [
    {
      version: 'v1',
      body: formBody({
        grant_type: 'client_credentials',
        client_id: clientId,
        client_secret: secret,
        resource: id,
      }),
    },
    {
      version: 'v2',
      body: formBody({
        grant_type: 'client_credentials',
        client_id: clientId,
        client_secret: secret,
        scope: 'https://' + id + '/.default',
      }),
    },
    {
      version: 'v2',
      body: formBody({
        grant_type: 'client_credentials',
        client_id: clientId,
        client_secret: secret,
        scope: 'api://' + id + '/.default',
      }),
    },
  ];
}

function checkConnection(input) {
  const tenant = String((input && input.tenant) || '').trim();
  const clientId = String((input && input.clientId) || '').trim();
  const mode = input && input.mode === 'secret' ? 'secret' : 'device';
  const secret = String((input && input.secret) || '').trim();
  authority(tenant);
  if (!GUID.test(clientId)) {
    throw new Error('Enter the application (client) id from the app registration.');
  }
  if (mode === 'secret' && !secret) throw new Error('Enter the client secret, or use sign-in instead.');
  return { tenant, clientId, mode, secret };
}

function downloadTokenAllows(token) {
  const claims = jwtPayload(token);
  const aud = String(claims.aud || '');
  if (aud === EDISCOVERY_DOWNLOAD_APP_ID || aud.indexOf(EDISCOVERY_DOWNLOAD_APP_ID) !== -1) return true;
  const roles = Array.isArray(claims.roles) ? claims.roles : [];
  const scopes = String(claims.scp || '').split(/\s+/);
  return roles.indexOf('eDiscovery.Download.Read') !== -1 || scopes.indexOf('eDiscovery.Download.Read') !== -1;
}

function jwtPayload(token) {
  const part = String(token || '').split('.')[1];
  if (!part) return {};
  try {
    const pad = part.replace(/-/g, '+').replace(/_/g, '/');
    const json = Buffer.from(pad, 'base64').toString('utf8');
    const parsed = JSON.parse(json);
    return parsed && typeof parsed === 'object' ? parsed : {};
  } catch (e) {
    return {};
  }
}

function accountLabel(token, clientId) {
  const claims = jwtPayload(token);
  const name = claims.preferred_username || claims.upn || claims.unique_name || claims.email;
  if (name) return String(name);
  if (claims.appid || claims.azp) return 'Application ' + (clientId || claims.appid || claims.azp);
  return '';
}

/** Routing hint for the Exchange Online Admin API. App-only calls have no user. */
function anchorMailbox(token, tenant) {
  const claims = jwtPayload(token);
  const upn = claims.preferred_username || claims.upn || claims.unique_name;
  if (upn && String(upn).indexOf('@') !== -1) return 'UPN:' + upn;
  return 'APP:SystemMailbox{bb558c35-97f1-4cb9-8ff7-d53741dc928c}@' + tenant;
}

function tokenExpiry(expiresIn, nowMs) {
  const seconds = Number(expiresIn);
  const life = Number.isFinite(seconds) && seconds > 0 ? seconds : 3600;
  // Refresh a couple of minutes early so a long export does not start with a dead token.
  return (nowMs == null ? Date.now() : nowMs) + Math.max(30, life - 120) * 1000;
}

function safeVerificationUrl(url) {
  try {
    const parsed = new URL(String(url || ''));
    if (parsed.protocol !== 'https:') return 'https://microsoft.com/devicelogin';
    const host = parsed.hostname.toLowerCase();
    if (host !== 'microsoft.com' && host !== 'www.microsoft.com' &&
        host !== 'login.microsoftonline.com' && host !== 'login.microsoft.com') {
      return 'https://microsoft.com/devicelogin';
    }
    return parsed.toString();
  } catch (e) {
    return 'https://microsoft.com/devicelogin';
  }
}

module.exports = {
  DEVICE_GRANT,
  GRAPH_SCOPES,
  EXCHANGE_SCOPES,
  EDISCOVERY_DOWNLOAD_APP_ID,
  EDISCOVERY_DOWNLOAD_SCOPES,
  COMPLIANCE_SCOPES,
  COMPLIANCE_POWERSHELL_CLIENT_ID,
  formBody,
  authority,
  deviceCodeUrl,
  tokenUrl,
  scopesFor,
  complianceScopeRejected,
  deviceCodeBody,
  deviceCodeRequest,
  devicePollBody,
  refreshBody,
  clientCredentialsBody,
  legacyTokenUrl,
  onBehalfOfBody,
  ediscoveryCredentialAttempts,
  checkConnection,
  jwtPayload,
  downloadTokenAllows,
  accountLabel,
  anchorMailbox,
  tokenExpiry,
  safeVerificationUrl,
};
