'use strict';

// Plans the Entra app registration Rubix Forensics creates, and the objects
// a later removal is allowed to delete. No network calls live here.

const APP_NAME = 'Rubix Forensics';
const BOOTSTRAP_CLIENT_ID = '14d82eec-204b-4c2f-b7e8-296a70dab67e';
const BOOTSTRAP_SCOPES = [
  'Application.ReadWrite.All',
  'AppRoleAssignment.ReadWrite.All',
  'DelegatedPermissionGrant.ReadWrite.All',
  'RoleManagement.ReadWrite.Directory',
  'Directory.Read.All',
].join(' ');

const GRAPH_APP_ID = '00000003-0000-0000-c000-000000000000';
const EXCHANGE_APP_ID = '00000002-0000-0ff1-ce00-000000000000';
const MESSAGE_TRACE_APP_ID = '8bd644d1-64a1-4d4b-ae52-2e0cbf64e373';
const EDISCOVERY_DOWNLOAD_APP_ID = 'b26e684c-5068-4120-a679-64a5d2c909d9';
const EDISCOVERY_DOWNLOAD_SCOPE = 'eDiscovery.Download.Read';
const EXCHANGE_ADMIN_ROLE_ID = '29232cdf-9323-42fd-ade2-1d097af3e4de';
const COMPLIANCE_HOST = 'ps.compliance.protection.outlook.com';
const NATIVE_REDIRECT = 'https://login.microsoftonline.com/common/oauth2/nativeclient';

// Message trace is readable with a delegated token when the signed-in account
// is an Exchange administrator, so an admin sign-in does not need the client
// secret for it. A tenant that does not publish the scope yet reports it as
// missing and the rest of the setup carries on.
const GRAPH_DELEGATED = ['User.Read', 'User.Read.All', 'GroupMember.Read.All', 'Mail.Read', 'eDiscovery.ReadWrite.All', 'ExchangeMessageTrace.Read.All'];
const GRAPH_APPLICATION = ['User.Read.All', 'GroupMember.Read.All', 'Mail.Read', 'eDiscovery.ReadWrite.All', 'ExchangeMessageTrace.Read.All'];
const EXCHANGE_DELEGATED = ['Exchange.Manage', 'Exchange.AdminAPI.Manage'];
const EXCHANGE_APPLICATION = ['Exchange.AdminAPI.ManageAsApp'];

const GUID = /^[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}$/;
const EXCHANGE_SCOPE = /^https:\/\/outlook\.office365\.com\/[A-Za-z0-9.]+$/;
// A bare Microsoft Graph delegated scope name, such as Mail.Read. No host, so
// a stored value cannot redirect the sign-in at another resource.
const GRAPH_SCOPE = /^[A-Za-z0-9]+(?:\.[A-Za-z0-9]+)*$/;

function indexPermissions(servicePrincipal) {
  const delegated = {};
  const application = {};
  const scopes = (servicePrincipal && servicePrincipal.oauth2PermissionScopes) || [];
  const roles = (servicePrincipal && servicePrincipal.appRoles) || [];
  scopes.forEach((scope) => {
    if (scope && scope.value && scope.id && scope.isEnabled !== false) delegated[scope.value] = scope.id;
  });
  roles.forEach((role) => {
    if (role && role.value && role.id && role.isEnabled !== false) application[role.value] = role.id;
  });
  return { delegated, application };
}

function selectPermissions(index, names, type) {
  const bag = type === 'Role' ? index.application : index.delegated;
  const found = [];
  const missing = [];
  names.forEach((name) => {
    if (bag[name]) found.push({ id: bag[name], type, value: name });
    else missing.push(name);
  });
  return { found, missing };
}

function withResourceEntries(requiredResourceAccess, resourceAppId, entries) {
  const add = (Array.isArray(entries) ? entries : [])
    .filter((item) => item && item.id)
    .map((item) => ({ id: item.id, type: item.type === 'Role' ? 'Role' : 'Scope' }));
  const required = [];
  const source = Array.isArray(requiredResourceAccess) ? requiredResourceAccess : [];
  let found = false;
  for (let i = 0; i < source.length; i++) {
    const entry = source[i] || {};
    const access = (Array.isArray(entry.resourceAccess) ? entry.resourceAccess : [])
      .filter((item) => item && item.id)
      .map((item) => ({ id: item.id, type: item.type === 'Role' ? 'Role' : 'Scope' }));
    if (entry.resourceAppId === resourceAppId) {
      found = true;
      add.forEach((item) => {
        if (!access.some((have) => have.id === item.id && have.type === item.type)) access.push(item);
      });
    }
    if (entry.resourceAppId) required.push({ resourceAppId: entry.resourceAppId, resourceAccess: access });
  }
  if (!found && add.length) required.push({ resourceAppId, resourceAccess: add });
  return required;
}

function withDelegatedScope(requiredResourceAccess, resourceAppId, scopeId) {
  return withResourceEntries(requiredResourceAccess, resourceAppId, [{ id: scopeId, type: 'Scope' }]);
}

function resourceAccess(resourceAppId, entries) {
  if (!entries.length) return null;
  return {
    resourceAppId,
    resourceAccess: entries.map((entry) => ({ id: entry.id, type: entry.type })),
  };
}

function planPermissions(graphSp, exchangeSp, downloadSp) {
  const graph = indexPermissions(graphSp);
  const exchange = indexPermissions(exchangeSp);
  const graphDelegated = selectPermissions(graph, GRAPH_DELEGATED, 'Scope');
  const graphApplication = selectPermissions(graph, GRAPH_APPLICATION, 'Role');
  const exchangeDelegated = selectPermissions(exchange, EXCHANGE_DELEGATED, 'Scope');
  const exchangeApplication = selectPermissions(exchange, EXCHANGE_APPLICATION, 'Role');
  const download = indexPermissions(downloadSp || {});
  const downloadDelegated = downloadSp
    ? selectPermissions(download, [EDISCOVERY_DOWNLOAD_SCOPE], 'Scope')
    : { found: [], missing: [] };
  const downloadApplication = downloadSp
    ? selectPermissions(download, [EDISCOVERY_DOWNLOAD_SCOPE], 'Role')
    : { found: [], missing: [] };
  const required = [
    resourceAccess(GRAPH_APP_ID, graphDelegated.found.concat(graphApplication.found)),
    resourceAccess(EXCHANGE_APP_ID, exchangeDelegated.found.concat(exchangeApplication.found)),
    resourceAccess(EDISCOVERY_DOWNLOAD_APP_ID, downloadDelegated.found.concat(downloadApplication.found)),
  ].filter(Boolean);
  const missing = []
    .concat(graphDelegated.missing, graphApplication.missing, exchangeDelegated.missing, exchangeApplication.missing);
  if (downloadSp && !downloadDelegated.found.length && !downloadApplication.found.length) {
    missing.push(EDISCOVERY_DOWNLOAD_SCOPE);
  }
  return {
    requiredResourceAccess: required,
    missing,
    graphDelegated: graphDelegated.found,
    graphApplication: graphApplication.found,
    exchangeDelegated: exchangeDelegated.found,
    exchangeApplication: exchangeApplication.found,
    downloadDelegated: downloadDelegated.found,
    downloadApplication: downloadApplication.found,
  };
}

function applicationBody(plan) {
  return {
    displayName: APP_NAME,
    signInAudience: 'AzureADMyOrg',
    isFallbackPublicClient: true,
    publicClient: { redirectUris: [NATIVE_REDIRECT] },
    requiredResourceAccess: plan.requiredResourceAccess,
    notes: 'Created by Rubix Forensics. Remove it from the app when the investigation is finished.',
  };
}

function delegatedGrant(clientSpId, resourceSpId, entries) {
  return {
    clientId: clientSpId,
    consentType: 'AllPrincipals',
    resourceId: resourceSpId,
    scope: entries.map((entry) => entry.value).join(' '),
  };
}

function appRoleAssignment(principalId, resourceId, appRoleId) {
  return { principalId, resourceId, appRoleId };
}

function directoryRoleAssignment(principalId) {
  return {
    '@odata.type': '#microsoft.graph.unifiedRoleAssignment',
    principalId,
    roleDefinitionId: EXCHANGE_ADMIN_ROLE_ID,
    directoryScopeId: '/',
  };
}

function exchangeScopeList(entries) {
  return entries
    .map((entry) => 'https://outlook.office365.com/' + entry.value)
    .filter((scope) => EXCHANGE_SCOPE.test(scope))
    .join(' ');
}

function sanitizeExchangeScopes(value) {
  const parts = String(value || '').trim().split(/\s+/).filter(Boolean);
  if (!parts.length || parts.some((part) => !EXCHANGE_SCOPE.test(part))) return '';
  return parts.join(' ');
}

/**
 * The Graph delegated scopes this tenant actually granted. Sign-in asks for
 * these so a scope the tenant does not publish is never requested, which would
 * fail the whole sign-in. Empty means fall back to the built-in list.
 */
function graphScopeList(entries) {
  return (entries || [])
    .map((entry) => String((entry && entry.value) || ''))
    .filter((scope) => GRAPH_SCOPE.test(scope))
    .join(' ');
}

function sanitizeGraphScopes(value) {
  const parts = String(value || '').trim().split(/\s+/).filter(Boolean);
  if (!parts.length || parts.some((part) => !GRAPH_SCOPE.test(part))) return '';
  return parts.join(' ');
}

function guidOrEmpty(value) {
  const text = String(value || '');
  return GUID.test(text) ? text : '';
}

function sanitizeSetup(value) {
  if (!value || typeof value !== 'object') return null;
  const appId = guidOrEmpty(value.appId);
  const applicationObjectId = guidOrEmpty(value.applicationObjectId);
  if (!appId || !applicationObjectId) return null;
  return {
    appId,
    applicationObjectId,
    servicePrincipalId: guidOrEmpty(value.servicePrincipalId),
    createdMessageTrace: Boolean(value.createdMessageTrace),
    messageTraceSpId: guidOrEmpty(value.messageTraceSpId),
    roleAssignmentId: guidOrEmpty(value.roleAssignmentId),
  };
}

function sameApplication(remote, setup) {
  return Boolean(remote && setup && remote.appId === setup.appId && remote.displayName === APP_NAME);
}

function allowedComplianceHost(hostname) {
  const host = String(hostname || '').toLowerCase().replace(/\.$/, '');
  if (host === COMPLIANCE_HOST) return true;
  return host.endsWith('.' + COMPLIANCE_HOST);
}

/**
 * The global compliance host redirects InvokeCommand to a regional host.
 * That Location is often on a different Microsoft host. Keep the original
 * command URL and move it to {region}.ps.compliance.protection.outlook.com.
 * The bearer token is never sent to the foreign host.
 */
function complianceFollowUrl(currentUrl, location) {
  const current = new URL(currentUrl);
  const next = new URL(String(location || ''), current);
  if (next.protocol === 'https:' && allowedComplianceHost(next.hostname)) return next.toString();
  const label = String(next.hostname || '').toLowerCase().split('.')[0];
  if (!/^[a-z]{2,8}\d{1,3}[a-z]?$/.test(label)) {
    const host = String(next.hostname || '').slice(0, 80);
    throw new Error('Refused a link that was not Purview compliance (' + host + ').');
  }
  const regional = new URL(current.toString());
  regional.protocol = 'https:';
  regional.hostname = label + '.' + COMPLIANCE_HOST;
  if (!allowedComplianceHost(regional.hostname)) {
    throw new Error('Refused a link that was not Purview compliance.');
  }
  return regional.toString();
}

function complianceInvokeUrl(tenant) {
  const value = String(tenant || '').trim();
  const domain = /^(?=.{1,253}$)[A-Za-z0-9](?:[A-Za-z0-9-]{0,61}[A-Za-z0-9])?(?:\.[A-Za-z0-9](?:[A-Za-z0-9-]{0,61}[A-Za-z0-9])?)+$/;
  if (!GUID.test(value) && !domain.test(value)) {
    throw new Error('Enter a tenant id (GUID) or a domain such as contoso.onmicrosoft.com.');
  }
  return 'https://' + COMPLIANCE_HOST + '/adminapi/beta/' + encodeURIComponent(value) + '/InvokeCommand';
}

function commandBody(name, parameters) {
  return { CmdletInput: { CmdletName: name, Parameters: parameters } };
}

/**
 * Purview checks its own role group. Entra consent does not grant it.
 * The signed-in account must already be in eDiscovery Manager before it can
 * be an eDiscovery Administrator, so that membership is added first.
 */
function purviewRoleCommands(appId, objectId, userId) {
  const commands = [
    {
      name: 'New-ServicePrincipal',
      body: commandBody('New-ServicePrincipal', {
        AppId: appId,
        ObjectId: objectId,
        DisplayName: APP_NAME,
      }),
    },
    {
      name: 'Add-RoleGroupMember',
      body: commandBody('Add-RoleGroupMember', {
        Identity: 'eDiscoveryManager',
        Member: objectId,
      }),
    },
    {
      name: 'Add-eDiscoveryCaseAdmin',
      body: commandBody('Add-eDiscoveryCaseAdmin', { User: objectId }),
    },
  ];
  if (userId && userId !== objectId) {
    commands.push(
      {
        name: 'Add-RoleGroupMember',
        body: commandBody('Add-RoleGroupMember', {
          Identity: 'eDiscoveryManager',
          Member: userId,
        }),
      },
      {
        name: 'Add-eDiscoveryCaseAdmin',
        body: commandBody('Add-eDiscoveryCaseAdmin', { User: userId }),
      }
    );
  }
  return commands;
}

function servicePrincipalBody(appId, objectId, mode) {
  const parameters = { AppId: appId, DisplayName: APP_NAME };
  if (mode === 'both') {
    parameters.ObjectId = objectId;
    parameters.ServiceId = objectId;
  } else if (mode === 'service') {
    parameters.ServiceId = objectId;
  } else {
    parameters.ObjectId = objectId;
  }
  return commandBody('New-ServicePrincipal', parameters);
}

function roleGroupMemberBody(member, identity) {
  return commandBody('Add-RoleGroupMember', {
    Identity: identity || 'eDiscoveryManager',
    Member: member,
  });
}

function purviewRoleExists(message) {
  return /already exists|already a member|is already|already been added|already an eDiscovery/i.test(String(message || ''));
}

function wantsServiceId(message) {
  const text = String(message || '');
  return /ObjectId/i.test(text) && /parameter|not found|cannot be found|not recognized|not a valid/i.test(text);
}

function wantsBothIds(message) {
  const text = String(message || '');
  return /ServiceId/i.test(text) && /mandatory|required|missing|must be specified|cannot be null/i.test(text);
}

function roleGroupMissing(message) {
  return /could not be found|couldn't be found|not found|not recognized|isn't a valid role group/i.test(String(message || ''));
}

module.exports = {
  APP_NAME,
  BOOTSTRAP_CLIENT_ID,
  BOOTSTRAP_SCOPES,
  GRAPH_APP_ID,
  EXCHANGE_APP_ID,
  MESSAGE_TRACE_APP_ID,
  EDISCOVERY_DOWNLOAD_APP_ID,
  EDISCOVERY_DOWNLOAD_SCOPE,
  EXCHANGE_ADMIN_ROLE_ID,
  indexPermissions,
  selectPermissions,
  planPermissions,
  withDelegatedScope,
  withResourceEntries,
  applicationBody,
  delegatedGrant,
  appRoleAssignment,
  directoryRoleAssignment,
  exchangeScopeList,
  sanitizeExchangeScopes,
  graphScopeList,
  sanitizeGraphScopes,
  sanitizeSetup,
  sameApplication,
  COMPLIANCE_HOST,
  allowedComplianceHost,
  complianceFollowUrl,
  complianceInvokeUrl,
  purviewRoleCommands,
  servicePrincipalBody,
  roleGroupMemberBody,
  purviewRoleExists,
  wantsServiceId,
  wantsBothIds,
  roleGroupMissing,
};
