'use strict';

// Creates and removes the Entra app registration. Tokens and the client secret
// stay in the caller. Progress text never includes them.

const setup = require('../shared/tenant-setup');
const oauth = require('../shared/oauth');

function graphError(err) {
  return err && err.message ? err.message : 'Microsoft Graph returned an error.';
}

async function findByAppId(graph, token, appId) {
  const filter = encodeURIComponent("appId eq '" + appId + "'");
  const url = 'https://graph.microsoft.com/v1.0/servicePrincipals?$filter=' + filter +
    '&$select=id,appId,displayName,appRoles,oauth2PermissionScopes';
  const page = await graph(token, url);
  const rows = (page.json && page.json.value) || [];
  return rows[0] || null;
}

async function findApplication(graph, token, displayName) {
  const filter = encodeURIComponent("displayName eq '" + displayName.replace(/'/g, "''") + "'");
  const url = 'https://graph.microsoft.com/v1.0/applications?$filter=' + filter +
    '&$select=id,appId,displayName';
  const page = await graph(token, url);
  const rows = (page.json && page.json.value) || [];
  return rows[0] || null;
}

async function createServicePrincipal(graph, token, appId, sleep) {
  let last;
  for (let attempt = 0; attempt < 5; attempt++) {
    try {
      const created = await graph(token, 'https://graph.microsoft.com/v1.0/servicePrincipals', {
        method: 'POST',
        body: { appId },
      });
      return created.json;
    } catch (err) {
      last = err;
      const existing = await findByAppId(graph, token, appId);
      if (existing) return existing;
      if (attempt === 4) break;
      await sleep(1500);
    }
  }
  throw last || new Error('Could not create the service principal.');
}

function alreadyGranted(err) {
  const text = graphError(err);
  return /already exists|conflicting object/i.test(text);
}

async function grantDelegated(graph, token, clientSpId, resourceSpId, entries) {
  if (!entries.length) return;
  const filter = encodeURIComponent("clientId eq '" + clientSpId + "' and resourceId eq '" + resourceSpId + "'");
  const listed = await graph(token, 'https://graph.microsoft.com/v1.0/oauth2PermissionGrants?$filter=' + filter);
  const grant = listed.json && listed.json.value && listed.json.value[0];
  const wanted = entries.map((entry) => entry.value);
  if (grant && grant.id) {
    const have = String(grant.scope || '').split(/\s+/).filter(Boolean);
    wanted.forEach((value) => { if (have.indexOf(value) === -1) have.push(value); });
    const scope = have.join(' ');
    if (scope !== String(grant.scope || '').trim()) {
      await graph(token, 'https://graph.microsoft.com/v1.0/oauth2PermissionGrants/' + encodeURIComponent(grant.id), {
        method: 'PATCH',
        body: { scope },
      });
    }
    return;
  }
  try {
    await graph(token, 'https://graph.microsoft.com/v1.0/oauth2PermissionGrants', {
      method: 'POST',
      body: setup.delegatedGrant(clientSpId, resourceSpId, entries),
    });
  } catch (err) {
    if (!alreadyGranted(err)) throw err;
  }
}

async function grantRoles(graph, token, principalId, resourceId, entries) {
  for (let i = 0; i < entries.length; i++) {
    try {
      await graph(token, 'https://graph.microsoft.com/v1.0/servicePrincipals/' + encodeURIComponent(resourceId) + '/appRoleAssignedTo', {
        method: 'POST',
        body: setup.appRoleAssignment(principalId, resourceId, entries[i].id),
      });
    } catch (err) {
      if (!alreadyGranted(err)) throw err;
    }
  }
}

async function runSetup(deps) {
  const tenant = String(deps.tenant || '').trim();
  oauth.authority(tenant);
  const emit = deps.emit;
  const graph = deps.graph;
  const warnings = [];
  emit({ type: 'setup-log', text: 'Waiting for a Global Administrator. The sign-in page shows Microsoft Graph Command Line Tools. It is only used to create the app registration.' });
  const bootstrap = await deps.pollDeviceCode(
    tenant,
    setup.BOOTSTRAP_CLIENT_ID,
    setup.BOOTSTRAP_SCOPES,
    'Microsoft Graph Command Line Tools',
    deps.current
  );
  const token = bootstrap.access_token;
  if (!token) throw new Error('Microsoft Entra did not return a setup token.');
  deps.assertRunning(deps.current);

  emit({ type: 'setup-log', text: 'Reading Microsoft Graph and Exchange permissions…' });
  const graphSp = await findByAppId(graph, token, setup.GRAPH_APP_ID);
  const exchangeSp = await findByAppId(graph, token, setup.EXCHANGE_APP_ID);
  if (!graphSp) throw new Error('Microsoft Graph is not available in this tenant.');
  if (!exchangeSp) warnings.push('Office 365 Exchange Online has no service principal in this tenant. Exchange permissions were not added.');
  let downloadSp = await findByAppId(graph, token, setup.EDISCOVERY_DOWNLOAD_APP_ID);
  if (!downloadSp) {
    try {
      await createServicePrincipal(graph, token, setup.EDISCOVERY_DOWNLOAD_APP_ID, deps.sleep);
      downloadSp = await findByAppId(graph, token, setup.EDISCOVERY_DOWNLOAD_APP_ID);
    } catch (err) {
      warnings.push('Purview eDiscovery download is not available in this tenant yet. A PST export still runs. ' + graphError(err));
      downloadSp = null;
    }
  }
  const plan = setup.planPermissions(graphSp, exchangeSp || {}, downloadSp);
  plan.missing.forEach((name) => warnings.push(name + ' is not published in this tenant, so it was not added.'));
  if (!plan.requiredResourceAccess.length) throw new Error('None of the required permissions are available in this tenant.');

  let application = null;
  const prior = deps.existingSetup;
  if (prior && prior.applicationObjectId) {
    try {
      const current = await graph(token, 'https://graph.microsoft.com/v1.0/applications/' + encodeURIComponent(prior.applicationObjectId) + '?$select=id,appId,displayName');
      if (setup.sameApplication(current.json, prior)) application = current.json;
    } catch (err) {
      if (!err.status || err.status !== 404) throw err;
    }
  }
  if (!application) {
    const named = await findApplication(graph, token, setup.APP_NAME);
    if (named) {
      throw new Error('An app named Rubix Forensics already exists in this tenant. Connect with its application id, or delete that app in Entra first.');
    }
    emit({ type: 'setup-log', text: 'Creating the Rubix Forensics app registration…' });
    const created = await graph(token, 'https://graph.microsoft.com/v1.0/applications', {
      method: 'POST',
      body: setup.applicationBody(plan),
    });
    application = created.json;
  } else {
    emit({ type: 'setup-log', text: 'Updating the existing Rubix Forensics app registration…' });
    await graph(token, 'https://graph.microsoft.com/v1.0/applications/' + encodeURIComponent(application.id), {
      method: 'PATCH',
      body: setup.applicationBody(plan),
    });
  }
  if (!application || !application.appId || !application.id) throw new Error('Microsoft Entra did not return the new app registration.');
  deps.assertRunning(deps.current);

  emit({ type: 'setup-log', text: 'Creating the service principal…' });
  const servicePrincipal = await createServicePrincipal(graph, token, application.appId, deps.sleep);
  const clientSpId = servicePrincipal.id;
  const partial = {
    tenant,
    clientId: application.appId,
    secret: '',
    exchangeScopes: setup.exchangeScopeList(plan.exchangeDelegated),
    graphScopes: setup.graphScopeList(plan.graphDelegated),
    setup: {
      appId: application.appId,
      applicationObjectId: application.id,
      servicePrincipalId: clientSpId || '',
      createdMessageTrace: false,
      messageTraceSpId: '',
      roleAssignmentId: '',
    },
  };
  if (deps.persist) deps.persist(partial);

  emit({ type: 'setup-log', text: 'Granting admin consent…' });
  try {
    await grantDelegated(graph, token, clientSpId, graphSp.id, plan.graphDelegated);
    if (exchangeSp) await grantDelegated(graph, token, clientSpId, exchangeSp.id, plan.exchangeDelegated);
    if (downloadSp) {
      await grantDelegated(graph, token, clientSpId, downloadSp.id, plan.downloadDelegated);
      await grantRoles(graph, token, clientSpId, downloadSp.id, plan.downloadApplication);
    }
    await grantRoles(graph, token, clientSpId, graphSp.id, plan.graphApplication);
    if (exchangeSp) await grantRoles(graph, token, clientSpId, exchangeSp.id, plan.exchangeApplication);
  } catch (err) {
    warnings.push('Admin consent did not finish. A Global Administrator can grant it in Entra. ' + graphError(err));
  }

  let secret = '';
  emit({ type: 'setup-log', text: 'Creating a client secret for message trace and app-only export…' });
  try {
    const end = new Date(Date.now() + 730 * 24 * 60 * 60 * 1000).toISOString();
    const added = await graph(token, 'https://graph.microsoft.com/v1.0/applications/' + encodeURIComponent(application.id) + '/addPassword', {
      method: 'POST',
      body: { passwordCredential: { displayName: 'Rubix Forensics', endDateTime: end } },
    });
    secret = added.json && added.json.secretText ? String(added.json.secretText) : '';
    if (!secret) warnings.push('Entra did not return a client secret. Message trace needs one.');
  } catch (err) {
    warnings.push('Could not create a client secret. ' + graphError(err));
  }

  let roleAssignmentId = prior && prior.roleAssignmentId || '';
  if (!roleAssignmentId) {
    emit({ type: 'setup-log', text: 'Assigning Exchange Administrator to the app…' });
    try {
      const role = await graph(token, 'https://graph.microsoft.com/v1.0/roleManagement/directory/roleAssignments', {
        method: 'POST',
        body: setup.directoryRoleAssignment(clientSpId),
      });
      roleAssignmentId = role.json && role.json.id ? String(role.json.id) : '';
    } catch (err) {
      warnings.push('Could not assign Exchange Administrator. Delegated sign-in can still change litigation hold when the signed-in account is an Exchange admin. ' + graphError(err));
    }
  }

  let createdMessageTrace = false;
  let messageTraceSpId = '';
  emit({ type: 'setup-log', text: 'Checking the message trace service principal…' });
  try {
    const existing = await findByAppId(graph, token, setup.MESSAGE_TRACE_APP_ID);
    if (existing) {
      messageTraceSpId = existing.id || '';
    } else {
      const created = await graph(token, 'https://graph.microsoft.com/v1.0/servicePrincipals', {
        method: 'POST',
        body: { appId: setup.MESSAGE_TRACE_APP_ID },
      });
      createdMessageTrace = true;
      messageTraceSpId = created.json && created.json.id ? created.json.id : '';
      warnings.push('The message trace service principal was created. Microsoft can take several hours before trace calls succeed.');
    }
  } catch (err) {
    warnings.push('Could not create the message trace service principal. ' + graphError(err));
  }

  return {
    tenant,
    clientId: application.appId,
    secret,
    exchangeScopes: setup.exchangeScopeList(plan.exchangeDelegated),
    graphScopes: setup.graphScopeList(plan.graphDelegated),
    setup: {
      appId: application.appId,
      applicationObjectId: application.id,
      servicePrincipalId: clientSpId || '',
      createdMessageTrace,
      messageTraceSpId,
      roleAssignmentId,
    },
    warnings,
  };
}

async function runRemoval(deps) {
  const record = setup.sanitizeSetup(deps.setup);
  if (!record) throw new Error('Rubix Forensics has no app registration recorded for this tenant. It will not delete an app it did not create.');
  const tenant = String(deps.tenant || '').trim();
  oauth.authority(tenant);
  const emit = deps.emit;
  const graph = deps.graph;
  emit({ type: 'setup-log', text: 'Waiting for a Global Administrator. The sign-in page shows Microsoft Graph Command Line Tools.' });
  const bootstrap = await deps.pollDeviceCode(
    tenant,
    setup.BOOTSTRAP_CLIENT_ID,
    setup.BOOTSTRAP_SCOPES,
    'Microsoft Graph Command Line Tools',
    deps.current
  );
  const token = bootstrap.access_token;
  if (!token) throw new Error('Microsoft Entra did not return a setup token.');
  deps.assertRunning(deps.current);

  let remote = null;
  try {
    const current = await graph(token, 'https://graph.microsoft.com/v1.0/applications/' + encodeURIComponent(record.applicationObjectId) + '?$select=id,appId,displayName');
    remote = current.json;
  } catch (err) {
    if (!err.status || err.status !== 404) throw err;
  }
  if (remote && !setup.sameApplication(remote, record)) {
    throw new Error('The recorded app is not the Rubix Forensics registration. Nothing was deleted.');
  }
  if (remote && record.roleAssignmentId) {
    try {
      await graph(token, 'https://graph.microsoft.com/v1.0/roleManagement/directory/roleAssignments/' + encodeURIComponent(record.roleAssignmentId), {
        method: 'DELETE',
      });
    } catch (err) {
      if (!err.status || err.status !== 404) throw err;
    }
  }
  if (remote) {
    emit({ type: 'setup-log', text: 'Deleting the Rubix Forensics app registration…' });
    await graph(token, 'https://graph.microsoft.com/v1.0/applications/' + encodeURIComponent(record.applicationObjectId), {
      method: 'DELETE',
    });
  }
  if (record.createdMessageTrace && record.messageTraceSpId) {
    emit({ type: 'setup-log', text: 'Removing the message trace service principal this app created…' });
    try {
      await graph(token, 'https://graph.microsoft.com/v1.0/servicePrincipals/' + encodeURIComponent(record.messageTraceSpId), {
        method: 'DELETE',
      });
    } catch (err) {
      if (!err.status || err.status !== 404) throw err;
    }
  }
  return { removed: true };
}

async function ensureDownloadService(deps) {
  const tenant = String(deps.tenant || '').trim();
  const clientId = String(deps.clientId || '').trim();
  oauth.authority(tenant);
  if (!clientId) throw new Error('Connect to the tenant first.');
  const emit = deps.emit;
  const graph = deps.graph;
  emit({
    type: 'status',
    text: 'This tenant has no Purview eDiscovery service yet. Sign in once as a Global Administrator to add it.',
  });
  const bootstrap = await deps.pollDeviceCode(
    tenant,
    setup.BOOTSTRAP_CLIENT_ID,
    setup.BOOTSTRAP_SCOPES,
    'Microsoft Graph Command Line Tools',
    deps.current
  );
  const token = bootstrap.access_token;
  if (!token) throw new Error('Microsoft Entra did not return a setup token.');
  deps.assertRunning(deps.current);

  emit({ type: 'status', text: 'Adding the Microsoft Purview eDiscovery service…' });
  let downloadSp = await findByAppId(graph, token, setup.EDISCOVERY_DOWNLOAD_APP_ID);
  if (!downloadSp) {
    await createServicePrincipal(graph, token, setup.EDISCOVERY_DOWNLOAD_APP_ID, deps.sleep);
    downloadSp = await findByAppId(graph, token, setup.EDISCOVERY_DOWNLOAD_APP_ID);
  }
  if (!downloadSp || !downloadSp.id) {
    throw new Error('Microsoft Entra did not create the Purview eDiscovery service. The export stays in Purview.');
  }
  let indexed = setup.indexPermissions(downloadSp);
  let scopeId = indexed.delegated[setup.EDISCOVERY_DOWNLOAD_SCOPE];
  let roleId = indexed.application[setup.EDISCOVERY_DOWNLOAD_SCOPE];
  if (!scopeId && !roleId) {
    await deps.sleep(2000);
    downloadSp = await findByAppId(graph, token, setup.EDISCOVERY_DOWNLOAD_APP_ID);
    indexed = downloadSp ? setup.indexPermissions(downloadSp) : { delegated: {}, application: {} };
    scopeId = indexed.delegated[setup.EDISCOVERY_DOWNLOAD_SCOPE];
    roleId = indexed.application[setup.EDISCOVERY_DOWNLOAD_SCOPE];
  }
  if (!scopeId && !roleId) {
    throw new Error('This tenant published Purview eDiscovery without the download permission. The export stays in Purview.');
  }

  const filter = encodeURIComponent("appId eq '" + clientId + "'");
  const listed = await graph(
    token,
    'https://graph.microsoft.com/v1.0/applications?$filter=' + filter + '&$select=id,appId,requiredResourceAccess'
  );
  const application = listed.json && listed.json.value && listed.json.value[0];
  if (!application || !application.id) throw new Error('The Rubix Forensics app registration was not found.');
  const entries = [];
  if (scopeId) entries.push({ id: scopeId, type: 'Scope' });
  if (roleId) entries.push({ id: roleId, type: 'Role' });
  const required = setup.withResourceEntries(application.requiredResourceAccess, setup.EDISCOVERY_DOWNLOAD_APP_ID, entries);
  const already = JSON.stringify(application.requiredResourceAccess || []) === JSON.stringify(required);
  if (!already) {
    emit({ type: 'status', text: 'Adding the Purview download permission to Rubix Forensics…' });
    await graph(token, 'https://graph.microsoft.com/v1.0/applications/' + encodeURIComponent(application.id), {
      method: 'PATCH',
      body: { requiredResourceAccess: required },
    });
  }
  const clientSp = await findByAppId(graph, token, clientId);
  if (!clientSp || !clientSp.id) throw new Error('The Rubix Forensics service principal was not found.');
  if (scopeId) {
    await grantDelegated(graph, token, clientSp.id, downloadSp.id, [{
      id: scopeId,
      type: 'Scope',
      value: setup.EDISCOVERY_DOWNLOAD_SCOPE,
    }]);
  }
  if (roleId) {
    await grantRoles(graph, token, clientSp.id, downloadSp.id, [{
      id: roleId,
      type: 'Role',
      value: setup.EDISCOVERY_DOWNLOAD_SCOPE,
    }]);
  }
  emit({ type: 'status', text: 'Purview eDiscovery download is ready. Sign in once more to save the PST.' });
}

module.exports = { runSetup, runRemoval, ensureDownloadService };
