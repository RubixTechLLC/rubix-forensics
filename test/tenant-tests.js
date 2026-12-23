'use strict';

const assert = require('assert');
const fs = require('fs');
const os = require('os');
const path = require('path');

const { apiMessage } = require('../src/shared/api-error');
const download = require('../src/shared/download');
const oauth = require('../src/shared/oauth');
const mailboxes = require('../src/shared/mailboxes');
const trace = require('../src/shared/message-trace');
const eml = require('../src/shared/eml-paths');
const pst = require('../src/shared/pst-export');
const activity = require('../src/renderer/search-activity');
const ediscoveryHold = require('../src/shared/ediscovery-hold');
const tenantSetup = require('../src/shared/tenant-setup');
const zip = require('../src/shared/zip');

function addTenantTests(tests, test) {
  tests.push(() => test('plans the Entra app and only removes the recorded registration', () => {
    const graphSp = {
      oauth2PermissionScopes: [
        { value: 'User.Read', id: 'aaaaaaaa-aaaa-aaaa-aaaa-aaaaaaaaaaaa', isEnabled: true },
        { value: 'Mail.Read', id: 'bbbbbbbb-bbbb-bbbb-bbbb-bbbbbbbbbbbb', isEnabled: false },
      ],
      appRoles: [
        { value: 'Mail.Read', id: 'cccccccc-cccc-cccc-cccc-cccccccccccc', isEnabled: true },
      ],
    };
    const exchangeSp = {
      oauth2PermissionScopes: [
        { value: 'Exchange.AdminAPI.Manage', id: 'dddddddd-dddd-dddd-dddd-dddddddddddd', isEnabled: true },
      ],
      appRoles: [],
    };
    const plan = tenantSetup.planPermissions(graphSp, exchangeSp);
    assert.ok(plan.missing.indexOf('Mail.Read') !== -1);
    assert.ok(plan.missing.indexOf('Exchange.Manage') !== -1);
    const body = tenantSetup.applicationBody(plan);
    assert.strictEqual(body.displayName, 'Rubix Forensics');
    assert.strictEqual(body.isFallbackPublicClient, true);
    assert.ok(body.requiredResourceAccess.some((entry) => entry.resourceAppId === tenantSetup.GRAPH_APP_ID));
    assert.strictEqual(
      tenantSetup.exchangeScopeList(plan.exchangeDelegated),
      'https://outlook.office365.com/Exchange.AdminAPI.Manage'
    );
    const record = tenantSetup.sanitizeSetup({
      appId: '11111111-1111-1111-1111-111111111111',
      applicationObjectId: '22222222-2222-2222-2222-222222222222',
      createdMessageTrace: true,
      messageTraceSpId: 'not-a-guid',
    });
    assert.strictEqual(record.createdMessageTrace, true);
    assert.strictEqual(record.messageTraceSpId, '');
    assert.strictEqual(tenantSetup.sanitizeSetup({ appId: 'nope' }), null);
    assert.strictEqual(tenantSetup.sameApplication({
      appId: record.appId,
      displayName: 'Rubix Forensics',
    }, record), true);
    assert.strictEqual(tenantSetup.sameApplication({
      appId: record.appId,
      displayName: 'Other app',
    }, record), false);
    assert.strictEqual(tenantSetup.sanitizeExchangeScopes('https://outlook.office365.com/Exchange.Manage https://graph.microsoft.com/Mail.Read'), '');
    assert.strictEqual(tenantSetup.BOOTSTRAP_CLIENT_ID, '14d82eec-204b-4c2f-b7e8-296a70dab67e');
  }));

  tests.push(() => test('reads a Graph error and a token error', () => {
    assert.strictEqual(
      apiMessage(403, '{"error":{"code":"Authorization_RequestDenied","message":"Insufficient privileges"}}'),
      'Authorization_RequestDenied: Insufficient privileges'
    );
    assert.ok(apiMessage(400, '{"error_description":"AADSTS7000215: Invalid client secret."}').includes('Invalid client secret'));
    assert.strictEqual(apiMessage(502, ''), 'HTTP 502');
    const holdError = apiMessage(400, JSON.stringify({
      error: {
        code: 'BadRequest',
        message: 'Error executing cmdlet',
        details: [{
          message: 'Ex163984|Microsoft.Exchange.Management.Tasks.RecipientTaskException|The license does not permit a litigation hold.',
        }],
        innererror: { message: 'Error executing cmdlet' },
      },
    }));
    assert.ok(holdError.includes('does not permit a litigation hold'));
    assert.ok(!holdError.includes('RecipientTaskException'));
    assert.strictEqual(holdError.indexOf('Error executing cmdlet Error executing cmdlet'), -1);
  }));

  tests.push(() => test('refuses export links that are not Microsoft https hosts', () => {
    assert.strictEqual(download.allowedDownloadHost('graph.microsoft.com'), true);
    assert.strictEqual(download.allowedDownloadHost('nam.blob.core.windows.net'), true);
    assert.strictEqual(download.allowedDownloadHost('gccm.proxyservice.ediscovery.gcc.svc.cloud.microsoft'), true);
    assert.strictEqual(download.allowedDownloadHost('cloud.microsoft.evil.test'), false);
    assert.strictEqual(download.allowedDownloadHost('evilmicrosoft.com'), false);
    assert.strictEqual(download.allowedDownloadHost('microsoft.com.evil.test'), false);
    assert.throws(() => download.assertDownloadUrl('http://graph.microsoft.com/file'), /https/);
    assert.throws(() => download.assertDownloadUrl('https://user:pass@graph.microsoft.com/file'), /credentials/);
    assert.throws(() => download.assertDownloadUrl('https://files.example.com/a.pst'), /not a Microsoft host/);
    const sas = new URL('https://contoso.blob.core.windows.net/export/a.pst?sig=abc');
    assert.strictEqual(download.linkCarriesSas(sas), true);
    assert.strictEqual(download.isSignInHost('login.microsoftonline.com'), true);
    assert.strictEqual(download.isSignInHost('gccm.proxyservice.ediscovery.gcc.svc.cloud.microsoft'), false);
    assert.strictEqual(download.isEdiscoveryProxy('gccm.proxyservice.ediscovery.gcc.svc.cloud.microsoft'), true);
    assert.strictEqual(download.isEdiscoveryProxy('contoso.blob.core.windows.net'), false);
    const proxy = new URL('https://gccm.proxyservice.ediscovery.gcc.svc.cloud.microsoft/ediscovery/api/proxy/export');
    const headers = download.pstDownloadHeaders(proxy, 'token-value');
    assert.strictEqual(headers.Authorization, 'Bearer token-value');
    assert.strictEqual(headers['X-AllowWithAADToken'], 'true');
    assert.deepStrictEqual(download.pstDownloadHeaders(sas, 'token-value'), {});
    assert.strictEqual(download.isSignInFailure({ code: 'signin' }), true);
    const payload = Buffer.from(JSON.stringify({
      IsDirectDownloadProxy: true,
      Size: 5,
      Token: 'secret-value',
    })).toString('base64');
    const facts = download.safeLinkFacts(new URL(
      'https://gccm.proxyservice.ediscovery.gcc.svc.cloud.microsoft/ediscovery/api/proxy/export(' + payload + ')?sig=secret'
    ));
    assert.ok(facts.includes('IsDirectDownloadProxy=true'));
    assert.ok(facts.includes('Size=5'));
    assert.ok(facts.includes('Token'));
    assert.ok(!facts.includes('secret'));
    assert.ok(facts.includes('sig'));
    assert.strictEqual(download.isSignInFailure({ status: 401 }), false);
  }));

  tests.push(() => test('sign-in asks for the Graph scopes the tenant granted', () => {
    // Message trace is readable with a delegated token, so the setup grants the
    // scope and sign-in has to ask for it. A tenant set up before this keeps
    // the built-in list rather than requesting a scope it never consented to.
    const granted = tenantSetup.graphScopeList([
      { value: 'Mail.Read' },
      { value: 'eDiscovery.ReadWrite.All' },
      { value: 'ExchangeMessageTrace.Read.All' },
    ]);
    assert.strictEqual(granted, 'Mail.Read eDiscovery.ReadWrite.All ExchangeMessageTrace.Read.All');
    assert.strictEqual(tenantSetup.sanitizeGraphScopes(granted), granted);
    assert.strictEqual(tenantSetup.sanitizeGraphScopes(''), '');
    // A stored value may not carry a host, so it cannot redirect the sign-in.
    assert.strictEqual(tenantSetup.sanitizeGraphScopes('https://evil.example/.default'), '');
    assert.strictEqual(tenantSetup.sanitizeGraphScopes('Mail.Read https://evil.example/x'), '');
    // Dropped silently rather than sent on, when a tenant lists something odd.
    assert.strictEqual(tenantSetup.graphScopeList([{ value: 'Mail.Read' }, { value: 'has space' }]), 'Mail.Read');
    assert.strictEqual(tenantSetup.graphScopeList([]), '');

    const refreshed = oauth.refreshBody('app', 'refresh-value', 'graph', 'offline_access Mail.Read');
    assert.ok(refreshed.includes('offline_access'));
    assert.ok(refreshed.includes('Mail.Read'));
    assert.ok(!refreshed.includes('eDiscovery.ReadWrite.All'));
    // No override keeps the built-in list, so an old connection is unchanged.
    const builtIn = oauth.refreshBody('app', 'refresh-value', 'graph', '');
    assert.ok(builtIn.includes('eDiscovery.ReadWrite.All'));
    assert.strictEqual(builtIn, oauth.refreshBody('app', 'refresh-value', 'graph'));
  }));

  tests.push(() => test('builds Entra requests and reads the signed-in account', () => {
    assert.strictEqual(
      oauth.authority('contoso.onmicrosoft.com'),
      'https://login.microsoftonline.com/contoso.onmicrosoft.com'
    );
    assert.throws(() => oauth.authority('https://contoso.onmicrosoft.com'), /tenant id/);
    assert.throws(() => oauth.authority(''), /tenant id/);
    const body = oauth.formBody({ scope: 'Mail.Read offline_access', client_id: 'abc' });
    assert.ok(body.includes('Mail.Read+offline_access') || body.includes('Mail.Read%20offline_access'));
    assert.ok(oauth.deviceCodeBody('11111111-1111-1111-1111-111111111111', 'graph').includes('eDiscovery.ReadWrite.All'));
    const exchangeBody = oauth.deviceCodeBody('11111111-1111-1111-1111-111111111111', 'exchange');
    assert.ok(exchangeBody.includes('https%3A%2F%2Foutlook.office365.com%2FExchange.AdminAPI.Manage') || exchangeBody.includes('outlook.office365.com%2FExchange.AdminAPI.Manage') || exchangeBody.includes('outlook.office365.com/Exchange.AdminAPI.Manage'));
    assert.ok(!/(^|&)scope=Exchange\.ManageV2(&|$)/.test(exchangeBody));
    assert.ok(oauth.clientCredentialsBody('app', 'secret', 'exchange').includes('outlook.office365.com'));
    assert.strictEqual(
      oauth.legacyTokenUrl('11111111-1111-1111-1111-111111111111'),
      'https://login.microsoftonline.com/11111111-1111-1111-1111-111111111111/oauth2/token'
    );
    const attempts = oauth.ediscoveryCredentialAttempts('app', 'secret-value');
    assert.strictEqual(attempts.length, 3);
    assert.strictEqual(attempts[0].version, 'v1');
    assert.ok(attempts[0].body.includes('resource=' + oauth.EDISCOVERY_DOWNLOAD_APP_ID));
    assert.ok(attempts[1].body.includes('https%3A%2F%2F' + oauth.EDISCOVERY_DOWNLOAD_APP_ID));
    assert.ok(attempts[2].body.includes('api%3A%2F%2F' + oauth.EDISCOVERY_DOWNLOAD_APP_ID));
    const obo = oauth.onBehalfOfBody('app', 'secret-value', 'assertion-value', 'scope-value');
    assert.ok(obo.includes('on_behalf_of'));
    assert.ok(obo.includes('assertion-value'));
    assert.ok(obo.includes('scope-value'));
    assert.strictEqual(pst.caseMemberMissing([], 'a@contoso.com'), true);
    assert.strictEqual(pst.caseMemberMissing([{ smtpAddress: 'A@contoso.com' }], 'a@contoso.com'), false);
    assert.strictEqual(pst.caseMemberMissing([{ smtpAddress: 'other@contoso.com' }], 'a@contoso.com'), true);
    assert.strictEqual(pst.caseMemberMissing([], ''), false);
    const complianceBody = oauth.deviceCodeBody('11111111-1111-1111-1111-111111111111', 'compliance');
    assert.ok(complianceBody.includes('offline_access'));
    assert.ok(complianceBody.includes('ps.compliance.protection.outlook.com'));
    assert.ok(!oauth.clientCredentialsBody('app', 'secret', 'compliance').includes('ps.compliance'));
    assert.strictEqual(oauth.complianceScopeRejected('AADSTS650053 The app asked for a scope that does not exist.'), true);
    assert.strictEqual(oauth.complianceScopeRejected('The sign-in was declined.'), false);
    assert.strictEqual(oauth.COMPLIANCE_POWERSHELL_CLIENT_ID, 'fb78d390-0c51-40cd-8e17-fdbfab77341b');
    const tenantId = '400af4aa-d697-43c2-907f-656ab0737b64';
    assert.strictEqual(
      tenantSetup.complianceInvokeUrl(tenantId),
      'https://ps.compliance.protection.outlook.com/adminapi/beta/' + tenantId + '/InvokeCommand'
    );
    assert.strictEqual(tenantSetup.allowedComplianceHost('ps.compliance.protection.outlook.com'), true);
    assert.strictEqual(tenantSetup.allowedComplianceHost('eur02b.ps.compliance.protection.outlook.com'), true);
    assert.strictEqual(tenantSetup.allowedComplianceHost('outlook.office365.com'), false);
    assert.strictEqual(tenantSetup.allowedComplianceHost('ps.compliance.protection.outlook.com.evil.test'), false);
    const invokeUrl = tenantSetup.complianceInvokeUrl(tenantId);
    assert.strictEqual(
      tenantSetup.complianceFollowUrl(invokeUrl, 'https://eur02b.ps.compliance.protection.outlook.com/adminapi/beta/' + tenantId + '/InvokeCommand'),
      'https://eur02b.ps.compliance.protection.outlook.com/adminapi/beta/' + tenantId + '/InvokeCommand'
    );
    assert.strictEqual(
      tenantSetup.complianceFollowUrl(invokeUrl, 'https://nam02.admin.protection.outlook.com/some/other/path'),
      invokeUrl.replace('ps.compliance.protection.outlook.com', 'nam02.ps.compliance.protection.outlook.com')
    );
    assert.throws(
      () => tenantSetup.complianceFollowUrl(invokeUrl, 'https://login.microsoftonline.com/common'),
      /login\.microsoftonline\.com/
    );
    const roleCommands = tenantSetup.purviewRoleCommands(
      '22222222-2222-2222-2222-222222222222',
      '33333333-3333-3333-3333-333333333333',
      'ada@contoso.com'
    );
    assert.strictEqual(roleCommands.length, 5);
    assert.strictEqual(roleCommands[0].body.CmdletInput.CmdletName, 'New-ServicePrincipal');
    assert.strictEqual(roleCommands[0].body.CmdletInput.Parameters.ObjectId, '33333333-3333-3333-3333-333333333333');
    assert.strictEqual(roleCommands[0].body.CmdletInput.Parameters.DisplayName, 'Rubix Forensics');
    assert.strictEqual(roleCommands[1].body.CmdletInput.Parameters.Identity, 'eDiscoveryManager');
    assert.strictEqual(roleCommands[1].body.CmdletInput.Parameters.Member, '33333333-3333-3333-3333-333333333333');
    assert.strictEqual(roleCommands[2].body.CmdletInput.Parameters.User, '33333333-3333-3333-3333-333333333333');
    assert.strictEqual(roleCommands[3].body.CmdletInput.Parameters.Member, 'ada@contoso.com');
    assert.strictEqual(roleCommands[4].body.CmdletInput.Parameters.User, 'ada@contoso.com');
    assert.strictEqual(tenantSetup.purviewRoleCommands('22222222-2222-2222-2222-222222222222', '33333333-3333-3333-3333-333333333333', '').length, 3);
    const serviceRetry = tenantSetup.servicePrincipalBody(
      '22222222-2222-2222-2222-222222222222',
      '33333333-3333-3333-3333-333333333333',
      'service'
    );
    assert.strictEqual(serviceRetry.CmdletInput.Parameters.ServiceId, '33333333-3333-3333-3333-333333333333');
    assert.ok(!serviceRetry.CmdletInput.Parameters.ObjectId);
    const bothIds = tenantSetup.servicePrincipalBody(
      '22222222-2222-2222-2222-222222222222',
      '33333333-3333-3333-3333-333333333333',
      'both'
    );
    assert.strictEqual(bothIds.CmdletInput.Parameters.ObjectId, bothIds.CmdletInput.Parameters.ServiceId);
    assert.strictEqual(tenantSetup.purviewRoleExists('The service principal already exists.'), true);
    assert.strictEqual(tenantSetup.purviewRoleExists('already a member of the role group'), true);
    assert.strictEqual(tenantSetup.purviewRoleExists('Access denied'), false);
    assert.strictEqual(tenantSetup.wantsServiceId("A parameter cannot be found that matches parameter name 'ObjectId'."), true);
    assert.strictEqual(tenantSetup.wantsServiceId('Access denied'), false);
    assert.strictEqual(tenantSetup.wantsBothIds('ServiceId is required.'), true);
    assert.strictEqual(tenantSetup.roleGroupMissing("The role group eDiscoveryManager couldn't be found."), true);
    assert.strictEqual(tenantSetup.roleGroupMemberBody('ada@contoso.com', 'eDiscovery Manager').CmdletInput.Parameters.Identity, 'eDiscovery Manager');
    const downloadBody = oauth.deviceCodeBody('11111111-1111-1111-1111-111111111111', 'ediscovery');
    assert.ok(downloadBody.includes('eDiscovery.Download.Read'));
    assert.ok(downloadBody.includes(oauth.EDISCOVERY_DOWNLOAD_APP_ID));
    assert.strictEqual(oauth.EDISCOVERY_DOWNLOAD_APP_ID, tenantSetup.EDISCOVERY_DOWNLOAD_APP_ID);
    const downloadPlan = tenantSetup.planPermissions(
      { oauth2PermissionScopes: [], appRoles: [] },
      { oauth2PermissionScopes: [], appRoles: [] },
      {
        oauth2PermissionScopes: [
          { value: 'eDiscovery.Download.Read', id: 'eeeeeeee-eeee-eeee-eeee-eeeeeeeeeeee', isEnabled: true },
        ],
        appRoles: [],
      }
    );
    assert.ok(downloadPlan.downloadDelegated.some((entry) => entry.value === 'eDiscovery.Download.Read'));
    assert.ok(downloadPlan.requiredResourceAccess.some((entry) => entry.resourceAppId === tenantSetup.EDISCOVERY_DOWNLOAD_APP_ID));
    const merged = tenantSetup.withDelegatedScope(
      [{ resourceAppId: tenantSetup.GRAPH_APP_ID, resourceAccess: [{ id: 'aaaaaaaa-aaaa-aaaa-aaaa-aaaaaaaaaaaa', type: 'Scope' }] }],
      tenantSetup.EDISCOVERY_DOWNLOAD_APP_ID,
      'eeeeeeee-eeee-eeee-eeee-eeeeeeeeeeee'
    );
    assert.strictEqual(merged.length, 2);
    assert.strictEqual(merged[1].resourceAccess[0].type, 'Scope');
    const again = tenantSetup.withDelegatedScope(merged, tenantSetup.EDISCOVERY_DOWNLOAD_APP_ID, 'eeeeeeee-eeee-eeee-eeee-eeeeeeeeeeee');
    assert.strictEqual(again[1].resourceAccess.length, 1);
    const withRole = tenantSetup.withResourceEntries(again, tenantSetup.EDISCOVERY_DOWNLOAD_APP_ID, [
      { id: 'ffffffff-ffff-ffff-ffff-ffffffffffff', type: 'Role' },
    ]);
    assert.strictEqual(withRole[1].resourceAccess.length, 2);
    const header = Buffer.from(JSON.stringify({ roles: ['eDiscovery.Download.Read'] })).toString('base64url');
    assert.strictEqual(oauth.downloadTokenAllows('a.' + header + '.c'), true);
    const delegated = Buffer.from(JSON.stringify({ scp: 'eDiscovery.Download.Read' })).toString('base64url');
    assert.strictEqual(oauth.downloadTokenAllows('a.' + delegated + '.c'), true);
    assert.strictEqual(oauth.downloadTokenAllows('a.' + Buffer.from('{}').toString('base64url') + '.c'), false);
    const audience = Buffer.from(JSON.stringify({ aud: oauth.EDISCOVERY_DOWNLOAD_APP_ID })).toString('base64url');
    assert.strictEqual(oauth.downloadTokenAllows('a.' + audience + '.c'), true);
    const checked = oauth.checkConnection({
      tenant: '11111111-1111-1111-1111-111111111111',
      clientId: '22222222-2222-2222-2222-222222222222',
      mode: 'device',
    });
    assert.strictEqual(checked.mode, 'device');
    assert.throws(() => oauth.checkConnection({
      tenant: 'contoso.onmicrosoft.com',
      clientId: 'not-a-guid',
      mode: 'secret',
      secret: 'supersecretvalue',
    }), /application \(client\) id/);

    const payload = Buffer.from(JSON.stringify({ preferred_username: 'ada@contoso.com' })).toString('base64url');
    const token = 'aaa.' + payload + '.sig';
    assert.strictEqual(oauth.accountLabel(token, 'app'), 'ada@contoso.com');
    assert.strictEqual(oauth.anchorMailbox(token, 'contoso.onmicrosoft.com'), 'UPN:ada@contoso.com');
    assert.ok(oauth.anchorMailbox('not-a-jwt', 'contoso.onmicrosoft.com').startsWith('APP:SystemMailbox'));
    assert.ok(oauth.tokenExpiry(3600, 0) < 3600 * 1000);
    assert.strictEqual(oauth.safeVerificationUrl('https://evil.example/devicelogin'), 'https://microsoft.com/devicelogin');
    assert.ok(oauth.safeVerificationUrl('https://login.microsoftonline.com/common/oauth2/deviceauth').includes('login.microsoftonline.com'));
  }));

  tests.push(() => test('normalizes Exchange mailboxes and skips non-mailboxes', () => {
    const page = {
      value: [
        JSON.stringify({
          DisplayName: 'Ada Lovelace',
          PrimarySmtpAddress: 'ada@contoso.com',
          RecipientTypeDetails: 'UserMailbox',
          LitigationHoldEnabled: true,
          LitigationHoldDuration: '365.00:00:00',
          LitigationHoldDate: '/Date(1700000000000)/',
          LitigationHoldOwner: 'legal@contoso.com',
          AccountDisabled: false,
          ExchangeGuid: 'aaaaaaaa-aaaa-aaaa-aaaa-aaaaaaaaaaaa',
        }),
        {
          DisplayName: 'Discovery Search',
          PrimarySmtpAddress: 'discovery@contoso.com',
          RecipientTypeDetails: 'DiscoveryMailbox',
        },
        {
          DisplayName: 'Shared',
          PrimarySmtpAddress: { Address: 'shared@contoso.com' },
          RecipientTypeDetails: 'SharedMailbox',
          LitigationHoldEnabled: 'False',
        },
      ],
    };
    const list = mailboxes.normalizeMailboxList(mailboxes.recordsFromCommand(page));
    assert.deepStrictEqual(list.map((box) => box.email), ['ada@contoso.com', 'shared@contoso.com']);
    assert.strictEqual(list[0].holdEnabled, true);
    assert.strictEqual(list[0].holdDuration, '365 days');
    assert.ok(list[0].holdSince.startsWith('2023-11-14'));
    assert.strictEqual(list[0].holdOwner, 'legal@contoso.com');
    assert.strictEqual(list[1].holdEnabled, false);
    assert.strictEqual(list[1].holdDuration, '');

    const graph = mailboxes.normalizeMailboxList([
      { id: '1', displayName: 'Bob', mail: 'bob@contoso.com', accountEnabled: true, userType: 'Member' },
      { id: '2', displayName: 'Guest', mail: 'guest@contoso.com', userType: 'Guest' },
      { id: '3', displayName: 'No mail', userPrincipalName: 'nomail@contoso.com', userType: 'Member' },
    ]);
    assert.deepStrictEqual(graph.map((box) => box.email), ['bob@contoso.com']);
    assert.strictEqual(graph[0].holdEnabled, null);
    assert.strictEqual(graph[0].source, 'graph');
  }));

  tests.push(() => test('builds a litigation hold command and rejects a bad duration', () => {
    const on = mailboxes.holdParameters({ enabled: true, durationDays: '', comment: 'Matter 12', owner: 'legal@contoso.com' });
    assert.deepStrictEqual(on, {
      LitigationHoldEnabled: true,
      LitigationHoldDuration: 'Unlimited',
      RetentionComment: 'Matter 12',
      LitigationHoldOwner: 'legal@contoso.com',
    });
    const timed = mailboxes.holdParameters({ enabled: true, durationDays: '365' });
    assert.strictEqual(timed.LitigationHoldDuration, 365);
    assert.strictEqual(timed.LitigationHoldEnabled, true);
    const off = mailboxes.holdParameters({ enabled: false, durationDays: '10', comment: '' });
    assert.deepStrictEqual(off, { LitigationHoldEnabled: false });
    assert.throws(() => mailboxes.holdParameters({ enabled: true, durationDays: '0' }), /duration/);
    const body = mailboxes.setHoldBody('ada@contoso.com', on);
    assert.strictEqual(body.CmdletInput.CmdletName, 'Set-Mailbox');
    assert.strictEqual(body.CmdletInput.Parameters.Identity, 'ada@contoso.com');
    assert.strictEqual(body.CmdletInput.Parameters.LitigationHoldEnabled, true);
  }));

  tests.push(() => test('splits message trace into 10-day windows and escapes the filter', () => {
    const now = Date.parse('2026-11-25T12:00:00Z');
    const windows = trace.traceWindows('2026-11-01T00:00:00Z', '2026-11-25T00:00:00Z', now);
    assert.strictEqual(windows.length, 3);
    assert.strictEqual(windows[0].start, '2026-11-01T00:00:00Z');
    assert.ok(windows[2].end.startsWith('2026-11-25T00:00:00'));
    assert.throws(() => trace.traceWindows('2026-01-01T00:00:00Z', '2026-01-02T00:00:00Z', now), /90 days/);
    assert.throws(() => trace.traceWindows('2026-11-20T00:00:00Z', '2026-11-19T00:00:00Z', now), /after the start/);
    const query = trace.normalizeQuery({
      sender: 'ada@contoso.com',
      recipient: "bob.o'hara@contoso.com",
      subject: "quarter's report",
      status: 'Delivered',
      messageId: '<abc@contoso.com>',
      start: windows[0].start,
      end: windows[0].end,
    });
    const filter = trace.traceFilter(windows[0], query);
    assert.ok(filter.includes("senderAddress eq 'ada@contoso.com'"));
    assert.ok(filter.includes("recipientAddress eq 'bob.o''hara@contoso.com'"));
    assert.ok(filter.includes("contains(subject, 'quarter''s report')"));
    assert.ok(filter.includes("status eq 'delivered'"));
    assert.ok(filter.includes("messageId eq '<abc@contoso.com>'"));
    assert.throws(() => trace.normalizeQuery({ status: 'deleted', start: windows[0].start, end: windows[0].end }), /status/);
    const detail = trace.detailUrl('4451a062-48cb-4e80-a8c0-196330437ae6', 'bob@contoso.com');
    assert.ok(detail.includes("/getDetailsByRecipient(recipientAddress='bob@contoso.com')"));
    assert.ok(trace.traceErrorHint('service principal was not found').includes('8bd644d1-64a1-4d4b-ae52-2e0cbf64e373'));
  }));

  tests.push(() => test('names EML files inside the mailbox folder and keeps them unique', () => {
    const byId = new Map([
      ['root', { id: 'root', displayName: 'Inbox', parentFolderId: null }],
      ['child', { id: 'child', displayName: 'Invoices/2026', parentFolderId: 'root' }],
    ]);
    assert.deepStrictEqual(eml.folderPath(byId.get('child'), byId), ['Inbox', 'Invoices/2026']);
    const used = new Set();
    const message = {
      subject: 'Pay <now>: wire?',
      receivedDateTime: '2026-11-01T15:04:00Z',
      internetMessageId: '<abc@contoso.com>',
      id: 'm1',
    };
    const first = eml.emlEntryName('ada@contoso.com', eml.folderPath(byId.get('child'), byId), message, used);
    const second = eml.emlEntryName('ada@contoso.com', eml.folderPath(byId.get('child'), byId), message, used);
    assert.ok(first.startsWith('ada@contoso.com/Inbox/Invoices 2026/'));
    assert.ok(first.endsWith('.eml'));
    assert.ok(!first.includes('<'));
    assert.notStrictEqual(first, second);
    assert.ok(second.includes('(2)'));
  }));

  tests.push(() => test('builds a Purview PST export for mailbox content only', () => {
    const source = pst.mailboxSourceBody('ada@contoso.com');
    assert.strictEqual(source.dataSource.email, 'ada@contoso.com');
    assert.strictEqual(source.dataSource.includedSources, 'mailbox');
    const search = pst.searchBody('Whole mailbox');
    assert.strictEqual(search.contentQuery, '');
    assert.strictEqual(search.dataSourceScopes, 'none');
    assert.strictEqual(search['noncustodialSources@odata.bind'], undefined);
    const added = pst.additionalMailboxSource('ada@contoso.com');
    assert.strictEqual(added.email, 'ada@contoso.com');
    assert.strictEqual(added.includedSources, 'mailbox');
    const body = pst.pstExportBody('Export');
    assert.strictEqual(body.exportFormat, 'pst');
    const running = pst.operationStatusText('PST export', { status: 'running', percent: 0 });
    assert.ok(running.includes('answered the status check'));
    assert.ok(running.includes('reports 0%'));
    assert.ok(running.includes('file is saved'));
    assert.strictEqual(
      pst.operationStatusText('Collection', { status: 'succeeded', percent: 100 }),
      'Collection: succeeded (100%)'
    );
    assert.ok(body.additionalOptions.includes('splitSource'));
    assert.ok(!body.additionalOptions.includes('advancedIndexing'));
    assert.strictEqual(
      pst.anyTermsQuery(['Jane Roe', 'Dr. Roe', 'Dr. Vance']),
      '"Jane Roe" OR "Dr. Roe" OR "Dr. Vance"'
    );
    assert.strictEqual(
      pst.correspondenceQuery(['ada@contoso.com', 'Ada@contoso.com'], 'Roe'),
      '(participants:"ada@contoso.com") AND "Roe"'
    );
    const wide = pst.querySearchBody('Names', '"Jane Roe"', 'allTenantMailboxes');
    assert.strictEqual(wide.dataSourceScopes, 'allTenantMailboxes');
    assert.strictEqual(wide.contentQuery, '"Jane Roe"');
    assert.ok(wide.description.includes('online archives'));
    assert.ok(wide.description.includes('No date limit'));
    const dated = pst.querySearchBody('Names', '("Jane Roe") AND (received>=2024-12-01 AND received<=2026-12-01)', 'allTenantMailboxes');
    assert.ok(dated.description.includes('Limited to the received dates'));
    assert.ok(!dated.description.includes('No date limit'));
    assert.strictEqual(pst.querySearchBody('One', '"Roe"', 'none').dataSourceScopes, 'none');
    assert.throws(() => pst.anyTermsQuery(['bad "quote"']), /quotes/);

    // Names given without mailboxes are matched as text, so a message that
    // only mentions someone is collected too. participants: would miss it.
    assert.strictEqual(
      pst.termsWithKeywordQuery(['Jane Roe', 'Dr. Roe', 'Dr. Vance'], 'Roe'),
      '("Jane Roe" OR "Dr. Roe" OR "Dr. Vance") AND "Roe"'
    );
    assert.strictEqual(
      pst.termsWithKeywordQuery('Jane Roe\nDr. Roe', 'Roe'),
      '("Jane Roe" OR "Dr. Roe") AND "Roe"'
    );
    // Duplicates collapse the same way the plain term search collapses them.
    assert.strictEqual(
      pst.termsWithKeywordQuery(['Dr. Roe', 'dr. roe'], 'Roe'),
      '("Dr. Roe") AND "Roe"'
    );
    assert.throws(() => pst.termsWithKeywordQuery([], 'Roe'), /at least one search term/);
    assert.throws(() => pst.termsWithKeywordQuery(['Dr. Roe'], ''), /Enter a search term/);
    assert.throws(() => pst.termsWithKeywordQuery(['Dr. Roe'], 'bad "quote"'), /quotes/);

    // No date restriction is the common case and has to add no clause at all,
    // so a whole-mailbox collection stays a blank query.
    assert.strictEqual(pst.dateRangeQuery('', ''), '');
    assert.strictEqual(pst.withDateRange('', '', ''), '');
    assert.strictEqual(pst.withDateRange('"term"', '', ''), '"term"');
    assert.strictEqual(
      pst.dateRangeQuery('2025-01-01', '2025-12-31'),
      '(received>=2025-01-01 AND received<=2025-12-31)'
    );
    assert.strictEqual(pst.dateRangeQuery('2025-01-01', ''), 'received>=2025-01-01');
    assert.strictEqual(pst.dateRangeQuery('', '2025-12-31'), 'received<=2025-12-31');
    // A range with no query collects everything in that range.
    assert.strictEqual(pst.withDateRange('', '2025-01-01', ''), 'received>=2025-01-01');
    assert.strictEqual(
      pst.withDateRange('"a" OR "b"', '2025-01-01', '2025-12-31'),
      '("a" OR "b") AND (received>=2025-01-01 AND received<=2025-12-31)'
    );
    assert.throws(() => pst.dateRangeQuery('2025-13-01', ''), /not a real date/);
    assert.throws(() => pst.dateRangeQuery('01/02/2025', ''), /YYYY-MM-DD/);
    assert.throws(() => pst.dateRangeQuery('2025-12-31', '2025-01-01'), /after the end date/);
    assert.ok(body.exportCriteria.includes('partiallyIndexed'));
    const hits = pst.searchHitExportBody('Export');
    assert.strictEqual(hits.exportCriteria, 'searchHits');
    assert.strictEqual(hits.exportLocation, 'responsiveLocations');
    assert.ok(!hits.additionalOptions.includes('splitSource'));
    assert.strictEqual(
      pst.operationUrl('/security/cases/ediscoveryCases/1/operations/2'),
      'https://graph.microsoft.com/v1.0/security/cases/ediscoveryCases/1/operations/2'
    );
    const files = pst.exportFiles({
      status: 'succeeded',
      exportFileMetadata: [{ fileName: 'ada.pst', downloadUrl: 'https://contoso.blob.core.windows.net/a.pst', size: 10 }],
    });
    assert.strictEqual(files[0].fileName, 'ada.pst');
    assert.strictEqual(pst.formatBytes(0), '0 B');
    assert.strictEqual(pst.formatBytes(1536), '1.5 KB');
    assert.strictEqual(pst.packageSummary([
      { size: 10 * 1024 * 1024 * 1024 },
      { size: 512 * 1024 * 1024 },
    ]), '2 files, 10.5 GB');
    assert.strictEqual(pst.packageSummary([{ size: 0 }]), '1 file');
    const used = new Set();
    assert.strictEqual(pst.safeDownloadName('../ada.pst', used), 'ada.pst');
    assert.ok(pst.safeDownloadName('ada.pst', used).includes('(2)'));
  }));

  tests.push(() => test('builds a Purview eDiscovery hold for people, groups, and sites', () => {
    assert.strictEqual(ediscoveryHold.holdIsUnsupported('Your license does not permit a litigation hold.'), true);
    assert.strictEqual(ediscoveryHold.holdIsUnsupported('MethodNotAllowed: not supported for standard cases'), true);
    assert.strictEqual(ediscoveryHold.holdIsUnsupported('The sign-in expired.'), false);
    const mailboxHold = ediscoveryHold.legalHoldBody('Jane Roe mailbox', 'Keep until released.', '');
    assert.strictEqual(mailboxHold.displayName, 'Jane Roe mailbox');
    assert.strictEqual(mailboxHold.contentQuery, undefined);
    const queryHold = ediscoveryHold.legalHoldBody('Keyword Roe', '', '"Roe"');
    assert.strictEqual(queryHold.contentQuery, '"Roe"');
    assert.strictEqual(ediscoveryHold.holdMailboxSource('ada@contoso.com').includedSources, 'mailbox');
    assert.strictEqual(
      ediscoveryHold.holdProgressText('Keyword Roe', {
        finished: 2,
        total: 10,
        placed: 1,
        failed: 1,
        detail: 'ada@contoso.com failed. HTTP 429',
      }),
      'Hold "Keyword Roe" is running.\n2 of 10 finished. 1 placed, 1 failed.\nada@contoso.com failed. HTTP 429'
    );
    assert.strictEqual(ediscoveryHold.policyVerdict('success'), 'applied');
    assert.strictEqual(ediscoveryHold.policyVerdict('pending'), 'applying');
    assert.strictEqual(ediscoveryHold.holdErrorRetryable(500, 'InternalServerError'), true);
    assert.strictEqual(ediscoveryHold.holdErrorRetryable(0, 'An unexpected error occurred.'), true);
    assert.strictEqual(ediscoveryHold.holdErrorRetryable(400, 'The mailbox address is invalid.'), false);
    assert.strictEqual(
      ediscoveryHold.holdErrorRetryable(0, 'Could not reach Microsoft 365. getaddrinfo ENOTFOUND graph.microsoft.com'),
      true
    );
    assert.strictEqual(ediscoveryHold.isRubixCaseName('Rubix Forensics preservation 20261130T191405Z'), true);
    assert.strictEqual(ediscoveryHold.isRubixCaseName('Rubix Forensics'), true);
    assert.strictEqual(ediscoveryHold.isRubixCaseName('Other matter'), false);
    assert.strictEqual(ediscoveryHold.isRubixCaseName('Rubix ForensicsExtra'), false);
    const listed = ediscoveryHold.collectionList([
      { displayName: 'Older', createdDateTime: '2026-01-01T00:00:00Z' },
      { displayName: '  Newer  ', createdDateTime: '2026-02-01T00:00:00Z', status: 'active' },
      { displayName: 'Newer', createdDateTime: '2026-02-01T00:00:00Z' },
      { displayName: '   ' },
    ]);
    assert.deepStrictEqual(listed.map((row) => row.name), ['Newer', 'Older']);
    assert.strictEqual(listed[0].status, 'active');
    const batchPath = ediscoveryHold.graphBatchPath(
      'https://graph.microsoft.com/v1.0/security/cases/ediscoveryCases/case-1/legalHolds/hold-1/userSources'
    );
    assert.strictEqual(batchPath, '/security/cases/ediscoveryCases/case-1/legalHolds/hold-1/userSources');
    const batch = ediscoveryHold.holdBatchBody(batchPath, ['a@contoso.com', 'b@contoso.com']);
    assert.strictEqual(batch.requests.length, 2);
    assert.strictEqual(batch.requests[1].body.email, 'b@contoso.com');
    assert.strictEqual(batch.requests[1].body.includedSources, 'mailbox');
    assert.strictEqual(ediscoveryHold.classifyHoldStatus(201, ''), 'placed');
    assert.strictEqual(ediscoveryHold.classifyHoldStatus(409, 'Already added'), 'placed');
    assert.strictEqual(ediscoveryHold.classifyHoldStatus(500, 'InternalServerError'), 'retry');
    assert.strictEqual(ediscoveryHold.classifyHoldStatus(400, 'The mailbox address is invalid.'), 'failed');
    const skipped = ediscoveryHold.holdExportNote({
      ok: false,
      unsupported: true,
      error: 'Your license does not permit a litigation hold.',
    });
    assert.strictEqual(skipped.continueExport, true);
    assert.strictEqual(skipped.canceled, false);
    assert.ok(skipped.note.includes('export is continuing'));
    assert.ok(skipped.note.includes('does not permit'));
    const standard = ediscoveryHold.holdExportNote({
      ok: false,
      error: 'MethodNotAllowed: not supported for standard cases',
    });
    assert.strictEqual(standard.continueExport, true);
    const stopped = ediscoveryHold.holdExportNote({ ok: false, error: 'Canceled.' });
    assert.strictEqual(stopped.continueExport, false);
    assert.strictEqual(stopped.canceled, true);
    const placed = ediscoveryHold.holdExportNote({
      ok: true,
      result: { caseName: 'Rubix Forensics hold', results: [{ ok: true }, { ok: false, error: 'not applied' }] },
    });
    assert.strictEqual(placed.continueExport, true);
    assert.ok(placed.note.includes('left in Purview'));
    assert.ok(placed.note.includes('1 location was not held'));
    assert.throws(() => ediscoveryHold.matterName(''), /matter name/);
    assert.throws(() => ediscoveryHold.matterName('Line\nbreak'), /line breaks/);
    const body = ediscoveryHold.caseBody('Contoso v. Example', 'Counsel directed');
    assert.strictEqual(body.displayName, 'Contoso v. Example');
    assert.ok(body.description.startsWith('Counsel directed '));
    const person = ediscoveryHold.userSourceBody('ada@contoso.com');
    assert.strictEqual(person.includedSources, 'mailbox, site');
    assert.strictEqual(ediscoveryHold.mailboxOnlyBody('ada@contoso.com').includedSources, 'mailbox');
    const bound = ediscoveryHold.groupSourceBody({
      id: '11111111-1111-1111-1111-111111111111',
      mail: 'team@contoso.com',
    });
    assert.strictEqual(bound['group@odata.bind'], 'https://graph.microsoft.com/v1.0/groups/11111111-1111-1111-1111-111111111111');
    assert.strictEqual(bound.includedSources, 'mailbox, site');
    assert.strictEqual(ediscoveryHold.groupSourceBody({ mail: 'team@contoso.com' }).group.mail, 'team@contoso.com');
    assert.strictEqual(ediscoveryHold.groupSourceBody({ displayName: 'no address' }), null);
    const inactive = ediscoveryHold.noncustodialUserBody('former@contoso.com');
    assert.strictEqual(inactive.dataSource.includedSources, 'mailbox');
    assert.strictEqual(inactive.dataSource['@odata.type'], 'microsoft.graph.security.userSource');
    const site = ediscoveryHold.noncustodialSiteBody('https://Contoso.sharepoint.com/sites/Finance/');
    assert.strictEqual(site.dataSource.site.webUrl, 'https://contoso.sharepoint.com/sites/Finance');
    assert.throws(() => ediscoveryHold.parseSiteUrls('http://contoso.sharepoint.com/sites/Finance'), /SharePoint/);
    assert.throws(() => ediscoveryHold.parseSiteUrls('https://user:pass@contoso.sharepoint.com/sites/Finance'), /SharePoint/);
    assert.throws(() => ediscoveryHold.parseSiteUrls('https://contoso.sharepoint.com.evil.test/sites/Finance'), /SharePoint/);
    assert.deepStrictEqual(
      ediscoveryHold.parseSiteUrls('https://contoso.sharepoint.com/sites/Finance\n\nhttps://contoso.sharepoint.com/sites/Finance/'),
      ['https://contoso.sharepoint.com/sites/Finance']
    );
    const groups = ediscoveryHold.memberGroups([
      { id: '22222222-2222-2222-2222-222222222222', displayName: 'Security', groupTypes: [], mail: 'sec@contoso.com' },
      { id: '33333333-3333-3333-3333-333333333333', displayName: 'Design', groupTypes: ['Unified'], mail: 'design@contoso.com' },
      { id: '33333333-3333-3333-3333-333333333333', displayName: 'Design', groupTypes: ['Unified'], mail: 'design@contoso.com' },
    ]);
    assert.strictEqual(groups.length, 1);
    assert.strictEqual(groups[0].displayName, 'Design');
    assert.strictEqual(ediscoveryHold.holdVerdict('Applied'), 'applied');
    assert.strictEqual(ediscoveryHold.holdVerdict('notApplied'), 'notApplied');
    assert.strictEqual(ediscoveryHold.holdVerdict(''), 'unknown');
    const prepared = ediscoveryHold.prepare({
      name: 'Matter',
      includeGroups: false,
      sites: 'https://contoso.sharepoint.com/sites/Finance',
      mailboxes: [
        { email: 'ada@contoso.com', type: 'UserMailbox' },
        { email: 'ada@contoso.com', type: 'UserMailbox' },
        { email: 'former@contoso.com', type: 'UserMailbox', inactive: true },
        { email: 'room@contoso.com', type: 'RoomMailbox' },
      ],
    });
    assert.strictEqual(prepared.includeGroups, false);
    assert.deepStrictEqual(prepared.custodians.map((row) => row.email), ['ada@contoso.com']);
    assert.deepStrictEqual(prepared.mailboxes.map((row) => row.email), ['former@contoso.com', 'room@contoso.com']);
    assert.strictEqual(prepared.sites.length, 1);
    const tooMany = [];
    for (let i = 0; i < 201; i++) tooMany.push({ email: 'user' + i + '@contoso.com', type: 'UserMailbox' });
    assert.throws(() => ediscoveryHold.prepare({ name: 'Matter', mailboxes: tooMany }), /200/);
    assert.ok(ediscoveryHold.groupListHint('403 Authorization_RequestDenied').includes('GroupMember.Read.All'));
  }));

  tests.push(() => test('round-trips a zip, including a forced ZIP64 archive', async () => {
    assert.strictEqual(zip.crc32(Buffer.from('123456789')), 0xcbf43926);
    const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'purview-zip-'));
    try {
      const file = path.join(dir, 'mail.zip');
      const writer = new zip.ZipWriter(file);
      await writer.add('Ada/Inbox/note.eml', Buffer.from('Subject: Hi\r\n\r\nHello'));
      await writer.add('Ada/Inbox/repeat.eml', Buffer.from('a'.repeat(2000)));
      await writer.close();
      const entries = zip.readZip(fs.readFileSync(file));
      assert.deepStrictEqual(entries.map((entry) => entry.name), ['Ada/Inbox/note.eml', 'Ada/Inbox/repeat.eml']);
      assert.strictEqual(entries[0].data.toString(), 'Subject: Hi\r\n\r\nHello');
      assert.strictEqual(entries[1].data.toString(), 'a'.repeat(2000));

      const zip64 = path.join(dir, 'zip64.zip');
      const forced = new zip.ZipWriter(zip64, { forceZip64: true });
      await forced.add('café.eml', Buffer.from('plain'));
      await forced.close();
      const wide = zip.readZip(fs.readFileSync(zip64));
      assert.strictEqual(wide[0].name, 'café.eml');
      assert.strictEqual(wide[0].data.toString(), 'plain');
      assert.strictEqual(download.zipFileComplete(file), true);
      const partial = path.join(dir, 'partial.zip');
      fs.writeFileSync(partial, fs.readFileSync(file).subarray(0, 40));
      assert.strictEqual(download.zipFileComplete(partial), false);
      assert.strictEqual(download.keepPartialFile(80), true);
      assert.strictEqual(download.keepPartialFile(0), false);
      assert.strictEqual(download.refuseByteRange(416, 80, false), true);
      assert.strictEqual(download.refuseByteRange(416, 80, true), false);
      assert.strictEqual(download.refuseByteRange(401, 80, false), false);
      const bad = new zip.ZipWriter(path.join(dir, 'bad.zip'));
      await assert.rejects(() => bad.add('../escape.eml', Buffer.from('x')), /relative path/);
      bad.out.destroy();
    } finally {
      fs.rmSync(dir, { recursive: true, force: true });
    }
  }));

  tests.push(() => test('shows a search through collection, export, and download', () => {
    const idle = activity.idlePhase();
    assert.strictEqual(idle.badge.label, 'Idle');
    assert.strictEqual(idle.query.state, 'wait');
    const phase = activity.phaseFromOperations([
      {
        action: 'estimateStatistics',
        status: 'succeeded',
        created: '2026-12-01T23:43:56Z',
        counts: {
          indexedItemCount: 25,
          indexedItemsSize: 17308630,
          mailboxCount: 7,
          unindexedItemCount: 0,
        },
      },
      {
        action: 'exportResult',
        status: 'succeeded',
        percent: 100,
        created: '2026-12-02T02:57:44Z',
      },
      {
        action: 'exportResult',
        status: 'succeeded',
        percent: 100,
        created: '2026-12-02T12:52:00Z',
      },
    ]);
    assert.strictEqual(phase.query.state, 'done');
    assert.strictEqual(phase.collect.state, 'done');
    assert.ok(phase.collect.detail.includes('25 indexed items'));
    assert.ok(phase.collect.detail.includes('16.5 MB'));
    assert.ok(phase.collect.detail.includes('7 mailboxes'));
    assert.ok(!phase.collect.detail.includes('partially indexed'));
    assert.strictEqual(phase.export.state, 'done');
    assert.strictEqual(phase.export.detail, 'Package is ready');
    assert.strictEqual(phase.badge.label, 'Ready to download');
    const counting = activity.phaseFromOperations([
      { action: 'estimateStatistics', status: 'running', percent: 0, created: '2026-12-01T23:43:56Z' },
    ]);
    assert.strictEqual(counting.collect.state, 'run');
    assert.ok(counting.collect.detail.includes('0%'));
    assert.strictEqual(counting.badge.label, 'Running');
    const live = activity.phaseFromStatus(
      'PST export is running. Purview answered the status check and reports 0%.',
      false
    );
    assert.strictEqual(live.export.state, 'run');
    assert.strictEqual(live.badge.label, 'Running');
    assert.strictEqual(live.collect, undefined);
    const saved = activity.phaseFromStatus('Downloaded 2 files for case "Example".', false);
    assert.strictEqual(saved.download.state, 'done');
    assert.strictEqual(saved.badge.label, 'Complete');
    const failed = activity.phaseFromStatus('Purview did not return an export operation.', true);
    assert.strictEqual(failed.badge.state, 'error');
    assert.ok(failed.badge.next.includes('export operation'));
  }));
}

module.exports = { addTenantTests };
