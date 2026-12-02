import assert from 'node:assert/strict';
import test from 'node:test';
import { loadServerConfig } from './config.js';

const gitlab = { GITLAB_ISSUER_URL: 'https://gitlab.example.test', GITLAB_CLIENT_ID: 'synthetic-client', GITLAB_CLIENT_SECRET: 'synthetic-secret' };
const wecom = { WECOM_CORP_ID: 'ww-synthetic-corp', WECOM_AGENT_ID: '1000004', WECOM_APP_SECRET: 'synthetic-secret' };

test('the default deployment preserves GitLab and only activates the selected provider', () => {
  const defaulted = loadServerConfig({ ...gitlab, ...wecom });
  assert.equal(defaulted.identityProvider, 'gitlab');
  assert.ok(defaulted.gitlabOAuth);
  assert.equal(defaulted.wecomOAuth, null);
  const selected = loadServerConfig({ ...gitlab, ...wecom, OFFICE_IDENTITY_PROVIDER: 'wecom', PASSWORD_AUTH_ENABLED: 'false', POC_PUBLIC_ORIGIN: 'https://office.example.test' });
  assert.equal(selected.gitlabOAuth, null);
  assert.deepEqual(selected.gitlabAccountLink, { issuerUrl: gitlab.GITLAB_ISSUER_URL, clientId: gitlab.GITLAB_CLIENT_ID,
    clientSecret: gitlab.GITLAB_CLIENT_SECRET, callbackUrl: 'https://office.example.test/api/auth/gitlab/callback' });
  assert.deepEqual(selected.wecomOAuth, { corpId: wecom.WECOM_CORP_ID, agentId: wecom.WECOM_AGENT_ID,
    appSecret: wecom.WECOM_APP_SECRET, callbackUrl: 'https://office.example.test/api/auth/wecom/callback' });
  assert.equal(selected.wecomShare, null);
  assert.ok(loadServerConfig({ ...wecom, OFFICE_IDENTITY_PROVIDER: 'wecom', GITLAB_CLIENT_ID: 'inactive-client' }).wecomOAuth);
  assert.equal(loadServerConfig({ ...wecom, OFFICE_IDENTITY_PROVIDER: 'wecom', GITLAB_CLIENT_ID: 'inactive-client' }).gitlabAccountLink, null);
  assert.equal(defaulted.gitlabAccountLink, null);
});

test('WeCom login needs the application identity even when sharing is disabled', () => {
  for (const missing of ['WECOM_CORP_ID', 'WECOM_AGENT_ID', 'WECOM_APP_SECRET']) {
    assert.throws(() => loadServerConfig({ ...wecom, [missing]: '', OFFICE_IDENTITY_PROVIDER: 'wecom' }), /WECOM/u);
  }
  assert.throws(() => loadServerConfig({ ...wecom, OFFICE_IDENTITY_PROVIDER: 'both' }), /OFFICE_IDENTITY_PROVIDER/u);
  assert.throws(() => loadServerConfig({ PASSWORD_AUTH_ENABLED: 'false' }), /selected identity provider/u);
});

test('WeCom link sharing remains independent of the selected login provider', () => {
  const config = loadServerConfig({ ...gitlab, ...wecom, OFFICE_IDENTITY_PROVIDER: 'gitlab', WECOM_SHARE_ENABLED: 'true' });
  assert.equal(config.wecomOAuth, null);
  assert.deepEqual(config.wecomShare, { corpId: wecom.WECOM_CORP_ID, appSecret: wecom.WECOM_APP_SECRET });
});

test('obsolete secondary GitLab callbacks disable recovery without interrupting WeCom login', () => {
  for (const callback of ['https://office.example.test:16666/api/auth/gitlab/callback', 'https://other.example.test/api/auth/gitlab/callback', 'invalid-callback']) {
    const config = loadServerConfig({ ...gitlab, ...wecom, OFFICE_IDENTITY_PROVIDER: 'wecom', POC_PUBLIC_ORIGIN: 'https://office.example.test', GITLAB_CALLBACK_URL: callback });
    assert.ok(config.wecomOAuth);
    assert.equal(config.gitlabOAuth, null);
    assert.equal(config.gitlabAccountLink, null);
    assert.match(config.gitlabAccountLinkError!, /GITLAB_CALLBACK_URL/u);
    assert.equal(config.gitlabAccountLinkError!.includes('synthetic-secret'), false);
  }
});
