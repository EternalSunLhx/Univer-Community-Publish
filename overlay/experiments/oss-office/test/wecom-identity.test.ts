import assert from 'node:assert/strict';
import test, { type TestContext } from 'node:test';
import express from 'express';
import { mkdtemp, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { basename, join, resolve, sep } from 'node:path';
import { createIdentityModule } from '../../../apps/workspace/server/src/modules/identity/identity.service.js';
import { openCommunityCatalog } from '../src/server/community/catalog.js';
import { createWecomIdentity } from '../src/server/community/wecom-identity.js';
import { createCommunityServer } from '../src/server/community/runtime.js';
import { HttpError } from '../src/server/errors.js';

const ORIGIN = 'http://127.0.0.1:18084', CORP = 'wwSyntheticCorp', AGENT = '1000002';
function json(value: unknown, status = 200) { return new Response(JSON.stringify(value), { status, headers: { 'content-type': 'application/json; charset=utf-8' } }); }
function rejected(code: string) { return (value: unknown) => value instanceof HttpError && value.code === code; }
function gate<T>() { let release!: (value: T) => void; const promise = new Promise<T>(resolve => { release = resolve; }); return { promise, release }; }
async function fixture(t: TestContext) {
  const directory = await mkdtemp(join(tmpdir(), 'office-wecom-identity-')); let clock = Date.now(); const now = () => clock;
  const catalog = await openCommunityCatalog(directory, now), identity = createIdentityModule({ repository: catalog.identityRepository, cookieName: 'wecom_identity_test', sessionTtlMs: 24 * 3600_000, now, passwordAuthEnabled: true, emailAuthEnabled: false, agentCreateLimitPerHour: 0 }); await identity.initialize();
  let broken = false, cyclic = false, rootParent = 1, permissionDenied = false, external = false, blocked = false;
  let exchangeHook: ((code: string) => Promise<Response>) | null = null;
  const calls: Array<{ url: URL; init: RequestInit }> = [];
  const fetcher = (async (input, init) => {
    const url = new URL(String(input)); calls.push({ url, init: init! }); assert.equal(url.origin, 'https://qyapi.weixin.qq.com'); assert.equal(init!.redirect, 'error');
    if (broken) throw new Error('private synthetic-app-secret synthetic-access-token');
    switch (url.pathname) {
      case '/cgi-bin/gettoken': return json({ access_token: 'synthetic-app-token', expires_in: 7200 });
      case '/cgi-bin/auth/getuserinfo': return exchangeHook ? exchangeHook(url.searchParams.get('code')!) : json(external ? { errcode: 0, openid: 'external-only' } : { errcode: 0, userid: url.searchParams.get('code') === 'member-b' ? 'employee-b' : 'employee-a' });
      case '/cgi-bin/user/get': return json({ errcode: 0, userid: url.searchParams.get('userid'), name: 'Synthetic Person', status: blocked ? 2 : 1, enable: blocked ? 0 : 1, department: [3] });
      case '/cgi-bin/department/simplelist': return json({ errcode: 0, department_id: [{ id: 1, parentid: cyclic ? 3 : 0 }, { id: 2, parentid: rootParent }, { id: 3, parentid: 2 }] });
      case '/cgi-bin/department/get': { const id = Number(url.searchParams.get('id')); return json({ errcode: 0, department: { id, name: `department-${id}`, parentid: id === 1 ? cyclic ? 3 : 0 : id === 2 ? rootParent : 2 } }); }
      case '/cgi-bin/tag/list': return json({ errcode: 0, taglist: [{ tagid: 7, tagname: 'Direct department tag' }, { tagid: 8, tagname: 'Other member tag' }, { tagid: 9, tagname: 'Direct member tag' }, { tagid: 10, tagname: 'Ancestor department tag' }] });
      case '/cgi-bin/tag/get': {
        if (permissionDenied) return json({ errcode: 48002, errmsg: 'private response body' });
        const id = Number(url.searchParams.get('tagid')); return json({ errcode: 0, userlist: id === 9 ? [{ userid: 'employee-a', name: 'Synthetic Person' }] : id === 8 ? [{ userid: 'someone-else' }] : [], partylist: id === 7 ? [3] : id === 10 ? [2] : [] });
      }
      default: throw new Error('Unexpected fixed API path');
    }
  }) as typeof fetch;
  const service = createWecomIdentity({ catalog, identity, config: { host: '127.0.0.1', port: 0, dataDirectory: directory, publicOrigin: ORIGIN, wecomOAuth: { corpId: CORP, agentId: AGENT, appSecret: 'synthetic-app-secret', callbackUrl: `${ORIGIN}/api/auth/wecom/callback` } }, now, fetcher });
  const app = express(); app.use('/api', service.router); app.use((error: unknown, _request: express.Request, response: express.Response, _next: express.NextFunction) => { response.status(error instanceof HttpError ? error.status : 500).json({ error: { code: error instanceof HttpError ? error.code : 'FAILED' } }); });
  const server = app.listen(0, '127.0.0.1'); await new Promise<void>(resolve => server.once('listening', resolve)); const address = server.address(); assert.ok(address && typeof address !== 'string'); const base = `http://127.0.0.1:${address.port}`;
  t.after(async () => { await new Promise<void>((resolve, reject) => server.close(error => error ? reject(error) : resolve())); await catalog.close(); const target = resolve(directory); assert.ok(target.startsWith(resolve(tmpdir()) + sep) && basename(target).startsWith('office-wecom-identity-')); await rm(target, { recursive: true, force: true }); });
  const request = (path: string, cookie?: string, init: RequestInit = {}) => fetch(base + path, { ...init, redirect: 'manual', headers: { origin: ORIGIN, ...(cookie ? { cookie } : {}), ...init.headers } });
  const start = async (intent = 'login', account?: string, query = '') => {
    const response = await request(`/api/auth/wecom/${intent}?returnTo=%2Fhome${query}`, account); assert.equal(response.status, 302);
    const url = new URL(response.headers.get('location')!), proof = response.headers.getSetCookie().find(value => value.startsWith('wecom_identity_test_wecom_oauth='))!;
    assert.match(proof, /HttpOnly/iu); assert.match(proof, /SameSite=Lax/iu); return { url, proof: proof.split(';')[0], state: url.searchParams.get('state')! };
  };
  const callback = (started: Awaited<ReturnType<typeof start>>, code = 'member-a', account?: string) => request(`/api/auth/wecom/callback?state=${encodeURIComponent(started.state)}&code=${encodeURIComponent(code)}`, [started.proof, account].filter(Boolean).join('; '));
  const login = async (code = 'member-a') => { const response = await callback(await start(), code); assert.equal(response.headers.get('location'), '/home'); const sessionCookie = response.headers.getSetCookie().find(value => value.startsWith(`${identity.cookieName}=`))!.split(';')[0]; const view = await identity.getSession(sessionCookie); assert.equal(view.authenticated, true); if (!view.authenticated) throw Error(); return { cookie: sessionCookie, id: view.user.id, view }; };
  const local = async () => { const created = await identity.registerWithPassword({ username: `local_${Math.random().toString(36).slice(2)}`, password: 'Synthetic-Password-Long-123!', displayName: 'Synthetic Person' }); return { cookie: `${identity.cookieName}=${created.cookieValue}`, id: created.view.user.id }; };
  return { service, catalog, identity, calls, fetcher, request, start, callback, login, local, advance: (value: number) => { clock += value; }, broken: () => { broken = true; }, cyclic: () => { cyclic = true; }, moveDepartment: () => { rootParent = 0; }, denyDirectory: () => { permissionDenied = true; }, external: () => { external = true; }, block: () => { blocked = true; }, setExchange: (value: typeof exchangeHook) => { exchangeHook = value; } };
}

test('WeCom uses official CorpApp desktop and snsapi_base in-client routes without startup API calls', async t => {
  const f = await fixture(t); assert.equal(f.calls.length, 0);
  const desktop = await f.start(); assert.equal(desktop.url.origin, 'https://login.work.weixin.qq.com'); assert.equal(desktop.url.pathname, '/wwlogin/sso/login'); assert.equal(desktop.url.searchParams.get('login_type'), 'CorpApp'); assert.equal(desktop.url.searchParams.get('appid'), CORP); assert.equal(desktop.url.searchParams.get('agentid'), AGENT);
  assert.equal(f.catalog.database.connection.prepare('SELECT providerissuer FROM community_wecom_oauth_states').get()!.providerissuer, `wecom:${CORP}:${AGENT}`);
  const mobile = await f.start('login', undefined, '&mode=wecom'); assert.equal(mobile.url.origin, 'https://open.weixin.qq.com'); assert.equal(mobile.url.pathname, '/connect/oauth2/authorize'); assert.equal(mobile.url.searchParams.get('scope'), 'snsapi_base'); assert.equal(mobile.url.hash, '#wechat_redirect');
  assert.equal(f.calls.length, 0);
});
test('first login creates an independent human, personal space and normal OfficeLab session', async t => {
  const f = await fixture(t), existing = await f.local(), member = await f.login(); assert.notEqual(existing.id, member.id);
  assert.equal(f.catalog.database.connection.prepare('SELECT kind FROM users WHERE id=?').get(member.id)!.kind, 'human');
  assert.equal(f.catalog.database.connection.prepare("SELECT COUNT(*) AS count FROM spaces WHERE owner_user_id=? AND type='personal'").get(member.id)!.count, 1);
  assert.equal(f.catalog.database.connection.prepare("SELECT COUNT(*) AS count FROM external_identities WHERE provider='gitlab'").get()!.count, 0);
  const view = f.service.decorateSession(member.view); assert.equal(view.wecomOAuthEnabled, true); assert.equal(view.wecomIdentity?.userId, 'employee-a'); assert.equal(f.service.issuer, `wecom:${CORP}:${AGENT}`);
  const again = await f.login(); assert.equal(again.id, member.id);
});
test('state is browser-bound, one-time, expiring and local return paths reject open redirects', async t => {
  const f = await fixture(t), started = await f.start();
  const wrong = await f.request(`/api/auth/wecom/callback?state=${started.state}&code=member-a`, `wecom_identity_test_wecom_oauth=${'A'.repeat(43)}`); assert.equal(wrong.headers.get('location'), '/login?oauthError=WECOM_OAUTH_FAILED'); assert.equal(f.calls.length, 0);
  const first = await f.callback(started); assert.equal(first.headers.get('location'), '/home'); const requests = f.calls.length;
  assert.equal((await f.callback(started)).headers.get('location'), '/login?oauthError=WECOM_OAUTH_FAILED'); assert.equal(f.calls.length, requests);
  const expired = await f.start(); f.advance(600_001); assert.equal((await f.callback(expired)).headers.get('location'), '/login?oauthError=WECOM_OAUTH_FAILED'); assert.equal(f.calls.length, requests);
  for (const value of ['//evil.example', '/\\evil.example', 'https://evil.example', '/%0a']) {
    const response = await f.request(`/api/auth/wecom/login?returnTo=${encodeURIComponent(value)}`); if (value !== '/%0a') assert.equal(response.status, 400);
  }
});
test('link requires the same still-active interactive session and never auto-matches an existing name', async t => {
  const f = await fixture(t), account = await f.local(), started = await f.start('link', account.cookie), other = await f.local();
  assert.equal((await f.callback(started, 'member-a', other.cookie)).headers.get('location'), '/login?oauthError=WECOM_OAUTH_FAILED'); assert.equal(f.calls.length, 0);
  const linked = await f.start('link', account.cookie); assert.equal((await f.callback(linked, 'member-a', account.cookie)).headers.get('location'), '/home');
  const row = f.catalog.database.connection.prepare('SELECT user_id FROM community_wecom_identities').get()!; assert.equal(row.user_id, account.id);
  const repeat = await f.start('link', account.cookie); assert.equal((await f.callback(repeat, 'member-a', account.cookie)).headers.get('location'), '/home');
  const conflict = await f.start('link', other.cookie); assert.equal((await f.callback(conflict, 'member-a', other.cookie)).headers.get('location'), '/login?oauthError=WECOM_OAUTH_FAILED');
});
test('logout during remote link exchange prevents a late identity binding', async t => {
  const f = await fixture(t), account = await f.local(), started = await f.start('link', account.cookie), ready = gate<Response>(); f.setExchange(async () => ready.promise);
  const pending = f.callback(started, 'member-a', account.cookie); while (!f.calls.some(call => call.url.pathname.endsWith('/auth/getuserinfo'))) await new Promise(resolve => setImmediate(resolve));
  await f.identity.logout(account.cookie); ready.release(json({ errcode: 0, userid: 'employee-a' }));
  assert.equal((await pending).headers.get('location'), '/login?oauthError=WECOM_OAUTH_FAILED'); assert.equal(f.catalog.database.connection.prepare('SELECT 1 FROM community_wecom_identities').get(), undefined);
});
test('external OpenID-only and inactive enterprise members cannot create OfficeLab identities', async t => {
  for (const mode of ['external', 'blocked']) {
    const f = await fixture(t); if (mode === 'external') f.external(); else f.block(); const response = await f.callback(await f.start());
    assert.equal(response.headers.get('location'), '/login?oauthError=WECOM_OAUTH_FAILED'); assert.equal(f.catalog.database.connection.prepare('SELECT 1 FROM community_wecom_identities').get(), undefined);
  }
});
test('department grants include ancestors but tags require direct user or direct department membership', async t => {
  const f = await fixture(t), member = await f.login(), groups = await f.service.groupsForUser(member.id);
  assert.deepEqual(groups.map(value => value.id), ['department:1', 'department:2', 'department:3', 'tag:7', 'tag:9']);
  assert.equal(groups.some(value => value.id === 'tag:8'), false); assert.equal(groups.some(value => value.id === 'tag:10'), false); const calls = f.calls.length; await f.service.groupsForUser(member.id); assert.equal(f.calls.length, calls);
  await assert.rejects(f.service.groupsForUser('unknown-local-user'), error => error instanceof HttpError && error.status === 403 && error.code === 'WECOM_LINK_REQUIRED');
});
test('nested directory and per-user caches never extend membership beyond the source five-minute deadline', async t => {
  const f = await fixture(t), a = await f.login(); await f.service.groupsForUser(a.id); f.advance(240_000);
  const b = await f.login('member-b'); assert.ok((await f.service.groupsForUser(b.id)).some(value => value.id === 'department:1'));
  f.moveDepartment(); f.advance(60_001); assert.equal((await f.service.groupsForUser(b.id)).some(value => value.id === 'department:1'), false);
});
test('insufficient tag permission and a department cycle fail closed rather than granting all users', async t => {
  for (const mode of ['denied', 'cycle']) { const f = await fixture(t), member = await f.login(); if (mode === 'denied') f.denyDirectory(); else f.cyclic(); await assert.rejects(f.service.groupsForUser(member.id), rejected(mode === 'denied' ? 'WECOM_DIRECTORY_FORBIDDEN' : 'WECOM_UNAVAILABLE')); }
});
test('expired membership is not served on failures and negative caching bounds repeated requests', async t => {
  const f = await fixture(t), member = await f.login(); await f.service.groupsForUser(member.id); f.advance(300_001); f.broken(); const before = f.calls.length;
  for (let index = 0; index < 5; index++) await assert.rejects(f.service.groupsForUser(member.id), error => error instanceof HttpError && error.code === 'WECOM_UNAVAILABLE' && !error.message.includes('synthetic'));
  assert.equal(f.calls.length, before + 1);
});
test('unlink invalidates cached membership and the last enabled login method cannot be removed', async t => {
  const f = await fixture(t), member = await f.login(); assert.equal((await f.request('/api/auth/wecom', member.cookie, { method: 'DELETE' })).status, 409);
  const account = await f.local(); assert.equal((await f.callback(await f.start('link', account.cookie), 'member-b', account.cookie)).headers.get('location'), '/home'); await f.service.groupsForUser(account.id);
  assert.equal((await f.request('/api/auth/wecom', account.cookie, { method: 'DELETE' })).status, 200); await assert.rejects(f.service.groupsForUser(account.id), rejected('WECOM_LINK_REQUIRED'));
});
test('full OfficeLab server exposes stable WeCom session metadata and only the selected login provider', async t => {
  const f = await fixture(t), directory = await mkdtemp(join(tmpdir(), 'office-wecom-identity-'));
  const application = await createCommunityServer({ host: '127.0.0.1', port: 0, dataDirectory: directory, publicOrigin: ORIGIN, identityProvider: 'wecom', passwordAuthEnabled: false, registrationEnabled: false, wecomOAuth: { corpId: CORP, agentId: AGENT, appSecret: 'synthetic-app-secret', callbackUrl: `${ORIGIN}/api/auth/wecom/callback` } }, { wecomIdentityFetch: f.fetcher });
  await new Promise<void>(resolve => application.server.listen(0, '127.0.0.1', resolve)); const address = application.server.address(); assert.ok(address && typeof address !== 'string'); const base = `http://127.0.0.1:${address.port}`;
  t.after(async () => { await application.close(); const target = resolve(directory); assert.ok(target.startsWith(resolve(tmpdir()) + sep) && basename(target).startsWith('office-wecom-identity-')); await rm(target, { recursive: true, force: true }); });
  const request = (path: string, cookie?: string) => fetch(base + path, { redirect: 'manual', headers: { origin: ORIGIN, ...(cookie ? { cookie } : {}) } });
  assert.equal(f.calls.length, 0);
  const anonymous = await request('/api/session').then(response => response.json()); assert.equal(anonymous.identityProvider, 'wecom'); assert.equal(anonymous.wecomOAuthEnabled, true); assert.equal(anonymous.gitlabOAuthEnabled, false); assert.equal(anonymous.wecomIdentity, null);
  assert.ok([403, 404, 503].includes((await request('/api/auth/gitlab/login')).status));
  const started = await request('/api/auth/wecom/login?returnTo=%2Fhome'), state = new URL(started.headers.get('location')!).searchParams.get('state')!, proof = started.headers.getSetCookie().find(value => value.includes('_wecom_oauth='))!.split(';')[0];
  const callback = await request(`/api/auth/wecom/callback?code=member-a&state=${state}`, proof); assert.equal(callback.headers.get('location'), '/home');
  const cookie = callback.headers.getSetCookie().find(value => value.startsWith('office_workspace_session='))!.split(';')[0];
  const view = await request('/api/session', cookie).then(response => response.json()); assert.equal(view.authenticated, true); assert.equal(view.user.kind, 'human'); assert.equal(view.identityProvider, 'wecom'); assert.equal(view.wecomIdentity.userId, 'employee-a');
  const groupsResponse = await request('/api/integrations/groups', cookie); assert.equal(groupsResponse.status, 200); const groups = await groupsResponse.json(); assert.equal(groups.provider, 'wecom'); assert.ok(groups.groups.some((group: { id: string }) => group.id === 'department:3'));
  assert.ok(!JSON.stringify(view).includes('synthetic-app-secret')); assert.ok(!JSON.stringify(groups).includes('synthetic-app-token'));
});
