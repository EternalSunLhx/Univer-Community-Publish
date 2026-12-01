import assert from 'node:assert/strict';
import { createHash, randomBytes } from 'node:crypto';
import { mkdtemp, readFile, rm, stat } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { basename, join, resolve, sep } from 'node:path';
import test, { type TestContext } from 'node:test';
import { createCommunityServer } from '../src/server/community/runtime.js';
import type { ServerConfig } from '../src/server/config.js';

const ORIGIN = 'http://127.0.0.1:18084', ISSUER = 'https://gitlab.example.test:16666', COOKIE = 'gitlab_group_login_test';
const CLIENT_ID = 'synthetic-client-id', CLIENT_SECRET = 'synthetic-client-secret';
const json = (body: unknown, status = 200, headers: Record<string, string> = {}) => new Response(JSON.stringify(body), {
  status, headers: { 'content-type': 'application/json; charset=utf-8', ...headers },
});
interface Account { id: string; cookie: string }
interface Started { state: string; proof: string; challenge: string; returnTo: string }
interface CredentialRow { user_id: string; issuer: string; subject: string; encrypted: string; version: string }

async function fixture(t: TestContext) {
  const directory = await mkdtemp(join(tmpdir(), 'gitlab-group-login-'));
  let clock = 1_800_000_000_000, base = '', tokenSequence = 0, forbiddenWecomCalls = 0;
  const memberships = new Map<number, { id: number; full_path: string }[]>([
    [42, [{ id: 7, full_path: 'company/project' }, { id: 8, full_path: 'company/owners' }]],
    [43, [{ id: 7, full_path: 'company/project' }]],
  ]);
  const credentials = new Map<string, number>(), challenges = new Map<string, string>();
  const calls: { path: string; subject?: number; code?: string }[] = [];
  const tokens: string[] = [];
  const fetcher = (async (input, init = {}) => {
    const url = new URL(String(input)); assert.equal(url.origin, ISSUER); assert.equal(init.redirect, 'error');
    assert.equal(url.href.includes('synthetic-access-'), false);
    if (url.pathname === '/oauth/token') {
      assert.equal(init.method, 'POST'); const body = new URLSearchParams(String(init.body));
      assert.equal(body.get('client_id'), CLIENT_ID); assert.equal(body.get('client_secret'), CLIENT_SECRET);
      assert.equal(body.get('grant_type'), 'authorization_code'); assert.equal(body.get('redirect_uri'), `${ORIGIN}/api/auth/gitlab/callback`);
      const code = body.get('code')!, verifier = body.get('code_verifier')!;
      assert.match(verifier, /^[A-Za-z0-9._~-]{43,128}$/u);
      assert.equal(createHash('sha256').update(verifier).digest('base64url'), challenges.get(code), 'token exchange must redeem the exact browser PKCE challenge');
      const subject = code.startsWith('guest') ? 43 : code.startsWith('bad-scope') ? 44 : 42;
      const access = `synthetic-access-${subject}-${++tokenSequence}`, refresh = `synthetic-refresh-${subject}-${tokenSequence}`;
      tokens.push(access, refresh); credentials.set(access, subject); calls.push({ path: url.pathname, subject, code });
      return json({ access_token: access, refresh_token: refresh, token_type: 'bearer', expires_in: 7200,
        scope: code.startsWith('bad-scope') ? 'read_user' : 'read_user read_api' });
    }
    const token = new Headers(init.headers).get('authorization')?.replace(/^Bearer /u, '') ?? '';
    const subject = credentials.get(token); assert.ok(subject, 'remote identity must be selected from the session-bound bearer token');
    calls.push({ path: url.pathname, subject });
    if (url.pathname === '/api/v4/user') return json({ id: subject, state: 'active', username: `gitlab-person-${subject}`, name: `GitLab Person ${subject}`, external: true });
    if (url.pathname === '/api/v4/groups') {
      assert.equal(url.searchParams.get('all_available'), 'false'); assert.equal(url.searchParams.get('page'), '1'); assert.equal(url.searchParams.get('per_page'), '100');
      return json(memberships.get(subject) ?? [], 200, { 'x-next-page': '' });
    }
    throw new Error('Unexpected synthetic GitLab path');
  }) as typeof fetch;
  let config: ServerConfig = { host: '127.0.0.1', port: 0, dataDirectory: directory, publicOrigin: ORIGIN, sessionCookieName: COOKIE,
    identityProvider: 'gitlab', passwordAuthEnabled: true, registrationEnabled: true,
    gitlabOAuth: { issuerUrl: ISSUER, clientId: CLIENT_ID, clientSecret: CLIENT_SECRET, callbackUrl: `${ORIGIN}/api/auth/gitlab/callback` } };
  let app: Awaited<ReturnType<typeof createCommunityServer>>;
  async function start() {
    app = await createCommunityServer(config, { now: () => clock, gitlabFetch: fetcher, trashSweepIntervalMs: 0,
      wecomIdentityFetch: (async () => { forbiddenWecomCalls++; throw new Error('WeCom must not be contacted by this GitLab test'); }) as typeof fetch });
    await new Promise<void>(done => app.server.listen(0, '127.0.0.1', done));
    const address = app.server.address(); assert.ok(address && typeof address !== 'string'); base = `http://127.0.0.1:${address.port}`;
  }
  await start();
  t.after(async () => {
    await app.close(); const target = resolve(directory);
    assert.ok(target.startsWith(resolve(tmpdir()) + sep) && basename(target).startsWith('gitlab-group-login-'));
    await rm(target, { recursive: true, force: true });
  });
  function request(path: string, cookie?: string, init: RequestInit = {}) {
    return fetch(base + path, { ...init, redirect: 'manual', signal: AbortSignal.timeout(10_000), headers: { origin: ORIGIN, ...(cookie ? { cookie } : {}), ...init.headers } });
  }
  async function api<T>(path: string, account?: Account, method = 'GET', body?: unknown, expected = 200): Promise<T> {
    const response = await request(path, account?.cookie, { method, ...(body === undefined ? {} : { headers: { 'content-type': 'application/json' }, body: JSON.stringify(body) }) });
    assert.equal(response.status, expected, `${method} ${path}: ${await response.clone().text()}`); return response.json() as Promise<T>;
  }
  async function begin(intent: 'login' | 'link' = 'login', account?: Account, returnTo = '/home'): Promise<Started> {
    const response = await request(`/api/auth/gitlab/${intent}?returnTo=${encodeURIComponent(returnTo)}`, account?.cookie); assert.equal(response.status, 302);
    const authorization = new URL(response.headers.get('location')!); assert.equal(authorization.origin, ISSUER); assert.equal(authorization.pathname, '/oauth/authorize');
    assert.equal(authorization.searchParams.get('scope'), 'read_user read_api'); assert.equal(authorization.searchParams.get('code_challenge_method'), 'S256');
    const state = authorization.searchParams.get('state')!, challenge = authorization.searchParams.get('code_challenge')!; assert.ok(state && challenge);
    const proof = response.headers.getSetCookie().find(value => value.startsWith(`${COOKIE}_gitlab_oauth=`)); assert.ok(proof);
    assert.match(proof, /HttpOnly/iu); assert.match(proof, /SameSite=Lax/iu);
    return { state, challenge, proof: proof.split(';')[0]!, returnTo };
  }
  async function callback(started: Started, code: string, account?: Account, proof = started.proof) {
    challenges.set(code, started.challenge);
    return request(`/api/auth/gitlab/callback?state=${encodeURIComponent(started.state)}&code=${encodeURIComponent(code)}`, [proof, account?.cookie].filter(Boolean).join('; '));
  }
  const issued = (response: Response) => response.headers.getSetCookie().find(value => value.startsWith(`${COOKIE}=`));
  async function login(code = 'owner-login', returnTo = '/home') {
    const started = await begin('login', undefined, returnTo), response = await callback(started, code);
    assert.equal(response.status, 302); assert.equal(response.headers.get('location'), returnTo);
    const proof = issued(response); assert.ok(proof); const cookie = proof.split(';')[0]!;
    const session = await api<{ authenticated: boolean; user: { id: string }; identityProvider: string }>('/api/session', { cookie, id: '' });
    assert.equal(session.authenticated, true); assert.equal(session.identityProvider, 'gitlab');
    return { id: session.user.id, cookie, started, response };
  }
  async function local(label: string) {
    const response = await request('/api/auth/password/register', undefined, { method: 'POST', headers: { 'content-type': 'application/json' },
      body: JSON.stringify({ username: `${label}-${randomBytes(5).toString('hex')}`, password: `Fixture-${randomBytes(24).toString('base64url')}!`, displayName: label }) });
    assert.equal(response.status, 201); const cookie = issued(response); assert.ok(cookie); const result = await response.json() as { user: { id: string } };
    return { id: result.user.id, cookie: cookie.split(';')[0]! };
  }
  function count(table: 'users' | 'login_sessions' | 'external_identities' | 'community_gitlab_credentials') {
    return Number(app.services.catalog.database.connection.prepare(`SELECT COUNT(*) AS count FROM ${table}`).get()!.count);
  }
  function stored(userId: string) {
    return app.services.catalog.database.connection.prepare('SELECT user_id, issuer, subject, encrypted, version FROM community_gitlab_credentials WHERE user_id = ?').get(userId) as unknown as CredentialRow | undefined;
  }
  return { directory, request, api, begin, callback, login, local, issued, count, stored, calls, tokens, advance: (ms: number) => { clock += ms; },
    setMembership: (subject: number, groups: { id: number; full_path: string }[]) => memberships.set(subject, groups),
    get app() { return app; }, get forbiddenWecomCalls() { return forbiddenWecomCalls; },
    async restart(overrides: Partial<ServerConfig> = {}) { await app.close(); config = { ...config, ...overrides }; await start(); } };
}

test('real GitLab PKCE login persists encrypted credentials by local user and drives group sharing until live membership expires', { timeout: 30_000 }, async t => {
  const f = await fixture(t), owner = await f.login();
  assert.equal(f.count('community_gitlab_credentials'), 1); const stored = f.stored(owner.id)!;
  assert.equal(stored.user_id, owner.id); assert.equal(stored.issuer, ISSUER); assert.equal(stored.subject, `${ISSUER}#42`);
  assert.notEqual(stored.user_id, '42'); for (const token of f.tokens) assert.equal(stored.encrypted.includes(token), false);
  assert.equal(stored.encrypted.includes(CLIENT_SECRET), false);
  const key = join(f.directory, 'gitlab-groups.key'); assert.equal((await readFile(key)).length, 32);
  if (process.platform !== 'win32') assert.equal((await stat(key)).mode & 0o777, 0o600);
  const groups = await f.api<{ groups: { id: string; fullPath: string }[]; provider: string }>('/api/integrations/groups', owner);
  assert.deepEqual(groups.groups.map(group => group.id), ['7', '8']); assert.equal(groups.provider, 'gitlab');
  assert.equal(f.calls.find(call => call.path === '/api/v4/groups')!.subject, 42);
  const team = await f.api<{ id: string }>('/api/team-spaces', owner, 'POST', { name: 'Private GitLab-shared team', publicRead: false }, 201);
  const file = await f.api<{ id: string; nodeId: string }>('/api/documents', owner, 'POST', { spaceId: team.id, name: 'Group spreadsheet', kind: 'sheet' }, 201);
  await f.api(`/api/nodes/${file.nodeId}/sharing`, owner, 'PUT', { mode: 'groups', role: 'editor', groupIds: ['7'] });
  const guest = await f.login('guest-login', `/?document=${file.id}`);
  const guestGroups = await f.api<{ groups: { id: string }[] }>('/api/integrations/groups', guest); assert.deepEqual(guestGroups.groups.map(group => group.id), ['7']);
  assert.equal(f.stored(guest.id)!.subject, `${ISSUER}#43`); assert.notEqual(f.stored(guest.id)!.encrypted, stored.encrypted);
  assert.equal((await f.api<{ role: string }>(`/poc/api/documents/${file.id}`, guest)).role, 'editor');
  assert.equal((await f.api<{ spaces: { id: string }[] }>('/api/spaces', guest)).spaces.some(space => space.id === team.id), false);
  f.setMembership(43, []);
  assert.equal((await f.request(`/poc/api/documents/${file.id}`, guest.cookie)).status, 200, 'existing five-minute cache is the declared membership lifetime');
  f.advance(300_001);
  assert.equal((await f.request(`/poc/api/documents/${file.id}`, guest.cookie)).status, 403);
  assert.deepEqual((await f.api<{ groups: unknown[] }>('/api/integrations/groups', guest)).groups, []);
  assert.equal((await f.api<{ authenticated: boolean }>('/api/session', guest)).authenticated, true);
  await f.restart(); assert.equal((await f.request(`/poc/api/documents/${file.id}`, guest.cookie)).status, 403);
  assert.deepEqual((await f.api<{ groups: { id: string }[] }>('/api/integrations/groups', owner)).groups.map(group => group.id), ['7', '8']);
});

test('linking the same GitLab subject rotates only its own encrypted credential and preserves the account and its files', { timeout: 30_000 }, async t => {
  const f = await fixture(t), owner = await f.login();
  const spaces = await f.api<{ spaces: { id: string; type: string }[] }>('/api/spaces', owner);
  const file = await f.api<{ id: string }>('/api/documents', owner, 'POST', { spaceId: spaces.spaces.find(space => space.type === 'personal')!.id, name: 'Keep this file', kind: 'sheet' }, 201);
  const before = f.stored(owner.id)!, counts = { users: f.count('users'), sessions: f.count('login_sessions'), credentials: f.count('community_gitlab_credentials') };
  const response = await f.callback(await f.begin('link', owner), 'owner-relink', owner);
  assert.equal(response.headers.get('location'), '/home'); assert.equal(f.issued(response), undefined);
  assert.equal(f.count('users'), counts.users); assert.equal(f.count('login_sessions'), counts.sessions); assert.equal(f.count('community_gitlab_credentials'), counts.credentials);
  assert.notEqual(f.stored(owner.id)!.version, before.version); assert.notEqual(f.stored(owner.id)!.encrypted, before.encrypted);
  assert.equal((await f.api<{ user: { id: string } }>('/api/session', owner)).user.id, owner.id);
  assert.equal((await f.api<{ title: string }>(`/poc/api/documents/${file.id}`, owner)).title, 'Keep this file');
  const other = await f.local('other'); const credential = f.stored(owner.id)!, sessions = f.count('login_sessions');
  const conflict = await f.callback(await f.begin('link', other), 'owner-conflict', other);
  assert.equal(conflict.headers.get('location'), '/login?oauthError=GITLAB_OAUTH_FAILED'); assert.equal(f.issued(conflict), undefined);
  assert.equal(f.stored(other.id), undefined); assert.equal(f.stored(owner.id)!.version, credential.version); assert.equal(f.count('login_sessions'), sessions);
});

test('bad scopes, a mismatched browser proof, another local user and callback replay never mint credentials or sessions', { timeout: 30_000 }, async t => {
  const f = await fixture(t), failed = '/login?oauthError=GITLAB_OAUTH_FAILED';
  const badScope = await f.callback(await f.begin(), 'bad-scope-login'); assert.equal(badScope.headers.get('location'), failed); assert.equal(f.issued(badScope), undefined);
  assert.equal(f.count('community_gitlab_credentials'), 0); assert.equal(f.count('login_sessions'), 0); assert.equal(f.count('external_identities'), 0);
  const browser = await f.begin(), callsBefore = f.calls.length;
  const wrongBrowser = await f.callback(browser, 'owner-wrong-browser', undefined, `${COOKIE}_gitlab_oauth=untrusted`);
  assert.equal(wrongBrowser.headers.get('location'), failed); assert.equal(f.calls.length, callsBefore); assert.equal(f.count('community_gitlab_credentials'), 0); assert.equal(f.count('login_sessions'), 0);
  const a = await f.local('a'), b = await f.local('b'), linking = await f.begin('link', a), sessions = f.count('login_sessions');
  const wrongUser = await f.callback(linking, 'owner-wrong-user', b); assert.equal(wrongUser.headers.get('location'), failed); assert.equal(f.issued(wrongUser), undefined);
  assert.equal(f.count('community_gitlab_credentials'), 0); assert.equal(f.count('external_identities'), 0); assert.equal(f.count('login_sessions'), sessions);
  const owner = await f.login(), credential = f.stored(owner.id)!, count = f.count('login_sessions'), exchanges = f.calls.filter(call => call.path === '/oauth/token').length;
  await f.restart();
  const replay = await f.callback(owner.started, 'owner-login'); assert.equal(replay.headers.get('location'), failed); assert.equal(f.issued(replay), undefined);
  assert.equal(f.calls.filter(call => call.path === '/oauth/token').length, exchanges); assert.equal(f.count('login_sessions'), count);
  assert.equal(f.stored(owner.id)!.version, credential.version); assert.equal(f.count('community_gitlab_credentials'), 1);
});

test('switching the active provider to WeCom disables an outstanding GitLab callback without contacting either remote service', { timeout: 30_000 }, async t => {
  const f = await fixture(t), started = await f.begin(); assert.equal(f.calls.length, 0);
  await f.restart({ identityProvider: 'wecom', wecomOAuth: { corpId: 'wwSyntheticCorp', agentId: '1000002', appSecret: 'synthetic-wecom-app-secret', callbackUrl: `${ORIGIN}/api/auth/wecom/callback` } });
  const response = await f.callback(started, 'owner-login'); assert.equal(response.status, 404); assert.equal((await response.json() as any).error.code, 'PROVIDER_DISABLED');
  assert.equal(f.issued(response), undefined); assert.equal(f.calls.length, 0); assert.equal(f.forbiddenWecomCalls, 0);
  assert.equal(f.count('login_sessions'), 0); assert.equal(f.count('community_gitlab_credentials'), 0); assert.equal(f.count('external_identities'), 0);
  const session = await f.api<{ authenticated: boolean; gitlabOAuthEnabled: boolean; wecomOAuthEnabled: boolean }>('/api/session');
  assert.equal(session.authenticated, false); assert.equal(session.gitlabOAuthEnabled, false); assert.equal(session.wecomOAuthEnabled, true);
});
