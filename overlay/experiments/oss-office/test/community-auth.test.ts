import assert from 'node:assert/strict';
import { mkdtemp, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { test } from 'node:test';
import WebSocket from 'ws';
import { createCommunityServer } from '../src/server/community/runtime.js';
import { createIdentityModule } from '../../../apps/workspace/server/src/modules/identity/identity.service.js';

const PUBLIC = 'http://community.test';
type App = Awaited<ReturnType<typeof createCommunityServer>>;
async function listen(app: App) {
  await new Promise<void>((done, reject) => { app.server.once('error', reject); app.server.listen(0, '127.0.0.1', done); });
  const address = app.server.address();
  assert.ok(address && typeof address !== 'string');
  return `http://127.0.0.1:${address.port}`;
}
function request(base: string, path: string, cookie?: string, init: RequestInit = {}) {
  return fetch(`${base}/api${path}`, { ...init, redirect: 'manual', headers: { origin: PUBLIC, 'content-type': 'application/json', ...(cookie ? { cookie } : {}), ...init.headers } });
}
function cookie(response: Response, name: string) {
  const value = response.headers.getSetCookie().find((value) => value.startsWith(`${name}=`))?.split(';')[0];
  assert.ok(value);
  return value;
}
function provider() {
  let exchanges = 0;
  return {
    get exchanges() { return exchanges; },
    implementation: {
      authorizationUrl: ({ state, codeChallenge }: { state: string; codeChallenge: string }) => `https://gitlab.example.test/oauth/authorize?state=${state}&code_challenge=${codeChallenge}`,
      exchangeCode: async () => { exchanges += 1; return { subject: 'https://gitlab.example.test#101', username: 'gitlab-user', displayName: 'GitLab User', avatarUrl: null }; },
    },
  };
}

test('community cookie namespace is independent and the original identity default remains compatible', async (t) => {
  const directory = await mkdtemp(join(tmpdir(), 'community-cookie-'));
  const app = await createCommunityServer({ host: '127.0.0.1', port: 0, dataDirectory: directory, publicOrigin: PUBLIC });
  t.after(async () => { await app.close(); await rm(directory, { recursive: true, force: true }); });
  const base = await listen(app);
  const registered = await request(base, '/auth/password/register', undefined, { method: 'POST', body: JSON.stringify({ username: 'alice', displayName: 'Alice', password: 'community-test-password' }) });
  assert.equal(registered.status, 201);
  const session = cookie(registered, 'office_workspace_session');
  assert.equal(registered.headers.getSetCookie().some((value) => value.startsWith('workspace_session=')), false);
  assert.equal(((await (await request(base, '/session', session)).json()) as any).authenticated, true);
  const wrongName = session.replace('office_workspace_session=', 'workspace_session=');
  assert.equal(((await (await request(base, '/session', wrongName)).json()) as any).authenticated, false);
  const original = createIdentityModule({ repository: app.services.catalog.identityRepository, sessionTtlMs: 60_000 });
  assert.equal(original.cookieName, 'workspace_session');
  assert.equal(original.gitlabOAuthCookieName, 'workspace_gitlab_oauth');
  await original.initialize();
  const legacy = await original.registerWithPassword({ username: 'original-default', displayName: 'Original Default', password: 'community-test-password' });
  const legacyCookie = `${original.cookieName}=${legacy.cookieValue}`;
  assert.equal((await original.getSession(legacyCookie)).authenticated, true);
  assert.equal((await app.services.identity.getSession(legacyCookie)).authenticated, false);
  await original.logout(legacyCookie);
  assert.equal((await original.getSession(legacyCookie)).authenticated, false);
  assert.equal(app.services.identity.gitlabOAuthCookieName, 'office_workspace_session_gitlab_oauth');
  assert.throws(() => createIdentityModule({ repository: app.services.catalog.identityRepository, sessionTtlMs: 60_000, cookieName: 'bad;name' }), /cookieName/);
});

test('custom GitLab state cookies complete once; wrong namespaces and replay never exchange a code', async (t) => {
  const directory = await mkdtemp(join(tmpdir(), 'community-oauth-'));
  const gitlab = provider();
  const app = await createCommunityServer({ host: '127.0.0.1', port: 0, dataDirectory: directory, publicOrigin: PUBLIC, passwordAuthEnabled: false }, { gitlabOAuthProvider: gitlab.implementation, oauthStateSecret: 'test-community-oauth-state' });
  t.after(async () => { await app.close(); await rm(directory, { recursive: true, force: true }); });
  const base = await listen(app);
  const start = await request(base, '/auth/gitlab/login?returnTo=%2Fhome');
  assert.equal(start.status, 302);
  const state = new URL(start.headers.get('location')!).searchParams.get('state');
  const signed = cookie(start, 'office_workspace_session_gitlab_oauth');
  const callback = `/auth/gitlab/callback?state=${encodeURIComponent(state!)}&code=test-code`;
  const wrong = await request(base, callback, signed.replace('office_workspace_session_gitlab_oauth=', 'workspace_gitlab_oauth='));
  assert.equal(wrong.headers.get('location'), '/login?oauthError=GITLAB_OAUTH_FAILED');
  assert.equal(gitlab.exchanges, 0);
  const completed = await request(base, callback, signed);
  assert.equal(completed.headers.get('location'), '/home');
  const session = cookie(completed, 'office_workspace_session');
  assert.equal(((await (await request(base, '/session', session)).json()) as any).authenticated, true);
  assert.equal(gitlab.exchanges, 1);
  const replay = await request(base, callback, signed);
  assert.equal(replay.headers.get('location'), '/login?oauthError=GITLAB_OAUTH_FAILED');
  assert.equal(gitlab.exchanges, 1);
  assert.equal(replay.headers.getSetCookie().some((value) => value.startsWith('office_workspace_session=')), false);
});

test('explicit GitLab linking preserves the account and a disabled password cannot permit unlinking its last method', async (t) => {
  const directory = await mkdtemp(join(tmpdir(), 'community-link-'));
  const config = { host: '127.0.0.1', port: 0, dataDirectory: directory, publicOrigin: PUBLIC };
  const gitlab = provider();
  const dependencies = { gitlabOAuthProvider: gitlab.implementation, oauthStateSecret: 'test-community-oauth-state' };
  let app = await createCommunityServer(config, dependencies);
  t.after(async () => { await app.close(); await rm(directory, { recursive: true, force: true }); });
  let base = await listen(app);
  const registered = await request(base, '/auth/password/register', undefined, { method: 'POST', body: JSON.stringify({ username: 'local-user', displayName: 'Local User', password: 'community-test-password' }) });
  const user = (await registered.json() as any).user;
  const session = cookie(registered, 'office_workspace_session');
  const started = await request(base, '/auth/gitlab/link?returnTo=%2Fhome', session);
  const signed = cookie(started, 'office_workspace_session_gitlab_oauth');
  const state = new URL(started.headers.get('location')!).searchParams.get('state')!;
  const callback = await request(base, `/auth/gitlab/callback?state=${encodeURIComponent(state)}&code=test-code`, `${session}; ${signed}`);
  assert.equal(callback.headers.get('location'), '/home');
  const linked = await (await request(base, '/session', session)).json() as any;
  assert.equal(linked.user.id, user.id);
  assert.deepEqual(linked.authenticationMethods.externalIdentities, [{ provider: 'gitlab', providerUsername: 'gitlab-user' }]);
  await app.close();
  app = await createCommunityServer({ ...config, passwordAuthEnabled: false }, dependencies);
  base = await listen(app);
  assert.equal((await request(base, '/auth/gitlab', session, { method: 'DELETE' })).status, 409);
  assert.equal(((await (await request(base, '/session', session)).json()) as any).user.id, user.id);
});

test('logout invalidates an open room and an old cookie is rejected with an authentication status on a new upgrade', { timeout: 15_000 }, async (t) => {
  const directory = await mkdtemp(join(tmpdir(), 'community-logout-'));
  const app = await createCommunityServer({ host: '127.0.0.1', port: 0, dataDirectory: directory, publicOrigin: PUBLIC });
  t.after(async () => { await app.close(); await rm(directory, { recursive: true, force: true }); });
  const base = await listen(app);
  const registered = await request(base, '/auth/password/register', undefined, { method: 'POST', body: JSON.stringify({ username: 'logout-user', displayName: 'Logout User', password: 'community-test-password' }) });
  const session = cookie(registered, 'office_workspace_session');
  const spaces = await (await request(base, '/spaces', session)).json() as any;
  const response = await request(base, '/documents', session, { method: 'POST', body: JSON.stringify({ spaceId: spaces.spaces[0].id, parentId: null, name: 'Logout test' }) });
  assert.equal(response.status, 201);
  const document = await response.json() as any;
  const url = `${base.replace('http', 'ws')}/poc/ws/${document.id}`;
  const socket = new WebSocket(url, { origin: PUBLIC, headers: { cookie: session } });
  socket.on('error', () => {});
  t.after(() => socket.terminate());
  await new Promise<void>((done) => socket.on('message', (value) => { if (JSON.parse(value.toString()).type === 'ready') done(); }));
  const error = new Promise<string>((done) => socket.on('message', (value) => { const message = JSON.parse(value.toString()); if (message.type === 'error') done(message.code); }));
  const closed = new Promise<number>((done) => socket.once('close', done));
  assert.equal((await request(base, '/auth/logout', session, { method: 'POST' })).status, 204);
  socket.send(JSON.stringify({ type: 'sync', stateVector: 'AA==' }));
  assert.equal(await error, 'UNAUTHENTICATED');
  assert.equal(await closed, 1008);
  const status = await new Promise<number>((done, reject) => {
    const next = new WebSocket(url, { origin: PUBLIC, headers: { cookie: session } });
    next.on('error', () => {});
    next.once('unexpected-response', (_request, result) => { result.resume(); done(result.statusCode ?? 0); next.terminate(); });
    next.once('open', () => { next.terminate(); reject(new Error('A logged-out cookie opened a room')); });
  });
  assert.equal(status, 401);
});
