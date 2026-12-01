import assert from 'node:assert/strict';
import { test, type TestContext } from 'node:test';
import { mkdtempSync, rmSync, readFileSync, lstatSync, unlinkSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { basename, join, resolve, sep } from 'node:path';
import { DatabaseSync } from 'node:sqlite';
import { GitLabGroups, type GitLabGroupCredential } from '../src/server/community/gitlab-groups.js';
import { HttpError } from '../src/server/errors.js';

const ISSUER = 'https://gitlab.example.test:16666';
const CONFIG = { issuerUrl: ISSUER, clientId: 'synthetic-client', clientSecret: 'synthetic-client-secret', callbackUrl: 'https://office.example.test/api/auth/gitlab/callback' };
function json(value: unknown, status = 200, headers: Record<string, string> = {}) { return new Response(JSON.stringify(value), { status, headers: { 'content-type': 'application/json', ...headers } }); }
function rejected(code: string) { return (error: unknown) => error instanceof HttpError && error.code === code; }
function gate<T>() { let release!: (value: T) => void; const promise = new Promise<T>(resolve => { release = resolve; }); return { promise, release }; }
function fixture(t: TestContext, handler?: (url: URL, init: RequestInit) => Promise<Response>) {
  const directory = mkdtempSync(join(tmpdir(), 'office-gitlab-groups-')), database = new DatabaseSync(join(directory, 'owned.sqlite'));
  database.exec('PRAGMA foreign_keys=ON; CREATE TABLE users(id TEXT PRIMARY KEY); CREATE TABLE external_identities(provider TEXT, provider_subject TEXT, user_id TEXT, PRIMARY KEY(provider,user_id)); INSERT INTO users VALUES (\'local-a\'), (\'local-b\')');
  let clock = 1_800_000_000_000;
  const calls: Array<{ url: URL; init: RequestInit }> = [];
  let remote = handler ?? (async url => url.pathname.endsWith('/user') ? json({ id: 42, username: 'synthetic', state: 'active', external: true }) : json([{ id: 7, full_path: 'team/subgroup' }], 200, { 'x-next-page': '' }));
  const fetcher = (async (input, init) => { const url = new URL(String(input)); calls.push({ url, init: init! }); return remote(url, init!); }) as typeof fetch;
  const service = new GitLabGroups(database, CONFIG, directory, { now: () => clock, fetcher });
  const connect = (user = 'local-a', overrides: Partial<GitLabGroupCredential> = {}) => {
    const credential = { subject: `${ISSUER}#42`, accessToken: 'synthetic-access-token', refreshToken: 'synthetic-refresh-token', expiresAt: clock + 7_200_000, ...overrides };
    database.prepare("INSERT INTO external_identities VALUES ('gitlab',?,?) ON CONFLICT(provider,user_id) DO UPDATE SET provider_subject=excluded.provider_subject").run(credential.subject, user);
    service.storeCredential(user, credential); return credential;
  };
  t.after(() => { database.close(); const path = resolve(directory); assert.ok(path.startsWith(resolve(tmpdir()) + sep) && basename(path).startsWith('office-gitlab-groups-')); rmSync(path, { recursive: true, force: true }); });
  return { directory, database, service, connect, calls, advance: (ms: number) => { clock += ms; }, now: () => clock, fetcher, setRemote: (value: typeof remote) => { remote = value; } };
}

test('owned provider preserves PKCE and issuer/user identity while requesting only read_user read_api', async t => {
  const f = fixture(t), captured: GitLabGroupCredential[] = [];
  f.setRemote(async (url, init) => {
    assert.equal(url.origin, ISSUER); assert.equal(init.redirect, 'error');
    if (url.pathname === '/oauth/token') { const body = new URLSearchParams(String(init.body)); assert.equal(body.get('code_verifier'), 'synthetic-verifier'); assert.equal(body.get('grant_type'), 'authorization_code'); return json({ access_token: 'synthetic-code-access', refresh_token: 'synthetic-code-refresh', token_type: 'bearer', expires_in: 7200, scope: 'read_user read_api' }); }
    assert.equal(new Headers(init.headers).get('authorization'), 'Bearer synthetic-code-access');
    return json({ id: 42, state: 'active', username: 'synthetic-user', name: 'Synthetic Person', external: true });
  });
  const provider = f.service.provider(value => captured.push(value));
  const authorization = new URL(provider.authorizationUrl({ state: 'synthetic-state', codeChallenge: 'synthetic-challenge' }));
  assert.equal(authorization.searchParams.get('scope'), 'read_user read_api'); assert.equal(authorization.searchParams.get('code_challenge_method'), 'S256'); assert.equal(authorization.searchParams.get('state'), 'synthetic-state');
  const identity = await provider.exchangeCode('synthetic-code', 'synthetic-verifier');
  assert.equal(identity.subject, `${ISSUER}#42`); assert.equal(captured.length, 1); assert.ok(!JSON.stringify(identity).includes('synthetic-code-access'));
  assert.equal(f.database.prepare('SELECT 1 FROM community_gitlab_credentials').get(), undefined);
  f.database.prepare("INSERT INTO external_identities VALUES ('gitlab',?,?)").run(identity.subject, 'local-a'); f.service.storeCredential('local-a', captured[0]);
  const row = f.database.prepare('SELECT encrypted FROM community_gitlab_credentials').get() as { encrypted: string };
  assert.ok(!row.encrypted.includes('synthetic-code')); assert.equal(readFileSync(join(f.directory, 'gitlab-groups.key')).length, 32);
  if (process.platform !== 'win32') assert.equal(lstatSync(join(f.directory, 'gitlab-groups.key')).mode & 0o777, 0o600);
});
test('credentials bind exact local identity and authenticated encryption rejects copied ciphertext', async t => {
  const f = fixture(t), credential = f.connect(); assert.throws(() => f.service.storeCredential('local-b', credential), rejected('GITLAB_REAUTH_REQUIRED'));
  f.connect('local-b'); f.database.exec("UPDATE community_gitlab_credentials SET encrypted=(SELECT encrypted FROM community_gitlab_credentials WHERE user_id='local-a') WHERE user_id='local-b'");
  await assert.rejects(f.service.groupsForUser('local-b'), rejected('GITLAB_REAUTH_REQUIRED')); assert.equal(f.calls.length, 0);
});
test('missing original encryption key fails closed and is never silently regenerated', t => {
  const f = fixture(t); f.connect(); unlinkSync(join(f.directory, 'gitlab-groups.key'));
  assert.throws(() => new GitLabGroups(f.database, CONFIG, f.directory), rejected('GITLAB_CREDENTIAL_STORAGE_UNAVAILABLE'));
});
test('only actual member groups are requested, including legitimately joined external users', async t => {
  const f = fixture(t); f.connect(); assert.deepEqual(await f.service.groupsForUser('local-a'), [{ id: '7', fullPath: 'team/subgroup' }]);
  const groups = f.calls.find(call => call.url.pathname === '/api/v4/groups')!;
  assert.equal(groups.url.searchParams.get('all_available'), 'false'); assert.equal(groups.url.searchParams.get('per_page'), '100'); assert.equal(groups.init.redirect, 'error');
  assert.equal(f.calls.some(call => call.url.href.includes('synthetic-access-token')), false);
  const returned = await f.service.groupsForUser('local-a'); returned[0].id = 'mutated';
  assert.deepEqual(await f.service.groupsForUser('local-a'), [{ id: '7', fullPath: 'team/subgroup' }]); assert.equal(f.calls.length, 2);
});
test('five-minute cache expiry rechecks live identity and membership; removed groups disappear', async t => {
  const f = fixture(t); f.connect(); await f.service.groupsForUser('local-a'); f.advance(300_001);
  f.setRemote(async url => url.pathname.endsWith('/user') ? json({ id: 42, state: 'active' }) : json([], 200, { 'x-next-page': '' }));
  assert.deepEqual(await f.service.groupsForUser('local-a'), []); assert.equal(f.calls.length, 4);
});
test('expired cache is not served on remote failure and version-bound negative caching limits retries', async t => {
  const f = fixture(t); f.connect(); await f.service.groupsForUser('local-a'); f.advance(300_001);
  f.setRemote(async () => { throw new Error('private synthetic-client-secret synthetic-access-token'); });
  for (let i = 0; i < 5; i++) await assert.rejects(f.service.groupsForUser('local-a'), error => error instanceof HttpError && error.code === 'GITLAB_GROUPS_UNAVAILABLE' && !error.message.includes('synthetic'));
  assert.equal(f.calls.length, 3); f.advance(15_001); await assert.rejects(f.service.groupsForUser('local-a')); assert.equal(f.calls.length, 4);
});
test('missing read_api, blocked users and a different authenticated subject never grant membership', async t => {
  for (const mode of ['forbidden', 'blocked', 'different']) {
    const f = fixture(t); f.connect(); f.setRemote(async url => url.pathname.endsWith('/user') ? json({ id: mode === 'different' ? 43 : 42, state: mode === 'blocked' ? 'blocked' : 'active' }) : json({ private: 'synthetic-secret' }, 403));
    await assert.rejects(f.service.groupsForUser('local-a'), rejected('GITLAB_REAUTH_REQUIRED'));
    assert.equal(f.calls.length, mode === 'forbidden' ? 2 : 1);
  }
});
test('member group pagination uses fixed same-origin paths and stable IDs', async t => {
  const f = fixture(t); f.connect(); f.setRemote(async url => {
    if (url.pathname.endsWith('/user')) return json({ id: 42, state: 'active' });
    return url.searchParams.get('page') === '1' ? json([{ id: 7, full_path: 'old/path' }], 200, { 'x-next-page': '2' }) : json([{ id: 8, full_path: 'other' }], 200, { 'x-next-page': '' });
  });
  assert.deepEqual(await f.service.groupsForUser('local-a'), [{ id: '7', fullPath: 'old/path' }, { id: '8', fullPath: 'other' }]);
  f.advance(300_001); f.setRemote(async url => url.pathname.endsWith('/user') ? json({ id: 42, state: 'active' }) : json([{ id: 7, full_path: 'renamed/path' }], 200, { 'x-next-page': '' }));
  assert.deepEqual(await f.service.groupsForUser('local-a'), [{ id: '7', fullPath: 'renamed/path' }]);
});
test('oversized, malformed and unbounded pagination results fail without partial authorization', async t => {
  for (const mode of ['oversize', 'wrong-mime', 'conflict', 'external-next', 'too-many-pages']) {
    const f = fixture(t); f.connect(); f.setRemote(async url => {
      if (url.pathname.endsWith('/user')) return json({ id: 42, state: 'active' });
      if (mode === 'oversize') return new Response('x'.repeat(1024 * 1024 + 1), { headers: { 'content-type': 'application/json' } });
      if (mode === 'wrong-mime') return new Response('<html/>', { headers: { 'content-type': 'text/html' } });
      if (mode === 'conflict') return json([{ id: 7, full_path: 'one' }, { id: 7, full_path: 'two' }]);
      if (mode === 'external-next') return json([], 200, { 'x-next-page': 'https://attacker.invalid/private' });
      const page = Number(url.searchParams.get('page')); return json([{ id: page, full_path: `group-${page}` }], 200, { 'x-next-page': String(page + 1) });
    });
    await assert.rejects(f.service.groupsForUser('local-a'), rejected('GITLAB_GROUPS_UNAVAILABLE')); assert.ok(f.calls.length <= 21);
  }
});
test('concurrent refreshes and group reads coalesce and rotate both tokens atomically', async t => {
  const f = fixture(t); f.connect('local-a', { expiresAt: f.now() + 1000 }); const ready = gate<Response>(); let refreshes = 0;
  f.setRemote(async (url, init) => {
    if (url.pathname === '/oauth/token') { refreshes++; assert.equal(new URLSearchParams(String(init.body)).get('refresh_token'), 'synthetic-refresh-token'); return ready.promise; }
    assert.equal(new Headers(init.headers).get('authorization'), 'Bearer synthetic-rotated-access');
    return url.pathname.endsWith('/user') ? json({ id: 42, state: 'active' }) : json([{ id: 7, full_path: 'team' }]);
  });
  const first = f.service.groupsForUser('local-a'), second = f.service.groupsForUser('local-a');
  ready.release(json({ access_token: 'synthetic-rotated-access', refresh_token: 'synthetic-rotated-refresh', expires_in: 7200 }));
  assert.deepEqual(await first, await second); assert.equal(refreshes, 1); assert.equal(f.calls.length, 3);
  f.advance(7_200_001); f.setRemote(async (_url, init) => { assert.equal(new URLSearchParams(String(init.body)).get('refresh_token'), 'synthetic-rotated-refresh'); return json({ error: 'invalid_grant' }, 400); });
  await assert.rejects(f.service.groupsForUser('local-a'), rejected('GITLAB_REAUTH_REQUIRED')); assert.equal(f.database.prepare('SELECT 1 FROM community_gitlab_credentials').get(), undefined);
});
test('unlink while a list or token rotation is in flight cannot restore credentials or membership', async t => {
  for (const during of ['groups', 'refresh']) {
    const f = fixture(t); f.connect('local-a', during === 'refresh' ? { expiresAt: f.now() + 1000 } : {}); const ready = gate<Response>();
    f.setRemote(async url => url.pathname.endsWith('/user') ? json({ id: 42, state: 'active' }) : ready.promise);
    const pending = f.service.groupsForUser('local-a'); while (f.calls.length < (during === 'groups' ? 2 : 1)) await new Promise(resolve => setImmediate(resolve));
    f.database.prepare("DELETE FROM external_identities WHERE user_id='local-a'").run(); f.service.removeUser('local-a');
    ready.release(during === 'refresh' ? json({ access_token: 'late-rotated-access', refresh_token: 'late-rotated-refresh', expires_in: 7200 }) : json([{ id: 7, full_path: 'team' }]));
    await assert.rejects(pending, rejected('GITLAB_REAUTH_REQUIRED')); assert.equal(f.database.prepare('SELECT 1 FROM community_gitlab_credentials').get(), undefined);
  }
});
test('a stale group request cannot overwrite or negative-cache a new login credential', async t => {
  const f = fixture(t); f.connect(); const ready = gate<Response>();
  f.setRemote(async url => url.pathname.endsWith('/user') ? json({ id: 42, state: 'active' }) : ready.promise);
  const old = f.service.groupsForUser('local-a'); while (f.calls.length < 2) await new Promise(resolve => setImmediate(resolve));
  f.connect('local-a', { accessToken: 'new-login-access', refreshToken: 'new-login-refresh' }); ready.release(json([{ id: 7, full_path: 'stale' }]));
  await assert.rejects(old, rejected('GITLAB_REAUTH_REQUIRED'));
  f.setRemote(async (url, init) => { assert.equal(new Headers(init.headers).get('authorization'), 'Bearer new-login-access'); return url.pathname.endsWith('/user') ? json({ id: 42, state: 'active' }) : json([{ id: 8, full_path: 'fresh' }]); });
  assert.deepEqual(await f.service.groupsForUser('local-a'), [{ id: '8', fullPath: 'fresh' }]);
});
test('provider refuses a narrowed scope and never includes raw token errors', async t => {
  const f = fixture(t); f.setRemote(async () => json({ access_token: 'synthetic-private-token', refresh_token: 'synthetic-private-refresh', expires_in: 7200, scope: 'read_user' }));
  const provider = f.service.provider(() => { throw new Error('must not capture'); });
  await assert.rejects(provider.exchangeCode('code', 'verifier'), error => error instanceof HttpError && error.code === 'GITLAB_REAUTH_REQUIRED' && !error.message.includes('synthetic-private'));
});
