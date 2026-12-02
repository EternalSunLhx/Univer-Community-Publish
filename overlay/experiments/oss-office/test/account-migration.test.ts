import assert from 'node:assert/strict';
import test, { type TestContext } from 'node:test';
import { randomUUID } from 'node:crypto';
import express from 'express';
import { mkdtemp, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { basename, join, resolve, sep } from 'node:path';
import { createIdentityModule } from '../../../apps/workspace/server/src/modules/identity/identity.service.js';
import { ApplicationError } from '../../../apps/workspace/server/src/middleware/errors.js';
import type { GitLabOAuthProvider } from '../../../apps/workspace/server/src/modules/identity/identity.types.js';
import { openCommunityCatalog } from '../src/server/community/catalog.js';
import { createWecomIdentity } from '../src/server/community/wecom-identity.js';
import { createAccountMigration } from '../src/server/community/account-migration.js';
import { HttpError } from '../src/server/errors.js';

const ORIGIN = 'http://127.0.0.1:18084', ISSUER = 'https://gitlab.example.test:16666', CORP = 'wwSyntheticCorp';
function gate<T>() { let release!: (value: T) => void; const promise = new Promise<T>(resolve => { release = resolve; }); return { promise, release }; }
async function fixture(t: TestContext, useHttpProvider = false) {
  const directory = await mkdtemp(join(tmpdir(), 'office-account-migration-')); let clock = Date.now(); const now = () => clock;
  const catalog = await openCommunityCatalog(directory, now), database = catalog.database.connection, identity = createIdentityModule({ repository: catalog.identityRepository, cookieName: 'migration_test', sessionTtlMs: 24 * 3600_000, now, passwordAuthEnabled: true, emailAuthEnabled: false, agentCreateLimitPerHour: 0 }); await identity.initialize();
  const config = { host: '127.0.0.1', port: 0, dataDirectory: directory, publicOrigin: ORIGIN, identityProvider: 'wecom' as const, wecomOAuth: { corpId: CORP, agentId: '1000002', appSecret: 'synthetic-app-secret', callbackUrl: `${ORIGIN}/api/auth/wecom/callback` }, gitlabAccountLink: { issuerUrl: ISSUER, clientId: 'synthetic-client', clientSecret: 'synthetic-client-secret', callbackUrl: `${ORIGIN}/api/auth/gitlab/callback` } };
  createWecomIdentity({ catalog, identity, config, now, fetcher: (async () => { throw Error('No real WeCom requests permitted'); }) as typeof fetch });
  const source = { id: randomUUID(), username: 'wecom_temporary', displayName: 'Synthetic Person', avatarUrl: null }, sourceSpace = randomUUID();
  catalog.database.transaction(db => {
    db.prepare("INSERT INTO users (id,username,display_name,avatar_url,created_at,updated_at,kind) VALUES (?,?,?,NULL,?,?,'human')").run(source.id, source.username, source.displayName, now(), now());
    db.prepare("INSERT INTO spaces (id,type,name,owner_user_id,created_at,updated_at) VALUES (?,'personal',?,?,?,?)").run(sourceSpace, 'Temporary empty space', source.id, now(), now());
    db.prepare('INSERT INTO community_wecom_identities VALUES (?,?,?,?,?,?)').run(`wecom:${CORP}`, 'employee-a', source.id, source.displayName, 'synthetic-source-version', now());
  });
  const issued = await identity.issueSession(source, 'browser'), cookie = `${identity.cookieName}=${issued.cookieValue}`;
  const targetAccount = await identity.registerWithPassword({ username: 'old_gitlab_account', password: 'Synthetic-Password-Long-123!', displayName: 'Original GitLab Person' }), target = targetAccount.view.user;
  await catalog.identityRepository.linkExternalIdentity({ provider: 'gitlab', userId: target.id, providerSubject: `${ISSUER}#42`, providerUsername: 'original-gitlab', updatedAt: now() });
  const targetSpace = String(database.prepare("SELECT id FROM spaces WHERE owner_user_id=? AND type='personal'").get(target.id)!.id), targetNode = randomUUID();
  database.prepare('INSERT INTO nodes (id,space_id,parent_id,name,created_by,created_at,updated_at) VALUES (?,?,NULL,?,?,?,?)').run(targetNode, targetSpace, 'Original preserved folder', target.id, now(), now());
  let subject = `${ISSUER}#42`, exchanges = 0, exchangeHook: (() => Promise<void>) | undefined, httpFailure = '';
  const provider: GitLabOAuthProvider = { authorizationUrl(input) { const url = new URL('/oauth/authorize', ISSUER); url.searchParams.set('state', input.state); url.searchParams.set('scope', 'read_user'); url.searchParams.set('code_challenge', input.codeChallenge); url.searchParams.set('code_challenge_method', 'S256'); url.searchParams.set('redirect_uri', config.gitlabAccountLink.callbackUrl); return url.href; }, async exchangeCode(_code, verifier) { exchanges++; assert.match(verifier, /^[A-Za-z0-9_-]{43}$/u); if (exchangeHook) await exchangeHook(); return { subject, username: 'original-gitlab', displayName: 'Synthetic Person', avatarUrl: null }; } };
  const calls: { url: URL; init: RequestInit }[] = [];
  const fetcher = (async (input, init) => { const url = new URL(String(input)); calls.push({ url, init: init! }); assert.equal(url.origin, ISSUER); assert.equal(init!.redirect, 'error'); if (httpFailure === 'oversized') return new Response('x'.repeat(1024 * 1024 + 1), { headers: { 'content-type': 'application/json' } }); if (httpFailure === 'redirect') return new Response('private', { status: 302, headers: { location: 'https://evil.example' } }); return new Response(JSON.stringify(url.pathname === '/oauth/token' ? { access_token: 'synthetic-read-user-token' } : { id: 42, state: 'active', username: 'original-gitlab', name: 'Synthetic Person' }), { headers: { 'content-type': 'application/json' } }); }) as typeof fetch;
  const migration = createAccountMigration({ catalog, identity, config, now, ...(useHttpProvider ? { gitlabFetch: fetcher } : { provider }) });
  const app = express(); app.use(express.json()); app.use('/api', migration.router); app.use((error: unknown, _request: express.Request, response: express.Response, _next: express.NextFunction) => { const known = error instanceof HttpError || error instanceof ApplicationError; response.status(known ? error.status : 500).json({ error: { code: known ? error.code : 'FAILED' } }); });
  const server = app.listen(0, '127.0.0.1'); await new Promise<void>(resolve => server.once('listening', resolve)); const address = server.address(); assert.ok(address && typeof address !== 'string'); const base = `http://127.0.0.1:${address.port}`;
  t.after(async () => { await new Promise<void>((resolve, reject) => server.close(error => error ? reject(error) : resolve())); await catalog.close(); const path = resolve(directory); assert.ok(path.startsWith(resolve(tmpdir()) + sep) && basename(path).startsWith('office-account-migration-')); await rm(path, { recursive: true, force: true }); });
  const request = (path: string, account = cookie, init: RequestInit = {}) => fetch(base + path, { ...init, redirect: 'manual', signal: AbortSignal.timeout(10_000), headers: { origin: ORIGIN, ...(account ? { cookie: account } : {}), ...init.headers } });
  const start = async (account = cookie) => { const response = await request('/api/auth/account-migration/gitlab/start', account); assert.equal(response.status, 302); const url = new URL(response.headers.get('location')!), proof = response.headers.getSetCookie().find(value => value.startsWith(`${identity.cookieName}_account_migration=`))!; assert.match(proof, /HttpOnly/iu); assert.match(proof, /SameSite=Lax/iu); assert.match(proof, /Path=\/api\/auth/iu); return { state: url.searchParams.get('state')!, proof: proof.split(';')[0], url }; };
  const callback = (started: Awaited<ReturnType<typeof start>>, account = cookie, proof = started.proof) => request(`/api/auth/gitlab/callback?state=${started.state}&code=synthetic-code`, [account, proof].filter(Boolean).join('; '));
  const state = (account = cookie) => request('/api/auth/account-migration', account).then(response => response.json());
  const ready = async () => { const started = await start(); assert.equal((await callback(started)).headers.get('location'), '/home?accountMigration=review'); return (await state()).review; };
  const confirm = (reviewId: string, account = cookie, origin = ORIGIN) => request('/api/auth/account-migration/confirm', account, { method: 'POST', headers: { origin, 'content-type': 'application/json' }, body: JSON.stringify({ reviewId }) });
  return { catalog, database, identity, migration, source, target, sourceSpace, targetSpace, targetNode, cookie, request, start, callback, state, ready, confirm, calls, now, exchanges: () => exchanges, advance: (ms: number) => { clock += ms; }, subject: (value: string) => { subject = value; }, setExchange: (value: typeof exchangeHook) => { exchangeHook = value; }, failHttp: (value: string) => { httpFailure = value; } };
}

test('migration is authenticated PKCE read_user proof only and does not move identities before review', async t => {
  const f = await fixture(t); assert.equal((await f.request('/api/auth/account-migration/gitlab/start', '')).status, 401);
  const started = await f.start(); assert.equal(started.url.origin, ISSUER); assert.equal(started.url.searchParams.get('scope'), 'read_user'); assert.equal(started.url.searchParams.get('redirect_uri'), `${ORIGIN}/api/auth/gitlab/callback`); assert.equal(started.url.searchParams.get('code_challenge_method'), 'S256');
  assert.equal((await f.callback(started)).headers.get('location'), '/home?accountMigration=review'); const state = await f.state(); assert.equal(state.status, 'review'); assert.equal(state.review.source.id, f.source.id); assert.equal(state.review.target.id, f.target.id); assert.equal(state.review.sourceEmpty, true); assert.deepEqual(state.review.blockers, []);
  assert.equal(f.database.prepare('SELECT user_id FROM community_wecom_identities').get()!.user_id, f.source.id); assert.equal(f.migration.retired(f.source.id), false);
  const malformed = await f.request('/api/auth/account-migration/confirm', f.cookie, { method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify({ reviewId: [state.review.id] }) }); assert.equal(malformed.status, 400);
});
test('confirm atomically transfers only the WeCom identity and preserves the old target and source audit shells', async t => {
  const f = await fixture(t), review = await f.ready(), response = await f.confirm(review.id); assert.equal(response.status, 200); const body = await response.json(); assert.equal(body.migrated, true); assert.equal(body.user.id, f.target.id);
  const targetCookie = response.headers.getSetCookie().find(value => value.startsWith(`${f.identity.cookieName}=`))!.split(';')[0], session = await f.identity.getSession(targetCookie); assert.equal(session.authenticated, true); if (session.authenticated) assert.equal(session.user.id, f.target.id);
  assert.equal((await f.identity.getSession(f.cookie)).authenticated, false); assert.equal(f.database.prepare('SELECT user_id FROM community_wecom_identities').get()!.user_id, f.target.id); assert.equal(f.migration.retired(f.source.id), true); assert.equal(f.migration.retired(f.target.id), false);
  assert.equal(f.database.prepare('SELECT name FROM nodes WHERE id=?').get(f.targetNode)!.name, 'Original preserved folder'); assert.ok(f.database.prepare('SELECT 1 FROM users WHERE id=?').get(f.source.id)); assert.ok(f.database.prepare('SELECT 1 FROM spaces WHERE id=?').get(f.sourceSpace));
  assert.equal(f.database.prepare("SELECT user_id FROM external_identities WHERE provider='gitlab'").get()!.user_id, f.target.id);
});
test('replayed, wrong-browser, expired or different-session proofs cannot create an authorization review', async t => {
  const f = await fixture(t), first = await f.start(); assert.equal((await f.callback(first, f.cookie, `${f.identity.cookieName}_account_migration=${'A'.repeat(43)}`)).headers.get('location'), '/home?accountMigration=failed'); assert.equal(f.exchanges(), 0);
  assert.equal((await f.callback(first)).headers.get('location'), '/home?accountMigration=review'); await f.callback(first); assert.equal(f.exchanges(), 1);
  const second = await f.start(), otherSession = await f.identity.issueSession(f.source, 'browser'); await f.callback(second, `${f.identity.cookieName}=${otherSession.cookieValue}`); assert.equal(f.exchanges(), 1);
  const third = await f.start(); f.advance(600_001); await f.callback(third); assert.equal(f.exchanges(), 1);
});
test('unknown GitLab identity is blocked without creating or merging a user by matching name', async t => {
  const f = await fixture(t); f.subject(`${ISSUER}#999`); const users = f.database.prepare('SELECT COUNT(*) AS count FROM users').get()!.count;
  assert.equal((await f.callback(await f.start())).headers.get('location'), '/home?accountMigration=failed'); const state = await f.state(); assert.equal(state.status, 'blocked'); assert.equal(state.error.code, 'MIGRATION_TARGET_NOT_FOUND'); assert.equal(state.review, undefined); assert.equal(f.database.prepare('SELECT COUNT(*) AS count FROM users').get()!.count, users);
});
test('target bound to another WeCom identity is never overwritten', async t => {
  const f = await fixture(t); f.database.prepare('INSERT INTO community_wecom_identities VALUES (?,?,?,?,?,?)').run(`wecom:${CORP}`, 'different-employee', f.target.id, 'Other', 'other-version', f.now());
  const review = await f.ready(), state = await f.state(); assert.equal(state.status, 'blocked'); assert.equal(review.sourceEmpty, true); assert.ok(review.blockers.length > 0); assert.equal((await f.confirm(review.id)).status, 409); assert.equal(f.database.prepare('SELECT user_id FROM community_wecom_identities WHERE userid=?').get('employee-a')!.user_id, f.source.id);
});
test('existing source folders, credentials and received grants are conservative blockers', async t => {
  for (const kind of ['folder', 'credential', 'grant']) {
    const f = await fixture(t);
    if (kind === 'folder') f.database.prepare('INSERT INTO nodes (id,space_id,parent_id,name,created_by,created_at,updated_at) VALUES (?,?,NULL,?,?,?,?)').run(randomUUID(), f.sourceSpace, 'Empty folder is content', f.source.id, f.now(), f.now());
    if (kind === 'credential') f.database.prepare('INSERT INTO password_credentials VALUES (?,?,?,?)').run(f.source.id, 'synthetic-hash', f.now(), f.now());
    if (kind === 'grant') f.database.prepare('INSERT INTO node_grants (node_id,user_id,role,granted_by,created_at,updated_at) VALUES (?,?,?,?,?,?)').run(f.targetNode, f.source.id, 'viewer', f.target.id, f.now(), f.now());
    const review = await f.ready(); assert.equal(review.sourceEmpty, false); assert.ok(review.blockers.length); assert.equal((await f.confirm(review.id)).status, 409); assert.equal(f.migration.retired(f.source.id), false);
  }
});
test('a late source write during target session preparation is rechecked and the unused target session is removed', async t => {
  const f = await fixture(t), review = await f.ready(), baseline = f.database.prepare('SELECT COUNT(*) AS count FROM login_sessions WHERE user_id=?').get(f.target.id)!.count, original = f.identity.issueSession;
  f.identity.issueSession = async (...parameters) => { const result = await original(...parameters); if (parameters[0].id === f.target.id) f.database.prepare('INSERT INTO nodes (id,space_id,parent_id,name,created_by,created_at,updated_at) VALUES (?,?,NULL,?,?,?,?)').run(randomUUID(), f.sourceSpace, 'Late source folder', f.source.id, f.now(), f.now()); return result; };
  assert.equal((await f.confirm(review.id)).status, 409); assert.equal(f.migration.retired(f.source.id), false); assert.equal(f.database.prepare('SELECT COUNT(*) AS count FROM login_sessions WHERE user_id=?').get(f.target.id)!.count, baseline); assert.equal((await f.identity.getSession(f.cookie)).authenticated, true);
});
test('review expiry, source binding rotation, target unlink and origin mismatch prevent confirmation', async t => {
  for (const change of ['expired', 'source', 'target', 'origin']) {
    const f = await fixture(t), review = await f.ready();
    if (change === 'expired') f.advance(300_001); if (change === 'source') f.database.prepare('UPDATE community_wecom_identities SET version=? WHERE user_id=?').run('rotated-version', f.source.id); if (change === 'target') f.database.prepare("DELETE FROM external_identities WHERE user_id=? AND provider='gitlab'").run(f.target.id);
    const response = await f.confirm(review.id, f.cookie, change === 'origin' ? 'https://evil.example' : ORIGIN); assert.ok([403, 409].includes(response.status)); assert.equal(f.migration.retired(f.source.id), false);
  }
});
test('logout during GitLab proof exchange cannot produce a review or mutate identities', async t => {
  const f = await fixture(t), started = await f.start(), ready = gate<void>(); f.setExchange(async () => ready.promise); const pending = f.callback(started);
  const deadline = Date.now() + 5000; while (!f.exchanges() && Date.now() < deadline) await new Promise(resolve => setTimeout(resolve, 10)); assert.equal(f.exchanges(), 1);
  await f.identity.logout(f.cookie); ready.release(); assert.equal((await pending).headers.get('location'), '/home?accountMigration=failed'); assert.equal(f.database.prepare('SELECT 1 FROM community_account_migration_reviews').get(), undefined);
});
test('already linked same account succeeds without requiring emptiness or retiring the user', async t => {
  const f = await fixture(t); f.database.prepare("DELETE FROM external_identities WHERE provider='gitlab'").run(); await f.catalog.identityRepository.linkExternalIdentity({ provider: 'gitlab', userId: f.source.id, providerSubject: `${ISSUER}#42`, providerUsername: 'original-gitlab', updatedAt: f.now() });
  f.database.prepare('INSERT INTO nodes (id,space_id,parent_id,name,created_by,created_at,updated_at) VALUES (?,?,NULL,?,?,?,?)').run(randomUUID(), f.sourceSpace, 'Own existing content', f.source.id, f.now(), f.now());
  const review = await f.ready(); assert.equal(review.alreadyLinked, true); assert.equal(review.sourceEmpty, false); assert.deepEqual(review.blockers, []);
  const result = await (await f.confirm(review.id)).json(); assert.equal(result.alreadyLinked, true); assert.equal(result.migrated, false); assert.equal(f.migration.retired(f.source.id), false); assert.equal((await f.identity.getSession(f.cookie)).authenticated, true);
});
test('the real migration provider is bounded, fixed-origin read_user without persisting bearer credentials', async t => {
  const f = await fixture(t, true); await f.ready(); assert.equal(f.calls.length, 2); assert.equal(f.calls[0].url.pathname, '/oauth/token'); assert.equal(f.calls[1].url.pathname, '/api/v4/user'); assert.equal(f.calls[0].init.redirect, 'error');
  assert.equal(f.database.prepare("SELECT name FROM sqlite_master WHERE name='community_gitlab_credentials'").get(), undefined);
  for (const failure of ['oversized', 'redirect']) { const bad = await fixture(t, true); bad.failHttp(failure); assert.equal((await bad.callback(await bad.start())).headers.get('location'), '/home?accountMigration=failed'); assert.equal((await bad.state()).error.code, 'MIGRATION_PROVIDER_UNAVAILABLE'); }
});
