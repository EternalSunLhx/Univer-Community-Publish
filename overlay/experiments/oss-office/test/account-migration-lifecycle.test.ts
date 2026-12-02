import assert from 'node:assert/strict';
import { randomBytes, randomUUID } from 'node:crypto';
import { mkdtemp, readFile, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { basename, join, resolve, sep } from 'node:path';
import test, { type TestContext } from 'node:test';
import type { GitLabOAuthProvider } from '../../../apps/workspace/server/src/modules/identity/identity.types.js';
import { createCommunityServer } from '../src/server/community/runtime.js';
import type { ServerConfig } from '../src/server/config.js';
import type { NativeSnapshotReply, OfficeKind } from '../src/shared/office-model.js';
import { cellKey, documentTypes, readDocument } from '../src/shared/model.js';
import { StandalonePeer } from './support/standalone-client.js';

const ORIGIN = 'http://127.0.0.1:18084', ISSUER = 'https://gitlab.example.test:16666';
const CORP = 'wwSyntheticMigrationCorp', COOKIE = 'migration_lifecycle_test';
interface Account { id: string; cookie: string; username: string }
interface File { id: string; nodeId: string; title: string }
interface Review { id: string; source: { id: string }; target: { id: string }; sourceEmpty: boolean; blockers: string[] }
interface State { enabled: boolean; status: 'idle' | 'review' | 'blocked'; review?: Review; error?: { code: string } }
function barrier() { let release!: () => void; const promise = new Promise<void>(resolve => { release = resolve; }); return { promise, release }; }
async function bounded<T>(promise: Promise<T>, label: string): Promise<T> {
  let timer: ReturnType<typeof setTimeout> | undefined;
  try { return await Promise.race([promise, new Promise<never>((_resolve, reject) => { timer = setTimeout(() => reject(new Error(`Timed out: ${label}`)), 8_000); })]); }
  finally { clearTimeout(timer); }
}

async function fixture(t: TestContext) {
  const directory = await mkdtemp(join(tmpdir(), 'account-migration-lifecycle-'));
  const clock = 1_800_000_000_000, peers: StandalonePeer[] = [], releases: (() => void)[] = [];
  let exchanges = 0;
  const provider: GitLabOAuthProvider = {
    authorizationUrl(input) {
      const url = new URL('/oauth/authorize', ISSUER);
      url.searchParams.set('state', input.state); url.searchParams.set('code_challenge', input.codeChallenge);
      url.searchParams.set('code_challenge_method', 'S256'); url.searchParams.set('scope', 'read_user');
      return url.href;
    },
    async exchangeCode(code, verifier) {
      exchanges++; assert.equal(code, 'original-account-proof'); assert.match(verifier, /^[A-Za-z0-9_-]{43}$/u);
      return { subject: `${ISSUER}#42`, username: 'original-gitlab', displayName: 'Original GitLab Person', avatarUrl: null };
    },
  };
  const wecomFetch = (async (input, init) => {
    const url = new URL(String(input)); assert.equal(url.origin, 'https://qyapi.weixin.qq.com'); assert.equal(init?.redirect, 'error');
    let value: unknown;
    switch (url.pathname) {
      case '/cgi-bin/gettoken': value = { access_token: 'synthetic-wecom-token', expires_in: 7200 }; break;
      case '/cgi-bin/auth/getuserinfo': value = { errcode: 0, userid: url.searchParams.get('code') === 'another-member' ? 'employee-b' : 'employee-a' }; break;
      case '/cgi-bin/user/get': value = { errcode: 0, userid: url.searchParams.get('userid'), name: 'New WeCom Person', status: 1, enable: 1, department: [3] }; break;
      default: throw new Error(`Unexpected WeCom API path: ${url.pathname}`);
    }
    return new Response(JSON.stringify(value), { headers: { 'content-type': 'application/json' } });
  }) as typeof fetch;
  const config: ServerConfig = { host: '127.0.0.1', port: 0, dataDirectory: directory, publicOrigin: ORIGIN,
    identityProvider: 'wecom', sessionCookieName: COOKIE, passwordAuthEnabled: true, registrationEnabled: true,
    wecomOAuth: { corpId: CORP, agentId: '1000002', appSecret: 'synthetic-wecom-secret', callbackUrl: `${ORIGIN}/api/auth/wecom/callback` },
    gitlabAccountLink: { issuerUrl: ISSUER, clientId: 'synthetic-recovery-client', clientSecret: 'synthetic-recovery-secret', callbackUrl: `${ORIGIN}/api/auth/gitlab/callback` } };
  const app = await createCommunityServer(config, { now: () => clock, accountMigrationProvider: provider,
    wecomIdentityFetch: wecomFetch, gitlabFetch: (async () => { throw new Error('Real GitLab HTTP is forbidden in this test'); }) as typeof fetch,
    trashSweepIntervalMs: 0 });
  await new Promise<void>(resolve => app.server.listen(0, '127.0.0.1', resolve));
  const address = app.server.address(); assert.ok(address && typeof address !== 'string'); const base = `http://127.0.0.1:${address.port}`;
  t.after(async () => {
    releases.forEach(release => release()); await Promise.all(peers.map(peer => peer.close())); await app.close();
    const path = resolve(directory); assert.ok(path.startsWith(resolve(tmpdir()) + sep) && basename(path).startsWith('account-migration-lifecycle-'));
    await rm(path, { recursive: true, force: true });
  });
  const request = (path: string, account?: Pick<Account, 'cookie'>, init: RequestInit = {}) => fetch(base + path, {
    ...init, redirect: 'manual', signal: AbortSignal.timeout(10_000), headers: { origin: ORIGIN, ...(account ? { cookie: account.cookie } : {}), ...init.headers },
  });
  async function json<T>(path: string, account?: Pick<Account, 'cookie'>, method = 'GET', body?: unknown, status = 200): Promise<T> {
    const response = await request(path, account, { method, ...(body === undefined ? {} : { headers: { 'content-type': 'application/json' }, body: JSON.stringify(body) }) });
    assert.equal(response.status, status, `${method} ${path}: ${await response.clone().text()}`); return response.json() as Promise<T>;
  }
  function sessionCookie(response: Response) {
    const cookie = response.headers.getSetCookie().find(value => value.startsWith(`${COOKIE}=`)); assert.ok(cookie); return cookie.split(';')[0]!;
  }
  async function local(label: string): Promise<Account> {
    const response = await request('/api/auth/password/register', undefined, { method: 'POST', headers: { 'content-type': 'application/json' },
      body: JSON.stringify({ username: `${label}_${randomBytes(4).toString('hex')}`, displayName: label, password: 'Synthetic-Long-Password-123!' }) });
    assert.equal(response.status, 201); const value = await response.json() as { user: { id: string; username: string } };
    return { ...value.user, cookie: sessionCookie(response) };
  }
  async function wecom(code = 'source-member'): Promise<Account> {
    const started = await request('/api/auth/wecom/login?returnTo=%2Fhome'); assert.equal(started.status, 302);
    const state = new URL(started.headers.get('location')!).searchParams.get('state')!;
    const proof = started.headers.getSetCookie().find(value => value.startsWith(`${COOKIE}_wecom_oauth=`)); assert.ok(proof);
    const response = await request(`/api/auth/wecom/callback?state=${encodeURIComponent(state)}&code=${code}`, { cookie: proof.split(';')[0]! });
    assert.equal(response.status, 302); assert.equal(response.headers.get('location'), '/home'); const cookie = sessionCookie(response);
    const view = await json<{ authenticated: boolean; user: { id: string; username: string } }>('/api/session', { cookie });
    assert.equal(view.authenticated, true); return { ...view.user, cookie };
  }
  async function personal(account: Account) {
    return (await json<{ spaces: { id: string; type: string }[] }>('/api/spaces', account)).spaces.find(space => space.type === 'personal')!.id;
  }
  const create = async (account: Account, kind: OfficeKind = 'sheet', spaceId?: string) => json<File>('/api/documents', account, 'POST', {
    spaceId: spaceId ?? await personal(account), parentId: null, kind, name: `Preserved ${kind}`,
  }, 201);
  async function migrationStart(account: Account) {
    const response = await request('/api/auth/account-migration/gitlab/start', account); assert.equal(response.status, 302);
    const url = new URL(response.headers.get('location')!), cookie = response.headers.getSetCookie().find(value => value.startsWith(`${COOKIE}_account_migration=`)); assert.ok(cookie);
    assert.equal(url.origin, ISSUER); assert.equal(url.searchParams.get('scope'), 'read_user'); assert.equal(url.searchParams.get('code_challenge_method'), 'S256');
    return { state: url.searchParams.get('state')!, proof: cookie.split(';')[0]! };
  }
  const callback = (started: Awaited<ReturnType<typeof migrationStart>>, account: Account) => request(
    `/api/auth/gitlab/callback?state=${encodeURIComponent(started.state)}&code=original-account-proof`, { cookie: `${account.cookie}; ${started.proof}` });
  const state = (account: Account) => json<State>('/api/auth/account-migration', account);
  async function review(account: Account) {
    const response = await callback(await migrationStart(account), account); assert.equal(response.headers.get('location'), '/home?accountMigration=review');
    const value = await state(account); assert.ok(value.review); return value.review;
  }
  const confirm = (account: Account, reviewId: string) => request('/api/auth/account-migration/confirm', account, {
    method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify({ reviewId }),
  });
  async function target() {
    const value = await local('original_gitlab');
    await app.services.catalog.identityRepository.linkExternalIdentity({ provider: 'gitlab', providerSubject: `${ISSUER}#42`, providerUsername: 'original-gitlab', userId: value.id, updatedAt: clock });
    return value;
  }
  async function peer(account: Account, file: File) { const value = new StandalonePeer(base, file.id, account.cookie, ORIGIN); peers.push(value); await value.sync(); return value; }
  return { app, directory, request, json, sessionCookie, local, wecom, personal, create, migrationStart, callback, state, review, confirm, target, peer, releases, exchanges: () => exchanges };
}

test('full migration preserves original GitLab content, assets, teams and ACLs while revoking both source sessions and live sockets', { timeout: 30_000 }, async t => {
  const f = await fixture(t), target = await f.target(), colleague = await f.local('colleague'), source = await f.wecom(), sourceAgain = await f.wecom();
  assert.equal(sourceAgain.id, source.id); assert.notEqual(sourceAgain.cookie, source.cookie); assert.notEqual(source.id, target.id);
  const team = await f.json<{ id: string }>('/api/team-spaces', target, 'POST', { name: 'Original GitLab team', publicRead: false }, 201);
  await f.json(`/api/team-spaces/${team.id}/members/${colleague.id}`, target, 'PUT', { role: 'editor' });
  const incomingTeam = await f.json<{ id: string }>('/api/team-spaces', colleague, 'POST', { name: 'Received team membership', publicRead: false }, 201);
  await f.json(`/api/team-spaces/${incomingTeam.id}/members/${target.id}`, colleague, 'PUT', { role: 'viewer' });
  const sheet = await f.create(target, 'sheet', team.id), word = await f.create(target, 'doc'), slides = await f.create(target, 'slide');
  const legacy = await f.create(target), received = await f.create(colleague);
  await f.json(`/api/nodes/${legacy.nodeId}/grants/${colleague.id}`, target, 'PUT', { role: 'viewer' });
  await f.json(`/api/nodes/${received.nodeId}/grants/${target.id}`, colleague, 'PUT', { role: 'editor' });
  await f.json(`/api/nodes/${sheet.nodeId}/sharing`, target, 'PUT', { mode: 'link', role: 'editor' });
  const ownerPeer = await f.peer(target, sheet), writer = await f.peer(source, sheet), idleSource = await f.peer(sourceAgain, sheet);
  const model = readDocument(writer.document), key = cellKey(model.rows[0]!, model.columns[0]!);
  writer.update(() => documentTypes(writer.document).cells.set(key, { v: 'Durable content before migration', t: 1 }));
  await writer.next('ack'); await ownerPeer.next('update'); await idleSource.next('update');
  const png = await readFile(new URL('./fixtures/red.png', import.meta.url));
  const uploaded = await f.request(`/poc/api/documents/${sheet.id}/assets`, target, { method: 'POST', headers: { 'content-type': 'image/png' }, body: png });
  assert.equal(uploaded.status, 201); const asset = await uploaded.json() as { url: string };
  const wordBefore = await f.json<NativeSnapshotReply>(`/poc/api/documents/${word.id}/content`, target);
  const slidesBefore = await f.json<NativeSnapshotReply>(`/poc/api/documents/${slides.id}/content`, target);
  const beforeBytes = await readFile(join(f.directory, 'documents', sheet.id, 'state.bin'));
  const db = f.app.services.catalog.database.connection;
  const originalRows = () => ({
    identity: db.prepare('SELECT * FROM external_identities WHERE user_id=? ORDER BY provider,provider_subject').all(target.id),
    spaces: db.prepare('SELECT * FROM spaces WHERE owner_user_id=? ORDER BY id').all(target.id),
    nodes: db.prepare('SELECT * FROM nodes WHERE created_by=? ORDER BY id').all(target.id),
    members: db.prepare('SELECT * FROM space_members WHERE user_id=? OR space_id=? ORDER BY space_id,user_id').all(target.id, team.id),
    grants: db.prepare('SELECT * FROM node_grants WHERE user_id=? OR granted_by=? ORDER BY node_id,user_id').all(target.id, target.id),
  });
  const beforeRows = originalRows(), review = await f.review(source);
  assert.equal(review.sourceEmpty, true); assert.deepEqual(review.blockers, []); assert.equal(review.target.id, target.id);
  const confirmed = await f.confirm(source, review.id); assert.equal(confirmed.status, 200);
  const result = await confirmed.json() as { migrated: boolean; user: { id: string } }; assert.equal(result.migrated, true); assert.equal(result.user.id, target.id);
  const migrated = { ...target, cookie: f.sessionCookie(confirmed) };
  assert.deepEqual(originalRows(), beforeRows); assert.deepEqual(await readFile(join(f.directory, 'documents', sheet.id, 'state.bin')), beforeBytes);
  assert.deepEqual(await f.json(`/poc/api/documents/${word.id}/content`, migrated), wordBefore);
  assert.deepEqual(await f.json(`/poc/api/documents/${slides.id}/content`, migrated), slidesBefore);
  assert.deepEqual(Buffer.from(await (await f.request(asset.url, migrated)).arrayBuffer()), png);
  const targetView = await f.json<{ user: { id: string } }>('/api/session', target); assert.equal(targetView.user.id, target.id);
  const migratedView = await f.json<{ user: { id: string } }>('/api/session', migrated); assert.equal(migratedView.user.id, target.id);
  const spaces = await f.json<{ spaces: { id: string }[] }>('/api/spaces', migrated);
  assert.ok(spaces.spaces.some(value => value.id === team.id)); assert.ok(spaces.spaces.some(value => value.id === incomingTeam.id));
  for (const stale of [source, sourceAgain]) {
    assert.equal((await f.json<{ authenticated: boolean }>('/api/session', stale)).authenticated, false);
    assert.equal((await f.request(`/poc/api/documents/${sheet.id}`, stale)).status, 401);
    assert.equal((await f.request(asset.url, stale)).status, 401);
  }
  const rejected = writer.next('error'), writerClosed = bounded(new Promise<number>(resolve => writer.socket.once('close', code => resolve(code))), 'retired writer close');
  const rejectedId = writer.update(() => documentTypes(writer.document).cells.set(key, { v: 'Retired source must not write', t: 1 }));
  assert.equal(typeof (await rejected).code, 'string'); assert.equal(await writerClosed, 1008);
  assert.equal(writer.received.some(value => value.type === 'ack' && value.id === rejectedId), false);
  const idleClosed = bounded(new Promise<number>(resolve => idleSource.socket.once('close', code => resolve(code))), 'retired observer close');
  ownerPeer.update(() => documentTypes(ownerPeer.document).cells.set(key, { v: 'Only the original target can continue', t: 1 })); await ownerPeer.next('ack');
  assert.equal(await idleClosed, 1008); assert.equal(readDocument(idleSource.document).cells[key]?.v, 'Durable content before migration');
  const continued = await f.peer(migrated, sheet); assert.equal(readDocument(continued.document).cells[key]?.v, 'Only the original target can continue');
  const relogin = await f.wecom(); assert.equal(relogin.id, target.id);
  assert.equal(db.prepare('SELECT user_id FROM community_wecom_identities WHERE userid=?').get('employee-a')!.user_id, target.id);
  assert.equal(db.prepare('SELECT target_user_id FROM community_account_migrations WHERE source_user_id=?').get(source.id)!.target_user_id, target.id);
  assert.ok(db.prepare('SELECT 1 FROM users WHERE id=?').get(source.id));
  assert.equal(db.prepare('SELECT COUNT(*) AS count FROM login_sessions WHERE user_id=?').get(source.id)!.count, 0);
});

test('retired source IDs from cached member and sharing pickers cannot receive new grants or make catalog mutations', { timeout: 20_000 }, async t => {
  const f = await fixture(t), target = await f.target(), source = await f.wecom(), sourceSpace = await f.personal(source);
  const team = await f.json<{ id: string }>('/api/team-spaces', target, 'POST', { name: 'Preserved owner team', publicRead: false }, 201);
  const legacy = await f.create(target), modern = await f.create(target), ready = await f.review(source);
  assert.equal((await f.confirm(source, ready.id)).status, 200);
  await f.json(`/api/team-spaces/${team.id}/members/${source.id}`, target, 'PUT', { role: 'editor' }, 409);
  await f.json(`/api/nodes/${legacy.nodeId}/grants/${source.id}`, target, 'PUT', { role: 'viewer' }, 409);
  await f.json(`/api/nodes/${modern.nodeId}/sharing`, target, 'PUT', { mode: 'users', role: 'editor', userIds: [source.id] }, 409);
  await assert.rejects(f.app.services.catalog.nodes.create(source.id, { spaceId: sourceSpace, parentNodeId: null, name: 'Stale principal folder' }),
    (error: unknown) => error instanceof Error && 'code' in error && error.code === 'ACCOUNT_MIGRATED');
  const users = await f.json<{ users: { id: string }[] }>(`/api/users?query=${encodeURIComponent(source.username)}`, target);
  assert.equal(users.users.some(value => value.id === source.id), false);
  const db = f.app.services.catalog.database.connection;
  assert.equal(db.prepare('SELECT 1 FROM space_members WHERE user_id=?').get(source.id), undefined);
  assert.equal(db.prepare('SELECT 1 FROM node_grants WHERE user_id=?').get(source.id), undefined);
  assert.equal(db.prepare('SELECT 1 FROM community_document_share_users WHERE user_id=?').get(source.id), undefined);
  assert.equal(db.prepare('SELECT 1 FROM nodes WHERE created_by=?').get(source.id), undefined);
});

test('migration and already authenticated queued folder creation linearize in both orders without losing source data', { timeout: 30_000 }, async t => {
  for (const migrationFirst of [true, false]) {
    const f = await fixture(t), target = await f.target(), source = await f.wecom(), spaceId = await f.personal(source), ready = await f.review(source);
    const mutations = f.app.services.catalog.mutations, entered = barrier(), release = barrier(), firstQueued = barrier(), secondQueued = barrier();
    f.releases.push(release.release);
    const held = mutations.run(async () => { entered.release(); await release.promise; }); await bounded(entered.promise, 'mutation gate held');
    const originalRun = mutations.run.bind(mutations); let queued = 0;
    mutations.run = <T>(operation: () => Promise<T>): Promise<T> => {
      queued++; if (queued === 1) firstQueued.release(); if (queued === 2) secondQueued.release(); return originalRun(operation);
    };
    const create = () => f.request('/api/folders', source, { method: 'POST', headers: { 'content-type': 'application/json' },
      body: JSON.stringify({ spaceId, parentId: null, name: 'Source data arriving during migration' }) });
    let first: Promise<Response> | undefined, second: Promise<Response> | undefined;
    try {
      first = migrationFirst ? f.confirm(source, ready.id) : create(); await bounded(firstQueued.promise, 'first HTTP mutation admission');
      second = migrationFirst ? create() : f.confirm(source, ready.id); await bounded(secondQueued.promise, 'second authenticated HTTP mutation admission');
    } finally { mutations.run = originalRun; release.release(); }
    await held; assert.notEqual(first, undefined); assert.notEqual(second, undefined); const [one, two] = await Promise.all([first!, second!]);
    const confirmed = migrationFirst ? one : two, created = migrationFirst ? two : one, db = f.app.services.catalog.database.connection;
    if (migrationFirst) {
      assert.equal(confirmed.status, 200); assert.equal(created.status, 403); assert.equal((await created.json() as { error: { code: string } }).error.code, 'ACCOUNT_MIGRATED');
      assert.equal(db.prepare('SELECT 1 FROM nodes WHERE created_by=?').get(source.id), undefined);
      assert.equal(db.prepare('SELECT target_user_id FROM community_account_migrations WHERE source_user_id=?').get(source.id)!.target_user_id, target.id);
    } else {
      assert.equal(created.status, 201); assert.equal(confirmed.status, 409); const node = await created.json() as { id: string };
      assert.equal(db.prepare('SELECT created_by FROM nodes WHERE id=?').get(node.id)!.created_by, source.id);
      assert.equal(db.prepare('SELECT 1 FROM community_account_migrations WHERE source_user_id=?').get(source.id), undefined);
      assert.equal(db.prepare('SELECT user_id FROM community_wecom_identities WHERE userid=?').get('employee-a')!.user_id, source.id);
      assert.equal((await f.json<{ authenticated: boolean }>('/api/session', source)).authenticated, true);
    }
  }
});

test('source emptiness is checked again for trash, received access and future foreign-key records', { timeout: 30_000 }, async t => {
  for (const added of ['trashed-folder', 'team-membership', 'received-document', 'future-table'] as const) {
    const f = await fixture(t), target = await f.target(), source = await f.wecom(), ready = await f.review(source), db = f.app.services.catalog.database.connection;
    if (added === 'trashed-folder') {
      const node = await f.json<{ id: string }>('/api/folders', source, 'POST', { spaceId: await f.personal(source), parentId: null, name: 'Trashed source data' }, 201);
      assert.equal((await f.request(`/api/nodes/${node.id}`, source, { method: 'DELETE' })).status, 200);
      assert.ok(db.prepare('SELECT trash_batch_id FROM nodes WHERE id=?').get(node.id)!.trash_batch_id);
    } else if (added === 'team-membership') {
      const team = await f.json<{ id: string }>('/api/team-spaces', target, 'POST', { name: 'Access must not disappear', publicRead: false }, 201);
      await f.json(`/api/team-spaces/${team.id}/members/${source.id}`, target, 'PUT', { role: 'viewer' });
    } else if (added === 'received-document') {
      const file = await f.create(target); await f.json(`/api/nodes/${file.nodeId}/sharing`, target, 'PUT', { mode: 'users', role: 'viewer', userIds: [source.id] });
    } else {
      db.exec('CREATE TABLE synthetic_future_business_record (id TEXT PRIMARY KEY, beneficiary TEXT NOT NULL REFERENCES users(id), payload TEXT NOT NULL)');
      db.prepare('INSERT INTO synthetic_future_business_record VALUES (?,?,?)').run(randomUUID(), source.id, 'Do not silently abandon future business data');
    }
    const pending = await f.state(source); assert.equal(pending.status, 'blocked'); assert.equal(pending.review!.sourceEmpty, false); assert.ok(pending.review!.blockers.length);
    const baseline = db.prepare('SELECT COUNT(*) AS count FROM login_sessions WHERE user_id=?').get(target.id)!.count;
    assert.equal((await f.confirm(source, ready.id)).status, 409);
    assert.equal(db.prepare('SELECT 1 FROM community_account_migrations WHERE source_user_id=?').get(source.id), undefined);
    assert.equal(db.prepare('SELECT user_id FROM community_wecom_identities WHERE userid=?').get('employee-a')!.user_id, source.id);
    assert.equal(db.prepare('SELECT COUNT(*) AS count FROM login_sessions WHERE user_id=?').get(target.id)!.count, baseline);
    assert.equal((await f.json<{ authenticated: boolean }>('/api/session', source)).authenticated, true);
  }
});

test('full routing keeps migration proofs session-bound and one-time without enabling inactive GitLab login', { timeout: 20_000 }, async t => {
  const f = await fixture(t), target = await f.target(), file = await f.create(target), source = await f.wecom(), second = await f.wecom(), other = await f.wecom('another-member');
  assert.equal((await f.request('/api/auth/gitlab/login')).status, 404);
  assert.equal((await f.request('/api/auth/account-migration/gitlab/start')).status, 401);
  const started = await f.migrationStart(source);
  assert.equal((await f.callback(started, other)).headers.get('location'), '/home?accountMigration=failed'); assert.equal(f.exchanges(), 0);
  assert.equal((await f.callback(started, source)).headers.get('location'), '/home?accountMigration=review'); assert.equal(f.exchanges(), 1);
  const ready = (await f.state(source)).review!;
  assert.equal((await f.confirm(second, ready.id)).status, 409); assert.equal((await f.state(second)).review, undefined);
  assert.equal((await f.callback(started, source)).headers.get('location'), '/home?accountMigration=failed'); assert.equal(f.exchanges(), 1);
  const confirmed = await f.confirm(source, ready.id); assert.equal(confirmed.status, 200);
  assert.equal((await f.confirm(source, ready.id)).status, 401);
  const cookie = f.sessionCookie(confirmed); const value = await f.json<{ id: string }>(`/poc/api/documents/${file.id}`, { cookie }); assert.equal(value.id, file.id);
  const db = f.app.services.catalog.database.connection;
  assert.equal(db.prepare('SELECT COUNT(*) AS count FROM community_account_migrations').get()!.count, 1);
  assert.equal(db.prepare("SELECT user_id FROM external_identities WHERE provider='gitlab' AND provider_subject=?").get(`${ISSUER}#42`)!.user_id, target.id);
});
