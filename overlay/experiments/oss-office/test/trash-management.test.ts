import assert from 'node:assert/strict';
import { randomBytes, randomUUID } from 'node:crypto';
import { mkdtemp, readFile, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import test, { type TestContext } from 'node:test';
import { createCommunityServer } from '../src/server/community/runtime.js';
import type { ServerConfig } from '../src/server/config.js';

const ORIGIN = 'http://trash-management.test', DAY = 86_400_000;
interface Account { id: string; cookie: string }
interface Policy { retentionDays: number; canManage: boolean; defaultRetentionDays: number }
interface TrashItem { id: string; capabilities: { restore: boolean; removePermanently: boolean }; removeBlockedBy: { code: string } | null }

async function fixture(t: TestContext) {
  const directory = await mkdtemp(join(tmpdir(), 'trash-management-'));
  let clock = Date.now();
  const config: ServerConfig = { host: '127.0.0.1', port: 0, dataDirectory: directory, publicOrigin: ORIGIN,
    passwordAuthEnabled: true, registrationEnabled: true };
  let app = await createCommunityServer(config, { now: () => clock, trashSweepIntervalMs: 0 });
  let base = '';
  async function listen() {
    await new Promise<void>(done => app.server.listen(0, '127.0.0.1', done));
    const address = app.server.address(); assert.ok(address && typeof address !== 'string'); base = `http://127.0.0.1:${address.port}`;
  }
  await listen();
  t.after(async () => { await app.close(); await rm(directory, { recursive: true, force: true }); });
  const request = (path: string, account?: Account, init: RequestInit = {}) => fetch(base + path, { ...init, redirect: 'manual',
    signal: AbortSignal.timeout(10_000), headers: { origin: ORIGIN, ...(account ? { cookie: account.cookie } : {}), ...init.headers } });
  async function json<T>(path: string, account?: Account, method = 'GET', body?: unknown, expected = 200): Promise<T> {
    const response = await request(path, account, { method, ...(body === undefined ? {} : {
      headers: { 'content-type': 'application/json' }, body: JSON.stringify(body),
    }) });
    assert.equal(response.status, expected, `${method} ${path}: ${await response.clone().text()}`);
    return response.json() as Promise<T>;
  }
  async function register(label: string): Promise<Account> {
    const response = await request('/api/auth/password/register', undefined, { method: 'POST', headers: { 'content-type': 'application/json' },
      body: JSON.stringify({ username: `${label}-${randomBytes(5).toString('hex')}`, displayName: label, password: `Trash-${randomBytes(24).toString('base64url')}!` }) });
    assert.equal(response.status, 201); const cookie = response.headers.getSetCookie().find(value => value.startsWith('office_workspace_session=')); assert.ok(cookie);
    const body = await response.json() as { user: { id: string } }; return { id: body.user.id, cookie: cookie.split(';')[0]! };
  }
  const owner = await register('owner');
  const spaces = await json<{ spaces: { id: string; type: string }[] }>('/api/spaces', owner);
  const spaceId = spaces.spaces.find(space => space.type === 'personal')!.id;
  const policy = (id = spaceId, account = owner) => json<Policy>(`/api/spaces/${id}/trash-policy`, account);
  const setPolicy = (days: unknown, id = spaceId, account = owner, expected = 200) => json<Policy>(`/api/spaces/${id}/trash-policy`, account, 'PUT', { retentionDays: days }, expected);
  const create = (name: string, kind: 'sheet' | 'doc' | 'slide' | 'folder' = 'doc', parentId: string | null = null, id = spaceId) => json<{
    id: string; nodeId?: string;
  }>(kind === 'folder' ? '/api/folders' : '/api/documents', owner, 'POST', { spaceId: id, parentId, name, ...(kind === 'folder' ? {} : { kind }) }, 201);
  const trash = (id: string) => json<{ id: string }>(`/api/nodes/${id}`, owner, 'DELETE');
  const list = (id = spaceId, account = owner, query = '') => json<{ items: TrashItem[]; nextCursor: string | null }>(`/api/spaces/${id}/trash${query}`, account);
  const remove = (id: string, account = owner) => request(`/api/trash-batches/${id}`, account, { method: 'DELETE' });
  const empty = (id = spaceId, account = owner, expected = 200) => json<{ removed: number; blocked: number }>(`/api/spaces/${id}/trash`, account, 'DELETE', undefined, expected);
  const age = (batchId: string, days: number) => app.services.catalog.database.connection.prepare('UPDATE trash_batches SET created_at = ? WHERE id = ?').run(clock - days * DAY, batchId);
  async function reserveUpload(parentId: string, expired: boolean) {
    const actor = await app.services.identity.requireInteractiveSession(owner.cookie);
    const reserved = await app.services.catalog.blobs.createUpload(actor, randomUUID(), { spaceId, parentNodeId: parentId,
      name: 'interrupted upload', originalFilename: 'interrupted.json', byteSize: 2, declaredMediaType: 'application/json' });
    const id = reserved.body.upload.id;
    app.services.catalog.database.connection.prepare('UPDATE blob_upload_sessions SET expires_at = ? WHERE id = ?').run(clock + (expired ? -1 : DAY), id);
    return id;
  }
  async function reopen() { await app.close(); app = await createCommunityServer(config, { now: () => clock, trashSweepIntervalMs: 0 }); await listen(); }
  return { directory, config, get app() { return app; }, get db() { return app.services.catalog.database.connection; }, owner, spaceId,
    request, json, register, policy, setPolicy, create, trash, list, remove, empty, age, reserveUpload, reopen, get now() { return clock; }, advance(ms: number) { clock += ms; } };
}

test('existing and new spaces start with cleanup disabled and expose a 30-day enable default without inserting policy rows', async t => {
  const f = await fixture(t), folder = await f.create('old folder', 'folder'), batch = await f.trash(folder.id); f.age(batch.id, 500);
  assert.deepEqual(await f.policy(), { retentionDays: 0, canManage: true, defaultRetentionDays: 30 });
  assert.equal(f.db.prepare('SELECT COUNT(*) AS n FROM community_trash_policies').get()?.n, 0);
  assert.deepEqual(await f.app.services.trashManagement.runMaintenance(), { removed: 0, blocked: 0 });
  await f.reopen(); assert.equal((await f.list()).items.length, 1); assert.equal((await f.policy()).retentionDays, 0);
  assert.equal(f.db.prepare('PRAGMA user_version').get()?.user_version, 37);
});

test('retention settings persist independently per space and saving an enabled policy does not immediately delete existing trash', async t => {
  const f = await fixture(t), team = await f.json<{ id: string }>('/api/team-spaces', f.owner, 'POST', { name: 'separate policy', publicRead: false }, 201);
  const folder = await f.create('old', 'folder'), batch = await f.trash(folder.id); f.age(batch.id, 100);
  assert.deepEqual(await f.setPolicy(30), { retentionDays: 30, canManage: true, defaultRetentionDays: 30 });
  assert.equal((await f.list()).items.length, 1);
  await f.setPolicy(9, team.id); assert.equal((await f.policy()).retentionDays, 30); assert.equal((await f.policy(team.id)).retentionDays, 9);
  await f.setPolicy(0); await f.reopen(); assert.equal((await f.policy()).retentionDays, 0); assert.equal((await f.policy(team.id)).retentionDays, 9);
  assert.equal((await f.list()).items.length, 1);
});

test('retention validates the exact JSON contract and accepts only integer days from zero through 3650', async t => {
  const f = await fixture(t);
  for (const days of [-1, 3651, 0.5, '30', null, true, {}, []]) await f.setPolicy(days, undefined, undefined, 400);
  for (const body of [{}, { retentionDays: 30, enabled: true }, [], null]) await f.json(`/api/spaces/${f.spaceId}/trash-policy`, f.owner, 'PUT', body, 400);
  for (const days of [0, 1, 30, 3650]) assert.equal((await f.setPolicy(days)).retentionDays, days);
  assert.equal((await f.policy()).retentionDays, 3650);
});

test('policy changes, clearing and permanent deletion require login, same Origin and the actual space owner', async t => {
  const f = await fixture(t), stranger = await f.register('stranger'), folder = await f.create('private', 'folder'), batch = await f.trash(folder.id);
  for (const [path, method, body] of [[`/api/spaces/${f.spaceId}/trash-policy`, 'GET', undefined],
    [`/api/spaces/${f.spaceId}/trash-policy`, 'PUT', { retentionDays: 30 }], [`/api/spaces/${f.spaceId}/trash`, 'DELETE', undefined],
    [`/api/trash-batches/${batch.id}`, 'DELETE', undefined]] as const) {
    assert.equal((await f.request(path, undefined, { method, ...(body ? { headers: { 'content-type': 'application/json' }, body: JSON.stringify(body) } : {}) })).status, 401);
  }
  for (const path of [`/api/spaces/${f.spaceId}/trash`, `/api/trash-batches/${batch.id}`]) {
    assert.equal((await f.request(path, f.owner, { method: 'DELETE', headers: { origin: 'http://other.test' } })).status, 403);
    assert.equal((await f.request(path, stranger, { method: 'DELETE' })).status, 404);
  }
  await f.setPolicy(30, undefined, stranger, 404);
  assert.equal((await f.list()).items.length, 1); assert.equal((await f.policy()).retentionDays, 0);
});

test('team admin/editor/viewer members keep existing trash access but cannot permanently delete, empty or change retention', async t => {
  const f = await fixture(t), member = await f.register('member');
  const team = await f.json<{ id: string }>('/api/team-spaces', f.owner, 'POST', { name: 'owner authority', publicRead: false }, 201);
  const folder = await f.create('team trash', 'folder', null, team.id), batch = await f.trash(folder.id);
  for (const role of ['admin', 'editor', 'viewer']) {
    await f.json(`/api/team-spaces/${team.id}/members/${member.id}`, f.owner, 'PUT', { role });
    const access = await f.app.services.catalog.access.resolveSpace(member.id, team.id); assert.ok(access);
    if (access.capabilities.viewTrash) {
      assert.equal((await f.policy(team.id, member)).canManage, false);
      const listing = await f.list(team.id, member); assert.equal(listing.items[0]!.capabilities.removePermanently, false);
      await f.setPolicy(30, team.id, member, 403); await f.empty(team.id, member, 403);
      assert.equal((await f.remove(batch.id, member)).status, 403);
    } else {
      assert.equal((await f.request(`/api/spaces/${team.id}/trash-policy`, member)).status, 404);
      assert.equal((await f.remove(batch.id, member)).status, 404);
    }
  }
  assert.equal((await f.list(team.id)).items[0]!.capabilities.removePermanently, true);
});

test('single permanent deletion is scoped, removes descendants and detaches completed upload receipts without deleting another space', async t => {
  const f = await fixture(t), folder = await f.create('parent', 'folder'), document = await f.create('child', 'doc', folder.id);
  const elsewhere = await f.create('elsewhere', 'sheet');
  const batch = await f.trash(folder.id); assert.equal((await f.remove(batch.id)).status, 204);
  assert.equal(f.db.prepare('SELECT 1 FROM nodes WHERE id = ?').get(folder.id), undefined);
  assert.equal(f.db.prepare('SELECT 1 FROM resources WHERE id = ?').get(document.id), undefined);
  assert.ok(f.db.prepare('SELECT 1 FROM resources WHERE id = ?').get(elsewhere.id));
  assert.equal(f.db.prepare('SELECT target_parent_node_id FROM blob_upload_sessions WHERE resource_id = ?').get(document.id)?.target_parent_node_id, null);
  assert.equal((await f.remove(batch.id)).status, 404);
});

test('clearing handles every batch beyond list pagination and is idempotent', async t => {
  const f = await fixture(t);
  const node = f.db.prepare('INSERT INTO nodes (id,space_id,parent_id,name,created_by,created_at,updated_at) VALUES (?,?,NULL,?,?,?,?)');
  for (let i = 0; i < 121; i++) {
    const id = randomUUID(); node.run(id, f.spaceId, `batch ${i}`, f.owner.id, f.now, f.now);
    await f.app.services.catalog.trash.trashNode(f.owner.id, id);
  }
  assert.equal((await f.list()).items.length, 50); assert.ok((await f.list()).nextCursor);
  assert.deepEqual(await f.empty(), { removed: 121, blocked: 0 }); assert.equal((await f.list()).items.length, 0);
  assert.deepEqual(await f.empty(), { removed: 0, blocked: 0 });
});

test('single nested batch is blocked while clearing safely processes children before their parent', async t => {
  const f = await fixture(t), parent = await f.create('parent', 'folder'), child = await f.create('child', 'folder', parent.id);
  const childBatch = await f.trash(child.id), parentBatch = await f.trash(parent.id);
  const rejected = await f.remove(parentBatch.id); assert.equal(rejected.status, 409);
  assert.equal((await rejected.json() as { error: { code: string } }).error.code, 'NESTED_TRASH_BATCH');
  const page = await f.list(); assert.equal(page.items.find(item => item.id === parentBatch.id)?.capabilities.removePermanently, false);
  assert.ok(page.items.some(item => item.id === childBatch.id)); assert.deepEqual(await f.empty(), { removed: 2, blocked: 0 });
});

test('the worker uses an inclusive N-day cutoff, preserves newer batches and ignores disabled spaces', async t => {
  const f = await fixture(t), batches = [];
  for (const age of [29, 30, 31]) { const folder = await f.create(`age ${age}`, 'folder'); const batch = await f.trash(folder.id); f.age(batch.id, age); batches.push(batch); }
  const disabled = await f.json<{ id: string }>('/api/team-spaces', f.owner, 'POST', { name: 'disabled', publicRead: false }, 201);
  const folder = await f.create('old disabled', 'folder', null, disabled.id), old = await f.trash(folder.id); f.age(old.id, 400);
  await f.setPolicy(30); assert.deepEqual(await f.app.services.trashManagement.runMaintenance(), { removed: 2, blocked: 0 });
  assert.deepEqual((await f.list()).items.map(item => item.id), [batches[0]!.id]); assert.equal((await f.list(disabled.id)).items.length, 1);
});

test('an expired parent is not allowed to delete its younger nested batch during automatic cleanup', async t => {
  const f = await fixture(t), parent = await f.create('old parent', 'folder'), child = await f.create('new nested', 'folder', parent.id);
  const childBatch = await f.trash(child.id), parentBatch = await f.trash(parent.id); f.age(childBatch.id, 5); f.age(parentBatch.id, 40);
  await f.setPolicy(30); assert.deepEqual(await f.app.services.trashManagement.runMaintenance(), { removed: 0, blocked: 1 });
  assert.equal((await f.list()).items.length, 2);
  f.age(childBatch.id, 30); assert.deepEqual(await f.app.services.trashManagement.runMaintenance(), { removed: 2, blocked: 0 });
});

test('an enabled persisted policy is executed on startup, while disabling it before restart preserves old items', async t => {
  const f = await fixture(t), folder = await f.create('startup eligible', 'folder'), batch = await f.trash(folder.id); f.age(batch.id, 50);
  await f.setPolicy(30); assert.equal((await f.list()).items.length, 1); await f.reopen(); assert.equal((await f.list()).items.length, 0);
  const next = await f.create('startup disabled', 'folder'), nextBatch = await f.trash(next.id); f.age(nextBatch.id, 50);
  await f.setPolicy(0); await f.reopen(); assert.equal((await f.list()).items.length, 1);
});

test('restored and active documents remain unaffected by automatic cleanup and manual emptying', async t => {
  const f = await fixture(t), active = await f.create('active', 'doc'), restored = await f.create('restore me', 'slide');
  const batch = await f.trash(restored.nodeId!); f.age(batch.id, 100);
  await f.json(`/api/trash-batches/${batch.id}/restore`, f.owner, 'POST', {});
  await f.setPolicy(1); assert.deepEqual(await f.app.services.trashManagement.runMaintenance(), { removed: 0, blocked: 0 });
  assert.deepEqual(await f.empty(), { removed: 0, blocked: 0 });
  for (const document of [active, restored]) assert.equal((await f.request(`/poc/api/documents/${document.id}`, f.owner)).status, 200);
});

test('concurrent worker ticks share one admitted operation and closing waits for queued cleanup', async t => {
  const f = await fixture(t), document = await f.create('held cleanup', 'doc'), batch = await f.trash(document.nodeId!); f.age(batch.id, 31); await f.setPolicy(30);
  let entered!: () => void, release!: () => void;
  const admission = new Promise<void>(resolve => { entered = resolve; }), barrier = new Promise<void>(resolve => { release = resolve; });
  const original = f.app.services.store.removeDocument.bind(f.app.services.store); let calls = 0;
  f.app.services.store.removeDocument = async id => { calls++; entered(); await barrier; await original(id); };
  const first = f.app.services.trashManagement.runMaintenance(), second = f.app.services.trashManagement.runMaintenance(); assert.equal(first, second);
  const timeout = setTimeout(release, 3000); timeout.unref();
  await admission; let closed = false; const closing = f.app.close().then(() => { closed = true; });
  await new Promise<void>(resolve => setTimeout(resolve, 20)); assert.equal(closed, false); release();
  assert.deepEqual(await first, { removed: 1, blocked: 0 }); await closing; clearTimeout(timeout); assert.equal(calls, 1);
});

test('a failing space does not prevent a different space or pre-existing cleanup jobs from being processed', async t => {
  const f = await fixture(t), team = await f.json<{ id: string }>('/api/team-spaces', f.owner, 'POST', { name: 'healthy policy', publicRead: false }, 201);
  const bad = await f.create('failed space item', 'folder'), badBatch = await f.trash(bad.id); f.age(badBatch.id, 40);
  const good = await f.create('healthy item', 'folder', null, team.id), goodBatch = await f.trash(good.id); f.age(goodBatch.id, 40);
  await f.setPolicy(30); await f.setPolicy(30, team.id);
  const pending = randomUUID(); f.db.prepare('INSERT INTO community_document_cleanup_jobs VALUES (?,?)').run(pending, f.now);
  const access = f.app.services.catalog.access, resolve = access.resolveSpace.bind(access);
  access.resolveSpace = async (userId, spaceId) => { if (spaceId === f.spaceId) throw new Error('synthetic policy read failure'); return resolve(userId, spaceId); };
  try {
    await assert.rejects(f.app.services.trashManagement.runMaintenance(), /部分回收站任务未完成/u);
    assert.ok(f.db.prepare('SELECT 1 FROM trash_batches WHERE id = ?').get(badBatch.id));
    assert.equal(f.db.prepare('SELECT 1 FROM trash_batches WHERE id = ?').get(goodBatch.id), undefined);
    assert.equal(f.db.prepare('SELECT 1 FROM community_document_cleanup_jobs WHERE document_id = ?').get(pending), undefined);
  } finally { access.resolveSpace = resolve; }
  assert.deepEqual(await f.app.services.trashManagement.runMaintenance(), { removed: 1, blocked: 0 });
});

test('maintenance rejection does not prevent shutdown from releasing the server and data-directory lock', async t => {
  const f = await fixture(t), pending = randomUUID();
  f.db.prepare('INSERT INTO community_document_cleanup_jobs VALUES (?,?)').run(pending, f.now);
  let entered!: () => void, release!: () => void;
  const admission = new Promise<void>(resolve => { entered = resolve; }), barrier = new Promise<void>(resolve => { release = resolve; });
  f.app.services.store.removeDocument = async () => { entered(); await barrier; throw new Error('synthetic disk cleanup failure'); };
  const rejected = assert.rejects(f.app.services.trashManagement.runMaintenance(), /部分回收站任务未完成/u);
  const timeout = setTimeout(release, 3000); timeout.unref(); await admission;
  const closing = f.app.close(); release(); await Promise.all([rejected, closing]); clearTimeout(timeout);
  await f.reopen();
  assert.equal((await f.policy()).retentionDays, 0);
  assert.equal(f.db.prepare('SELECT 1 FROM community_document_cleanup_jobs WHERE document_id = ?').get(pending), undefined);
});

test('a stale manifest-deletion job cannot remove an object still referenced by an active or soft-deleted resource', async t => {
  const f = await fixture(t), document = await f.create('referenced manifest', 'doc');
  const row = f.db.prepare('SELECT object_key FROM blob_resources WHERE resource_id = ?').get(document.id) as { object_key: string };
  const path = join(f.directory, 'catalog', 'manifest-blobs', row.object_key), bytes = await readFile(path);
  f.db.prepare(`INSERT INTO object_deletion_jobs (id, object_key, reason, next_attempt_at, created_at, updated_at)
    VALUES (?,?,'blob_resource_deleted',?,?,?)`).run(randomUUID(), row.object_key, f.now, f.now, f.now);
  await f.app.services.trashManagement.runMaintenance(); assert.deepEqual(await readFile(path), bytes);
  const batch = await f.trash(document.nodeId!); await f.app.services.trashManagement.runMaintenance(); assert.deepEqual(await readFile(path), bytes);
  assert.equal((await f.remove(batch.id)).status, 204); await assert.rejects(readFile(path), { code: 'ENOENT' });
});

for (const action of ['single', 'empty', 'automatic'] as const) {
  test(`${action}: an expired interrupted upload is expired before folder cleanup instead of blocking forever`, async t => {
    const f = await fixture(t), folder = await f.create('interrupted parent', 'folder'), child = await f.create('saved child', 'doc', folder.id);
    const upload = await f.reserveUpload(folder.id, true), batch = await f.trash(folder.id); f.age(batch.id, 40);
    if (action === 'single') assert.equal((await f.remove(batch.id)).status, 204);
    else if (action === 'empty') assert.deepEqual(await f.empty(), { removed: 1, blocked: 0 });
    else { await f.setPolicy(30); assert.deepEqual(await f.app.services.trashManagement.runMaintenance(), { removed: 1, blocked: 0 }); }
    assert.equal(f.db.prepare('SELECT 1 FROM nodes WHERE id = ?').get(folder.id), undefined);
    assert.equal(f.db.prepare('SELECT 1 FROM resources WHERE id = ?').get(child.id), undefined);
    assert.deepEqual(f.db.prepare('SELECT state, target_parent_node_id, last_error_code FROM blob_upload_sessions WHERE id = ?').get(upload),
      Object.assign(Object.create(null), { state: 'expired', target_parent_node_id: null, last_error_code: 'UPLOAD_EXPIRED' }));
    const operation = f.db.prepare('SELECT state, last_error_code FROM operations WHERE id = (SELECT operation_id FROM blob_upload_sessions WHERE id = ?)').get(upload);
    assert.equal(operation?.state, 'failed'); assert.equal(operation?.last_error_code, 'UPLOAD_EXPIRED');
  });

  test(`${action}: an unexpired upload still blocks deleting its parent and preserves all content`, async t => {
    const f = await fixture(t), folder = await f.create('active parent', 'folder'), child = await f.create('saved child', 'doc', folder.id);
    const upload = await f.reserveUpload(folder.id, false), batch = await f.trash(folder.id); f.age(batch.id, 40);
    if (action === 'single') {
      const response = await f.remove(batch.id); assert.equal(response.status, 409);
      assert.equal((await response.json() as { error: { code: string } }).error.code, 'ACTIVE_UPLOAD_REFERENCE');
    } else if (action === 'empty') assert.deepEqual(await f.empty(), { removed: 0, blocked: 1 });
    else { await f.setPolicy(30); assert.deepEqual(await f.app.services.trashManagement.runMaintenance(), { removed: 0, blocked: 1 }); }
    assert.ok(f.db.prepare('SELECT 1 FROM nodes WHERE id = ?').get(folder.id));
    assert.ok(f.db.prepare('SELECT 1 FROM resources WHERE id = ?').get(child.id));
    assert.equal(f.db.prepare('SELECT state FROM blob_upload_sessions WHERE id = ?').get(upload)?.state, 'waiting_for_upload');
    assert.equal((await f.list()).items.length, 1);
  });
}
