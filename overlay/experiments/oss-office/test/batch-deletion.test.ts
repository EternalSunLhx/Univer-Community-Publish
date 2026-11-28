import assert from 'node:assert/strict';
import { randomBytes, randomUUID } from 'node:crypto';
import { access, mkdtemp, readFile, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import test, { type TestContext } from 'node:test';
import { createCommunityServer } from '../src/server/community/runtime.js';
import type { ServerConfig } from '../src/server/config.js';
import type { BatchMutationResult } from '../src/shared/batch-operation.js';
import type { NativeSnapshotReply } from '../src/shared/office-model.js';

const ORIGIN = 'http://batch-deletion.test';
interface Account { id: string; cookie: string }
interface File { id: string; nodeId: string }
function deferred() { let resolve!: () => void; const promise = new Promise<void>(done => { resolve = done; }); return { promise, resolve }; }
async function exists(path: string) { try { await access(path); return true; } catch { return false; } }

async function fixture(t: TestContext) {
  const directory = await mkdtemp(join(tmpdir(), 'batch-deletion-'));
  const clock = Date.now(), config: ServerConfig = { host: '127.0.0.1', port: 0, dataDirectory: directory, publicOrigin: ORIGIN,
    passwordAuthEnabled: true, registrationEnabled: true };
  const app = await createCommunityServer(config, { now: () => clock, trashSweepIntervalMs: 0 });
  await new Promise<void>(done => app.server.listen(0, '127.0.0.1', done));
  const address = app.server.address(); assert.ok(address && typeof address !== 'string'); const base = `http://127.0.0.1:${address.port}`;
  t.after(async () => { await app.close(); await rm(directory, { recursive: true, force: true }); });
  const request = (path: string, account?: Account, init: RequestInit = {}) => fetch(base + path, { ...init, redirect: 'manual',
    signal: AbortSignal.timeout(10_000), headers: { origin: ORIGIN, ...(account ? { cookie: account.cookie } : {}), ...init.headers } });
  async function json<T>(path: string, account?: Account, method = 'GET', body?: unknown, expected = 200): Promise<T> {
    const response = await request(path, account, { method, ...(body === undefined ? {} : { headers: { 'content-type': 'application/json' }, body: JSON.stringify(body) }) });
    assert.equal(response.status, expected, `${method} ${path}: ${await response.clone().text()}`); return response.json() as Promise<T>;
  }
  async function register(label: string): Promise<Account> {
    const response = await request('/api/auth/password/register', undefined, { method: 'POST', headers: { 'content-type': 'application/json' },
      body: JSON.stringify({ username: `${label}-${randomBytes(5).toString('hex')}`, displayName: label, password: `Batch-${randomBytes(24).toString('base64url')}!` }) });
    assert.equal(response.status, 201); const cookie = response.headers.getSetCookie().find(value => value.startsWith('office_workspace_session=')); assert.ok(cookie);
    return { id: (await response.json() as { user: { id: string } }).user.id, cookie: cookie.split(';')[0]! };
  }
  const owner = await register('owner'), editor = await register('editor');
  const spaces = await json<{ spaces: { id: string; type: string }[] }>('/api/spaces', owner), spaceId = spaces.spaces.find(space => space.type === 'personal')!.id;
  const folder = (name: string, parentId: string | null = null, space = spaceId) => json<{ id: string }>('/api/folders', owner, 'POST', { spaceId: space, parentId, name }, 201);
  const create = (name: string, parentId: string | null = null, space = spaceId) => json<File>('/api/documents', owner, 'POST', { spaceId: space, parentId, name, kind: 'doc' }, 201);
  const trash = (id: string) => json<{ id: string }>(`/api/nodes/${id}`, owner, 'DELETE');
  const batchTrash = (nodeIds: string[], account = owner) => json<BatchMutationResult>('/api/nodes/batch-trash', account, 'POST', { nodeIds });
  const permanent = (batchIds: string[], space = spaceId, account = owner, expected = 200) =>
    json<BatchMutationResult>(`/api/spaces/${space}/trash/batch-delete`, account, 'POST', { batchIds }, expected);
  const grant = (id: string, role: 'editor' | 'viewer' | null) => json(`/api/nodes/${id}/sharing`, owner, 'PUT', { userId: editor.id, role });
  const path = (file: File) => join(directory, 'documents', file.id);
  return { app, directory, owner, editor, spaceId, now: clock, db: app.services.catalog.database.connection, request, json, register,
    folder, create, trash, batchTrash, permanent, grant, path };
}

for (const operation of ['trash', 'permanent'] as const) {
  test(`${operation}: invalid, empty, oversized and mixed invalid IDs are rejected before any mutation`, async t => {
    const f = await fixture(t), file = await f.create('unchanged'), batch = operation === 'permanent' ? await f.trash(file.nodeId) : null;
    const id = batch?.id ?? file.nodeId, key = operation === 'trash' ? 'nodeIds' : 'batchIds';
    const route = operation === 'trash' ? '/api/nodes/batch-trash' : `/api/spaces/${f.spaceId}/trash/batch-delete`;
    const beforeNodes = f.db.prepare('SELECT * FROM nodes ORDER BY id').all(), beforeBatches = f.db.prepare('SELECT * FROM trash_batches ORDER BY id').all();
    for (const body of [null, [], {}, { [key]: [] }, { [key]: 'id' }, { [key]: [id, 'invalid'] }, { [key]: [id, null] },
      { [key]: [id], extra: true }, { [key]: Array.from({ length: 501 }, () => id) }]) {
      await f.json(route, f.owner, 'POST', body, 400);
    }
    assert.deepEqual(f.db.prepare('SELECT * FROM nodes ORDER BY id').all(), beforeNodes);
    assert.deepEqual(f.db.prepare('SELECT * FROM trash_batches ORDER BY id').all(), beforeBatches);
    assert.equal(await exists(f.path(file)), true);
  });

  test(`${operation}: duplicate IDs are normalized and processed once, preserving first unique input order`, async t => {
    const f = await fixture(t), first = await f.create('first'), second = await f.create('second');
    const a = operation === 'trash' ? first.nodeId : (await f.trash(first.nodeId)).id;
    const b = operation === 'trash' ? second.nodeId : (await f.trash(second.nodeId)).id;
    const result = operation === 'trash' ? await f.batchTrash([b.toUpperCase(), a, b, a]) : await f.permanent([b.toUpperCase(), a, b, a]);
    assert.deepEqual(result, { results: [{ id: b, status: 'deleted' }, { id: a, status: 'deleted' }], deleted: 2, covered: 0, failed: 0 });
  });
}

test('batch requests require interactive login and the configured same Origin', async t => {
  const f = await fixture(t), file = await f.create('protected'), batch = await f.trash(file.nodeId);
  for (const [route, body] of [['/api/nodes/batch-trash', { nodeIds: [file.nodeId] }],
    [`/api/spaces/${f.spaceId}/trash/batch-delete`, { batchIds: [batch.id] }]] as const) {
    const init = { method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify(body) };
    assert.equal((await f.request(route, undefined, init)).status, 401);
    assert.equal((await f.request(route, f.owner, { ...init, headers: { ...init.headers, origin: 'http://untrusted.test' } })).status, 403);
  }
  assert.ok(f.db.prepare('SELECT 1 FROM resources WHERE id = ?').get(file.id));
});

test('selecting a parent and descendants produces one trash batch and reports covered items in input order', async t => {
  const f = await fixture(t), parent = await f.folder('parent'), child = await f.folder('child', parent.id), file = await f.create('file', child.id);
  const result = await f.batchTrash([file.nodeId, parent.id, child.id]);
  assert.deepEqual(result, { results: [{ id: file.nodeId, status: 'covered' }, { id: parent.id, status: 'deleted' }, { id: child.id, status: 'covered' }],
    deleted: 1, covered: 2, failed: 0 });
  assert.equal(f.db.prepare('SELECT COUNT(*) AS n FROM trash_batches').get()?.n, 1);
  assert.equal(await exists(f.path(file)), true, 'Moving to trash must not permanently remove file bytes.');
  assert.equal((await f.request(`/poc/api/documents/${file.id}`, f.owner)).status, 403);
});

test('a failed selected ancestor does not prevent an independently authorized child from moving to trash', async t => {
  const f = await fixture(t), parent = await f.folder('private parent'), child = await f.create('editable child', parent.id);
  f.db.exec(`CREATE TRIGGER test_fail_selected_parent BEFORE INSERT ON trash_batches WHEN NEW.root_node_id = '${parent.id}'
    BEGIN SELECT RAISE(ABORT, 'synthetic parent-only failure'); END;`);
  const result = await f.batchTrash([parent.id, child.nodeId]);
  assert.equal(result.deleted, 1); assert.equal(result.failed, 1); assert.equal(result.covered, 0);
  assert.deepEqual(result.results.map(item => [item.id, item.status, item.code]), [[parent.id, 'failed', 'DELETE_FAILED'], [child.nodeId, 'deleted', undefined]]);
  assert.equal(f.db.prepare('SELECT trash_batch_id FROM nodes WHERE id = ?').get(parent.id)?.trash_batch_id, null);
});

test('mixed missing and inaccessible selections fail safely while authorized nodes succeed', async t => {
  const f = await fixture(t), visible = await f.create('allowed'), missing = randomUUID();
  const spaces = await f.json<{ spaces: { id: string; type: string }[] }>('/api/spaces', f.editor);
  const spaceId = spaces.spaces.find(space => space.type === 'personal')!.id;
  const hidden = await f.json<File>('/api/documents', f.editor, 'POST', { spaceId, name: 'private hidden document', kind: 'doc' }, 201);
  const result = await f.batchTrash([hidden.nodeId, visible.nodeId, missing]);
  assert.deepEqual([result.deleted, result.covered, result.failed], [1, 0, 2]);
  assert.deepEqual(result.results.map(item => item.status), ['failed', 'deleted', 'failed']);
  assert.equal(result.results[0]!.code, 'NOT_FOUND'); assert.equal(result.results[2]!.code, 'NOT_FOUND');
  assert.equal(result.results[0]!.message, result.results[2]!.message); assert.equal(JSON.stringify(result).includes('private hidden'), false);
});

test('already trashed descendants are not falsely reported as covered by a newly selected parent', async t => {
  const f = await fixture(t), parent = await f.folder('parent'), child = await f.create('already trashed', parent.id), old = await f.trash(child.nodeId);
  const result = await f.batchTrash([parent.id, child.nodeId]);
  assert.deepEqual(result.results.map(item => item.status), ['deleted', 'failed']); assert.equal(result.results[1]!.code, 'NOT_FOUND');
  assert.ok(f.db.prepare('SELECT 1 FROM trash_batches WHERE id = ?').get(old.id));
});

test('revoking a grant before a queued batch is admitted prevents deletion despite the earlier UI selection', async t => {
  const f = await fixture(t), team = await f.json<{ id: string }>('/api/team-spaces', f.owner, 'POST', { name: 'revocable admin', publicRead: false }, 201);
  const file = await f.create('revocable', null, team.id);
  await f.json(`/api/team-spaces/${team.id}/members/${f.editor.id}`, f.owner, 'PUT', { role: 'admin' });
  assert.equal((await f.app.services.catalog.access.resolveNode(f.editor.id, file.nodeId))?.capabilities.trash, true);
  const entered = deferred(), release = deferred(), timer = setTimeout(release.resolve, 3000); timer.unref();
  const holding = f.app.services.catalog.mutations.run(async () => { entered.resolve(); await release.promise; }); await entered.promise;
  const revoked = f.app.services.catalog.permissions.removeTeamMember(f.owner.id, team.id, f.editor.id);
  const received = new Promise<void>(resolve => f.app.server.once('request', () => resolve()));
  const deleting = f.batchTrash([file.nodeId], f.editor);
  try { await received; } finally { release.resolve(); }
  await holding; await revoked; const result = await deleting; clearTimeout(timer);
  assert.equal(result.failed, 1); assert.equal(result.results[0]!.code, 'NOT_FOUND');
  assert.equal(f.db.prepare('SELECT trash_batch_id FROM nodes WHERE id = ?').get(file.nodeId)?.trash_batch_id, null);
});

test('permanent selection is owner-only and rejects cross-space batches individually without deleting unselected items', async t => {
  const f = await fixture(t), team = await f.json<{ id: string }>('/api/team-spaces', f.owner, 'POST', { name: 'other space', publicRead: false }, 201);
  const chosen = await f.create('chosen'), unchosen = await f.create('unchosen'), other = await f.create('other space', null, team.id);
  const a = await f.trash(chosen.nodeId), b = await f.trash(unchosen.nodeId), c = await f.trash(other.nodeId), missing = randomUUID();
  await f.permanent([a.id], undefined, f.editor, 404);
  await f.json(`/api/team-spaces/${team.id}/members/${f.editor.id}`, f.owner, 'PUT', { role: 'admin' });
  await f.permanent([c.id], team.id, f.editor, 403);
  const result = await f.permanent([c.id, a.id, missing]);
  assert.deepEqual(result.results.map(item => [item.status, item.code]), [['failed', 'NOT_FOUND'], ['deleted', undefined], ['failed', 'NOT_FOUND']]);
  assert.equal(result.results[0]!.message, result.results[2]!.message);
  for (const id of [b.id, c.id]) assert.ok(f.db.prepare('SELECT 1 FROM trash_batches WHERE id = ?').get(id));
  assert.equal(await exists(f.path(chosen)), false); assert.equal(await exists(f.path(unchosen)), true); assert.equal(await exists(f.path(other)), true);
});

test('selected nested batches are deleted child-first without expanding to an unselected batch', async t => {
  const f = await fixture(t), parent = await f.folder('parent'), child = await f.folder('child', parent.id), file = await f.create('child file', child.id);
  const nested = await f.trash(child.id), root = await f.trash(parent.id), untouched = await f.trash((await f.folder('untouched')).id);
  const result = await f.permanent([root.id, nested.id]);
  assert.deepEqual(result, { results: [{ id: root.id, status: 'deleted' }, { id: nested.id, status: 'deleted' }], deleted: 2, covered: 0, failed: 0 });
  assert.ok(f.db.prepare('SELECT 1 FROM trash_batches WHERE id = ?').get(untouched.id)); assert.equal(await exists(f.path(file)), false);
});

test('an unselected nested batch blocks only its selected parent while independent selected batches succeed', async t => {
  const f = await fixture(t), parent = await f.folder('parent'), child = await f.folder('child', parent.id);
  const nested = await f.trash(child.id), root = await f.trash(parent.id), sibling = await f.trash((await f.folder('sibling')).id);
  const result = await f.permanent([root.id, sibling.id]);
  assert.deepEqual(result.results.map(item => [item.status, item.code]), [['failed', 'NESTED_TRASH_BATCH'], ['deleted', undefined]]);
  assert.equal(result.deleted, 1); assert.equal(result.failed, 1);
  for (const id of [root.id, nested.id]) assert.ok(f.db.prepare('SELECT 1 FROM trash_batches WHERE id = ?').get(id));
});

test('expired uploads stop blocking selected folders while live uploads produce an isolated per-item failure', async t => {
  const f = await fixture(t), parent = await f.folder('upload parent'), actor = await f.app.services.identity.requireInteractiveSession(f.owner.cookie);
  const reserved = await f.app.services.catalog.blobs.createUpload(actor, randomUUID(), { spaceId: f.spaceId, parentNodeId: parent.id,
    name: 'unfinished', originalFilename: 'unfinished.json', byteSize: 2, declaredMediaType: 'application/json' });
  const a = await f.trash(parent.id), b = await f.trash((await f.folder('independent')).id);
  const first = await f.permanent([a.id, b.id]); assert.equal(first.results[0]!.code, 'ACTIVE_UPLOAD_REFERENCE'); assert.equal(first.results[1]!.status, 'deleted');
  f.db.prepare('UPDATE blob_upload_sessions SET expires_at = ? WHERE id = ?').run(f.now - 1, reserved.body.upload.id);
  const second = await f.permanent([a.id]); assert.equal(second.deleted, 1);
  assert.equal(f.db.prepare('SELECT state FROM blob_upload_sessions WHERE id = ?').get(reserved.body.upload.id)?.state, 'expired');
});

test('batch permanent cleanup removes assets and journals one disk failure without preventing other selected files', async t => {
  const f = await fixture(t), first = await f.create('retry later'), second = await f.create('cleanup now');
  const png = await readFile(new URL('./fixtures/red.png', import.meta.url));
  const asset = await f.app.services.store.writeAsset(second.id, png, 'image/png');
  const a = await f.trash(first.nodeId), b = await f.trash(second.nodeId), remove = f.app.services.store.removeDocument.bind(f.app.services.store);
  f.app.services.store.removeDocument = async id => { if (id === first.id) throw new Error('synthetic private disk detail'); return remove(id); };
  const result = await f.permanent([a.id, b.id]); assert.equal(result.deleted, 2); assert.equal(JSON.stringify(result).includes('private disk'), false);
  assert.equal(await exists(join(f.path(second), 'assets', asset.id + '.bin')), false); assert.equal(await exists(f.path(first)), true);
  assert.ok(f.db.prepare('SELECT 1 FROM community_document_cleanup_jobs WHERE document_id = ?').get(first.id));
  f.app.services.store.removeDocument = remove; await f.app.services.trashManagement.runMaintenance(); assert.equal(await exists(f.path(first)), false);
});

test('a batch waits for an admitted save, then stale saves cannot resurrect a permanently removed selected file', async t => {
  const f = await fixture(t), file = await f.create('admitted save'), endpoint = `/poc/api/documents/${file.id}`;
  const snapshot = await f.json<NativeSnapshotReply>(endpoint + '/content', f.owner), model = structuredClone(snapshot.model); model.snapshot.batchDeletionTest = 'admitted';
  const body = { baseVersion: snapshot.version, operationId: randomUUID(), model }, entered = deferred(), release = deferred();
  const save = f.app.services.store.saveNative.bind(f.app.services.store), timer = setTimeout(release.resolve, 3000); timer.unref();
  f.app.services.store.saveNative = async (id, bytes) => { entered.resolve(); await release.promise; return save(id, bytes); };
  const saving = f.json(endpoint + '/content', f.owner, 'PUT', body); await entered.promise;
  const received = new Promise<void>(resolve => f.app.server.once('request', () => resolve())); let completed = false;
  const deleting = f.batchTrash([file.nodeId]).then(result => { completed = true; return result; });
  try { await received; assert.equal(completed, false); } finally { release.resolve(); }
  await saving; assert.equal((await deleting).deleted, 1); clearTimeout(timer);
  const row = f.db.prepare('SELECT trash_batch_id FROM nodes WHERE id = ?').get(file.nodeId) as { trash_batch_id: string };
  assert.equal((await f.permanent([row.trash_batch_id])).deleted, 1);
  const stale = await f.request(endpoint + '/content', f.owner, { method: 'PUT', headers: { 'content-type': 'application/json' }, body: JSON.stringify(body) });
  assert.ok([403, 404].includes(stale.status)); assert.equal(await exists(f.path(file)), false);
});
