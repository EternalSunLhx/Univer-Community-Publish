import assert from 'node:assert/strict';
import { randomBytes, randomUUID } from 'node:crypto';
import { access, mkdtemp, readFile, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { setTimeout as delay } from 'node:timers/promises';
import test, { type TestContext } from 'node:test';
import { createCommunityServer } from '../src/server/community/runtime.js';
import type { ServerConfig } from '../src/server/config.js';
import { cellImageId, cellKey, documentTypes, readDocument } from '../src/shared/model.js';
import type { NativeSnapshotReply, OfficeKind } from '../src/shared/office-model.js';
import { StandalonePeer } from './support/standalone-client.js';

const ORIGIN = 'http://permanent-trash.test';
interface Account { id: string; cookie: string }
interface File { id: string; nodeId: string; title: string; kind: OfficeKind }
interface Folder { id: string }
interface Asset { id: string; url: string }
function deferred() { let resolve!: () => void; const promise = new Promise<void>(done => { resolve = done; }); return { promise, resolve }; }
async function exists(path: string) { try { await access(path); return true; } catch { return false; } }

async function fixture(t: TestContext) {
  const directory = await mkdtemp(join(tmpdir(), 'permanent-trash-'));
  let clock = Date.now();
  const config: ServerConfig = { host: '127.0.0.1', port: 0, dataDirectory: directory,
    publicOrigin: ORIGIN, passwordAuthEnabled: true, registrationEnabled: true };
  let application = await createCommunityServer(config, { now: () => clock, trashSweepIntervalMs: 0 }), base = '';
  const peers: StandalonePeer[] = [];
  async function listen() {
    await new Promise<void>(done => application.server.listen(0, '127.0.0.1', done));
    const address = application.server.address(); assert.ok(address && typeof address !== 'string');
    base = `http://127.0.0.1:${address.port}`;
  }
  await listen();
  t.after(async () => { await Promise.all(peers.map(peer => peer.close())); await application.close(); await rm(directory, { recursive: true, force: true }); });
  function request(path: string, account?: Account, init: RequestInit = {}) {
    return fetch(base + path, { ...init, redirect: 'manual', signal: AbortSignal.timeout(10_000), headers: {
      origin: ORIGIN, ...(account ? { cookie: account.cookie } : {}), ...init.headers,
    } });
  }
  async function json<T>(path: string, account?: Account, method = 'GET', body?: unknown, status = 200): Promise<T> {
    const response = await request(path, account, { method, ...(body === undefined ? {} : {
      headers: { 'content-type': 'application/json' }, body: JSON.stringify(body),
    }) });
    assert.equal(response.status, status, `${method} ${path}: ${await response.clone().text()}`);
    return response.json() as Promise<T>;
  }
  async function register(label: string): Promise<Account> {
    const response = await request('/api/auth/password/register', undefined, { method: 'POST', headers: { 'content-type': 'application/json' },
      body: JSON.stringify({ username: `${label}-${randomBytes(5).toString('hex')}`, password: `Permanent-${randomBytes(24).toString('base64url')}!`, displayName: label }) });
    assert.equal(response.status, 201);
    const cookie = response.headers.getSetCookie().find(value => value.startsWith('office_workspace_session=')); assert.ok(cookie);
    const user = await response.json() as { user: { id: string } }; return { id: user.user.id, cookie: cookie.split(';')[0]! };
  }
  const owner = await register('owner'), editor = await register('editor');
  const spaces = await json<{ spaces: { id: string; type: string }[] }>('/api/spaces', owner);
  const spaceId = spaces.spaces.find(space => space.type === 'personal')!.id;
  const folder = (name: string, parentId: string | null = null) => json<Folder>('/api/folders', owner, 'POST', { spaceId, parentId, name }, 201);
  const create = (kind: OfficeKind, parentId: string | null = null) => json<File>('/api/documents', owner, 'POST', { spaceId, parentId, kind, name: `Permanent ${kind}` }, 201);
  const endpoint = (file: File) => `/poc/api/documents/${file.id}`;
  const grant = (nodeId: string) => json(`/api/nodes/${nodeId}/sharing`, owner, 'PUT', { userId: editor.id, role: 'editor' });
  const trash = (nodeId: string) => json<{ id: string; nodeCount: number }>(`/api/nodes/${nodeId}`, owner, 'DELETE');
  const restore = (batchId: string) => request(`/api/trash-batches/${batchId}/restore`, owner, { method: 'POST', headers: { 'content-type': 'application/json' }, body: '{}' });
  async function permanent(batchId: string, expected = 204) {
    const response = await request(`/api/trash-batches/${batchId}`, owner, { method: 'DELETE' });
    assert.equal(response.status, expected, await response.clone().text()); return response;
  }
  async function peer(file: File, account = owner) {
    const peer = new StandalonePeer(base, file.id, account.cookie, ORIGIN); peers.push(peer); await peer.sync(); return peer;
  }
  async function image(file: File): Promise<Asset> {
    const png = await readFile(new URL('./fixtures/red.png', import.meta.url));
    const response = await request(`${endpoint(file)}/assets`, owner, { method: 'POST', headers: { 'content-type': 'image/png' }, body: png });
    assert.equal(response.status, 201); return response.json() as Promise<Asset>;
  }
  async function attach(file: File, asset: Asset) {
    if (file.kind === 'sheet') {
      const client = await peer(file), model = readDocument(client.document), rowId = model.rows[1]!, colId = model.columns[1]!, id = cellImageId(rowId, colId);
      client.update(() => {
        const types = documentTypes(client.document);
        types.images.set(id, { id, kind: 'cell', rowId, colId, assetId: asset.id, url: asset.url, width: 24, height: 16, offsetX: 0, offsetY: 0 });
        types.cells.set(cellKey(rowId, colId), { imageId: id });
      });
      await client.next('ack'); return;
    }
    const current = await json<NativeSnapshotReply>(`${endpoint(file)}/content`, owner), model = structuredClone(current.model);
    if (file.kind === 'slide') {
      (model.snapshot.slides as { elements: Record<string, unknown>[] }[])[0]!.elements.push({ id: 'permanent-image', type: 'image', src: asset.url, left: 0, top: 0, width: 24, height: 16 });
    } else model.snapshot.diagnosticImage = { src: asset.url };
    await json(`${endpoint(file)}/content`, owner, 'PUT', { baseVersion: current.version, operationId: randomUUID(), model });
  }
  const documentPath = (file: File) => join(directory, 'documents', file.id);
  function objectKey(file: File) {
    const row = application.services.catalog.database.connection.prepare('SELECT object_key FROM blob_resources WHERE resource_id = ?').get(file.id) as { object_key: string } | undefined;
    assert.ok(row); return row.object_key;
  }
  const objectPath = (key: string) => join(directory, 'catalog', 'manifest-blobs', key);
  const resourceExists = (id: string) => Boolean(application.services.catalog.database.connection.prepare('SELECT 1 FROM resources WHERE id = ?').get(id));
  return { directory, config, request, json, owner, editor, spaceId, folder, create, endpoint, grant, trash, restore, permanent, peer, image, attach,
    documentPath, objectKey, objectPath, resourceExists, advance(ms: number) { clock += ms; },
    get app() { return application; },
    async restart() { await Promise.all(peers.splice(0).map(peer => peer.close())); await application.close(); application = await createCommunityServer(config, { now: () => clock, trashSweepIntervalMs: 0 }); await listen(); } };
}

for (const kind of ['sheet', 'doc', 'slide'] as const) {
  test(`${kind}: permanent deletion removes the entire document and asset directory plus manifest bytes without touching a live sibling`, async t => {
    const f = await fixture(t), file = await f.create(kind), sibling = await f.create(kind), image = await f.image(file);
    await f.attach(file, image);
    const original = f.documentPath(file), key = f.objectKey(file), siblingMeta = await readFile(join(f.documentPath(sibling), 'meta.json'));
    assert.equal(await exists(original), true); assert.equal(await exists(f.objectPath(key)), true);
    const batch = await f.trash(file.nodeId); await f.permanent(batch.id);
    assert.equal(f.resourceExists(file.id), false); assert.equal(await exists(original), false); assert.equal(await exists(f.objectPath(key)), false);
    assert.deepEqual(await readFile(join(f.documentPath(sibling), 'meta.json')), siblingMeta);
    for (const path of [f.endpoint(file), image.url]) assert.ok([403, 404].includes((await f.request(path, f.owner)).status));
    assert.equal((await f.restore(batch.id)).status, 404);
    await f.permanent(batch.id, 404);
    await f.restart(); assert.equal(await exists(original), false); assert.equal((await f.request(f.endpoint(sibling), f.owner)).status, 200);
  });
}

test('permanently removing an ancestor clears nested Office directories despite completed upload-session parent references', async t => {
  const f = await fixture(t), parent = await f.folder('Parent'), child = await f.folder('Child', parent.id);
  const files = await Promise.all((['sheet', 'doc', 'slide'] as const).map(kind => f.create(kind, child.id)));
  const keys = files.map(f.objectKey);
  for (const file of files) await f.attach(file, await f.image(file));
  const before = f.app.services.catalog.database.connection.prepare('SELECT COUNT(*) AS count FROM blob_upload_sessions WHERE target_parent_node_id = ? AND state = ?').get(child.id, 'completed') as { count: number };
  assert.equal(before.count, 3, 'Real document creation retains completed manifest sessions that reference its parent.');
  const batch = await f.trash(parent.id); await f.permanent(batch.id);
  for (const file of files) { assert.equal(await exists(f.documentPath(file)), false); assert.equal(f.resourceExists(file.id), false); }
  for (const key of keys) assert.equal(await exists(f.objectPath(key)), false);
  assert.equal((await f.restore(batch.id)).status, 404);
});

test('manual emptying uses complete disk cleanup for all Office kinds while keeping files outside trash', async t => {
  const f = await fixture(t), live = await f.create('doc'), files = await Promise.all((['sheet', 'doc', 'slide'] as const).map(kind => f.create(kind)));
  const liveBefore = await readFile(join(f.documentPath(live), 'content.json'));
  const keys = files.map(f.objectKey);
  for (const file of files) { await f.attach(file, await f.image(file)); await f.trash(file.nodeId); }
  const result = await f.json<{ removed: number; blocked: number }>(`/api/spaces/${f.spaceId}/trash`, f.owner, 'DELETE');
  assert.equal(result.removed, 3); assert.equal(result.blocked, 0);
  for (const file of files) assert.equal(await exists(f.documentPath(file)), false);
  for (const key of keys) assert.equal(await exists(f.objectPath(key)), false);
  assert.deepEqual(await readFile(join(f.documentPath(live), 'content.json')), liveBefore);
});

test('permanent deletion closes an existing sheet peer and a late read cannot rebuild the deleted room while file removal is paused', async t => {
  const f = await fixture(t), file = await f.create('sheet'); await f.grant(file.nodeId);
  const client = await f.peer(file, f.editor), image = await f.image(file); await f.attach(file, image);
  const batch = await f.trash(file.nodeId), entered = deferred(), resume = deferred();
  const original = f.app.services.store.removeDocument.bind(f.app.services.store);
  f.app.services.store.removeDocument = async id => { if (id === file.id) { entered.resolve(); await resume.promise; } return original(id); };
  const closed = new Promise<number>(resolve => client.socket.once('close', code => resolve(code)));
  const removing = f.permanent(batch.id);
  try {
    await entered.promise; assert.equal(f.resourceExists(file.id), false);
    assert.equal(await closed, 1008);
    await assert.rejects(f.app.services.rooms.snapshot(file.id, f.editor.cookie));
    const cache = Reflect.get(f.app.services.rooms, 'rooms') as Map<string, unknown>;
    assert.equal(cache.has(file.id), false, 'A rejected late read must not leave a new cached Y.Doc after eviction.');
  } finally { resume.resolve(); }
  await removing; assert.equal(await exists(f.documentPath(file)), false);
  assert.equal(client.received.some(message => message.type === 'error' && message.code === 'NOT_FOUND'), true);
});

for (const kind of ['sheet', 'doc', 'slide'] as const) {
  test(`${kind}: an admitted save completes before trash and permanent removal, and its stale retry cannot recreate files`, async t => {
    const f = await fixture(t), file = await f.create(kind); await f.grant(file.nodeId);
    const entered = deferred(), resume = deferred(), store = f.app.services.store;
    const original = kind === 'sheet' ? store.save.bind(store) : store.saveNative.bind(store);
    const paused = async (id: string, state: Uint8Array) => { if (id === file.id) { entered.resolve(); await resume.promise; } return original(id, state); };
    if (kind === 'sheet') store.save = paused; else store.saveNative = paused;
    let saving: Promise<unknown>, stale: Record<string, unknown>;
    if (kind === 'sheet') {
      const client = await f.peer(file, f.editor), model = readDocument(client.document);
      stale = { operationId: randomUUID(), baseVersion: (await f.json<{ version: string }>(f.endpoint(file), f.editor)).version, update: 'AA==' };
      client.update(() => documentTypes(client.document).cells.set(cellKey(model.rows[1]!, model.columns[1]!), { v: 'Admitted before removal', t: 1 }));
      saving = client.next('ack');
    } else {
      const current = await f.json<NativeSnapshotReply>(`${f.endpoint(file)}/content`, f.editor), model = structuredClone(current.model);
      model.snapshot.retentionTest = 'Admitted before removal';
      stale = { baseVersion: current.version, operationId: randomUUID(), model };
      saving = f.json(`${f.endpoint(file)}/content`, f.editor, 'PUT', stale);
    }
    await entered.promise;
    let trashed = false;
    const received = new Promise<void>(resolve => f.app.server.once('request', () => resolve()));
    const trashing = f.trash(file.nodeId).then(batch => { trashed = true; return batch; });
    try { await received; await delay(40); assert.equal(trashed, false); }
    finally { resume.resolve(); }
    await saving; const batch = await trashing; await f.permanent(batch.id);
    const denied = await f.request(`${f.endpoint(file)}/${kind === 'sheet' ? 'commit' : 'content'}`, f.editor, {
      method: kind === 'sheet' ? 'POST' : 'PUT', headers: { 'content-type': 'application/json' }, body: JSON.stringify(stale),
    });
    assert.ok([403, 404].includes(denied.status)); assert.equal(f.resourceExists(file.id), false); assert.equal(await exists(f.documentPath(file)), false);
  });
}

test('an asset response already holding bytes is denied after metadata removal instead of leaking data during physical cleanup', async t => {
  const f = await fixture(t), file = await f.create('doc'), image = await f.image(file); await f.attach(file, image); await f.grant(file.nodeId);
  const assetEntered = deferred(), assetResume = deferred(), removalEntered = deferred(), removalResume = deferred();
  const asset = f.app.services.store.asset.bind(f.app.services.store), remove = f.app.services.store.removeDocument.bind(f.app.services.store);
  f.app.services.store.asset = async (id, assetId) => { const result = await asset(id, assetId); if (id === file.id) { assetEntered.resolve(); await assetResume.promise; } return result; };
  f.app.services.store.removeDocument = async id => { if (id === file.id) { removalEntered.resolve(); await removalResume.promise; } return remove(id); };
  const reading = f.request(image.url, f.editor);
  let removing: Promise<Response> | undefined;
  try {
    await assetEntered.promise; const batch = await f.trash(file.nodeId); removing = f.permanent(batch.id);
    await removalEntered.promise; assert.equal(f.resourceExists(file.id), false);
    assetResume.resolve(); assert.ok([403, 404].includes((await reading).status));
  } finally { assetResume.resolve(); removalResume.resolve(); }
  await removing; assert.equal(await exists(f.documentPath(file)), false);
});

for (const first of ['restore', 'delete'] as const) {
  test(`restore racing permanent deletion (${first} requested first) has one winner and never deletes restored content`, async t => {
    const f = await fixture(t), file = await f.create('doc'); await f.attach(file, await f.image(file));
    const original = await readFile(join(f.documentPath(file), 'content.json')), key = f.objectKey(file), batch = await f.trash(file.nodeId);
    const requests = first === 'restore'
      ? [f.restore(batch.id), f.request(`/api/trash-batches/${batch.id}`, f.owner, { method: 'DELETE' })]
      : [f.request(`/api/trash-batches/${batch.id}`, f.owner, { method: 'DELETE' }), f.restore(batch.id)];
    const responses = await Promise.all(requests), restored = responses[first === 'restore' ? 0 : 1]!, removed = responses[first === 'restore' ? 1 : 0]!;
    assert.ok(restored.status === 200 && removed.status === 404 || removed.status === 204 && restored.status === 404,
      `Exactly one operation must win: restore=${restored.status}, delete=${removed.status}`);
    if (restored.status === 200) {
      assert.equal(f.resourceExists(file.id), true); assert.deepEqual(await readFile(join(f.documentPath(file), 'content.json')), original);
      assert.equal(await exists(f.objectPath(key)), true); assert.equal((await f.request(f.endpoint(file), f.owner)).status, 200);
    } else { assert.equal(f.resourceExists(file.id), false); assert.equal(await exists(f.documentPath(file)), false); }
  });
}

test('a failed physical cleanup remains durable and startup retries it without deleting a live resource', async t => {
  const f = await fixture(t), file = await f.create('doc'), sibling = await f.create('doc'), image = await f.image(file);
  await f.attach(file, image); const batch = await f.trash(file.nodeId);
  const original = f.app.services.store.removeDocument.bind(f.app.services.store);
  f.app.services.store.removeDocument = async id => { if (id === file.id) throw new Error('Controlled storage failure'); return original(id); };
  await f.permanent(batch.id);
  assert.equal(f.resourceExists(file.id), false); assert.equal(await exists(f.documentPath(file)), true);
  const queued = f.app.services.catalog.database.connection.prepare('SELECT document_id FROM community_document_cleanup_jobs WHERE document_id = ?').get(file.id);
  assert.ok(queued); assert.ok([403, 404].includes((await f.request(image.url, f.owner)).status));
  await f.restart();
  assert.equal(await exists(f.documentPath(file)), false); assert.equal(await exists(f.documentPath(sibling)), true);
  assert.equal(f.app.services.catalog.database.connection.prepare('SELECT 1 FROM community_document_cleanup_jobs WHERE document_id = ?').get(file.id), undefined);
});

test('queued cleanup cannot remove content or manifest bytes still referenced by an active resource', async t => {
  const f = await fixture(t), file = await f.create('sheet'), image = await f.image(file); await f.attach(file, image);
  const key = f.objectKey(file), database = f.app.services.catalog.database.connection;
  database.prepare('INSERT INTO community_document_cleanup_jobs(document_id,created_at) VALUES (?,?)').run(file.id, Date.now());
  database.prepare('INSERT INTO object_deletion_jobs(id,object_key,reason,next_attempt_at,created_at,updated_at) VALUES (?,?,?,?,?,?)')
    .run(randomUUID(), key, 'blob_resource_deleted', 0, 0, 0);
  await f.app.services.trashManagement.runMaintenance();
  assert.equal(f.resourceExists(file.id), true); assert.equal(await exists(f.documentPath(file)), true); assert.equal(await exists(f.objectPath(key)), true);
  assert.equal((await f.request(image.url, f.owner)).status, 200); assert.equal((await f.request(f.endpoint(file), f.owner)).status, 200);
});

test('an active worktree reference blocks permanent deletion and preserves all physical bytes', async t => {
  const f = await fixture(t), file = await f.create('doc'), image = await f.image(file); await f.attach(file, image);
  const key = f.objectKey(file), database = f.app.services.catalog.database.connection, worktree = randomUUID();
  database.prepare('INSERT INTO worktrees(id,name,creator_user_id,kind,visibility,created_at,updated_at) VALUES (?,?,?,?,?,?,?)')
    .run(worktree, 'Protected reference', f.owner.id, 'user', 'private', Date.now(), Date.now());
  database.prepare('INSERT INTO worktree_units(worktree_id,unit_id,resource_id,source,ordinal,added_at) VALUES (?,?,?,?,?,?)')
    .run(worktree, file.id, file.id, 'trunk', 0, Date.now());
  const batch = await f.trash(file.nodeId); await f.permanent(batch.id, 409); await f.app.services.trashManagement.runMaintenance();
  assert.equal(f.resourceExists(file.id), true); assert.equal(await exists(f.documentPath(file)), true); assert.equal(await exists(f.objectPath(key)), true);
  assert.equal((await f.restore(batch.id)).status, 200); assert.equal((await f.request(image.url, f.owner)).status, 200);
});

test('a nested trash batch blocks the parent until explicitly removed, without losing its live sibling', async t => {
  const f = await fixture(t), parent = await f.folder('Parent'), one = await f.create('doc', parent.id), two = await f.create('slide', parent.id);
  await f.attach(one, await f.image(one)); await f.attach(two, await f.image(two));
  const nested = await f.trash(one.nodeId), outer = await f.trash(parent.id);
  await f.permanent(outer.id, 409);
  for (const file of [one, two]) assert.equal(await exists(f.documentPath(file)), true);
  await f.permanent(nested.id); assert.equal(await exists(f.documentPath(one)), false); assert.equal(await exists(f.documentPath(two)), true);
  await f.permanent(outer.id); assert.equal(await exists(f.documentPath(two)), false);
});

test('the retention worker uses the same complete physical cleanup for every Office kind', async t => {
  const f = await fixture(t), files = await Promise.all((['sheet', 'doc', 'slide'] as const).map(kind => f.create(kind)));
  for (const file of files) { await f.attach(file, await f.image(file)); await f.trash(file.nodeId); }
  await f.json(`/api/spaces/${f.spaceId}/trash-policy`, f.owner, 'PUT', { retentionDays: 1 });
  f.advance(2 * 24 * 60 * 60 * 1000);
  const result = await f.app.services.trashManagement.runMaintenance(); assert.equal(result.removed, 3);
  for (const file of files) { assert.equal(f.resourceExists(file.id), false); assert.equal(await exists(f.documentPath(file)), false); }
});
