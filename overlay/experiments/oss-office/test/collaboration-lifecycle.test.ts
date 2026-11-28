import assert from 'node:assert/strict';
import { randomBytes, randomUUID } from 'node:crypto';
import { mkdtemp, readFile, rm, stat } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { setTimeout as delay } from 'node:timers/promises';
import test, { type TestContext } from 'node:test';
import { createCommunityServer } from '../src/server/community/runtime.js';
import type { ServerConfig } from '../src/server/config.js';
import type { JsonValue, NativeOfficeKind, NativeOfficeModel, NativeSnapshotReply } from '../src/shared/office-model.js';

const ORIGIN = 'http://collaboration-lifecycle.test';
const DOCX = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
const PPTX = 'application/vnd.openxmlformats-officedocument.presentationml.presentation';
const PNG = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+aT1sAAAAASUVORK5CYII=', 'base64');
interface Account { id: string; cookie: string }
interface OfficeFile { id: string; nodeId: string; title: string; kind: NativeOfficeKind }
interface Node { id: string; name: string }
function deferred() {
  let resolve!: () => void;
  const promise = new Promise<void>(done => { resolve = done; });
  return { promise, resolve };
}

async function fixture(t: TestContext) {
  const directory = await mkdtemp(join(tmpdir(), 'office-lifecycle-'));
  const config: ServerConfig = { host: '127.0.0.1', port: 0, dataDirectory: directory,
    publicOrigin: ORIGIN, passwordAuthEnabled: true, registrationEnabled: true };
  const app = await createCommunityServer(config);
  await new Promise<void>(done => app.server.listen(0, '127.0.0.1', done));
  const address = app.server.address(); assert.ok(address && typeof address !== 'string');
  const base = `http://127.0.0.1:${address.port}`;
  t.after(async () => { await app.close(); await rm(directory, { recursive: true, force: true }); });
  function request(path: string, account?: Account, init: RequestInit = {}) {
    return fetch(base + path, { ...init, redirect: 'manual', signal: AbortSignal.timeout(10_000), headers: {
      origin: ORIGIN, ...(account ? { cookie: account.cookie } : {}), ...init.headers,
    } });
  }
  async function json<T>(path: string, account?: Account, method = 'GET', body?: unknown, expected = 200): Promise<T> {
    const response = await request(path, account, { method, ...(body === undefined ? {} : {
      headers: { 'content-type': 'application/json' }, body: JSON.stringify(body),
    }) });
    assert.equal(response.status, expected, `${method} ${path}: ${await response.clone().text()}`);
    return response.json() as Promise<T>;
  }
  async function register(label: string): Promise<Account> {
    const response = await request('/api/auth/password/register', undefined, { method: 'POST', headers: { 'content-type': 'application/json' },
      body: JSON.stringify({ username: `${label}-${randomBytes(5).toString('hex')}`, password: `Lifecycle-${randomBytes(24).toString('base64url')}!`, displayName: label }) });
    assert.equal(response.status, 201);
    const cookie = response.headers.getSetCookie().find(value => value.startsWith('office_workspace_session=')); assert.ok(cookie);
    const body = await response.json() as { user: { id: string } };
    return { id: body.user.id, cookie: cookie.split(';')[0]! };
  }
  const owner = await register('owner'), editor = await register('editor');
  const spaces = await json<{ spaces: { id: string; type: string }[] }>('/api/spaces', owner);
  const spaceId = spaces.spaces.find(space => space.type === 'personal')!.id;
  const folder = (name: string, parentId: string | null = null) => json<Node>('/api/folders', owner, 'POST', { spaceId, parentId, name }, 201);
  const create = (kind: NativeOfficeKind, parentId: string | null = null) => json<OfficeFile>('/api/documents', owner, 'POST', {
    spaceId, parentId, kind, name: `Lifecycle ${kind}`,
  }, 201);
  const endpoint = (file: OfficeFile) => `/poc/api/documents/${file.id}`;
  const content = (file: OfficeFile, account = owner) => json<NativeSnapshotReply>(`${endpoint(file)}/content`, account);
  const save = (file: OfficeFile, account: Account, snapshot: NativeSnapshotReply, model = changed(snapshot.model, randomUUID()), expected = 200) =>
    json<NativeSnapshotReply>(`${endpoint(file)}/content`, account, 'PUT', { baseVersion: snapshot.version, operationId: randomUUID(), model }, expected);
  const grant = (nodeId: string, role: 'viewer' | 'editor' | null) => json(`/api/nodes/${nodeId}/sharing`, owner, 'PUT', { userId: editor.id, role });
  const trash = (nodeId: string) => json<{ id: string; nodeCount: number }>(`/api/nodes/${nodeId}`, owner, 'DELETE');
  const restore = (batchId: string) => json(`/api/trash-batches/${batchId}/restore`, owner, 'POST', {});
  const bytes = (file: OfficeFile) => readFile(join(directory, 'documents', file.id, 'content.json'));
  async function image(file: OfficeFile) {
    const response = await request(`${endpoint(file)}/assets`, owner, { method: 'POST', headers: { 'content-type': 'image/png' }, body: PNG });
    assert.equal(response.status, 201); return response.json() as Promise<{ id: string; url: string }>;
  }
  async function importFile(file: OfficeFile, account: Account, baseVersion: string) {
    const source = await readFile(new URL(file.kind === 'doc' ? './fixtures/word-basic.docx' : './fixtures/pptx-basic.pptx', import.meta.url));
    return request(`${endpoint(file)}/import`, account, { method: 'POST', headers: {
      'content-type': file.kind === 'doc' ? DOCX : PPTX, 'x-office-base-version': baseVersion,
    }, body: source });
  }
  return { directory, app, request, json, owner, editor, spaceId, folder, create, endpoint, content, save, grant, trash, restore, bytes, image, importFile };
}

function changed(model: NativeOfficeModel, value: string): NativeOfficeModel {
  const next = structuredClone(model);
  if (next.kind === 'doc') next.snapshot.body = { dataStream: value + '\r\n', paragraphs: [{ startIndex: value.length }], sectionBreaks: [{ startIndex: value.length + 1 }] };
  else (next.snapshot.slides as Record<string, JsonValue>[])[0]!.remark = value;
  return next;
}

for (const kind of ['doc', 'slide'] as const) {
  for (const deleted of ['file', 'ancestor'] as const) {
    test(`${kind}: deleting the ${deleted} invalidates an editor's open bootstrap, content, import, export and assets without resurrection`, async t => {
      const f = await fixture(t), parent = await f.folder('Parent'), nested = await f.folder('Nested', parent.id);
      const file = await f.create(kind, nested.id); await f.grant(parent.id, 'editor');
      const bootstrap = await f.json<{ role: string }>(f.endpoint(file), f.editor); assert.equal(bootstrap.role, 'editor');
      const initial = await f.content(file, f.editor), before = await f.bytes(file), image = await f.image(file);
      const batch = await f.trash(deleted === 'file' ? file.nodeId : parent.id);
      assert.equal(batch.nodeCount, deleted === 'file' ? 1 : 3);
      await f.save(file, f.editor, initial, undefined, 403);
      for (const account of [f.owner, f.editor]) {
        for (const path of [f.endpoint(file), `${f.endpoint(file)}/content`, `${f.endpoint(file)}/export`, image.url]) {
          assert.equal((await f.request(path, account)).status, 403, path);
        }
        assert.equal((await f.importFile(file, account, initial.version)).status, 403);
        assert.equal((await f.request(`${f.endpoint(file)}/assets`, account, { method: 'POST', headers: { 'content-type': 'image/png' }, body: PNG })).status, 403);
      }
      assert.deepEqual(await f.bytes(file), before);
      const row = f.app.services.catalog.database.connection.prepare('SELECT trash_batch_id FROM nodes WHERE id=?').get(file.nodeId);
      assert.equal(row?.trash_batch_id, batch.id);
      await f.restore(batch.id); assert.deepEqual(await f.bytes(file), before);
      const newVersion = await f.save(file, f.owner, await f.content(file), changed(initial.model, 'Post-restore owner revision'));
      await f.save(file, f.editor, initial, undefined, 409);
      assert.equal((await f.content(file)).version, newVersion.version);
    });
  }

  test(`${kind}: revocation and editor-to-viewer downgrade reject cached writes and preserve durable bytes`, async t => {
    const f = await fixture(t), file = await f.create(kind); await f.grant(file.nodeId, 'editor');
    const initial = await f.content(file, f.editor), image = await f.image(file), before = await f.bytes(file);
    await f.grant(file.nodeId, 'viewer');
    await f.save(file, f.editor, initial, undefined, 403);
    assert.equal((await f.importFile(file, f.editor, initial.version)).status, 403);
    assert.equal((await f.content(file, f.editor)).version, initial.version);
    assert.equal((await f.request(image.url, f.editor)).status, 200);
    assert.equal((await f.request(`${f.endpoint(file)}/export`, f.editor)).status, kind === 'doc' ? 200 : 422);
    await f.grant(file.nodeId, null);
    await f.save(file, f.editor, initial, undefined, 403);
    assert.equal((await f.importFile(file, f.editor, initial.version)).status, 403);
    for (const path of [f.endpoint(file), `${f.endpoint(file)}/content`, `${f.endpoint(file)}/export`, image.url]) {
      assert.equal((await f.request(path, f.editor)).status, 403);
    }
    assert.deepEqual(await f.bytes(file), before);
  });

  test(`${kind}: moving a renamed file out of a shared parent revokes inherited access and rejects stale CAS`, async t => {
    const f = await fixture(t), source = await f.folder('Shared'), target = await f.folder('Private');
    await f.grant(source.id, 'editor'); const file = await f.create(kind, source.id);
    const initial = await f.content(file, f.editor), image = await f.image(file);
    await f.json(`/api/nodes/${file.nodeId}`, f.owner, 'PATCH', { name: 'Moved file', parentId: target.id });
    const moved = await f.content(file); assert.notEqual(moved.version, initial.version);
    assert.equal(moved.model.snapshot.title, 'Moved file');
    await f.save(file, f.owner, initial, undefined, 409);
    await f.save(file, f.editor, initial, undefined, 403);
    assert.equal((await f.request(image.url, f.editor)).status, 403);
    assert.equal((await f.request(f.endpoint(file), f.editor)).status, 403);
    assert.deepEqual(await f.content(file), moved);
  });

  test(`${kind}: fifty simultaneous save requests sharing one base revision produce one durable winner and no silent overwrite`, async t => {
    const f = await fixture(t), file = await f.create(kind); await f.grant(file.nodeId, 'editor');
    const initial = await f.content(file), attempts = Array.from({ length: 50 }, (_, i) => ({
      baseVersion: initial.version, operationId: `concurrent-${i}`, model: changed(initial.model, `Candidate ${i}`),
    }));
    const responses = await Promise.all(attempts.map((body, i) => f.request(`${f.endpoint(file)}/content`, i % 2 ? f.editor : f.owner, {
      method: 'PUT', headers: { 'content-type': 'application/json' }, body: JSON.stringify(body),
    })));
    assert.equal(responses.filter(response => response.status === 200).length, 1);
    assert.equal(responses.filter(response => response.status === 409).length, 49);
    const winner = responses.findIndex(response => response.status === 200);
    const saved = await responses[winner]!.json() as NativeSnapshotReply;
    assert.equal(saved.revision, initial.revision + 1);
    assert.deepEqual(saved.model, attempts[winner]!.model);
    assert.deepEqual(await f.content(file, f.editor), saved);
  });

  for (const change of ['trash', 'revoke', 'downgrade'] as const) test(`${kind}: ${change} waits for an admitted durable save and rejects every subsequent cached write`, async t => {
    const f = await fixture(t), parent = await f.folder('Deleting parent'), file = await f.create(kind, parent.id);
    await f.grant(parent.id, 'editor'); const initial = await f.content(file, f.editor), before = await f.bytes(file);
    const entered = deferred(), released = deferred();
    const original = f.app.services.store.saveNative.bind(f.app.services.store);
    f.app.services.store.saveNative = async (...args) => { entered.resolve(); await released.promise; return original(...args); };
    t.after(() => { released.resolve(); f.app.services.store.saveNative = original; });
    const saving = f.save(file, f.editor, initial, changed(initial.model, 'Admitted before lifecycle change'));
    await entered.promise;
    let changedAccess = false;
    const changing = (change === 'trash' ? f.trash(parent.id) : f.grant(parent.id, change === 'revoke' ? null : 'viewer'))
      .then(result => { changedAccess = true; return result as { id: string }; });
    await delay(35);
    const completedWhileCommitPaused = changedAccess;
    released.resolve(); const saved = await saving, lifecycle = await changing;
    assert.equal(completedWhileCommitPaused, false, 'A completed deletion/revocation must never be followed by an older admitted disk commit.');
    assert.notEqual(saved.version, initial.version); assert.notDeepEqual(await f.bytes(file), before);
    const afterLifecycle = await f.bytes(file);
    await f.save(file, f.editor, saved, undefined, 403);
    assert.deepEqual(await f.bytes(file), afterLifecycle);
    if (change === 'trash') await f.restore(lifecycle.id);
    else await f.grant(parent.id, 'editor');
    assert.equal((await f.content(file)).version, saved.version);
    await f.save(file, f.editor, initial, undefined, 409);
  });
}

test('asset bytes read before permission revocation are not sent after the reader loses access', async t => {
  const f = await fixture(t), file = await f.create('doc'); await f.grant(file.nodeId, 'editor'); const image = await f.image(file);
  const entered = deferred(), released = deferred();
  const original = f.app.services.store.asset.bind(f.app.services.store);
  f.app.services.store.asset = async (...args) => { const result = await original(...args); entered.resolve(); await released.promise; return result; };
  t.after(() => { released.resolve(); f.app.services.store.asset = original; });
  const reading = f.request(image.url, f.editor); await entered.promise;
  await f.grant(file.nodeId, null); released.resolve(); const response = await reading;
  assert.equal(response.status, 403); assert.equal(response.headers.get('content-type')?.includes('image/'), false);
  assert.equal(Buffer.from(await response.arrayBuffer()).includes(PNG), false);
});

test('DOCX export interrupted by ancestor deletion returns an error rather than already-read document or image bytes', async t => {
  const f = await fixture(t), parent = await f.folder('Exporting parent'), file = await f.create('doc', parent.id);
  await f.grant(parent.id, 'editor');
  const initial = await f.content(file), imported = await f.importFile(file, f.owner, initial.version); assert.equal(imported.status, 200);
  const before = await f.bytes(file), entered = deferred(), released = deferred();
  const original = f.app.services.store.asset.bind(f.app.services.store);
  f.app.services.store.asset = async (...args) => { const result = await original(...args); entered.resolve(); await released.promise; return result; };
  t.after(() => { released.resolve(); f.app.services.store.asset = original; });
  const exporting = f.request(`${f.endpoint(file)}/export`, f.editor); await entered.promise;
  const batch = await f.trash(parent.id); released.resolve(); const response = await exporting;
  assert.equal(response.status, 403); assert.equal(response.headers.get('content-type')?.includes('wordprocessingml'), false);
  const bytes = Buffer.from(await response.arrayBuffer()); assert.equal(bytes.subarray(0, 2).toString('ascii') === 'PK', false);
  assert.deepEqual(await f.bytes(file), before); await f.restore(batch.id);
});

test('DOCX import racing ancestor deletion never commits after the deletion has returned successfully', async t => {
  const f = await fixture(t), parent = await f.folder('Importing parent'), file = await f.create('doc', parent.id);
  await f.grant(parent.id, 'editor');
  const initial = await f.content(file), before = await f.bytes(file), entered = deferred(), released = deferred();
  const original = f.app.services.store.writeAsset.bind(f.app.services.store);
  f.app.services.store.writeAsset = async (...args) => { entered.resolve(); await released.promise; return original(...args); };
  t.after(() => { released.resolve(); f.app.services.store.writeAsset = original; });
  const importing = f.importFile(file, f.editor, initial.version); await entered.promise;
  let atDeletion: Buffer | undefined;
  const deleting = f.trash(parent.id).then(async batch => { atDeletion = await f.bytes(file); return batch; });
  // Both valid orderings are accepted: the import commits first, or deletion cancels its admission.
  await delay(35); released.resolve();
  const response = await importing, batch = await deleting;
  assert.ok([200, 403].includes(response.status), await response.clone().text());
  assert.ok(atDeletion); assert.deepEqual(await f.bytes(file), atDeletion, 'Content may not change after deletion is acknowledged.');
  if (response.status === 403) assert.deepEqual(await f.bytes(file), before);
  await f.restore(batch.id);
  assert.equal((await f.content(file)).revision, response.status === 200 ? 1 : 0);
});

test('permanently deleted Word/PPT IDs cannot be resurrected by an acknowledged operation replay or by creating the same name', async t => {
  const f = await fixture(t);
  for (const kind of ['doc', 'slide'] as const) {
    const file = await f.create(kind); await f.grant(file.nodeId, 'editor');
    const initial = await f.content(file), body = { baseVersion: initial.version, operationId: randomUUID(), model: changed(initial.model, 'Last legitimate write') };
    await f.json(`${f.endpoint(file)}/content`, f.editor, 'PUT', body);
    const acknowledged = await f.content(file);
    assert.deepEqual(acknowledged.model, body.model, 'The legitimate operation must be durable before it is replayed.');
    const image = await f.image(file), batch = await f.trash(file.nodeId);
    const directory = join(f.directory, 'documents', file.id);
    const assertAbsent = () => assert.rejects(stat(directory), { code: 'ENOENT' }, 'The old document directory must remain physically absent.');
    assert.equal((await f.request(`/api/trash-batches/${batch.id}`, f.owner, { method: 'DELETE' })).status, 204);
    await assertAbsent();
    for (const account of [f.owner, f.editor]) await f.json(`${f.endpoint(file)}/content`, account, 'PUT', body, 403);
    for (const path of [f.endpoint(file), `${f.endpoint(file)}/content`, `${f.endpoint(file)}/export`, image.url]) {
      assert.equal((await f.request(path, f.owner)).status, 403);
    }
    await assertAbsent();
    const replacement = await f.create(kind); assert.equal(replacement.title, file.title); assert.notEqual(replacement.id, file.id); assert.notEqual(replacement.nodeId, file.nodeId);
    assert.equal((await f.request(f.endpoint(file), f.owner)).status, 403);
    const fresh = await f.content(replacement);
    assert.equal(fresh.revision, 0); assert.equal(JSON.stringify(fresh.model).includes('Last legitimate write'), false);
    assert.equal((await f.request(f.endpoint(replacement), f.editor)).status, 403, 'Old grants must not transfer to a same-name replacement.');
    for (const account of [f.owner, f.editor]) await f.json(`${f.endpoint(file)}/content`, account, 'PUT', body, 403);
    assert.deepEqual(await f.content(replacement), fresh, 'Replaying an old ID must not change its same-name replacement.');
    await assertAbsent();
    assert.equal(f.app.services.catalog.database.connection.prepare('SELECT id FROM nodes WHERE id=?').get(file.nodeId), undefined);
    assert.equal(f.app.services.catalog.database.connection.prepare('SELECT id FROM resources WHERE id=?').get(file.id), undefined);
  }
});
