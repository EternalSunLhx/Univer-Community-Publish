import assert from 'node:assert/strict';
import { randomBytes, randomUUID } from 'node:crypto';
import { mkdtemp, readFile, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import test, { type TestContext } from 'node:test';
import WebSocket from 'ws';
import * as Y from 'yjs';
import { createCommunityServer } from '../src/server/community/runtime.js';
import { cellKey, documentTypes, patchDocument, readDocument, type NormalizedDoc } from '../src/shared/model.js';
import type { ServerConfig } from '../src/server/config.js';
import { StandalonePeer } from './support/standalone-client.js';

const ORIGIN = 'http://sheet-lifecycle.test';
const XLSX = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
interface Account { id: string; cookie: string }
interface File { id: string; nodeId: string; title: string }
interface Folder { id: string }
interface Location { spaceId: string; parentId?: string | null }
const encode = (bytes: Uint8Array) => Buffer.from(bytes).toString('base64');

async function fixture(t: TestContext) {
  const directory = await mkdtemp(join(tmpdir(), 'sheet-lifecycle-'));
  const config: ServerConfig = { host: '127.0.0.1', port: 0, dataDirectory: directory,
    publicOrigin: ORIGIN, passwordAuthEnabled: true, registrationEnabled: true };
  let application = await createCommunityServer(config), base = '';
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
      body: JSON.stringify({ username: `${label}-${randomBytes(5).toString('hex')}`, password: `Lifecycle-${randomBytes(24).toString('base64url')}!`, displayName: label }) });
    assert.equal(response.status, 201);
    const cookie = response.headers.getSetCookie().find(value => value.startsWith('office_workspace_session=')); assert.ok(cookie);
    const user = await response.json() as { user: { id: string } }; return { id: user.user.id, cookie: cookie.split(';')[0]! };
  }
  async function space(account: Account) {
    const { spaces } = await json<{ spaces: { id: string; type: string }[] }>('/api/spaces', account);
    const personal = spaces.find(space => space.type === 'personal'); assert.ok(personal); return personal.id;
  }
  async function folder(account: Account, name: string, location?: Location) {
    return json<Folder>('/api/folders', account, 'POST', { spaceId: location?.spaceId ?? await space(account), parentId: location?.parentId ?? null, name }, 201);
  }
  async function create(account: Account, location?: Location) {
    return json<File>('/api/documents', account, 'POST', { spaceId: location?.spaceId ?? await space(account), parentId: location?.parentId ?? null,
      name: 'Shared lifecycle workbook', kind: 'sheet' }, 201);
  }
  const grant = (owner: Account, id: string, editor: Account, role: 'editor' | 'viewer' | null) => json(`/api/nodes/${id}/sharing`, owner, 'PUT', { userId: editor.id, role });
  async function peer(file: File, account: Account) {
    const peer = new StandalonePeer(base, file.id, account.cookie, ORIGIN); peers.push(peer); await peer.sync(); return peer;
  }
  async function rejectReconnect(file: File, account: Account) {
    await new Promise<void>((resolve, reject) => {
      const socket = new WebSocket(`${base.replace(/^http/u, 'ws')}/poc/ws/${file.id}`, { origin: ORIGIN, headers: { cookie: account.cookie } });
      const timeout = setTimeout(() => { socket.terminate(); reject(new Error('Unauthorized reconnect timed out')); }, 5000);
      socket.once('open', () => { clearTimeout(timeout); socket.terminate(); reject(new Error('Unauthorized reconnect unexpectedly opened')); });
      socket.once('unexpected-response', (_request, response) => { clearTimeout(timeout); response.resume(); socket.terminate(); assert.equal(response.statusCode, 403); resolve(); });
      socket.on('error', () => {});
    });
  }
  const savedBytes = (file: File) => readFile(join(directory, 'documents', file.id, 'state.bin'));
  return { request, json, register, space, folder, create, grant, peer, rejectReconnect, savedBytes,
    get app() { return application; },
    async restart() { await Promise.all(peers.splice(0).map(peer => peer.close())); await application.close(); application = await createCommunityServer(config); await listen(); } };
}

function proposal(peer: StandalonePeer, change: (next: NormalizedDoc) => void) {
  const candidate = new Y.Doc();
  try {
    Y.applyUpdate(candidate, Y.encodeStateAsUpdate(peer.document));
    const before = readDocument(candidate), next = structuredClone(before); change(next); patchDocument(candidate, next, before);
    return encode(Y.encodeStateAsUpdate(candidate, Y.encodeStateVector(peer.document)));
  } finally { candidate.destroy(); }
}
function edit(peer: StandalonePeer, text: string, offset = 1) {
  const model = readDocument(peer.document), key = cellKey(model.rows[offset]!, model.columns[1]!);
  return peer.update(() => documentTypes(peer.document).cells.set(key, { v: text, t: 1 }));
}

for (const deleted of ['file', 'parent folder'] as const) {
  test(`deleting a ${deleted} denies an already-open sheet, HTTP writes, reconnects and assets without changing saved bytes`, async t => {
    const f = await fixture(t), owner = await f.register('owner'), editor = await f.register('editor');
    const location = { spaceId: await f.space(owner), parentId: (await f.folder(owner, 'Parent')).id };
    const nested = await f.folder(owner, 'Nested', location), file = await f.create(owner, { ...location, parentId: nested.id });
    await f.grant(owner, location.parentId, editor, 'editor');
    const a = await f.peer(file, editor), b = await f.peer(file, owner);
    edit(a, 'Already saved'); await a.next('ack'); await b.next('update');
    const png = await readFile(new URL('./fixtures/red.png', import.meta.url));
    const uploaded = await f.request(`/poc/api/documents/${file.id}/assets`, owner, { method: 'POST', headers: { 'content-type': 'image/png' }, body: png });
    assert.equal(uploaded.status, 201); const image = await uploaded.json() as { url: string };
    const before = await f.savedBytes(file), version = (await f.json<{ version: string }>(`/poc/api/documents/${file.id}`, editor)).version;
    const pending = proposal(a, next => { next.sheetName = 'Must not commit'; });
    const trash = await f.json<{ id: string; nodeCount: number }>(`/api/nodes/${deleted === 'file' ? file.nodeId : location.parentId}`, owner, 'DELETE');
    assert.equal(trash.nodeCount, deleted === 'file' ? 1 : 3);
    const closed = new Promise<number>(resolve => a.socket.once('close', code => resolve(code)));
    const rejectedId = edit(a, 'Unsaved after deletion');
    assert.equal((await a.next('error')).code, 'FORBIDDEN'); assert.equal(await closed, 1008);
    assert.equal(a.received.some(message => message.type === 'ack' && message.id === rejectedId), false);
    for (const account of [owner, editor]) {
      for (const path of [`/poc/api/documents/${file.id}`, `/poc/api/documents/${file.id}/export`, image.url]) assert.equal((await f.request(path, account)).status, 403);
      await f.json(`/poc/api/documents/${file.id}/commit`, account, 'POST', { operationId: randomUUID(), baseVersion: version, update: pending }, 403);
      assert.equal((await f.request(`/poc/api/documents/${file.id}/import`, account, { method: 'POST', headers: { 'content-type': XLSX }, body: png })).status, 403);
      await f.rejectReconnect(file, account);
    }
    assert.deepEqual(await f.savedBytes(file), before);
    await f.json(`/api/trash-batches/${trash.id}/restore`, owner, 'POST', {});
    const restored = await f.peer(file, editor), model = readDocument(restored.document);
    assert.equal(model.cells[cellKey(model.rows[1]!, model.columns[1]!)]?.v, 'Already saved');
    assert.deepEqual(await f.savedBytes(file), before);
    await f.restart(); const reopened = await f.peer(file, editor);
    assert.equal(readDocument(reopened.document).cells[cellKey(model.rows[1]!, model.columns[1]!)]?.v, 'Already saved');
  });
}

for (const action of ['revoke', 'viewer', 'move'] as const) {
  test(`${action} rechecks a connected editor and preserves the last acknowledged sheet`, async t => {
    const f = await fixture(t), owner = await f.register('owner'), editor = await f.register('editor');
    const location = { spaceId: await f.space(owner), parentId: (await f.folder(owner, 'Shared folder')).id };
    const file = await f.create(owner, location); await f.grant(owner, location.parentId, editor, 'editor');
    const a = await f.peer(file, editor), b = await f.peer(file, owner);
    edit(a, 'Durable before access changes'); await a.next('ack'); await b.next('update');
    const before = await f.savedBytes(file);
    if (action === 'move') await f.json(`/api/nodes/${file.nodeId}`, owner, 'PATCH', { parentId: null });
    else await f.grant(owner, location.parentId, editor, action === 'viewer' ? 'viewer' : null);
    const closed = new Promise<number>(resolve => a.socket.once('close', code => resolve(code)));
    edit(a, 'Denied after access change'); assert.equal((await a.next('error')).code, 'FORBIDDEN'); assert.equal(await closed, 1008);
    assert.deepEqual(await f.savedBytes(file), before);
    if (action === 'viewer') {
      const viewer = await f.peer(file, editor); assert.equal((await f.json<{ role: string }>(`/poc/api/documents/${file.id}`, editor)).role, 'viewer');
      edit(b, 'Owner can still edit', 2); await b.next('ack'); await viewer.next('update');
      assert.equal((await f.request(`/poc/api/documents/${file.id}/export`, editor)).status, 200);
    } else {
      await f.rejectReconnect(file, editor); assert.equal((await f.request(`/poc/api/documents/${file.id}/export`, editor)).status, 403);
      edit(b, 'Owner can still edit', 2); await b.next('ack');
    }
    await f.restart(); const restored = await f.peer(file, owner), model = readDocument(restored.document);
    assert.equal(model.cells[cellKey(model.rows[1]!, model.columns[1]!)]?.v, 'Durable before access changes');
    assert.equal(model.cells[cellKey(model.rows[2]!, model.columns[1]!)]?.v, 'Owner can still edit');
  });
}

test('removing a team member rejects that member\'s old socket and reconnect while the owner continues editing', async t => {
  const f = await fixture(t), owner = await f.register('owner'), editor = await f.register('editor');
  const team = await f.json<{ id: string }>('/api/team-spaces', owner, 'POST', { name: 'Lifecycle team', publicRead: false }, 201);
  await f.json(`/api/team-spaces/${team.id}/members/${editor.id}`, owner, 'PUT', { role: 'editor' });
  const file = await f.create(owner, { spaceId: team.id }), a = await f.peer(file, editor), b = await f.peer(file, owner);
  edit(a, 'Team saved'); await a.next('ack'); await b.next('update'); const before = await f.savedBytes(file);
  const removed = await f.request(`/api/team-spaces/${team.id}/members/${editor.id}`, owner, { method: 'DELETE' }); assert.equal(removed.status, 204);
  const closed = new Promise<number>(resolve => a.socket.once('close', code => resolve(code)));
  edit(a, 'Former member'); assert.equal((await a.next('error')).code, 'FORBIDDEN'); assert.equal(await closed, 1008);
  await f.rejectReconnect(file, editor); assert.deepEqual(await f.savedBytes(file), before);
  edit(b, 'Owner saved after member removal', 2); await b.next('ack');
});

test('catalog rename and a simultaneous cell update converge to the new title without losing either person\'s edit', async t => {
  const f = await fixture(t), owner = await f.register('owner'), editor = await f.register('editor'), file = await f.create(owner);
  await f.grant(owner, file.nodeId, editor, 'editor'); const a = await f.peer(file, editor), b = await f.peer(file, owner);
  const id = edit(a, 'Edited during rename');
  await Promise.all([a.next('ack'), f.json(`/api/nodes/${file.nodeId}`, owner, 'PATCH', { name: 'Renamed while editing' })]);
  await a.next('update'); await b.next('update'); await b.next('update');
  assert.equal(a.received.some(message => message.type === 'ack' && message.id === id), true);
  assert.equal((await f.json<{ title: string }>(`/poc/api/documents/${file.id}`, editor)).title, 'Renamed while editing');
  await f.restart(); const reopened = await f.peer(file, editor), model = readDocument(reopened.document);
  assert.equal(model.name, 'Renamed while editing'); assert.equal(model.cells[cellKey(model.rows[1]!, model.columns[1]!)]?.v, 'Edited during rename');
});

for (const operation of ['socket edit', 'checked commit', 'XLSX import'] as const) {
  for (const action of ['delete parent', 'revoke editor'] as const) {
    test(`${operation} and ${action} have a single durable order even when storage is paused`, async t => {
      const f = await fixture(t), owner = await f.register('owner'), editor = await f.register('editor');
      const location = { spaceId: await f.space(owner), parentId: (await f.folder(owner, 'Shared folder')).id };
      const file = await f.create(owner, location); await f.grant(owner, location.parentId, editor, 'editor');
      const a = await f.peer(file, editor), b = await f.peer(file, owner);
      const initial = await f.json<{ version: string }>(`/poc/api/documents/${file.id}`, editor);
      const bytes = operation === 'XLSX import' ? await readFile(new URL('./fixtures/xlsxwriter-native-images.xlsx', import.meta.url)) : undefined;
      let release!: () => void, entered!: () => void;
      const paused = new Promise<void>(resolve => { entered = resolve; }), resume = new Promise<void>(resolve => { release = resolve; });
      const original = f.app.services.store.save.bind(f.app.services.store); let intercepted = false;
      f.app.services.store.save = async (id, state) => {
        if (id === file.id && !intercepted) { intercepted = true; entered(); await resume; }
        return original(id, state);
      };
      t.after(() => release());
      let saving: Promise<unknown>;
      if (operation === 'socket edit') {
        edit(a, 'Admitted before lifecycle change'); saving = a.next('ack');
      } else if (operation === 'checked commit') {
        saving = f.json(`/poc/api/documents/${file.id}/commit`, editor, 'POST', { operationId: randomUUID(), baseVersion: initial.version,
          update: proposal(a, next => { next.sheetName = 'Admitted worksheet'; }) });
      } else {
        saving = f.request(`/poc/api/documents/${file.id}/import`, editor, { method: 'POST', headers: { 'content-type': XLSX }, body: bytes! })
          .then(async response => { assert.equal(response.status, 200, await response.clone().text()); return response.json(); });
      }
      await paused;
      let mutationFinished = false;
      const receivedMutation = new Promise<void>(resolve => f.app.server.once('request', () => resolve()));
      const mutation = (action === 'delete parent'
        ? f.json(`/api/nodes/${location.parentId}`, owner, 'DELETE')
        : f.grant(owner, location.parentId, editor, null)).then(result => { mutationFinished = true; return result; });
      // The owner has received no success while the earlier durable write is still in flight.
      try {
        await receivedMutation;
        await new Promise(resolve => setTimeout(resolve, 40));
        assert.equal(mutationFinished, false, 'A lifecycle response must not precede an already admitted durable write.');
      } finally { release(); }
      await saving; await mutation; await b.next('update');
      const after = await f.savedBytes(file);
      const denied = edit(a, 'Must not write after lifecycle success');
      assert.equal((await a.next('error')).code, 'FORBIDDEN');
      assert.equal(a.received.some(message => message.type === 'ack' && message.id === denied), false);
      assert.deepEqual(await f.savedBytes(file), after);
      assert.equal((await f.request(`/poc/api/documents/${file.id}/export`, editor)).status, 403);
      if (action === 'revoke editor') {
        edit(b, 'Owner still has access', 3); await b.next('ack');
        const snapshot = await f.app.services.rooms.snapshot(file.id, owner.cookie);
        if (operation === 'socket edit') assert.equal(snapshot.model.cells[cellKey(snapshot.model.rows[1]!, snapshot.model.columns[1]!)]?.v, 'Admitted before lifecycle change');
        if (operation === 'checked commit') assert.equal(snapshot.model.sheetName, 'Admitted worksheet');
      }
    });
  }
}

for (const action of ['delete parent', 'revoke editor'] as const) {
  test(`image upload cannot finish after a successful ${action} response`, async t => {
    const f = await fixture(t), owner = await f.register('owner'), editor = await f.register('editor');
    const location = { spaceId: await f.space(owner), parentId: (await f.folder(owner, 'Asset parent')).id };
    const file = await f.create(owner, location); await f.grant(owner, location.parentId, editor, 'editor');
    const png = await readFile(new URL('./fixtures/red.png', import.meta.url));
    let release!: () => void, entered!: () => void;
    const paused = new Promise<void>(resolve => { entered = resolve; }), resume = new Promise<void>(resolve => { release = resolve; });
    const original = f.app.services.store.writeAsset.bind(f.app.services.store); let uploads = 0;
    f.app.services.store.writeAsset = async (...args) => { uploads++; entered(); await resume; return original(...args); };
    t.after(() => release());
    const uploading = f.request(`/poc/api/documents/${file.id}/assets`, editor, { method: 'POST', headers: { 'content-type': 'image/png' }, body: png });
    await paused; let mutationFinished = false;
    const receivedMutation = new Promise<void>(resolve => f.app.server.once('request', () => resolve()));
    const mutation = (action === 'delete parent'
      ? f.json(`/api/nodes/${location.parentId}`, owner, 'DELETE')
      : f.grant(owner, location.parentId, editor, null)).then(result => { mutationFinished = true; return result; });
    try {
      await receivedMutation;
      await new Promise(resolve => setTimeout(resolve, 40));
      assert.equal(mutationFinished, false, 'The upload was admitted first; removal must wait for its durable boundary.');
    } finally { release(); }
    const uploaded = await uploading; assert.equal(uploaded.status, 201); const image = await uploaded.json() as { url: string };
    await mutation;
    assert.equal((await f.request(image.url, editor)).status, 403);
    const denied = await f.request(`/poc/api/documents/${file.id}/assets`, editor, { method: 'POST', headers: { 'content-type': 'image/png' }, body: png });
    assert.equal(denied.status, 403); assert.equal(uploads, 1);
  });
}
