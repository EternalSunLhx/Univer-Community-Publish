import assert from 'node:assert/strict';
import { randomUUID } from 'node:crypto';
import { mkdtemp, rm } from 'node:fs/promises';
import { createServer, type Server } from 'node:http';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { test } from 'node:test';
import express from 'express';
import WebSocket from 'ws';
import * as Y from 'yjs';
import ExcelJS from 'exceljs';
import { documentTypes, readDocument } from '../src/shared/model.js';
import { createPocServer } from '../src/server/app.js';
import { base64 } from '../src/server/rooms.js';
import { LegacyWorkspaceAuthority } from './support/legacy-workspace.js';

const PUBLIC_ORIGIN = 'http://poc.test';
const SPACE = '10000000-0000-4000-8000-000000000001';
const PNG = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+aT1sAAAAASUVORK5CYII=', 'base64');
type Role = 'editor' | 'viewer' | 'none';

async function upstream() {
  const app = express();
  const uploads = new Map<string, { id: string; nodeId: string; name: string; bytes?: Buffer }>();
  const documents = new Map<string, { id: string; nodeId: string; name: string; kind: 'blob' | 'univer' }>();
  const roles = new Map<string, Role>([['alice', 'editor'], ['viewer', 'viewer'], ['outsider', 'none']]);
  const calls: string[] = [];
  let available = true;
  app.use((request, response, next) => {
    calls.push(`${request.method} ${request.path}`);
    if (!available) { response.status(503).json({ error: 'private upstream diagnostics' }); return; }
    const account = /^workspace_session=(alice|viewer|outsider)$/.exec(request.headers.cookie ?? '')?.[1];
    response.locals.account = account;
    if (!account) { response.status(401).end(); return; }
    next();
  });
  app.get('/api/session', (_request, response) => response.json({ authenticated: true, user: { id: response.locals.account, kind: 'human', username: response.locals.account, displayName: response.locals.account } }));
  app.get('/api/spaces', (_request, response) => response.json({ spaces: [{ id: SPACE, name: 'Test space', fullName: null, capabilities: { createAtRoot: response.locals.account === 'alice' } }] }));
  app.post('/api/blob-upload-sessions', express.json(), (request, response) => {
    if (response.locals.account !== 'alice') { response.status(403).end(); return; }
    assert.equal(request.body.spaceId, SPACE);
    const id = randomUUID();
    uploads.set(id, { id: randomUUID(), nodeId: randomUUID(), name: request.body.name });
    response.status(201).json({ upload: { id } });
  });
  app.put('/api/blob-upload-sessions/:id/content', express.raw({ type: () => true }), (request, response) => {
    assert.equal(request.get('content-type'), 'application/octet-stream');
    const upload = uploads.get(String(request.params.id))!;
    upload.bytes = request.body as Buffer;
    assert.equal(JSON.parse(upload.bytes.toString()).format, 'univer-oss-office-poc');
    response.status(204).end();
  });
  app.post('/api/blob-upload-sessions/:id/complete', (request, response) => {
    const upload = uploads.get(String(request.params.id))!;
    assert.ok(upload.bytes);
    documents.set(upload.id, { ...upload, kind: 'blob' });
    response.status(201).json({ node: { id: upload.nodeId, resource: { id: upload.id, kind: 'blob' } } });
  });
  app.get('/api/resources/:id', (request, response) => {
    const document = documents.get(String(request.params.id));
    const role = roles.get(response.locals.account) ?? 'none';
    if (!document || role === 'none') { response.status(404).end(); return; }
    const resource = { id: document.id, kind: document.kind, capabilities: { openContent: true, editContent: role === 'editor' } };
    response.json({ resource, node: { id: document.nodeId, name: document.name, resource, accessRole: role } });
  });
  const server = createServer(app);
  const url = await listen(server);
  return {
    url, roles, calls, documents, setAvailable(value: boolean) { available = value; },
    close: () => closeServer(server),
  };
}

async function fixture(t: { after(fn: () => Promise<void>): void }) {
  const workspace = await upstream();
  const directory = await mkdtemp(join(tmpdir(), 'oss-office-server-'));
  const config = { host: '127.0.0.1', port: 0, dataDirectory: directory, publicOrigin: PUBLIC_ORIGIN, workspaceOrigin: workspace.url };
  const authority = new LegacyWorkspaceAuthority(workspace.url);
  let application = await createPocServer(config, { authority });
  let url = await listen(application.server);
  t.after(async () => { await application.close(); await workspace.close(); await rm(directory, { recursive: true, force: true }); });
  return {
    workspace, directory, config,
    get application() { return application; }, get url() { return url; },
    async restart() { await application.close(); application = await createPocServer(config, { authority }); url = await listen(application.server); },
    async create() {
      const response = await request(url, '/poc/api/documents', 'alice', { method: 'POST', body: JSON.stringify({ spaceId: SPACE, parentNodeId: null, name: 'POC spreadsheet' }) });
      assert.equal(response.status, 201);
      return (await response.json()) as { id: string; nodeId: string; title: string };
    },
  };
}

function request(base: string, path: string, account = 'alice', init: RequestInit = {}) {
  return fetch(`${base}${path}`, { ...init, headers: { origin: PUBLIC_ORIGIN, cookie: `workspace_session=${account}`, 'content-type': 'application/json', ...init.headers } });
}

class Client {
  readonly document = new Y.Doc();
  readonly socket: WebSocket;
  readonly opened: Promise<void>;
  readonly received: any[] = [];
  private inbox: any[] = [];
  private pending: { type: string; resolve(value: any): void; reject(error: Error): void; timer: ReturnType<typeof setTimeout> }[] = [];
  constructor(base: string, id: string, account: string, origin = PUBLIC_ORIGIN) {
    this.socket = new WebSocket(`${base.replace('http', 'ws')}/poc/ws/${id}`, { origin, headers: { cookie: `workspace_session=${account}` } });
    this.opened = new Promise((resolve, reject) => { this.socket.once('open', resolve); this.socket.once('error', reject); });
    this.socket.on('message', (data) => {
      const message = JSON.parse(data.toString());
      this.received.push(message);
      if (message.type === 'sync' || message.type === 'update') Y.applyUpdate(this.document, Buffer.from(message.data, 'base64'));
      const index = this.pending.findIndex((waiter) => waiter.type === message.type);
      if (index < 0) this.inbox.push(message);
      else { const [waiter] = this.pending.splice(index, 1); clearTimeout(waiter!.timer); waiter!.resolve(message); }
    });
  }
  next(type: string): Promise<any> {
    const index = this.inbox.findIndex((message) => message.type === type);
    if (index >= 0) return Promise.resolve(this.inbox.splice(index, 1)[0]);
    return new Promise((resolve, reject) => {
      const timer = setTimeout(() => reject(new Error(`Timed out waiting for ${type}`)), 5_000);
      this.pending.push({ type, resolve, reject, timer });
    });
  }
  async sync() {
    await this.opened;
    await this.next('ready');
    this.socket.send(JSON.stringify({ type: 'sync', stateVector: base64(Y.encodeStateVector(this.document)) }));
    await this.next('sync');
  }
  update(change: () => void, extra: Record<string, unknown> = {}) {
    const before = Y.encodeStateVector(this.document);
    const baseEpoch = Number(documentTypes(this.document).meta.get('structureEpoch') ?? 0);
    this.document.transact(change);
    const id = randomUUID();
    this.socket.send(JSON.stringify({ type: 'update', id, data: base64(Y.encodeStateAsUpdate(this.document, before)), baseEpoch, ...extra }));
    return id;
  }
  close() { for (const waiter of this.pending) clearTimeout(waiter.timer); this.socket.terminate(); this.document.destroy(); }
}

async function checkedCommit(base: string, id: string, client: Client, change: (candidate: Y.Doc) => void) {
  const bootstrap = await request(base, `/poc/api/documents/${id}`);
  assert.equal(bootstrap.status, 200);
  const { version } = await bootstrap.json() as { version: string };
  const candidate = new Y.Doc();
  try {
    Y.applyUpdate(candidate, Y.encodeStateAsUpdate(client.document));
    const vector = Y.encodeStateVector(candidate);
    candidate.transact(() => change(candidate));
    const response = await request(base, `/poc/api/documents/${id}/commit`, 'alice', { method: 'POST', body: JSON.stringify({
      operationId: randomUUID(), baseVersion: version, update: base64(Y.encodeStateAsUpdate(candidate, vector)),
    }) });
    return { response, baseVersion: version };
  } finally { candidate.destroy(); }
}

test('creates only standalone blob manifests and enforces authentication and same-origin creation', async (t) => {
  const f = await fixture(t);
  const anonymous = await fetch(`${f.url}/poc/api/spaces`);
  assert.equal(anonymous.status, 401);
  const spaces = await request(f.url, '/poc/api/spaces');
  assert.equal(((await spaces.json()) as any).spaces[0].id, SPACE);
  const crossOrigin = await request(f.url, '/poc/api/documents', 'alice', { method: 'POST', headers: { origin: 'https://evil.example' }, body: '{}' });
  assert.equal(crossOrigin.status, 403);
  const forgedRole = await request(f.url, '/poc/api/documents', 'alice', { method: 'POST', body: JSON.stringify({ spaceId: SPACE, name: 'test', role: 'editor' }) });
  assert.equal(forgedRole.status, 400);
  const created = await f.create();
  assert.ok(f.workspace.calls.includes('POST /api/blob-upload-sessions'));
  assert.equal(f.workspace.documents.get(created.id)?.kind, 'blob');
  const legacyId = randomUUID();
  f.workspace.documents.set(legacyId, { id: legacyId, nodeId: randomUUID(), name: 'Old workbook', kind: 'univer' });
  assert.equal((await request(f.url, `/poc/api/documents/${legacyId}`)).status, 403);
  assert.equal((await request(f.url, `/poc/api/documents/${created.id}`, 'outsider')).status, 403);
  assert.equal(await rejectedUpgrade(f.url, created.id, 'alice', 'https://evil.example'), 403);
  assert.equal(await rejectedUpgrade(f.url, created.id, 'outsider'), 403);
  assert.equal(await rejectedUpgrade(f.url, created.id, 'unknown'), 401);
});

test('two authenticated clients converge; acked state and image bytes survive a restart', async (t) => {
  const f = await fixture(t);
  const { id } = await f.create();
  const alice = new Client(f.url, id, 'alice');
  const peer = new Client(f.url, id, 'alice');
  t.after(() => { alice.close(); peer.close(); });
  await Promise.all([alice.sync(), peer.sync()]);
  const initial = readDocument(alice.document);
  assert.equal(initial.rows.length, 100);
  assert.equal(initial.columns.length, 26);
  assert.deepEqual(readDocument(peer.document).rows, initial.rows);
  const key = `${initial.rows[0]}:${initial.columns[0]}`;
  const updateId = alice.update(() => documentTypes(alice.document).cells.set(key, { v: 'durable edit', t: 1 }));
  assert.equal((await alice.next('ack')).id, updateId);
  await peer.next('update');
  assert.equal(readDocument(peer.document).cells[key]?.v, 'durable edit');
  const persisted = new Y.Doc();
  Y.applyUpdate(persisted, await f.application.services.store.state(id));
  assert.equal(readDocument(persisted).cells[key]?.v, 'durable edit');
  persisted.destroy();
  const uploaded = await request(f.url, `/poc/api/documents/${id}/assets`, 'alice', { method: 'POST', headers: { 'content-type': 'image/png' }, body: PNG });
  assert.equal(uploaded.status, 201);
  const image = await uploaded.json() as { id: string; url: string };
  await f.restart();
  const restored = new Client(f.url, id, 'alice');
  t.after(() => restored.close());
  await restored.sync();
  assert.equal(readDocument(restored.document).cells[key]?.v, 'durable edit');
  assert.deepEqual(Buffer.from(await (await request(f.url, image.url)).arrayBuffer()), PNG);
});

test('viewers cannot write even when they forge an editor role, and revoked readers receive no new updates', async (t) => {
  const f = await fixture(t);
  const { id } = await f.create();
  const editor = new Client(f.url, id, 'alice');
  const viewer = new Client(f.url, id, 'viewer');
  t.after(() => { editor.close(); viewer.close(); });
  await Promise.all([editor.sync(), viewer.sync()]);
  const model = readDocument(editor.document);
  const key = `${model.rows[0]}:${model.columns[0]}`;
  viewer.update(() => documentTypes(viewer.document).cells.set(key, { v: 'forbidden' }), { role: 'editor' });
  assert.equal((await viewer.next('error')).code, 'FORBIDDEN');
  assert.equal((await f.application.services.rooms.snapshot(id, 'workspace_session=alice')).model.cells[key], undefined);
  const reader = new Client(f.url, id, 'viewer');
  t.after(() => reader.close());
  await reader.sync();
  const closed = new Promise<number>((resolve) => reader.socket.once('close', resolve));
  f.workspace.roles.set('viewer', 'none');
  editor.update(() => documentTypes(editor.document).cells.set(key, { v: 'private update' }));
  await editor.next('ack');
  assert.equal(await closed, 1008);
  assert.equal(readDocument(reader.document).cells[key], undefined);
});

test('baseline changes require a checked CAS instead of raw WebSocket writes, and editor permission is rechecked', async (t) => {
  const f = await fixture(t);
  const { id } = await f.create();
  const editor = new Client(f.url, id, 'alice');
  t.after(() => editor.close());
  await editor.sync();
  const originalBaseline = readDocument(editor.document).protectedRowId;
  editor.update(() => documentTypes(editor.document).meta.set('protectedRowId', readDocument(editor.document).rows[1]!));
  assert.equal((await editor.next('error')).code, 'ATOMIC_COMMIT_REQUIRED');
  assert.equal((await f.application.services.rooms.snapshot(id, 'workspace_session=alice')).model.protectedRowId, originalBaseline);
  const newEditor = new Client(f.url, id, 'alice');
  t.after(() => newEditor.close());
  await newEditor.sync();
  f.workspace.roles.set('alice', 'viewer');
  const model = readDocument(newEditor.document);
  newEditor.update(() => documentTypes(newEditor.document).cells.set(`${model.rows[0]}:${model.columns[0]}`, { v: 'revoked edit' }));
  assert.equal((await newEditor.next('error')).code, 'FORBIDDEN');
});

test('fails closed for upstream failures, prevents cross-document assets, and locks its data directory', async (t) => {
  const f = await fixture(t);
  const first = await f.create();
  const second = await f.create();
  const upload = await request(f.url, `/poc/api/documents/${first.id}/assets`, 'alice', { method: 'POST', headers: { 'content-type': 'image/png' }, body: PNG });
  const asset = await upload.json() as { id: string };
  assert.equal((await request(f.url, `/poc/api/documents/${second.id}/assets/${asset.id}`)).status, 404);
  assert.equal((await request(f.url, `/poc/api/documents/${first.id}/assets`, 'viewer', { method: 'POST', headers: { 'content-type': 'image/png' }, body: PNG })).status, 403);
  const svg = await request(f.url, `/poc/api/documents/${first.id}/assets`, 'alice', { method: 'POST', headers: { 'content-type': 'image/svg+xml' }, body: '<svg />' });
  assert.equal(svg.status, 400);
  await assert.rejects(createPocServer(f.config, { authority: new LegacyWorkspaceAuthority(f.workspace.url) }), /locked/);
  f.workspace.setAvailable(false);
  const unavailable = await request(f.url, `/poc/api/documents/${first.id}`);
  assert.equal(unavailable.status, 503);
  assert.ok(!(await unavailable.text()).includes('private upstream diagnostics'));
});

test('does not acknowledge or broadcast an update when durable storage fails', async (t) => {
  const f = await fixture(t);
  const { id } = await f.create();
  const editor = new Client(f.url, id, 'alice');
  const reader = new Client(f.url, id, 'viewer');
  t.after(() => { editor.close(); reader.close(); });
  await Promise.all([editor.sync(), reader.sync()]);
  const save = f.application.services.store.save.bind(f.application.services.store);
  f.application.services.store.save = async () => { throw new Error('simulated storage failure'); };
  const model = readDocument(editor.document);
  const key = `${model.rows[0]}:${model.columns[0]}`;
  editor.update(() => documentTypes(editor.document).cells.set(key, { v: 'not saved' }));
  assert.equal((await editor.next('error')).code, 'UPDATE_REJECTED');
  assert.equal(editor.received.some((message) => message.type === 'ack'), false);
  assert.equal(reader.received.some((message) => message.type === 'update'), false);
  assert.equal(readDocument(reader.document).cells[key], undefined);
  f.application.services.store.save = save;
  assert.equal((await f.application.services.rooms.snapshot(id, 'workspace_session=alice')).model.cells[key], undefined);
});

test('formula edits require CAS rather than raw WebSocket writes; imports and numeric dependencies remain durable', async (t) => {
  const f = await fixture(t);
  const { id } = await f.create();
  const clients: Client[] = [];
  t.after(() => clients.forEach((client) => client.close()));
  async function client() { const value = new Client(f.url, id, 'alice'); clients.push(value); await value.sync(); return value; }
  const fresh = await client();
  const initial = readDocument(fresh.document);
  fresh.update(() => documentTypes(fresh.document).cells.set(`${initial.rows[0]}:${initial.columns[1]}`, { f: '=A1+1', v: 3 }));
  assert.equal((await fresh.next('error')).code, 'ATOMIC_COMMIT_REQUIRED');
  assert.equal(fresh.received.some((message) => message.type === 'ack'), false);

  const checked = await client();
  const checkedModel = readDocument(checked.document);
  const accepted = await checkedCommit(f.url, id, checked, candidate => {
    const cells = documentTypes(candidate).cells;
    cells.set(`${checkedModel.rows[0]}:${checkedModel.columns[0]}`, { v: 2, t: 2 });
    cells.set(`${checkedModel.rows[0]}:${checkedModel.columns[1]}`, { f: '=A1+1', v: 3, t: 2 });
  });
  assert.equal(accepted.response.status, 200);
  await checked.next('update');
  assert.equal(readDocument(checked.document).cells[`${checkedModel.rows[0]}:${checkedModel.columns[1]}`]?.f, '=A1+1');

  const imported = await request(f.url, `/poc/api/documents/${id}/import`, 'alice', {
    method: 'POST', headers: { 'content-type': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }, body: await xlsx(true),
  });
  assert.equal(imported.status, 200);
  const dependency = await client();
  const model = readDocument(dependency.document);
  assert.equal(model.name, 'POC spreadsheet');
  const input = `${model.rows[0]}:${model.columns[0]}`;
  const formula = `${model.rows[0]}:${model.columns[1]}`;
  assert.equal(model.cells[formula]?.f, '=A1+1');
  dependency.update(() => {
    documentTypes(dependency.document).cells.set(input, { v: 4, t: 2 });
    documentTypes(dependency.document).cells.set(formula, { ...model.cells[formula]!, v: 5, s: { bl: 1 } });
  });
  await dependency.next('ack');
  assert.equal((await f.application.services.rooms.snapshot(id, 'workspace_session=alice')).model.cells[input]?.v, 4);
  dependency.update(() => documentTypes(dependency.document).cells.set(formula, { f: '=A1+2', v: 6 }));
  assert.equal((await dependency.next('error')).code, 'ATOMIC_COMMIT_REQUIRED');

  const deletion = await client();
  deletion.update(() => documentTypes(deletion.document).cells.set(formula, { v: 5 }));
  assert.equal((await deletion.next('error')).code, 'ATOMIC_COMMIT_REQUIRED');
  assert.equal(deletion.received.some((message) => message.type === 'ack'), false);
  const structure = await client();
  structure.update(() => documentTypes(structure.document).rows.insert(1, [randomUUID()]));
  assert.equal((await structure.next('error')).code, 'ATOMIC_COMMIT_REQUIRED');
  assert.equal(structure.received.some((message) => message.type === 'ack'), false);
  assert.equal((await f.application.services.rooms.snapshot(id, 'workspace_session=alice')).model.cells[formula]?.f, '=A1+1');
});

test('merged-range structure requires CAS, and advanced picture geometry is protected through both write paths', async (t) => {
  const f = await fixture(t);
  const { id } = await f.create();
  const clients: Client[] = [];
  t.after(() => clients.forEach((client) => client.close()));
  async function client() { const value = new Client(f.url, id, 'alice'); clients.push(value); await value.sync(); return value; }
  let snapshot = await f.application.services.rooms.snapshot(id, 'workspace_session=alice');
  snapshot.model.merges = [{ startRowId: snapshot.model.rows[0]!, endRowId: snapshot.model.rows[1]!, startColId: snapshot.model.columns[0]!, endColId: snapshot.model.columns[1]! }];
  await f.application.services.rooms.replace(id, 'workspace_session=alice', snapshot.model, snapshot.version);
  const merged = await client();
  merged.update(() => documentTypes(merged.document).columns.insert(1, [randomUUID()]));
  assert.equal((await merged.next('error')).code, 'ATOMIC_COMMIT_REQUIRED');
  assert.equal(merged.received.some((message) => message.type === 'ack'), false);

  const image = await f.application.services.store.writeAsset(id, PNG, 'image/png');
  snapshot = await f.application.services.rooms.snapshot(id, 'workspace_session=alice');
  snapshot.model.merges = [];
  const imageId = randomUUID();
  snapshot.model.images[imageId] = { id: imageId, kind: 'floating', assetId: image.id, url: image.url,
    rowId: snapshot.model.rows[2]!, colId: snapshot.model.columns[2]!, width: 32, height: 24, offsetX: 0, offsetY: 0, anchorMode: 'absolute' };
  await f.application.services.rooms.replace(id, 'workspace_session=alice', snapshot.model, snapshot.version);
  const dimensions = await client();
  dimensions.update(() => documentTypes(dimensions.document).rowHeights.set(snapshot.model.rows[0]!, 80));
  assert.equal((await dimensions.next('error')).code, 'ADVANCED_IMAGE_LAYOUT_LOCKED');
  assert.equal(dimensions.received.some((message) => message.type === 'ack'), false);
  const checkedGeometry = await client();
  const geometryChanges = [
    { name: 'row height', change: (candidate: Y.Doc) => documentTypes(candidate).rowHeights.set(snapshot.model.rows[0]!, 80) },
    { name: 'column structure', change: (candidate: Y.Doc) => documentTypes(candidate).columns.insert(1, [randomUUID()]) },
  ];
  for (const geometry of geometryChanges) {
    const attempted = await checkedCommit(f.url, id, checkedGeometry, geometry.change);
    assert.equal(attempted.response.status, 422, geometry.name);
    const body = await attempted.response.json() as { error: { code: string } };
    assert.equal(body.error.code, 'ADVANCED_IMAGE_LAYOUT_LOCKED', geometry.name);
    const current = await request(f.url, `/poc/api/documents/${id}`);
    assert.equal((await current.json() as { version: string }).version, attempted.baseVersion);
  }
  assert.equal(checkedGeometry.received.some(message => message.type === 'update'), false);
  const retained = (await f.application.services.rooms.snapshot(id, 'workspace_session=alice')).model;
  assert.deepEqual(retained.rowHeights, snapshot.model.rowHeights);
  assert.deepEqual(retained.columns, snapshot.model.columns);
  assert.equal(retained.images[imageId]?.anchorMode, 'absolute');
  const anchor = await client();
  anchor.update(() => documentTypes(anchor.document).images.set(imageId, { ...snapshot.model.images[imageId]!, anchorMode: 'oneCell' }));
  assert.equal((await anchor.next('error')).code, 'ANCHOR_MODE_LOCKED');
  const ordinary = await client();
  ordinary.update(() => documentTypes(ordinary.document).cells.set(`${snapshot.model.rows[0]}:${snapshot.model.columns[0]}`, { v: 7, t: 2 }));
  await ordinary.next('ack');
});

test('an edit committed while an XLSX import is parsing causes a conflict instead of overwriting the live document', async (t) => {
  const f = await fixture(t);
  const { id } = await f.create();
  const editor = new Client(f.url, id, 'alice');
  t.after(() => editor.close());
  await editor.sync();
  let entered!: () => void;
  const reachedAsset = new Promise<void>((done) => { entered = done; });
  let release!: () => void;
  const resume = new Promise<void>((done) => { release = done; });
  const store = f.application.services.store;
  const writeAsset = store.writeAsset.bind(store);
  store.writeAsset = async (...arguments_) => {
    const asset = await writeAsset(...arguments_);
    entered();
    await resume;
    return asset;
  };
  try {
    const importing = request(f.url, `/poc/api/documents/${id}/import`, 'alice', {
      method: 'POST', headers: { 'content-type': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }, body: await xlsx(false, true),
    });
    await Promise.race([reachedAsset, importing.then((response) => { throw new Error(`Import returned ${response.status} before the controlled pause`); })]);
    const model = readDocument(editor.document);
    const key = `${model.rows[0]}:${model.columns[0]}`;
    editor.update(() => documentTypes(editor.document).cells.set(key, { v: 'concurrent edit' }));
    await editor.next('ack');
    release();
    const response = await importing;
    assert.equal(response.status, 409);
    assert.equal(((await response.json()) as any).error.code, 'DOCUMENT_CHANGED');
    const saved = (await f.application.services.rooms.snapshot(id, 'workspace_session=alice')).model;
    assert.equal(saved.cells[key]?.v, 'concurrent edit');
    assert.deepEqual(saved.rows, model.rows);
  } finally { release(); store.writeAsset = writeAsset; }
});

test('raw WebSocket updates cannot rename catalog files and merged ranges use checked CAS commits', async (t) => {
  const f = await fixture(t);
  const { id } = await f.create();
  const peers: Client[] = [];
  t.after(() => peers.forEach((peer) => peer.close()));
  async function client() { const peer = new Client(f.url, id, 'alice'); peers.push(peer); await peer.sync(); return peer; }
  const rename = await client();
  rename.update(() => documentTypes(rename.document).meta.set('name', 'Unapproved title'));
  assert.equal((await rename.next('error')).code, 'CATALOG_RENAME_REQUIRED');
  assert.equal(rename.received.some((message) => message.type === 'ack'), false);
  const merge = await client();
  const model = readDocument(merge.document);
  const range = { startRowId: model.rows[0]!, endRowId: model.rows[1]!, startColId: model.columns[0]!, endColId: model.columns[1]! };
  merge.update(() => documentTypes(merge.document).merges.push([range]));
  assert.equal((await merge.next('error')).code, 'ATOMIC_COMMIT_REQUIRED');
  assert.equal(merge.received.some((message) => message.type === 'ack'), false);
  const checked = await client();
  const accepted = await checkedCommit(f.url, id, checked, candidate => documentTypes(candidate).merges.push([range]));
  assert.equal(accepted.response.status, 200);
  await checked.next('update');
  assert.deepEqual(readDocument(checked.document).merges, [range]);
  await f.application.services.rooms.rename(id, 'workspace_session=alice', 'Catalog title');
  const snapshot = await f.application.services.rooms.snapshot(id, 'workspace_session=alice');
  snapshot.model.merges = [range];
  snapshot.model.name = 'Ignored imported workbook title';
  await f.application.services.rooms.replace(id, 'workspace_session=alice', snapshot.model, snapshot.version);
  const removal = await client();
  assert.equal(readDocument(removal.document).name, 'Catalog title');
  removal.update(() => documentTypes(removal.document).merges.delete(0, 1));
  assert.equal((await removal.next('error')).code, 'ATOMIC_COMMIT_REQUIRED');
  assert.equal(removal.received.some((message) => message.type === 'ack'), false);
  await f.restart();
  const restored = await client();
  assert.equal(readDocument(restored.document).name, 'Catalog title');
  assert.deepEqual(readDocument(restored.document).merges, [range]);
});

async function xlsx(formula = false, image = false): Promise<Uint8Array<ArrayBuffer>> {
  const book = new ExcelJS.Workbook();
  const sheet = book.addWorksheet('Sheet1');
  sheet.getCell('A1').value = 2;
  if (formula) sheet.getCell('B1').value = { formula: 'A1+1', result: 3 };
  if (image) {
    const id = book.addImage({ base64: `data:image/png;base64,${PNG.toString('base64')}`, extension: 'png' });
    sheet.addImage(id, { tl: { col: 0, row: 2 }, ext: { width: 32, height: 24 }, editAs: 'oneCell' });
  }
  return new Uint8Array(await book.xlsx.writeBuffer());
}

async function listen(server: Server): Promise<string> {
  await new Promise<void>((resolve, reject) => { server.once('error', reject); server.listen(0, '127.0.0.1', resolve); });
  const address = server.address();
  assert.ok(address && typeof address !== 'string');
  return `http://127.0.0.1:${address.port}`;
}
async function closeServer(server: Server): Promise<void> {
  await new Promise<void>((resolve, reject) => server.close((error) => error ? reject(error) : resolve()));
}

function rejectedUpgrade(base: string, id: string, account: string, requestOrigin = PUBLIC_ORIGIN): Promise<number> {
  return new Promise((resolve, reject) => {
    const socket = new WebSocket(`${base.replace('http', 'ws')}/poc/ws/${id}`, { origin: requestOrigin, headers: { cookie: `workspace_session=${account}` } });
    socket.on('error', () => {});
    socket.once('unexpected-response', (_request, response) => { response.resume(); resolve(response.statusCode ?? 0); socket.terminate(); });
    socket.once('open', () => { socket.terminate(); reject(new Error('An unauthorized upgrade was accepted.')); });
  });
}
