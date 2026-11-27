import assert from 'node:assert/strict';
import test, { type TestContext } from 'node:test';
import * as Y from 'yjs';
import { cellKey, documentTypes, initializeDocument, readDocument } from '../shared/model.js';
import { LocalEditOrigin } from './model-binding.js';
import { RoomSync, fromBase64, toBase64, type SyncStatus } from './sync.js';

class FakeSocket extends EventTarget {
  static OPEN = 1;
  static instances: FakeSocket[] = [];
  static onCreate: ((socket: FakeSocket) => void) | undefined;
  readyState = 0;
  messages: { type: string; id?: string; data?: string; baseEpoch?: number }[] = [];
  constructor(readonly url: URL) { super(); FakeSocket.instances.push(this); FakeSocket.onCreate?.(this); }
  send(message: string) { this.messages.push(JSON.parse(message)); }
  open() { this.readyState = 1; this.dispatchEvent(new Event('open')); }
  receive(message: object) { this.dispatchEvent(new MessageEvent('message', { data: JSON.stringify(message) })); }
  close(code = 1000) { this.readyState = 3; this.dispatchEvent(Object.assign(new Event('close'), { code })); }
}

function install(context: TestContext, key: string, value: unknown) {
  const original = Object.getOwnPropertyDescriptor(globalThis, key);
  Object.defineProperty(globalThis, key, { value, writable: true, configurable: true });
  context.after(() => {
    if (original) Object.defineProperty(globalThis, key, original);
    else Reflect.deleteProperty(globalThis, key);
  });
}

function setup(context: TestContext, cached?: Y.Doc, role: 'viewer' | 'editor' = 'editor') {
  let cleanup = () => {};
  context.after(() => cleanup());
  const storage = new Map<string, string>();
  if (cached) storage.set('cache', toBase64(Y.encodeStateAsUpdate(cached)));
  install(context, 'localStorage', { getItem: (key: string) => storage.get(key) ?? null,
    setItem: (key: string, value: string) => storage.set(key, value), removeItem: (key: string) => storage.delete(key) });
  install(context, 'window', Object.assign(new EventTarget(), { location: { href: 'http://localhost/poc/', origin: 'http://localhost' } }));
  install(context, 'WebSocket', FakeSocket);
  FakeSocket.instances = [];
  FakeSocket.onCreate = undefined;
  const doc = new Y.Doc();
  const states: SyncStatus[] = [];
  const sync = new RoomSync(doc, '/poc/ws/doc', role, 'cache', (state) => states.push(state));
  cleanup = () => sync.dispose();
  sync.start();
  const socket = FakeSocket.instances[0]!;
  socket.open();
  return { doc, sync, socket, states, storage };
}

function serverDocument(clientId?: number) {
  const server = new Y.Doc();
  if (clientId !== undefined) server.clientID = clientId;
  let id = 0;
  initializeDocument(server, 'Server', () => `id-${++id}`);
  return server;
}

function completeSync(socket: FakeSocket, doc: Y.Doc, server: Y.Doc) {
  socket.receive({ type: 'sync', data: toBase64(Y.encodeStateAsUpdate(server, Y.encodeStateVector(doc))),
    stateVector: toBase64(Y.encodeStateVector(server)), version: 'a'.repeat(64),
    epoch: Number(documentTypes(server).meta.get('structureEpoch') ?? 0) });
}

test('sync handshake and websocket delivery never claim a pending update is durably saved', (context) => {
  const { doc, sync, socket, states } = setup(context);
  completeSync(socket, doc, serverDocument());
  assert.equal(sync.isSaved, true);
  doc.getMap('meta').set('name', 'Unsaved name');
  const update = [...socket.messages].reverse().find((message) => message.type === 'update')!;
  assert.equal(states.at(-1)?.pending, 1);
  assert.equal(sync.isSaved, false);
  socket.receive({ type: 'update', data: update.data });
  assert.equal(sync.isSaved, false);
  socket.receive({ type: 'ack', id: update.id });
  assert.equal(sync.isSaved, true);
  assert.equal(states.at(-1)?.pending, 0);
});

test('disconnected edits stay pending and are retained in browser cache', (context) => {
  const { doc, sync, socket, states, storage } = setup(context);
  completeSync(socket, doc, serverDocument());
  socket.close(1006);
  doc.getMap('meta').set('name', 'Offline');
  assert.equal(sync.isSaved, false);
  assert.equal(states.at(-1)?.connected, false);
  assert.equal(states.at(-1)?.pending, 1);
  const restored = new Y.Doc();
  const cached = JSON.parse(storage.get('cache')!) as { data: string; epoch: number };
  Y.applyUpdate(restored, fromBase64(cached.data));
  assert.equal(cached.epoch, 0);
  assert.equal(restored.getMap('meta').get('name'), 'Offline');
});

test('a restored local draft is reconciled against the server state vector and needs a durable ack', (context) => {
  const server = serverDocument();
  const draft = new Y.Doc();
  Y.applyUpdate(draft, Y.encodeStateAsUpdate(server));
  draft.getMap('meta').set('name', 'Recovered draft');
  const { doc, sync, socket, states } = setup(context, draft);
  completeSync(socket, doc, server);
  const update = [...socket.messages].reverse().find((message) => message.type === 'update')!;
  assert.ok(update?.id && update.data);
  assert.equal(sync.isSaved, false);
  Y.applyUpdate(server, fromBase64(update.data));
  assert.equal(server.getMap('meta').get('name'), 'Recovered draft');
  socket.receive({ type: 'ack', id: update.id });
  assert.equal(states.at(-1)?.pending, 0);
  assert.equal(sync.isSaved, true);
});

test('a read-only client never uploads cached or local updates', (context) => {
  const server = serverDocument();
  const { doc, socket } = setup(context, undefined, 'viewer');
  completeSync(socket, doc, server);
  doc.getMap('meta').set('name', 'Local only');
  assert.equal(socket.messages.some((message) => message.type === 'update'), false);
});

test('permission rejection stops writes and never reports unsaved content as saved', (context) => {
  const { doc, sync, socket, states } = setup(context);
  completeSync(socket, doc, serverDocument());
  doc.getMap('meta').set('name', 'Pending');
  socket.close(1008);
  assert.equal(sync.isTerminal, true);
  assert.equal(sync.isSaved, false);
  assert.equal(states.at(-1)?.pending, 1);
});

test('a durable atomic echo enters local history once and does not upload itself again', async context => {
  const { doc, sync, socket, states } = setup(context);
  const server = serverDocument(); completeSync(socket, doc, server);
  const cells = documentTypes(doc).cells;
  const undo = new Y.UndoManager(cells, { trackedOrigins: new Set([LocalEditOrigin]), captureTimeout: 0 });
  context.after(() => undo.destroy());
  let reply!: (response: Response) => void;
  install(context, 'fetch', async (_url: string, options: RequestInit) => {
    const body = JSON.parse(String(options.body)); assert.equal(body.operationId, 'operation-1');
    return new Promise<Response>(resolve => { reply = resolve; });
  });
  const candidate = new Y.Doc(); Y.applyUpdate(candidate, Y.encodeStateAsUpdate(doc));
  context.after(() => candidate.destroy());
  const base = readDocument(candidate), key = cellKey(base.rows[1]!, base.columns[1]!);
  documentTypes(candidate).cells.set(key, { f: '=1+2', v: 3, t: 2 });
  const pending = sync.commitAtomic({ operationId: 'operation-1', baseVersion: 'a'.repeat(64), update: Y.encodeStateAsUpdate(candidate, Y.encodeStateVector(doc)) });
  assert.equal(sync.isSaved, false); assert.equal(states.at(-1)?.pending, 1);
  assert.equal(cells.has(key), false);
  Y.applyUpdate(server, Y.encodeStateAsUpdate(candidate, Y.encodeStateVector(server)));
  documentTypes(server).meta.set('structureEpoch', 1);
  const result = { operationId: 'operation-1', version: 'b'.repeat(64), epoch: 1,
    data: toBase64(Y.encodeStateAsUpdate(server, Y.encodeStateVector(doc))) };
  socket.receive({ type: 'update', ...result });
  assert.equal(cells.get(key)?.f, '=1+2'); assert.equal(undo.undoStack.length, 1);
  reply(Response.json(result)); await pending;
  assert.equal(sync.isSaved, true); assert.equal(sync.currentEpoch, 1);
  assert.equal(undo.undoStack.length, 1);
  assert.equal(socket.messages.filter(message => message.type === 'update').length, 0);
});

test('a rejected atomic proposal is never applied and ordinary edits keep their view epoch', async context => {
  const { doc, sync, socket, states, storage } = setup(context);
  const server = serverDocument(); documentTypes(server).meta.set('structureEpoch', 2);
  completeSync(socket, doc, server);
  install(context, 'fetch', async () => Response.json({ error: { message: 'Document changed' } }, { status: 409 }));
  await assert.rejects(sync.commitAtomic({ operationId: 'reject-1', baseVersion: 'a'.repeat(64), update: new Uint8Array([0, 0]) }), /Document changed/u);
  assert.equal(sync.isSaved, true);
  const model = readDocument(doc), key = cellKey(model.rows[1]!, model.columns[1]!);
  doc.transact(() => documentTypes(doc).cells.set(key, { v: 'Unsaved old view' }), new LocalEditOrigin(1, 'old-view'));
  assert.equal(socket.messages.at(-1)?.baseEpoch, 1);
  socket.receive({ type: 'error', code: 'VIEW_REVISION_CHANGED', message: 'Layout changed; preserve draft' });
  assert.equal(sync.isTerminal, true); assert.equal(sync.isSaved, false);
  assert.equal(storage.has('cache'), false);
  assert.equal(JSON.parse(storage.get('cache:recovery')!).cells[key].v, 'Unsaved old view');
  assert.ok(states.at(-1)?.recovery?.includes('Unsaved old view'));
});

test('an old-layout cached draft is preserved before reconnect merging can replace its text', context => {
  const server = serverDocument(100), base = readDocument(server), key = cellKey(base.rows[1]!, base.columns[1]!);
  documentTypes(server).cells.set(key, { v: 'Initial' });
  const draft = new Y.Doc(); Y.applyUpdate(draft, Y.encodeStateAsUpdate(server)); draft.clientID = 1;
  documentTypes(draft).cells.set(key, { v: 'Offline draft' });
  const other = new Y.Doc(); Y.applyUpdate(other, Y.encodeStateAsUpdate(server)); other.clientID = 2;
  documentTypes(other).cells.set(key, { v: 'Server sorted' });
  Y.applyUpdate(server, Y.encodeStateAsUpdate(other, Y.encodeStateVector(server)));
  documentTypes(server).meta.set('structureEpoch', 1);
  const { doc, sync, socket, states, storage } = setup(context, draft);
  completeSync(socket, doc, server);
  assert.equal(readDocument(doc).cells[key]?.v, 'Server sorted');
  assert.equal(JSON.parse(storage.get('cache:pending-recovery')!).cells[key].v, 'Offline draft');
  socket.receive({ type: 'error', code: 'VIEW_REVISION_CHANGED', message: 'Layout changed' });
  assert.equal(JSON.parse(storage.get('cache:recovery')!).cells[key].v, 'Offline draft');
  assert.equal(storage.has('cache'), false); assert.equal(storage.has('cache:pending-recovery'), false);
  assert.equal(JSON.parse(states.at(-1)!.recovery!).cells[key].v, 'Offline draft');
  assert.equal(sync.isTerminal, true);
  server.destroy(); draft.destroy(); other.destroy();
});

test('an in-flight cell draft survives a newer-epoch live update and later rejection', context => {
  const server = serverDocument(100), base = readDocument(server), key = cellKey(base.rows[1]!, base.columns[1]!);
  documentTypes(server).cells.set(key, { v: 'Initial' });
  const { doc, sync, socket, storage } = setup(context); completeSync(socket, doc, server); doc.clientID = 1;
  doc.transact(() => documentTypes(doc).cells.set(key, { v: 'In-flight draft' }), new LocalEditOrigin(0, 'a'.repeat(64)));
  const other = new Y.Doc(); Y.applyUpdate(other, Y.encodeStateAsUpdate(server)); other.clientID = 2;
  documentTypes(other).cells.set(key, { v: 'Server sorted' });
  Y.applyUpdate(server, Y.encodeStateAsUpdate(other, Y.encodeStateVector(server)));
  documentTypes(server).meta.set('structureEpoch', 1);
  socket.receive({ type: 'update', data: toBase64(Y.encodeStateAsUpdate(server, Y.encodeStateVector(doc))), version: 'b'.repeat(64), epoch: 1 });
  assert.equal(readDocument(doc).cells[key]?.v, 'Server sorted');
  socket.receive({ type: 'error', code: 'VIEW_REVISION_CHANGED', message: 'Layout changed' });
  assert.equal(JSON.parse(storage.get('cache:recovery')!).cells[key].v, 'In-flight draft');
  assert.equal(sync.isSaved, false); server.destroy(); other.destroy();
});

test('reconnect during an atomic request cannot downgrade a newer revision or capture remote history', async context => {
  const { doc, sync, socket, states } = setup(context);
  const server = serverDocument(); completeSync(socket, doc, server);
  const undo = new Y.UndoManager(documentTypes(doc).cells, { trackedOrigins: new Set([LocalEditOrigin]), captureTimeout: 0 });
  context.after(() => undo.destroy());
  let reply!: (response: Response) => void;
  install(context, 'fetch', async () => new Promise<Response>(resolve => { reply = resolve; }));
  const candidate = new Y.Doc(); Y.applyUpdate(candidate, Y.encodeStateAsUpdate(doc));
  const base = readDocument(candidate), key = cellKey(base.rows[1]!, base.columns[1]!);
  documentTypes(candidate).cells.set(key, { f: '=1+2', v: 3, t: 2 });
  const vector = Y.encodeStateVector(doc), update = Y.encodeStateAsUpdate(candidate, vector);
  const pending = sync.commitAtomic({ operationId: 'reconnect-operation', baseVersion: 'a'.repeat(64), update });
  Y.applyUpdate(server, update); documentTypes(server).meta.set('structureEpoch', 1);
  const result = { data: toBase64(Y.encodeStateAsUpdate(server, vector)), version: 'b'.repeat(64), epoch: 1 };
  const remoteKey = cellKey(base.rows[2]!, base.columns[2]!); documentTypes(server).cells.set(remoteKey, { v: 'Later remote value' });
  const created = new Promise<FakeSocket>(resolve => { FakeSocket.onCreate = resolve; });
  socket.close(1006); const reconnected = await created; FakeSocket.onCreate = undefined; reconnected.open();
  reconnected.receive({ type: 'sync', data: toBase64(Y.encodeStateAsUpdate(server, Y.encodeStateVector(doc))),
    stateVector: toBase64(Y.encodeStateVector(server)), version: 'c'.repeat(64), epoch: 1 });
  assert.equal(states.at(-1)?.historyGeneration, 1);
  assert.equal(sync.currentVersion, 'c'.repeat(64));
  reply(Response.json(result)); await pending;
  assert.equal(sync.currentVersion, 'c'.repeat(64)); assert.equal(sync.isSaved, true);
  assert.equal(documentTypes(doc).cells.get(key)?.f, '=1+2');
  assert.equal(documentTypes(doc).cells.get(remoteKey)?.v, 'Later remote value');
  assert.equal(undo.undoStack.length, 0);
  assert.equal(reconnected.messages.some(message => message.type === 'update'), false);
  assert.equal(states.at(-1)?.historyGeneration, 1);
  server.destroy(); candidate.destroy();
});

test('an HTTP-first atomic response still enters history exactly once before its duplicate echo', async context => {
  const { doc, sync, socket, states } = setup(context);
  const server = serverDocument(); completeSync(socket, doc, server);
  const undo = new Y.UndoManager(documentTypes(doc).cells, { trackedOrigins: new Set([LocalEditOrigin]), captureTimeout: 0 });
  context.after(() => undo.destroy());
  const candidate = new Y.Doc(); Y.applyUpdate(candidate, Y.encodeStateAsUpdate(doc));
  const base = readDocument(candidate), key = cellKey(base.rows[1]!, base.columns[1]!);
  documentTypes(candidate).cells.set(key, { f: '=2+3', v: 5, t: 2 });
  const vector = Y.encodeStateVector(doc), update = Y.encodeStateAsUpdate(candidate, vector);
  Y.applyUpdate(server, update); documentTypes(server).meta.set('structureEpoch', 1);
  const result = { data: toBase64(Y.encodeStateAsUpdate(server, vector)), version: 'b'.repeat(64), epoch: 1, operationId: 'http-first' };
  install(context, 'fetch', async () => Response.json(result));
  await sync.commitAtomic({ operationId: 'http-first', baseVersion: 'a'.repeat(64), update });
  assert.equal(undo.undoStack.length, 1); assert.equal(sync.isSaved, true);
  socket.receive({ type: 'update', ...result });
  assert.equal(undo.undoStack.length, 1); assert.equal(sync.currentVersion, 'b'.repeat(64));
  assert.equal(states.at(-1)?.historyGeneration, 0);
  assert.equal(socket.messages.some(message => message.type === 'update'), false);
  server.destroy(); candidate.destroy();
});
