import assert from 'node:assert/strict';
import test from 'node:test';
import * as Y from 'yjs';
import { initializeDocument, readDocument } from '../shared/model.js';
import { RoomSync, toBase64, type SyncStatus } from './sync.js';

class Socket extends EventTarget {
  static OPEN = 1;
  static instances: Socket[] = [];
  readyState = 0;
  messages: { type: string; id?: string }[] = [];
  constructor(readonly url: URL) { super(); Socket.instances.push(this); }
  send(message: string) { this.messages.push(JSON.parse(message)); }
  open() { this.readyState = 1; this.dispatchEvent(new Event('open')); }
  receive(message: object) { this.dispatchEvent(new MessageEvent('message', { data: JSON.stringify(message) })); }
  close(code = 1000) { this.readyState = 3; this.dispatchEvent(Object.assign(new Event('close'), { code })); }
}

function fixture(t: test.TestContext) {
  const storage = new Map<string, string>(), states: SyncStatus[] = [];
  const replacements = { WebSocket: Socket, window: Object.assign(new EventTarget(), { location: { href: 'http://office.test/', origin: 'http://office.test' } }),
    localStorage: { getItem: (key: string) => storage.get(key) ?? null, setItem: (key: string, value: string) => storage.set(key, value), removeItem: (key: string) => storage.delete(key) } };
  const previous = new Map(Object.keys(replacements).map(key => [key, Object.getOwnPropertyDescriptor(globalThis, key)]));
  for (const [key, value] of Object.entries(replacements)) Object.defineProperty(globalThis, key, { configurable: true, value });
  Socket.instances = [];
  const doc = new Y.Doc(), server = new Y.Doc(); let id = 0;
  initializeDocument(server, '服务器表格', () => `id-${++id}`);
  const sync = new RoomSync(doc, '/poc/ws/document', 'editor', 'access-test', state => states.push(state));
  t.after(() => { sync.dispose(); doc.destroy(); server.destroy(); for (const [key, descriptor] of previous) {
    if (descriptor) Object.defineProperty(globalThis, key, descriptor); else Reflect.deleteProperty(globalThis, key);
  } });
  function handshake(socket: Socket) {
    socket.open(); socket.receive({ type: 'sync', data: toBase64(Y.encodeStateAsUpdate(server, Y.encodeStateVector(doc))),
      stateVector: toBase64(Y.encodeStateVector(server)), version: 'a'.repeat(64), epoch: 0 });
  }
  sync.start(); const socket = Socket.instances[0]!; handshake(socket);
  return { doc, server, sync, socket, states, storage, handshake };
}

test('metadata access loss preserves pending spreadsheet drafts and rejects old socket replies and further sends', t => {
  const f = fixture(t); f.doc.getMap('meta').set('name', '尚未确认的编辑');
  const draft = JSON.stringify({ document: readDocument(f.doc), editor: { pendingInputs: [{ value: '尚未按Enter的文字' }] } });
  f.sync.block('文件权限已撤销，请保留草稿。', draft);
  assert.equal(f.sync.isTerminal, true); assert.equal(f.sync.isSaved, false); assert.equal(f.socket.readyState, 3);
  assert.equal(f.states.at(-1)!.pending, 1); assert.equal(f.states.at(-1)!.recovery, draft);
  assert.equal(f.storage.get('access-test:recovery'), draft);
  const before = readDocument(f.doc).name, sent = f.socket.messages.length;
  f.server.getMap('meta').set('name', '旧连接晚到的覆盖'); f.socket.receive({ type: 'update', data: toBase64(Y.encodeStateAsUpdate(f.server)) });
  assert.equal(readDocument(f.doc).name, before);
  f.doc.getMap('meta').set('name', '阻塞后不能上传'); assert.equal(f.socket.messages.length, sent);
  f.sync.start(); assert.equal(Socket.instances.length, 1, 'A revoked editor must not reconnect or retry sending its stale draft.');
});

test('a clean spreadsheet role downgrade replaces the old connection and never uploads viewer updates', t => {
  const f = fixture(t); assert.equal(f.sync.isSaved, true);
  f.sync.setRole('viewer'); assert.equal(f.socket.readyState, 3); assert.equal(f.sync.isReady, false);
  const viewer = Socket.instances[1]!; f.handshake(viewer); assert.equal(f.sync.isReady, true);
  f.server.getMap('meta').set('name', '其他成员的新标题'); viewer.receive({ type: 'update', data: toBase64(Y.encodeStateAsUpdate(f.server)), version: 'b'.repeat(64) });
  assert.equal(readDocument(f.doc).name, '其他成员的新标题');
  const sent = viewer.messages.length; f.doc.getMap('meta').set('name', '只读本地变化');
  assert.equal(viewer.messages.length, sent); assert.equal(f.states.at(-1)!.pending, 0);
  const count = Socket.instances.length; f.sync.setRole('viewer'); assert.equal(Socket.instances.length, count);
});

test('a role change with pending edits must preserve the existing draft instead of silently switching connections', t => {
  const f = fixture(t); f.doc.getMap('meta').set('name', '还未确认');
  assert.throws(() => f.sync.setRole('viewer'), /未确认编辑/u);
  assert.equal(Socket.instances.length, 1); assert.equal(f.socket.readyState, 1); assert.equal(f.states.at(-1)!.pending, 1);
  f.sync.block('权限变化，已停止上传。');
  assert.match(f.storage.get('access-test:recovery')!, /还未确认/u);
  f.sync.setRole('editor'); assert.equal(Socket.instances.length, 1);
});
