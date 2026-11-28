import assert from 'node:assert/strict';
import test from 'node:test';
import { JSDOM } from 'jsdom';
import { createNativeOfficeModel, type NativeOfficeModel } from '../shared/office-model.js';
import { NativeSession, type NativeContent } from './native-session.js';
import type { DocumentBootstrap } from './workspace-api.js';

const bootstrap: DocumentBootstrap = { id: 'doc', kind: 'doc', title: '文字测试', role: 'editor', schemaVersion: 1,
  user: { id: 'alice', username: 'alice', displayName: 'Alice' } };
const reply = (body: unknown, status = 200) => new Response(JSON.stringify(body), { status, headers: { 'Content-Type': 'application/json' } });
const base = (): NativeContent => ({ kind: 'doc', model: createNativeOfficeModel('doc', 'doc', '文字测试'), version: 'a'.repeat(64), revision: 0 });

class Session extends NativeSession {
  private document?: NativeOfficeModel;
  constructor(root: HTMLElement, b = structuredClone(bootstrap)) { super(root, b, () => {}, 'doc'); }
  protected async mountSnapshot(model: NativeOfficeModel) { this.document = structuredClone(model); }
  protected readSnapshot() { return structuredClone(this.document!); }
  protected releaseEditor() {}
  protected async exportNative() {}
  async importFile() {}
  open() { return this.ready; }
  save() { return this.flush(); }
  edit(text: string) { (this.document!.snapshot.body as Record<string, unknown>).dataStream = `${text}\r\n`; this.capture(); }
  text() { return (this.document!.snapshot.body as Record<string, unknown>).dataStream; }
}

function environment(t: test.TestContext, fetcher: typeof fetch) {
  const dom = new JSDOM('<div id="app"></div>', { url: 'http://office.test/' });
  const keys = ['window', 'document', 'location', 'HTMLElement', 'HTMLInputElement', 'Event', 'confirm', 'fetch'];
  const previous = new Map(keys.map(key => [key, Object.getOwnPropertyDescriptor(globalThis, key)]));
  for (const key of keys) Object.defineProperty(globalThis, key, { configurable: true,
    value: key === 'fetch' ? fetcher : key === 'confirm' ? () => false : Reflect.get(dom.window, key) });
  const root = dom.window.document.querySelector<HTMLElement>('#app')!;
  let owner: Session | undefined;
  t.after(() => { owner?.dispose(); dom.window.close(); for (const [key, descriptor] of previous) {
    if (descriptor) Object.defineProperty(globalThis, key, descriptor); else Reflect.deleteProperty(globalThis, key);
  } });
  return (b?: DocumentBootstrap) => owner = new Session(root, b);
}

test('native save preserves edits typed while the first durable request is in flight', async t => {
  let server = base(), unblock: (() => void) | undefined;
  const requests: { baseVersion: string; model: NativeOfficeModel }[] = [];
  const newSession = environment(t, (async (_path, init) => {
    if (init?.method !== 'PUT') return reply(server);
    const input = JSON.parse(String(init.body)); requests.push(input);
    if (requests.length === 1) await new Promise<void>(resolve => unblock = resolve);
    assert.equal(input.baseVersion, server.version);
    server = { ...server, model: input.model, version: requests.length === 1 ? 'b'.repeat(64) : 'c'.repeat(64), revision: server.revision + 1 };
    return reply(server);
  }) as typeof fetch);
  const session = newSession(); await session.open();
  session.edit('第一版'); const saving = session.save();
  while (!unblock) await new Promise(resolve => setImmediate(resolve));
  session.edit('请求期间继续输入'); unblock(); await saving;
  assert.equal(requests.length, 2);
  assert.equal(requests[1]!.baseVersion, 'b'.repeat(64));
  assert.equal(session.text(), '请求期间继续输入\r\n');
  assert.equal((server.model.snapshot.body as Record<string, unknown>).dataStream, session.text());
  assert.equal(session.canLeave(), true);
});

test('a competing server version retains the local draft and blocks blind retry', async t => {
  let writes = 0;
  const newSession = environment(t, (async (_path, init) => {
    if (init?.method !== 'PUT') return reply(base());
    writes++; return reply({ error: { code: 'DOCUMENT_CHANGED', message: 'Other edit' } }, 409);
  }) as typeof fetch);
  const session = newSession(); await session.open(); session.edit('我的草稿');
  await assert.rejects(session.save(), /Other edit/u);
  assert.equal(session.text(), '我的草稿\r\n');
  assert.match(document.querySelector('[role="alert"]')!.textContent!, /其他成员/u);
  await assert.rejects(session.save(), /尚未保存/u);
  assert.equal(writes, 1);
  assert.equal(session.canLeave(), false);
});

test('network failure is retryable without changing the checked base version', async t => {
  let writes = 0;
  const newSession = environment(t, (async (_path, init) => {
    if (init?.method !== 'PUT') return reply(base());
    writes++; if (writes === 1) throw new TypeError('network offline');
    const input = JSON.parse(String(init.body)); assert.equal(input.baseVersion, base().version);
    return reply({ ...base(), model: input.model, version: 'b'.repeat(64), revision: 1 });
  }) as typeof fetch);
  const session = newSession(); await session.open(); session.edit('离线草稿');
  await assert.rejects(session.save(), /network offline/u);
  assert.equal(session.canLeave(), false); await session.save();
  assert.equal(writes, 2); assert.equal(session.canLeave(), true);
});

test('the Word shell contains file actions and no spreadsheet cell image controls', async t => {
  const newSession = environment(t, (async () => reply(base())) as typeof fetch);
  const session = newSession(); await session.open();
  assert.match(document.body.textContent!, /导入 DOCX/u);
  assert.doesNotMatch(document.body.textContent!, /单元格|浮动图片|粘贴图片时/u);
  assert.equal(document.querySelector('[data-part="image-mode"]'), null);
});

test('a lost save acknowledgement retries the same operation before sending newer edits', async t => {
  let server = base(), first: Record<string, unknown> | undefined;
  const operations: string[] = [];
  const newSession = environment(t, (async (_path, init) => {
    if (init?.method !== 'PUT') return reply(server);
    const input = JSON.parse(String(init.body)); operations.push(input.operationId);
    if (!first) {
      first = input; server = { ...server, model: input.model, version: 'b'.repeat(64), revision: 1 };
      throw new TypeError('acknowledgement lost');
    }
    if (operations.length === 2) {
      assert.deepEqual(input, first); return reply(server);
    }
    assert.equal(input.baseVersion, server.version);
    server = { ...server, model: input.model, version: 'c'.repeat(64), revision: 2 }; return reply(server);
  }) as typeof fetch);
  const session = newSession(); await session.open(); session.edit('已经持久化的一版');
  await assert.rejects(session.save(), /acknowledgement lost/u);
  session.edit('ACK 丢失期间继续输入'); await session.save();
  assert.equal(operations.length, 3); assert.equal(operations[0], operations[1]); assert.notEqual(operations[1], operations[2]);
  assert.equal((server.model.snapshot.body as Record<string, unknown>).dataStream, 'ACK 丢失期间继续输入\r\n');
  assert.equal(session.canLeave(), true);
});
