import assert from 'node:assert/strict';
import test from 'node:test';
import { JSDOM } from 'jsdom';
import { createNativeOfficeModel, type NativeOfficeKind, type NativeOfficeModel } from '../shared/office-model.js';
import { NativeSession, type NativeContent } from './native-session.js';
import { PresentationSession } from './presentation-session.js';
import { Workbench } from './workbench.js';
import { jsonBody, requestJson, type DocumentBootstrap } from './workspace-api.js';

const reply = (body: unknown, status = 200) => new Response(JSON.stringify(body), { status, headers: { 'Content-Type': 'application/json' } });
const tick = () => new Promise<void>(resolve => setImmediate(resolve));
const version = (revision: number) => revision.toString(16).padStart(64, '0');
const user = { id: 'alice', username: 'alice', displayName: 'Alice' };

class Session extends NativeSession {
  private document?: NativeOfficeModel;
  constructor(root: HTMLElement, bootstrap: DocumentBootstrap) { super(root, bootstrap, () => {}, bootstrap.kind as NativeOfficeKind); }
  protected async mountSnapshot(model: NativeOfficeModel) { this.document = structuredClone(model); }
  protected readSnapshot() { return structuredClone(this.document!); }
  protected releaseEditor() {}
  protected async exportNative() {}
  async importFile() {}
  open() { return this.ready; }
  save() { return this.flush(); }
  edit(text: string, capture = true) {
    if (this.document!.kind === 'doc') (this.document!.snapshot.body as Record<string, unknown>).dataStream = `${text}\r\n`;
    else this.document!.snapshot.slides = [{ id: text, elements: [] }];
    if (capture) this.capture();
  }
  text() {
    return this.document!.kind === 'doc' ? (this.document!.snapshot.body as Record<string, unknown>).dataStream
      : (this.document!.snapshot.slides as { id: string }[])[0]!.id;
  }
  title() { return this.document!.snapshot.title; }
}

function environment(t: test.TestContext) {
  const dom = new JSDOM('<div id="app"></div>', { url: 'http://office.test/' });
  const keys = ['window', 'document', 'location', 'history', 'HTMLElement', 'HTMLInputElement', 'Event', 'MouseEvent', 'confirm', 'fetch'];
  const previous = new Map(keys.map(key => [key, Object.getOwnPropertyDescriptor(globalThis, key)]));
  for (const key of keys) Object.defineProperty(globalThis, key, { configurable: true,
    value: key === 'confirm' ? () => false : Reflect.get(dom.window, key) });
  Object.defineProperty(dom.window.HTMLDialogElement.prototype, 'showModal', { value(this: HTMLDialogElement) { this.open = true; } });
  Object.defineProperty(dom.window.HTMLDialogElement.prototype, 'close', { value(this: HTMLDialogElement) {
    this.open = false; this.dispatchEvent(new dom.window.Event('close'));
  } });
  const owners: { dispose(): void }[] = [];
  t.after(() => { for (const owner of owners) owner.dispose(); dom.window.close(); for (const [key, descriptor] of previous) {
    if (descriptor) Object.defineProperty(globalThis, key, descriptor); else Reflect.deleteProperty(globalThis, key);
  } });
  return { dom, owners, root: dom.window.document.querySelector<HTMLElement>('#app')! };
}

async function fixture(t: test.TestContext, kind: NativeOfficeKind) {
  const env = environment(t);
  const bootstrap: DocumentBootstrap = { id: 'document', kind, title: '原标题', role: 'editor', schemaVersion: 1, user };
  let server: NativeContent = { kind, model: createNativeOfficeModel(kind, bootstrap.id, bootstrap.title), revision: 0, version: version(0) };
  const writes: { baseVersion: string; operationId: string; model: NativeOfficeModel }[] = [], calls: string[] = [];
  let failCanonical = false, saveError: 'conflict' | 'network' | undefined, renameStatus: number | undefined;
  function advance(model: NativeOfficeModel) {
    server = { kind, model: structuredClone(model), revision: server.revision + 1, version: version(server.revision + 1) };
  }
  const fetcher = (async (path, init) => {
    const method = init?.method ?? 'GET'; calls.push(method);
    if (method === 'PATCH') {
      assert.equal(env.root.querySelector<HTMLElement>('[data-native-part="canvas"]')!.inert, true, 'Freeze editor input while renaming.');
      if (renameStatus) return reply({ error: { code: renameStatus === 403 ? 'FORBIDDEN' : 'NOT_FOUND', message: '文件已删除或权限已撤销。' } }, renameStatus);
      const { name } = JSON.parse(String(init?.body)) as { name: string };
      if (name === '已占用') return reply({ error: { code: 'NAME_CONFLICT', message: '当前目录下已存在同名文件，请使用其他名称。' } }, 409);
      const model = structuredClone(server.model); model.snapshot.title = name.trim(); advance(model);
      return reply({ id: 'node', name: model.snapshot.title });
    }
    assert.equal(String(path), '/poc/api/documents/document/content');
    if (method === 'PUT') {
      const input = JSON.parse(String(init?.body)) as typeof writes[number]; writes.push(input);
      if (saveError === 'network') { saveError = undefined; throw new TypeError('network offline'); }
      if (saveError === 'conflict' || input.baseVersion !== server.version) return reply({ error: { code: 'DOCUMENT_CHANGED', message: '服务器版本已改变。' } }, 409);
      const model = structuredClone(input.model); model.snapshot.title = server.model.snapshot.title; advance(model);
    } else if (failCanonical) throw new TypeError('canonical snapshot unavailable');
    return reply(server);
  }) as typeof fetch;
  Object.defineProperty(globalThis, 'fetch', { configurable: true, value: fetcher });
  const session = new Session(env.root, bootstrap); env.owners.push(session); await session.open(); calls.length = 0;
  const rename = (name: string) => session.rename(async () => (await requestJson<{ name: string }>('/api/nodes/node', {
    method: 'PATCH', ...jsonBody({ name }),
  })).name);
  return { ...env, session, rename, calls, writes, get server() { return server; },
    failCanonical: () => { failCanonical = true; }, failSave: (error: typeof saveError) => { saveError = error; },
    rejectRename: (status: number) => { renameStatus = status; } };
}

for (const kind of ['doc', 'slide'] as const) {
  test(`${kind} rename flushes uncaptured edits and synchronizes the canonical version before the next save`, async t => {
    const f = await fixture(t, kind);
    f.session.edit('重命名前最后一次输入', false);
    assert.equal(await f.rename('  新标题  '), '新标题');
    assert.deepEqual(f.calls, ['PUT', 'PATCH', 'GET']);
    assert.equal(f.writes[0]!.baseVersion, version(0));
    assert.equal(f.server.revision, 2); assert.equal(f.session.title(), '新标题');
    assert.equal(f.session.text(), kind === 'doc' ? '重命名前最后一次输入\r\n' : '重命名前最后一次输入');
    assert.equal(f.session.canLeave(), true);
    f.session.edit('重命名后马上编辑'); await f.session.save();
    assert.equal(f.writes[1]!.baseVersion, version(2), 'The next save must use the version advanced by the server rename.');
    assert.equal(f.server.revision, 3); assert.equal(f.server.model.snapshot.title, '新标题');
    assert.equal(f.session.text(), kind === 'doc' ? '重命名后马上编辑\r\n' : '重命名后马上编辑');
    assert.equal(f.session.canLeave(), true);
    assert.equal(document.querySelector('[data-native-part="status"]')!.textContent, '已保存');
  });

  test(`${kind} rename conflict preserves the flushed draft and allows editing and a corrected retry`, async t => {
    const f = await fixture(t, kind); f.session.edit('冲突前的编辑');
    await assert.rejects(f.rename('已占用'), /已存在同名/u);
    assert.deepEqual(f.calls, ['PUT', 'PATCH']);
    assert.equal(f.session.title(), '原标题'); assert.equal(f.server.model.snapshot.title, '原标题');
    assert.equal(f.session.text(), kind === 'doc' ? '冲突前的编辑\r\n' : '冲突前的编辑');
    assert.equal(f.session.canLeave(), true); assert.equal(f.root.querySelector<HTMLElement>('[data-native-part="canvas"]')!.inert, false);
    f.session.edit('冲突后继续编辑'); await f.rename('没有冲突的新标题');
    assert.equal(f.session.text(), kind === 'doc' ? '冲突后继续编辑\r\n' : '冲突后继续编辑');
    f.session.edit('重试成功后编辑'); await f.session.save();
    assert.equal(f.writes.at(-1)!.baseVersion, version(3)); assert.equal(f.server.model.snapshot.title, '没有冲突的新标题');
  });

  test(`${kind} an unsuccessful draft save prevents the catalog rename and retains the local text`, async t => {
    const f = await fixture(t, kind); f.session.edit('不能丢失的草稿'); f.failSave('conflict');
    await assert.rejects(f.rename('不应重命名'), /服务器版本已改变/u);
    assert.deepEqual(f.calls, ['PUT']); assert.equal(f.server.revision, 0); assert.equal(f.server.model.snapshot.title, '原标题');
    assert.equal(f.session.text(), kind === 'doc' ? '不能丢失的草稿\r\n' : '不能丢失的草稿');
    assert.equal(f.session.canLeave(), false);
  });

  test(`${kind} a failed canonical read after renaming preserves the draft and blocks writes against the stale version`, async t => {
    const f = await fixture(t, kind); f.session.edit('改名前编辑'); f.failCanonical();
    await assert.rejects(f.rename('服务器已经改名'), /canonical snapshot unavailable/u);
    assert.deepEqual(f.calls, ['PUT', 'PATCH', 'GET']); assert.equal(f.server.model.snapshot.title, '服务器已经改名');
    assert.equal(f.session.text(), kind === 'doc' ? '改名前编辑\r\n' : '改名前编辑');
    assert.equal(f.root.querySelector<HTMLElement>('[data-native-part="canvas"]')!.inert, true);
    assert.match(document.querySelector('[role="alert"]')!.textContent!, /已重命名.*同步服务器版本/u);
    const writes = f.writes.length; f.session.edit('不应盲写'); await f.session.save(); assert.equal(f.writes.length, writes);
  });

  for (const status of [403, 404]) test(`${kind} a ${status} during rename retains the draft and disables further server writes`, async t => {
    const f = await fixture(t, kind); f.session.edit('权限变化前的编辑'); f.rejectRename(status);
    await assert.rejects(f.rename('不再可访问'), status === 403 ? /权限/u : /已删除/u);
    assert.deepEqual(f.calls, ['PUT', 'PATCH']); assert.equal(f.server.model.snapshot.title, '原标题');
    assert.equal(f.session.text(), kind === 'doc' ? '权限变化前的编辑\r\n' : '权限变化前的编辑');
    assert.equal(f.root.querySelector<HTMLElement>('[data-native-part="canvas"]')!.inert, true);
    assert.match(document.querySelector('[role="alert"]')!.textContent!, /草稿仍在本页/u);
    f.session.edit('不应继续保存'); await f.session.save();
    assert.deepEqual(f.calls, ['PUT', 'PATCH']);
  });
}

test('PPT rename reads the iframe snapshot before flushing edits not yet delivered by its change notification', async t => {
  const f = environment(t);
  let server: NativeContent = { kind: 'slide', model: createNativeOfficeModel('slide', 'presentation', '演示'), version: version(0), revision: 0 };
  let bridgeSnapshot = structuredClone(server.model.snapshot);
  const writes: { baseVersion: string; model: NativeOfficeModel }[] = [], bridgeCalls: string[] = [];
  const fetcher = (async (_path, init) => {
    if (init?.method === 'PUT') {
      const input = JSON.parse(String(init.body)); writes.push(input); assert.equal(input.baseVersion, server.version);
      server = { ...server, model: input.model, version: version(server.revision + 1), revision: server.revision + 1 };
    } else if (init?.method === 'PATCH') {
      server.model.snapshot.title = '新演示标题'; server = { ...server, version: version(server.revision + 1), revision: server.revision + 1 };
      return reply({ name: '新演示标题' });
    }
    return reply(server);
  }) as typeof fetch;
  Object.defineProperty(globalThis, 'fetch', { configurable: true, value: fetcher });
  class Presentation extends PresentationSession { open() { return this.ready; } save() { return this.flush(); } }
  const session = new Presentation(f.root, { id: 'presentation', kind: 'slide', title: '演示', role: 'editor', schemaVersion: 1, user }, () => {});
  f.owners.push(session);
  while (!document.querySelector('iframe')) await tick();
  const frame = document.querySelector<HTMLIFrameElement>('iframe')!;
  const token = new URLSearchParams(new URL(frame.src).hash.slice(1)).get('token')!;
  const emit = (data: Record<string, unknown>) => f.dom.window.dispatchEvent(new f.dom.window.MessageEvent('message', {
    origin: location.origin, source: frame.contentWindow, data: { channel: 'office-presentation-v1', token, ...data },
  }));
  frame.contentWindow!.postMessage = (message: unknown) => {
    const request = message as { type: string; id: string; snapshot?: NativeOfficeModel['snapshot'] }; bridgeCalls.push(request.type);
    if (request.type === 'load') bridgeSnapshot = structuredClone(request.snapshot!);
    queueMicrotask(() => emit({ id: request.id, type: 'result', snapshot: structuredClone(bridgeSnapshot) }));
  };
  emit({ type: 'ready' }); await session.open();
  bridgeSnapshot.slides = [{ id: '尚未触发change事件的编辑', elements: [] }];
  await session.rename(async () => (await requestJson<{ name: string }>('/api/nodes/node', { method: 'PATCH', ...jsonBody({ name: '新演示标题' }) })).name);
  assert.deepEqual(bridgeCalls, ['load', 'snapshot', 'load']); assert.equal(writes.length, 1);
  assert.deepEqual(server.model.snapshot.slides, [{ id: '尚未触发change事件的编辑', elements: [] }]);
  bridgeSnapshot.slides = [{ id: '重命名之后继续编辑', elements: [] }];
  emit({ type: 'changed', snapshot: structuredClone(bridgeSnapshot) }); await session.save();
  assert.equal(writes[1]!.baseVersion, version(2)); assert.equal(server.model.snapshot.title, '新演示标题');
  assert.deepEqual(server.model.snapshot.slides, [{ id: '重命名之后继续编辑', elements: [] }]);
});

test('a retryable network failure while saving postpones the rename and retries the original save operation', async t => {
  const f = await fixture(t, 'doc'); f.session.edit('离线草稿'); f.failSave('network');
  await assert.rejects(f.rename('网络恢复后改名'), /network offline/u);
  assert.deepEqual(f.calls, ['PUT']); assert.equal(f.session.canLeave(), false);
  await f.rename('网络恢复后改名');
  assert.equal(f.writes[0]!.operationId, f.writes[1]!.operationId);
  assert.equal(f.server.model.snapshot.title, '网络恢复后改名'); assert.equal(f.session.text(), '离线草稿\r\n');
  assert.equal(f.session.canLeave(), true);
});

test('Workbench delegates current-document renaming to the editor transaction and displays its canonical name', async t => {
  const f = environment(t); const calls: string[] = [];
  const fetcher = (async (path, init) => {
    if (String(path) === '/api/session') return reply({ authenticated: true, user, passwordAuthEnabled: true, gitlabOAuthEnabled: false });
    if (String(path) === '/api/spaces') return reply({ spaces: [{ id: 'personal', name: '个人空间', type: 'personal', role: 'owner', canCreate: true }] });
    if (String(path) === '/poc/api/documents/document') return reply({ id: 'document', kind: 'doc', title: '原标题', role: 'editor', schemaVersion: 1,
      user, nodeId: 'node', spaceId: 'personal', parentId: null, canRename: true });
    assert.equal(String(path), '/api/nodes/node'); assert.equal(init?.method, 'PATCH'); calls.push('PATCH');
    assert.deepEqual(JSON.parse(String(init?.body)), { name: '输入标题' });
    return reply({ id: 'node', name: '服务器规范标题' });
  }) as typeof fetch;
  const workbench = new Workbench(f.root, { fetcher, mountEditor: () => ({
    dispose() {}, canLeave: () => true,
    setTitle: () => { assert.fail('A native rename must synchronize its version rather than only set the title.'); },
    async rename(operation) { calls.push('flush'); const name = await operation(); assert.equal(name, '服务器规范标题'); calls.push('canonical'); return '当前服务器标题'; },
  }) });
  f.owners.push(workbench); await workbench.start(); await workbench.navigate({ document: 'document' });
  f.root.querySelector<HTMLButtonElement>('[data-action="rename-current"]')!.click(); await tick();
  const dialog = document.querySelector<HTMLDialogElement>('dialog')!;
  dialog.querySelector<HTMLInputElement>('[name="name"]')!.value = '  输入标题  ';
  dialog.querySelector('form')!.dispatchEvent(new Event('submit', { bubbles: true, cancelable: true })); await tick();
  assert.deepEqual(calls, ['flush', 'PATCH', 'canonical']); assert.equal(document.querySelector('dialog'), null);
  assert.equal(f.root.querySelector('[data-part="document-title"]')!.textContent, '当前服务器标题');
  assert.equal(f.root.querySelector('[data-part="document-crumb"]')!.textContent, '当前服务器标题');
  assert.equal(document.title, '当前服务器标题 · OfficeLab');
});
