import assert from 'node:assert/strict';
import test from 'node:test';
import { JSDOM } from 'jsdom';
import { createNativeOfficeModel, type NativeOfficeKind, type NativeOfficeModel } from '../shared/office-model.js';
import { NativeSession, type NativeContent } from './native-session.js';
import { PresentationSession } from './presentation-session.js';
import type { DocumentBootstrap } from './workspace-api.js';

const tick = () => new Promise<void>(resolve => setImmediate(resolve));
const version = (value: number) => value.toString(16).padStart(64, '0');
const reply = (body: unknown, status = 200) => new Response(JSON.stringify(body), { status, headers: { 'Content-Type': 'application/json' } });
const user = { id: 'alice', username: 'alice', displayName: 'Alice' };
function deferred<T>() { let resolve!: (value: T) => void; const promise = new Promise<T>(done => { resolve = done; }); return { promise, resolve }; }

function environment(t: test.TestContext) {
  const dom = new JSDOM('<div id="app"></div>', { url: 'http://office.test/' });
  Object.defineProperty(dom.window.document, 'visibilityState', { configurable: true, value: 'visible' });
  const keys = ['window', 'document', 'location', 'history', 'HTMLElement', 'HTMLInputElement', 'Event', 'MouseEvent', 'confirm', 'fetch'];
  const previous = new Map(keys.map(key => [key, Object.getOwnPropertyDescriptor(globalThis, key)]));
  for (const key of keys) Object.defineProperty(globalThis, key, { configurable: true, value: key === 'confirm' ? () => false : Reflect.get(dom.window, key) });
  const owners: { dispose(): void }[] = [];
  t.after(() => { for (const owner of owners) owner.dispose(); dom.window.close(); for (const [key, descriptor] of previous) {
    if (descriptor) Object.defineProperty(globalThis, key, descriptor); else Reflect.deleteProperty(globalThis, key);
  } });
  return { dom, owners, root: dom.window.document.querySelector<HTMLElement>('#app')! };
}

class Session extends NativeSession {
  private snapshot?: NativeOfficeModel;
  mounts = 0; exports = 0;
  constructor(root: HTMLElement, bootstrap: DocumentBootstrap) { super(root, bootstrap, () => {}, bootstrap.kind as NativeOfficeKind); }
  protected async mountSnapshot(model: NativeOfficeModel) { this.mounts++; this.snapshot = structuredClone(model); }
  protected readSnapshot() { return structuredClone(this.snapshot!); }
  protected releaseEditor() {}
  protected async exportNative() { this.exports++; }
  async importFile() {}
  open() { return this.ready; }
  save() { return this.flush(); }
  pollNow() { return (this as unknown as { pollServer(): Promise<void> }).pollServer(); }
  get currentVersion() { return this.version; }
  get writable() { return this.editable; }
  get title() { return this.snapshot!.snapshot.title; }
  text() { return this.snapshot!.kind === 'doc' ? String((this.snapshot!.snapshot.body as Record<string, unknown>).dataStream)
    : String((this.snapshot!.snapshot.slides as { id: string }[])[0]!.id); }
  edit(text: string) {
    if (this.snapshot!.kind === 'doc') this.snapshot!.snapshot.body = { dataStream: text + '\r\n', paragraphs: [{ startIndex: text.length }], sectionBreaks: [{ startIndex: text.length + 1 }] };
    else this.snapshot!.snapshot.slides = [{ id: text, elements: [] }];
    this.capture();
  }
}

async function fixture(t: test.TestContext, kind: NativeOfficeKind) {
  const env = environment(t), bootstrap: DocumentBootstrap = { id: 'document', kind, title: 'Original', role: 'editor', schemaVersion: 1, user };
  let server: NativeContent = { kind, model: createNativeOfficeModel(kind, bootstrap.id, bootstrap.title), version: version(0), revision: 0 };
  let held: { entered: ReturnType<typeof deferred<void>>; response: ReturnType<typeof deferred<Response>> } | undefined;
  const writes: { baseVersion: string; model: NativeOfficeModel }[] = [];
  function advance(model: NativeOfficeModel) { server = { kind, model: structuredClone(model), revision: server.revision + 1, version: version(server.revision + 1) }; }
  const fetcher = (async (_path, init) => {
    if (init?.method === 'PUT') {
      const input = JSON.parse(String(init.body)) as typeof writes[number]; writes.push(input);
      if (input.baseVersion !== server.version) return reply({ error: { code: 'DOCUMENT_CHANGED', message: 'Stale CAS' } }, 409);
      advance(input.model); return reply(server);
    }
    if (held) { const current = held; held = undefined; current.entered.resolve(); return current.response.promise; }
    return reply(server);
  }) as typeof fetch;
  Object.defineProperty(globalThis, 'fetch', { configurable: true, value: fetcher });
  const session = new Session(env.root, bootstrap); env.owners.push(session); await session.open();
  const metadata = (): DocumentBootstrap => ({ ...bootstrap, version: server.version, title: String(server.model.snapshot.title) });
  return { ...env, session, bootstrap, writes, metadata,
    get server() { return server; },
    holdRead() { const next = { entered: deferred<void>(), response: deferred<Response>() }; held = next; return next; },
    async rename(title: string) { return session.rename(async () => { const model = structuredClone(server.model); model.snapshot.title = title; advance(model); return title; }); },
    externalChange(text: string) { const model = structuredClone(server.model); if (kind === 'doc') model.snapshot.body = { dataStream: text + '\r\n' };
      else model.snapshot.slides = [{ id: text, elements: [] }]; advance(model); },
  };
}

for (const kind of ['doc', 'slide'] as const) {
  test(`${kind}: a content poll begun before an own rename cannot roll back the new title or CAS version`, async t => {
    const f = await fixture(t, kind), stale = structuredClone(f.server), hold = f.holdRead();
    const polling = f.session.pollNow(); await hold.entered.promise;
    await f.rename('Renamed'); assert.equal(f.session.currentVersion, version(1));
    hold.response.resolve(reply(stale)); await polling;
    assert.equal(f.session.currentVersion, version(1)); assert.equal(f.session.title, 'Renamed');
    f.session.edit('Edit after rename'); await f.session.save();
    assert.equal(f.writes[0]!.baseVersion, version(1)); assert.equal(f.server.model.snapshot.title, 'Renamed');
  });

  test(`${kind}: a successful content response arriving after access is blocked cannot replace the frozen editor`, async t => {
    const f = await fixture(t, kind); f.externalChange('Remote revision that was read before deletion');
    const hold = f.holdRead(), polling = f.session.pollNow(); await hold.entered.promise;
    const mounts = f.session.mounts, text = f.session.text(); f.session.blockAccess('Deleted while reading');
    hold.response.resolve(reply(f.server)); await polling;
    assert.equal(f.session.mounts, mounts); assert.equal(f.session.text(), text); assert.equal(f.session.currentVersion, version(0));
    assert.equal(f.session.writable, false); assert.equal(f.root.querySelector<HTMLElement>('[data-native-part="canvas"]')!.inert, true);
  });

  test(`${kind}: dirty downgrade keeps local content and remains blocked even when an older editor role reappears`, async t => {
    const f = await fixture(t, kind); f.session.edit('Unsaved draft'); const draft = f.session.text();
    await f.session.revalidateAccess({ ...f.metadata(), role: 'viewer' }, f.session.accessState());
    assert.equal(f.session.text(), draft); assert.equal(f.session.currentVersion, version(0));
    assert.equal(f.session.writable, false); assert.equal(f.session.canLeave(), false);
    await f.session.revalidateAccess({ ...f.metadata(), role: 'editor' }, f.session.accessState());
    assert.equal(f.session.text(), draft); assert.equal(f.session.writable, false);
    await assert.rejects(f.session.save(), /草稿|未保存/u); assert.equal(f.writes.length, 0);
  });

  test(`${kind}: a clean downgrade keeps reading and export while disabling edits`, async t => {
    const f = await fixture(t, kind), text = f.session.text();
    await f.session.revalidateAccess({ ...f.metadata(), role: 'viewer' }, f.session.accessState());
    assert.equal(f.session.text(), text); assert.equal(f.session.writable, false);
    assert.equal(f.root.querySelector<HTMLElement>('[data-native-part="canvas"]')!.inert, false);
    f.root.querySelector<HTMLButtonElement>('[data-native-action="export"]')!.click(); await tick(); await tick();
    assert.equal(f.session.exports, 1); assert.equal(f.writes.length, 0);
  });

  test(`${kind}: a bootstrap read begun before an own save cannot misclassify its later local draft as a remote conflict`, async t => {
    const f = await fixture(t, kind), oldAccess = f.metadata(), requestState = f.session.accessState();
    f.session.edit('Acknowledged own save'); await f.session.save();
    f.session.edit('Next unsaved local edit'); const draft = f.session.text();
    assert.equal(await f.session.revalidateAccess(oldAccess, requestState), false);
    assert.equal(f.session.text(), draft); assert.equal(f.session.writable, true);
    await f.session.save(); assert.equal(f.writes[1]!.baseVersion, version(1)); assert.equal(f.session.currentVersion, version(2));
  });
}

test('PPT access blocking preserves active iframe input not yet reported by a changed message and downloads that complete draft', async t => {
  const f = environment(t), bootstrap: DocumentBootstrap = { id: 'presentation', kind: 'slide', title: 'Presentation', role: 'editor', schemaVersion: 1, user };
  const server: NativeContent = { kind: 'slide', model: createNativeOfficeModel('slide', bootstrap.id, bootstrap.title), version: version(0), revision: 0 };
  let bridgeSnapshot = structuredClone(server.model.snapshot); const calls: string[] = [], writes: string[] = [], downloads: Blob[] = [];
  Object.defineProperty(globalThis, 'fetch', { configurable: true, value: (async (_path: unknown, init?: RequestInit) => {
    if (init?.method === 'PUT') writes.push(String(init.body)); return reply(server);
  }) as typeof fetch });
  const createObjectURL = URL.createObjectURL, revokeObjectURL = URL.revokeObjectURL;
  const schedule = globalThis.setTimeout;
  globalThis.setTimeout = ((...args: Parameters<typeof schedule>) => { const handle = schedule(...args); if (args[1] === 60_000) handle.unref(); return handle; }) as typeof schedule;
  URL.createObjectURL = blob => { downloads.push(blob as Blob); return 'blob:local-draft'; }; URL.revokeObjectURL = () => {};
  f.dom.window.HTMLAnchorElement.prototype.click = () => {};
  t.after(() => { URL.createObjectURL = createObjectURL; URL.revokeObjectURL = revokeObjectURL; globalThis.setTimeout = schedule; });
  class Presentation extends PresentationSession { open() { return this.ready; } }
  const session = new Presentation(f.root, bootstrap, () => {}); f.owners.push(session);
  while (!document.querySelector('iframe')) await tick(); const frame = document.querySelector<HTMLIFrameElement>('iframe')!;
  const token = new URLSearchParams(new URL(frame.src).hash.slice(1)).get('token')!;
  const emit = (value: Record<string, unknown>) => f.dom.window.dispatchEvent(new f.dom.window.MessageEvent('message', {
    origin: location.origin, source: frame.contentWindow, data: { channel: 'office-presentation-v1', token, ...value },
  }));
  frame.contentWindow!.postMessage = (message: unknown) => {
    const request = message as { type: string; id: string; snapshot?: NativeOfficeModel['snapshot'] }; calls.push(request.type);
    if (request.type === 'load') bridgeSnapshot = structuredClone(request.snapshot!);
    queueMicrotask(() => emit({ type: 'result', id: request.id, snapshot: structuredClone(bridgeSnapshot) }));
  };
  emit({ type: 'ready' }); await session.open();
  bridgeSnapshot.slides = [{ id: 'Active unreported iframe text', elements: [] }];
  session.blockAccess('Parent deleted'); await tick(); await tick();
  assert.equal(f.root.querySelector<HTMLElement>('[data-native-part="canvas"]')!.inert, true);
  assert.equal(session.canLeave(), false, 'Unreported active iframe input must still trigger the unsaved-draft leave guard.');
  const unloading = new f.dom.window.Event('beforeunload', { cancelable: true }); f.dom.window.dispatchEvent(unloading);
  assert.equal(unloading.defaultPrevented, true, 'Browser refresh and close must retain the same protection as workspace navigation.');
  f.root.querySelector<HTMLButtonElement>('[data-native-action="draft"]')!.click(); await tick(); await tick();
  assert.ok(calls.includes('snapshot')); assert.equal(downloads.length, 1);
  const draft = JSON.parse(await downloads[0]!.text()) as NativeOfficeModel;
  assert.deepEqual(draft.snapshot.slides, [{ id: 'Active unreported iframe text', elements: [] }]); assert.equal(writes.length, 0);
});
