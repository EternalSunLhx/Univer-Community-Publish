import assert from 'node:assert/strict';
import test from 'node:test';
import { JSDOM } from 'jsdom';
import { createNativeOfficeModel, type NativeOfficeModel } from '../shared/office-model.js';
import { PresentationSession } from './presentation-session.js';
import type { DocumentBootstrap } from './workspace-api.js';
import type { NativeContent } from './native-session.js';

const CHANNEL = 'office-presentation-v1';
const reply = (body: unknown) => new Response(JSON.stringify(body), { headers: { 'Content-Type': 'application/json' } });
const tick = () => new Promise<void>(resolve => setImmediate(resolve));
class Session extends PresentationSession {
  open() { return this.ready; }
  save() { return this.flush(); }
  snapshot() { return this.readSnapshot(); }
  exportFile() { return this.exportNative(); }
}

async function environment(t: test.TestContext, options: { viewer?: boolean; importError?: string; revokeDuringExport?: boolean } = {}) {
  const dom = new JSDOM('<div id="app"></div>', { url: 'http://office.test/' });
  const keys = ['window', 'document', 'location', 'HTMLElement', 'HTMLInputElement', 'Event', 'MessageEvent', 'confirm', 'fetch'];
  const previous = new Map(keys.map(key => [key, Object.getOwnPropertyDescriptor(globalThis, key)]));
  const bootstrap: DocumentBootstrap = { id: 'presentation', kind: 'slide', title: '演示', schemaVersion: 1,
    user: { id: 'alice', username: 'alice', displayName: 'Alice' }, role: options.viewer ? 'viewer' : 'editor' };
  let server: NativeContent = { kind: 'slide', model: createNativeOfficeModel('slide', bootstrap.id, bootstrap.title), version: 'a'.repeat(64), revision: 0 };
  const writes: NativeOfficeModel[] = [];
  const bridgeCalls: { type: string; readOnly?: boolean }[] = [];
  let validations = 0;
  let canRead = true, accessChecks = 0;
  const fetcher = (async (url, init) => {
    if (String(url) === '/poc/api/documents/presentation') {
      accessChecks++;
      return canRead ? reply(bootstrap) : new Response(JSON.stringify({ error: { code: 'FORBIDDEN' } }), { status: 403 });
    }
    if (String(url).endsWith('/validate-pptx')) { validations++; return reply({ valid: true }); }
    if (init?.method === 'PUT') {
      const input = JSON.parse(String(init.body)); writes.push(input.model);
      server = { ...server, model: input.model, version: 'b'.repeat(64), revision: server.revision + 1 };
    }
    return reply(server);
  }) as typeof fetch;
  for (const key of keys) Object.defineProperty(globalThis, key, { configurable: true,
    value: key === 'fetch' ? fetcher : key === 'confirm' ? () => false : Reflect.get(dom.window, key) });
  const session = new Session(dom.window.document.querySelector<HTMLElement>('#app')!, bootstrap, () => {});
  t.after(() => { session.dispose(); dom.window.close(); for (const [key, descriptor] of previous) {
    if (descriptor) Object.defineProperty(globalThis, key, descriptor); else Reflect.deleteProperty(globalThis, key);
  } });
  while (!document.querySelector('iframe')) await tick();
  const frame = document.querySelector<HTMLIFrameElement>('iframe')!;
  const token = new URLSearchParams(new URL(frame.src).hash.slice(1)).get('token')!;
  const emit = (data: Record<string, unknown>, overrides: { origin?: string; source?: Window } = {}) => {
    dom.window.dispatchEvent(new dom.window.MessageEvent('message', { origin: overrides.origin ?? location.origin,
      source: overrides.source ?? frame.contentWindow, data: { channel: CHANNEL, token, ...data } }));
  };
  frame.contentWindow!.postMessage = (message: unknown) => {
    const request = message as { type: string; id: string; readOnly?: boolean; snapshot?: NativeOfficeModel['snapshot'] };
    bridgeCalls.push(request);
    queueMicrotask(() => {
      if (request.type === 'load') emit({ id: request.id, type: 'result', snapshot: request.snapshot });
      else if (request.type === 'import') emit({ id: request.id, type: 'result', error: options.importError ?? '无法解析此 PPTX。' });
      else if (request.type === 'export') {
        if (options.revokeDuringExport) canRead = false;
        emit({ id: request.id, type: 'result', bytes: new ArrayBuffer(3) });
      }
      else emit({ id: request.id, type: 'result', snapshot: server.model.snapshot });
    });
  };
  emit({ type: 'ready' }); await session.open();
  return { session, emit, writes, bridgeCalls, frame, dom, validations: () => validations,
    revoke: () => { canRead = false; }, accessChecks: () => accessChecks };
}

test('presentation messages require the current frame, exact origin and token before durable saving', async t => {
  const { session, emit, writes, dom } = await environment(t);
  const changed = structuredClone(session.snapshot().snapshot);
  changed.slides = [{ id: 'changed-slide', elements: [] }];
  emit({ type: 'changed', snapshot: changed }, { origin: 'https://untrusted.test' });
  emit({ type: 'changed', snapshot: changed }, { source: dom.window as unknown as Window });
  emit({ type: 'changed', token: 'wrong-token', snapshot: changed });
  await session.save(); assert.equal(writes.length, 0);
  emit({ type: 'changed', snapshot: changed });
  const unloading = new dom.window.Event('beforeunload', { cancelable: true }); dom.window.dispatchEvent(unloading);
  assert.equal(unloading.defaultPrevented, true);
  await session.save(); assert.equal(writes.length, 1);
  assert.deepEqual(writes[0]!.snapshot.slides, changed.slides);
  assert.equal(session.canLeave(), true);
});

test('a failed PPTX conversion preserves the old model and never writes an empty replacement', async t => {
  const { session, writes, bridgeCalls, validations } = await environment(t, { importError: '无效的演示文稿。' });
  const before = session.snapshot();
  await assert.rejects(session.importFile(new File(['invalid OOXML'], '失败.pptx'), { confirmReplace: false }), /无效的演示文稿/u);
  assert.deepEqual(session.snapshot(), before);
  assert.equal(validations(), 1);
  assert.equal(bridgeCalls.filter(call => call.type === 'import').length, 1);
  assert.equal(writes.length, 0);
  assert.equal(session.canLeave(), true);
});

test('readonly presentations request a viewer and reject import before validation or conversion', async t => {
  const { session, emit, writes, bridgeCalls, validations } = await environment(t, { viewer: true });
  assert.equal(bridgeCalls.find(call => call.type === 'load')?.readOnly, true);
  await assert.rejects(session.importFile(new File(['pptx'], '演示.pptx'), { confirmReplace: false }), /没有导入/u);
  const changed = structuredClone(session.snapshot().snapshot);
  changed.slides = [{ id: 'forged-viewer-edit', elements: [] }];
  emit({ type: 'changed', snapshot: changed }); await session.save();
  assert.equal(validations(), 0); assert.equal(writes.length, 0);
  assert.equal(bridgeCalls.some(call => call.type === 'import'), false);
  assert.doesNotMatch(document.body.textContent!, /单元格|浮动图片|粘贴图片时/u);
});

test('the mounted presentation closes its host File menu on iframe pointer and Escape', async t => {
  const { frame, dom } = await environment(t);
  const menu = document.querySelector<HTMLDetailsElement>('.editor-menu')!;
  menu.open = true;
  frame.contentDocument!.dispatchEvent(new dom.window.Event('pointerdown', { bubbles: true }));
  assert.equal(menu.open, false);
  menu.open = true;
  frame.contentDocument!.dispatchEvent(new dom.window.KeyboardEvent('keydown', { key: 'Escape', bubbles: true }));
  assert.equal(menu.open, false);
});

test('a revoked viewer cannot export a cached unchanged presentation', async t => {
  const { session, revoke, bridgeCalls, accessChecks } = await environment(t, { viewer: true });
  revoke();
  await assert.rejects(session.exportFile(), /权限/u);
  assert.equal(accessChecks(), 1);
  assert.equal(bridgeCalls.some(call => call.type === 'export'), false);
});

test('access revoked during local PPTX conversion prevents the download', async t => {
  const { session, bridgeCalls, accessChecks } = await environment(t, { revokeDuringExport: true });
  await assert.rejects(session.exportFile(), /权限/u);
  assert.equal(bridgeCalls.filter(call => call.type === 'export').length, 1);
  assert.equal(accessChecks(), 2);
});
