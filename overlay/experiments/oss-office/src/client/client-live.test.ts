import assert from 'node:assert/strict';
import test from 'node:test';
import { JSDOM } from 'jsdom';
import { Workbench, type EditorHandle } from './workbench.js';
import type { DocumentBootstrap, NodeItem, NodePage } from './workspace-api.js';

const reply = (body: unknown, status = 200) => new Response(JSON.stringify(body), { status, headers: { 'Content-Type': 'application/json' } });
const tick = () => new Promise<void>(resolve => setImmediate(resolve));
const user = { id: 'alice', username: 'alice', displayName: 'Alice' };
const space = { id: 'personal', name: '个人空间', type: 'personal', role: 'owner', canCreate: true };
const file = (name: string, id = name): NodeItem => ({ id, name, kind: 'doc', documentId: id, spaceId: space.id, parentId: null,
  updatedAt: '2026-11-28T00:00:00Z', role: 'owner', canRename: true, canDelete: true, canManage: true });

async function fixture(t: test.TestContext, options: { path?: string; editor?: EditorHandle; handler?: (path: string, init: RequestInit) => Response | Promise<Response> } = {}) {
  t.mock.timers.enable({ apis: ['setInterval'] });
  const dom = new JSDOM('<div id="app"></div>', { url: `http://office.test${options.path ?? '/'}` });
  const keys = ['window', 'document', 'location', 'history', 'navigator', 'HTMLElement', 'HTMLInputElement', 'Event', 'MouseEvent', 'FormData'];
  const previous = new Map(keys.map(key => [key, Object.getOwnPropertyDescriptor(globalThis, key)]));
  for (const key of keys) Object.defineProperty(globalThis, key, { configurable: true, value: Reflect.get(dom.window, key) });
  Object.defineProperty(dom.window.document, 'visibilityState', { configurable: true, value: 'visible' });
  Object.defineProperty(dom.window.HTMLDialogElement.prototype, 'showModal', { value(this: HTMLDialogElement) { this.open = true; } });
  Object.defineProperty(dom.window.HTMLDialogElement.prototype, 'close', { value(this: HTMLDialogElement) { this.open = false; this.dispatchEvent(new dom.window.Event('close')); } });
  let page: NodePage = { items: [file('原文档')], breadcrumbs: [], canCreate: true }, status = 200, offline = false;
  let access: DocumentBootstrap = { id: 'document', nodeId: 'node', kind: 'doc', title: '原标题', role: 'editor', schemaVersion: 1,
    user, spaceId: space.id, parentId: null, canRename: true, canManage: true, version: 'a'.repeat(64) };
  const calls: string[] = [];
  const fetcher = (async (input, init = {}) => {
    const path = String(input); calls.push(path);
    if (path === '/api/session') return reply({ authenticated: true, user, passwordAuthEnabled: true, gitlabOAuthEnabled: false });
    if (path === '/api/spaces') return reply({ spaces: [space] });
    if (path === '/api/nodes/suggest-name') return reply({ name: (JSON.parse(String(init.body)) as { name: string }).name });
    if (options.handler) return options.handler(path, init);
    if (offline) throw new TypeError('network offline');
    if (status !== 200) return reply({ error: { code: 'NOT_FOUND', message: '文件已不可访问。' } }, status);
    return reply(path.startsWith('/poc/api/documents/') ? access : page);
  }) as typeof fetch;
  const root = dom.window.document.querySelector<HTMLElement>('#app')!;
  const workbench = new Workbench(root, { fetcher, mountEditor: () => options.editor ?? { dispose() {}, canLeave: () => true } });
  t.after(() => { workbench.dispose(); dom.window.close(); for (const [key, descriptor] of previous) {
    if (descriptor) Object.defineProperty(globalThis, key, descriptor); else Reflect.deleteProperty(globalThis, key);
  } });
  await workbench.start(); calls.length = 0;
  async function poll() { t.mock.timers.tick(3000); await tick(); await tick(); }
  function visibility(value: 'visible' | 'hidden') {
    Object.defineProperty(document, 'visibilityState', { configurable: true, value }); document.dispatchEvent(new dom.window.Event('visibilitychange'));
  }
  return { dom, root, workbench, calls, poll, visibility,
    page: (next: NodePage) => { page = next; }, access: (next: Partial<DocumentBootstrap>) => { access = { ...access, ...next }; },
    status: (value: number) => { status = value; }, offline: (value: boolean) => { offline = value; } };
}

test('the foreground list refreshes every three seconds and preserves the search text and caret', async t => {
  const f = await fixture(t);
  const input = f.root.querySelector<HTMLInputElement>('[data-file-search]')!; input.value = '报告';
  input.dispatchEvent(new Event('input', { bubbles: true })); input.focus(); input.setSelectionRange(1, 2);
  f.page({ items: [file('报告一'), file('其他文件')], breadcrumbs: [], canCreate: true });
  t.mock.timers.tick(2999); await tick(); assert.equal(f.calls.length, 0);
  t.mock.timers.tick(1); await tick(); await tick();
  const updated = f.root.querySelector<HTMLInputElement>('[data-file-search]')!;
  assert.equal(updated.value, '报告'); assert.equal(document.activeElement, updated); assert.equal(updated.selectionStart, 1); assert.equal(updated.selectionEnd, 2);
  assert.match(f.root.querySelector('[data-part="rows"]')!.textContent!, /报告一/u);
  assert.doesNotMatch(f.root.querySelector('[data-part="rows"]')!.textContent!, /其他文件/u);
});

test('background list updates preserve open menus and dialogs until the next check after closing', async t => {
  const f = await fixture(t), menu = f.root.querySelector<HTMLDetailsElement>('.new-menu')!;
  menu.open = true; f.page({ items: [file('更新文档')], breadcrumbs: [], canCreate: true }); await f.poll();
  assert.equal(f.root.querySelector('.new-menu'), menu); assert.equal(menu.open, true); assert.match(f.root.textContent!, /原文档/u);
  menu.open = false; f.root.querySelector<HTMLButtonElement>('[data-action="create-folder"]')!.click(); await tick();
  const dialog = document.querySelector<HTMLDialogElement>('dialog')!, input = dialog.querySelector<HTMLInputElement>('[name="name"]')!;
  input.value = '还没提交的文件夹名'; await f.poll();
  assert.equal(document.querySelector('dialog'), dialog); assert.equal(input.value, '还没提交的文件夹名'); assert.match(f.root.textContent!, /原文档/u);
  dialog.close(); await f.poll(); assert.match(f.root.textContent!, /更新文档/u);
});

test('hidden tabs stop polling and returning to the foreground validates immediately', async t => {
  const f = await fixture(t); f.visibility('hidden'); await f.poll(); await f.poll(); assert.equal(f.calls.length, 0);
  f.page({ items: [file('恢复前台后的文档')], breadcrumbs: [], canCreate: true }); f.visibility('visible'); await tick(); await tick();
  assert.equal(f.calls.filter(path => path.startsWith('/api/nodes')).length, 1); assert.match(f.root.textContent!, /恢复前台后的文档/u);
});

test('a slow background request never overlaps and an old reply cannot replace a newly navigated folder', async t => {
  let first = true, release!: (response: Response) => void;
  const f = await fixture(t, { handler: path => {
    if (first) { first = false; return reply({ items: [file('旧目录')], breadcrumbs: [], canCreate: true }); }
    if (path.includes('parentId=new-folder')) return reply({ items: [file('新目录内容')], breadcrumbs: [{ id: 'new-folder', name: '新目录' }], canCreate: true });
    return new Promise<Response>(resolve => { release = resolve; });
  } });
  await f.poll(); await f.poll(); assert.equal(f.calls.filter(path => path.startsWith('/api/nodes')).length, 1);
  await f.workbench.navigate({ space: space.id, folder: 'new-folder' });
  release(reply({ items: [file('旧请求晚到')], breadcrumbs: [], canCreate: true })); await tick();
  assert.match(f.root.textContent!, /新目录内容/u); assert.doesNotMatch(f.root.textContent!, /旧请求晚到/u);
});

for (const status of [403, 404]) test(`a ${status} for the current folder clears stale actions and recovers after access returns`, async t => {
  const f = await fixture(t); f.status(status); await f.poll();
  assert.match(f.root.textContent!, /当前目录不可访问/u);
  assert.equal(f.root.querySelector('[data-action="import-office"]'), null); assert.equal(f.root.querySelector('.new-menu'), null);
  assert.equal(f.root.querySelector('[data-action="rename-node"]'), null); assert.equal(f.root.querySelector('.file-row'), null);
  f.status(200); f.page({ items: [file('权限恢复')], breadcrumbs: [], canCreate: false }); await f.poll();
  assert.match(f.root.textContent!, /权限恢复/u); assert.doesNotMatch(f.root.textContent!, /当前目录不可访问/u);
});

test('network interruption shows an unconfirmed state while retaining the old list, then clears it after recovery', async t => {
  const f = await fixture(t); f.offline(true); await f.poll();
  assert.match(f.root.querySelector('[data-part="live-status"]')!.textContent!, /无法确认/u); assert.match(f.root.textContent!, /原文档/u);
  assert.doesNotMatch(f.root.textContent!, /当前目录不可访问/u); f.offline(false); await f.poll();
  assert.equal(f.root.querySelector<HTMLElement>('[data-part="live-status"]')!.hidden, true);
});

test('an active document updates remote title, parent path and capabilities without remounting the editor', async t => {
  const checked: DocumentBootstrap[] = []; let disposed = 0;
  const editor: EditorHandle = { dispose: () => { disposed++; }, canLeave: () => true, revalidateAccess: access => { checked.push(access); } };
  const f = await fixture(t, { path: '/?document=document', editor });
  f.access({ title: '远端重命名', parentId: 'new-parent', role: 'viewer', canRename: false }); await f.poll();
  assert.equal(checked.length, 1); assert.equal(disposed, 0);
  assert.equal(f.root.querySelector('[data-part="document-title"]')!.textContent, '远端重命名');
  assert.equal(f.root.querySelector('.document-heading .role-badge')!.textContent, '只读');
  assert.equal(f.root.querySelector('[data-action="rename-current"]'), null);
  assert.match(f.root.querySelector<HTMLAnchorElement>('[aria-label="返回文件列表"]')!.href, /folder=new-parent/u);
});

test('a deleted or forbidden active document freezes the editor and retains its mounted draft', async t => {
  const blocked: string[] = []; let disposed = 0;
  const f = await fixture(t, { path: '/?document=document', editor: { dispose: () => { disposed++; }, canLeave: () => false,
    blockAccess: message => { blocked.push(message); } } });
  f.status(404); await f.poll(); assert.equal(blocked.length, 1); assert.equal(disposed, 0);
  assert.match(blocked[0]!, /草稿仍在本页/u);
  assert.equal(f.root.querySelector<HTMLButtonElement>('[data-action="rename-current"]')!.disabled, true);
  assert.equal(f.root.querySelector<HTMLButtonElement>('[data-action="share-current"]')!.disabled, true);
  assert.ok(f.root.querySelector('[data-part="editor-host"]'));
});

test('a stale metadata response rejected by the editor cannot roll back a newly saved title', async t => {
  const f = await fixture(t, { path: '/?document=document', editor: { dispose() {}, canLeave: () => true, accessState: () => 'new-version',
    revalidateAccess: () => false } });
  f.root.querySelector('[data-part="document-title"]')!.textContent = '自己刚修改的标题';
  f.access({ title: '旧标题' }); await f.poll();
  assert.equal(f.root.querySelector('[data-part="document-title"]')!.textContent, '自己刚修改的标题');
});
