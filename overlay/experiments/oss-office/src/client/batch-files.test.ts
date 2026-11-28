import assert from 'node:assert/strict';
import test from 'node:test';
import { JSDOM } from 'jsdom';
import { Workbench } from './workbench.js';
import { MAX_BATCH_ITEMS, type BatchMutationResult } from '../shared/batch-operation.js';
import type { NodeItem, NodePage } from './workspace-api.js';

const json = (body: unknown, status = 200) => new Response(JSON.stringify(body), { status, headers: { 'Content-Type': 'application/json' } });
const tick = () => new Promise<void>(resolve => setImmediate(resolve));
const settle = async () => { await tick(); await tick(); await tick(); };
const node = (id: string, kind: NodeItem['kind'] = 'doc', canDelete = true): NodeItem => ({ id, name: `项目 ${id}`, kind, spaceId: 'personal', parentId: null,
  ...(kind === 'folder' ? {} : { documentId: `document-${id}` }), updatedAt: '2026-11-28T00:00:00Z', role: canDelete ? 'owner' : 'viewer',
  canDelete, canRename: canDelete, canManage: canDelete });
interface Call { path: string; method: string; body?: unknown }

async function fixture(t: test.TestContext, options: { path?: string; items?: NodeItem[];
  handler?: (call: Call) => Response | Promise<Response> | undefined } = {}) {
  t.mock.timers.enable({ apis: ['setInterval'] });
  const dom = new JSDOM('<div id="app"></div>', { url: `http://office.test${options.path ?? '/'}` });
  const keys = ['window', 'document', 'location', 'history', 'navigator', 'HTMLElement', 'HTMLInputElement', 'Event', 'MouseEvent', 'FormData'];
  const previous = new Map(keys.map(key => [key, Object.getOwnPropertyDescriptor(globalThis, key)]));
  for (const key of keys) Object.defineProperty(globalThis, key, { configurable: true, value: Reflect.get(dom.window, key) });
  Object.defineProperty(document, 'visibilityState', { configurable: true, value: 'visible' });
  Object.defineProperty(dom.window.HTMLDialogElement.prototype, 'showModal', { value(this: HTMLDialogElement) { this.open = true; } });
  Object.defineProperty(dom.window.HTMLDialogElement.prototype, 'close', { value(this: HTMLDialogElement) { this.open = false; this.dispatchEvent(new dom.window.Event('close')); } });
  let page: NodePage = { items: options.items ?? [node('a'), node('b', 'sheet'), node('readonly', 'doc', false)], breadcrumbs: [], canCreate: true };
  const calls: Call[] = [], confirmations: string[] = []; let accepted = true;
  dom.window.confirm = message => { confirmations.push(message ?? ''); return accepted; };
  const fetcher = (async (input, init = {}) => {
    const call: Call = { path: String(input), method: init.method ?? 'GET', ...(init.body ? { body: JSON.parse(String(init.body)) } : {}) }; calls.push(call);
    if (call.path === '/api/session') return json({ authenticated: true, passwordAuthEnabled: true, user: { id: 'alice', username: 'alice', displayName: 'Alice' } });
    if (call.path === '/api/spaces') return json({ spaces: [{ id: 'personal', name: '个人', type: 'personal', role: 'owner', canCreate: true }] });
    const custom = options.handler?.(call); if (custom) return custom;
    if (call.path === '/api/nodes/suggest-name') return json({ name: (call.body as { name: string }).name });
    if (call.path === '/api/nodes/batch-trash') {
      const ids = (call.body as { nodeIds: string[] }).nodeIds;
      page = { ...page, items: page.items.filter(item => !ids.includes(item.id)) };
      return json({ results: ids.map(id => ({ id, status: 'deleted' })), deleted: ids.length, covered: 0, failed: 0 });
    }
    return json(call.path === '/api/shared' ? { items: page.items } : page);
  }) as typeof fetch;
  const root = document.querySelector<HTMLElement>('#app')!, workbench = new Workbench(root, { fetcher });
  t.after(() => { workbench.dispose(); dom.window.close(); for (const [key, descriptor] of previous) {
    if (descriptor) Object.defineProperty(globalThis, key, descriptor); else Reflect.deleteProperty(globalThis, key);
  } });
  await workbench.start(); calls.length = 0;
  const select = (id: string) => root.querySelector<HTMLInputElement>(`[data-file-select="${id}"]`)!;
  const selected = () => [...root.querySelectorAll<HTMLInputElement>('[data-file-select]:checked')].map(input => input.dataset.fileSelect!);
  const all = () => root.querySelector<HTMLInputElement>('[data-file-select-all]')!;
  const button = (action: string) => root.querySelector<HTMLButtonElement>(`[data-action="${action}"]`)!;
  const search = (value: string) => { const input = root.querySelector<HTMLInputElement>('[data-file-search]')!; input.value = value; input.dispatchEvent(new Event('input', { bubbles: true })); };
  const batches = () => calls.filter(call => call.path === '/api/nodes/batch-trash');
  return { dom, root, workbench, calls, confirmations, select, selected, all, button, search, batches,
    accept: (value: boolean) => { accepted = value; }, setPage: (value: NodePage) => { page = value; },
    poll: async () => { t.mock.timers.tick(3000); await settle(); } };
}

test('mixed Office files and folders use one confirmed batch request and never select read-only rows', async t => {
  const f = await fixture(t, { items: [node('folder', 'folder'), node('sheet', 'sheet'), node('doc'), node('slide', 'slide'), node('readonly', 'doc', false)] });
  assert.equal(f.select('readonly').disabled, true); f.select('readonly').click(); assert.deepEqual(f.selected(), []);
  f.all().click(); assert.deepEqual(f.selected(), ['folder', 'sheet', 'doc', 'slide']); assert.equal(f.all().checked, true); assert.equal(f.all().indeterminate, false);
  assert.match(f.root.querySelector('[data-part="selected-count"]')!.textContent!, /4/u);
  f.button('batch-trash').click(); await settle();
  assert.equal(f.batches().length, 1); assert.deepEqual(f.batches()[0].body, { nodeIds: ['folder', 'sheet', 'doc', 'slide'] });
  assert.equal(f.confirmations.length, 1); assert.match(f.confirmations[0], /4 个.*文件夹.*子项目.*回收站恢复/u);
  assert.equal(f.calls.some(call => call.method === 'DELETE'), false); assert.deepEqual(f.selected(), []);
  assert.equal(f.root.querySelectorAll('.file-row').length, 1); assert.match(f.root.querySelector('[data-part="batch-result"]')!.textContent!, /移入回收站 4 项.*失败 0 项/u);
});

test('cancelling the single confirmation preserves selection without any mutation or extra refresh', async t => {
  const f = await fixture(t); f.select('a').click(); f.accept(false); f.button('batch-trash').click(); await settle();
  assert.deepEqual(f.selected(), ['a']); assert.equal(f.calls.length, 0); assert.equal(f.confirmations.length, 1);
  f.button('clear-selection').click(); assert.deepEqual(f.selected(), []); assert.equal(f.all().indeterminate, false);
  assert.equal(f.root.querySelector<HTMLElement>('[data-part="batch-actions"]')!.hidden, true);
});

test('selection updates keep checkbox focus and accessible names while a partial selection is indeterminate', async t => {
  const f = await fixture(t), checkbox = f.select('a'); checkbox.focus(); checkbox.click();
  assert.equal(document.activeElement, checkbox); assert.equal(f.select('a'), checkbox); assert.equal(f.all().indeterminate, true);
  assert.equal(checkbox.getAttribute('aria-label'), '选择项目 a'); assert.match(f.all().getAttribute('aria-label')!, /当前显示.*可删除/u);
  f.all().click(); assert.deepEqual(f.selected(), ['a', 'b']); assert.equal(f.all().checked, true); f.all().click(); assert.deepEqual(f.selected(), []);
  f.select('readonly').checked = true; f.select('readonly').dispatchEvent(new Event('change', { bubbles: true })); assert.deepEqual(f.selected(), []);
});

test('search only selects visible matches and permanently drops hidden selections', async t => {
  const f = await fixture(t); f.all().click(); f.search('项目 a'); assert.deepEqual(f.selected(), ['a']);
  f.search(''); assert.deepEqual(f.selected(), ['a']);
  f.button('clear-selection').click(); f.search('项目 b'); f.all().click(); assert.deepEqual(f.selected(), ['b']);
  f.button('batch-trash').click(); await settle(); assert.deepEqual(f.batches()[0].body, { nodeIds: ['b'] });
});

test('foreground refresh preserves only selections that still exist and remain deletable', async t => {
  const f = await fixture(t, { items: [node('a'), node('b'), node('c')] }); f.all().click();
  f.setPage({ items: [node('a'), node('b', 'doc', false), node('new')], breadcrumbs: [], canCreate: true }); await f.poll();
  assert.deepEqual(f.selected(), ['a']); assert.equal(f.select('b').disabled, true); assert.equal(f.select('new').checked, false);
  f.button('batch-trash').click(); await settle(); assert.deepEqual(f.batches()[0].body, { nodeIds: ['a'] });
});

test('select all and individual changes never exceed the shared 500 item limit', async t => {
  const f = await fixture(t, { items: Array.from({ length: MAX_BATCH_ITEMS + 2 }, (_, index) => node(String(index))) });
  f.all().click(); assert.equal(f.selected().length, MAX_BATCH_ITEMS); assert.equal(f.all().indeterminate, true);
  f.select(String(MAX_BATCH_ITEMS)).click(); assert.equal(f.selected().length, MAX_BATCH_ITEMS); assert.equal(f.select(String(MAX_BATCH_ITEMS)).checked, false);
  assert.match(f.root.querySelector('[data-part="toast"]')!.textContent!, /最多选择 500 项/u);
  f.all().click(); assert.equal(f.selected().length, 0);
});

test('partial results remove confirmed successes, keep failed selections and preserve safe reasons across polls', async t => {
  const response: BatchMutationResult = { results: [{ id: 'folder', status: 'deleted' }, { id: 'child', status: 'covered' },
    { id: 'failed', status: 'failed', code: 'FORBIDDEN', message: '<img src=x> secret=do-not-display' }], deleted: 1, covered: 1, failed: 1 };
  const f = await fixture(t, { items: [node('folder', 'folder'), node('child'), { ...node('failed'), name: '失败 <文件>' }],
    handler: call => call.path === '/api/nodes/batch-trash' ? json(response) : undefined });
  f.all().click(); f.setPage({ items: [{ ...node('failed'), name: '失败 <文件>' }], breadcrumbs: [], canCreate: true }); f.button('batch-trash').click(); await settle();
  assert.deepEqual(f.selected(), ['failed']);
  const result = () => f.root.querySelector('[data-part="batch-result"]')!;
  assert.match(result().textContent!, /移入回收站 1 项.*包含 1 项.*失败 1 项/u); assert.match(result().textContent!, /失败 <文件>.*权限/u);
  assert.equal(result().querySelector('img'), null); assert.doesNotMatch(result().textContent!, /secret|do-not-display/u);
  await f.poll(); assert.match(result().textContent!, /失败 1 项/u); assert.deepEqual(f.selected(), ['failed']);
});

test('shared items may include a selected ancestor and descendant, and send their IDs to the same batch API', async t => {
  const f = await fixture(t, { path: '/?view=shared', items: [node('parent', 'folder'), { ...node('descendant'), parentId: 'parent', spaceId: 'team' }] });
  f.all().click(); f.button('batch-trash').click(); await settle();
  assert.deepEqual(f.batches()[0].body, { nodeIds: ['parent', 'descendant'] }); assert.ok(f.calls.some(call => call.path === '/api/shared'));
});

test('a network failure refreshes actual state and retains only still-visible retryable selections', async t => {
  let f!: Awaited<ReturnType<typeof fixture>>;
  f = await fixture(t, { handler: call => {
    if (call.path !== '/api/nodes/batch-trash') return undefined;
    f.setPage({ items: [node('b')], breadcrumbs: [], canCreate: true }); return Promise.reject(new TypeError('private transport error'));
  } });
  f.all().click(); f.button('batch-trash').click(); await settle();
  assert.deepEqual(f.selected(), ['b']); assert.equal(f.root.querySelector('[data-file-select="a"]'), null);
  assert.match(f.root.querySelector('[data-part="batch-result"]')!.textContent!, /尚未确认.*确认后重试/u);
  assert.doesNotMatch(f.root.textContent!, /private transport error/u); assert.ok(f.calls.some(call => call.path.startsWith('/api/nodes?')));
});

test('an incomplete or unrelated result cannot announce success or discard the requested selection', async t => {
  const f = await fixture(t, { handler: call => call.path === '/api/nodes/batch-trash'
    ? json({ results: [{ id: 'other-id', status: 'deleted' }], deleted: 1, covered: 0, failed: 0 }) : undefined });
  f.select('a').click(); f.button('batch-trash').click(); await settle();
  assert.deepEqual(f.selected(), ['a']); const message = f.root.querySelector('[data-part="batch-result"]')!.textContent!;
  assert.match(message, /尚未确认/u); assert.doesNotMatch(message, /已移入回收站/u);
});

test('a pending batch blocks duplicate submission, navigation, new/import actions and browser unload', async t => {
  let release!: (response: Response) => void;
  const f = await fixture(t, { handler: call => call.path === '/api/nodes/batch-trash' ? new Promise<Response>(resolve => { release = resolve; }) : undefined });
  f.select('a').click(); f.button('batch-trash').click(); await settle();
  assert.equal(f.select('a').disabled, true); assert.equal(f.button('create-doc').disabled, true); assert.equal(f.button('import-office').disabled, true);
  f.button('batch-trash').click(); await f.workbench.navigate({ folder: 'other', space: 'personal' });
  f.button('create-doc').dispatchEvent(new MouseEvent('click', { bubbles: true, cancelable: true }));
  const input = f.root.querySelector<HTMLInputElement>('[data-office-import]')!;
  Object.defineProperty(input, 'files', { configurable: true, value: [new f.dom.window.File(['x'], 'test.docx')] }); input.dispatchEvent(new Event('change', { bubbles: true }));
  const unload = new Event('beforeunload', { cancelable: true }); window.dispatchEvent(unload); assert.equal(unload.defaultPrevented, true);
  history.pushState(null, '', '/?space=personal&folder=other'); window.dispatchEvent(new Event('popstate'));
  assert.equal(new URL(location.href).searchParams.get('folder'), null); await f.poll();
  assert.equal(f.batches().length, 1); assert.equal(f.calls.some(call => call.path === '/api/documents' || call.path === '/api/nodes/suggest-name'), false);
  assert.equal(f.calls.some(call => call.path.includes('parentId=other')), false);
  release(json({ results: [{ id: 'a', status: 'deleted' }], deleted: 1, covered: 0, failed: 0 })); await settle();
  assert.equal(f.root.querySelector('.workspace-app')!.hasAttribute('data-batch-busy'), false); assert.equal(f.button('create-doc').disabled, false);
});

test('an old list response cannot resurrect a file after its batch succeeds', async t => {
  let deferList = false, release!: (response: Response) => void;
  const f = await fixture(t, { handler: call => call.path.startsWith('/api/nodes?') && deferList
    ? new Promise<Response>(resolve => { deferList = false; release = resolve; }) : undefined });
  f.select('a').click(); deferList = true; await f.poll();
  f.button('batch-trash').click(); await settle(); assert.equal(f.root.querySelector('[data-file-select="a"]'), null);
  release(json({ items: [node('a'), node('b')], breadcrumbs: [], canCreate: true })); await settle();
  assert.equal(f.root.querySelector('[data-file-select="a"]'), null); assert.deepEqual(f.selected(), []);
});

test('dispose and a different view ignore a late batch success and its feedback', async t => {
  let release!: (response: Response) => void;
  const f = await fixture(t, { handler: call => call.path === '/api/nodes/batch-trash' ? new Promise<Response>(resolve => { release = resolve; }) : undefined });
  f.select('a').click(); f.button('batch-trash').click(); await settle(); f.workbench.dispose(); f.root.innerHTML = '<p>另一个页面</p>';
  release(json({ results: [{ id: 'a', status: 'deleted' }], deleted: 1, covered: 0, failed: 0 })); await settle();
  assert.equal(f.root.textContent, '另一个页面');
});

test('navigation and loss of directory access clear selection without reselecting recovered files', async t => {
  let forbidden = false;
  const f = await fixture(t, { handler: call => forbidden && call.path.startsWith('/api/nodes?') ? json({}, 403) : undefined });
  f.select('a').click(); await f.workbench.navigate({ space: 'personal', folder: 'other' }); assert.deepEqual(f.selected(), []);
  f.select('a').click(); forbidden = true; await f.poll(); assert.equal(f.root.querySelector('[data-file-select]'), null);
  forbidden = false; await f.poll(); assert.deepEqual(f.selected(), []); assert.equal(f.root.querySelector<HTMLElement>('[data-part="batch-actions"]')!.hidden, true);
});
