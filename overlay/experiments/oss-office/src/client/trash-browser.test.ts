import assert from 'node:assert/strict';
import test from 'node:test';
import { JSDOM } from 'jsdom';
import { TrashBrowser, type TrashItem } from './trash-browser.js';
import { Workbench } from './workbench.js';
import { MAX_BATCH_ITEMS } from '../shared/batch-operation.js';

const json = (body: unknown, status = 200) => new Response(JSON.stringify(body), { status, headers: { 'Content-Type': 'application/json' } });
const tick = () => new Promise<void>(resolve => setImmediate(resolve));
const settle = async () => { await tick(); await tick(); await tick(); };
const item = (id = 'record', removable = true): TrashItem => ({ id, root: { name: `文件 <${id}>` }, nodeCount: 2,
  trashedAt: '2026-11-28T00:00:00Z', capabilities: { restore: true, removePermanently: removable } });
const batchResult = (ids: string[], outcomes: Record<string, 'deleted' | 'covered' | 'failed'> = {}) => {
  const results = ids.map(id => ({ id, status: outcomes[id] ?? 'deleted' }));
  return { results, deleted: results.filter(result => result.status === 'deleted').length,
    covered: results.filter(result => result.status === 'covered').length, failed: results.filter(result => result.status === 'failed').length };
};
interface Call { path: string; method: string; body?: unknown }
interface Policy { retentionDays: number; canManage: boolean; defaultRetentionDays: number }

function browser(t: test.TestContext, path = '/') {
  const dom = new JSDOM('<div id="app"></div>', { url: `http://office.test${path}` });
  const keys = ['window', 'document', 'location', 'history', 'navigator', 'HTMLElement', 'HTMLInputElement', 'Event', 'MouseEvent', 'FormData'];
  const previous = new Map(keys.map(key => [key, Object.getOwnPropertyDescriptor(globalThis, key)]));
  const cleanups: (() => void)[] = [];
  for (const key of keys) Object.defineProperty(globalThis, key, { configurable: true, value: Reflect.get(dom.window, key) });
  Object.defineProperty(document, 'visibilityState', { configurable: true, value: 'visible' });
  t.after(() => { for (const cleanup of cleanups) cleanup(); dom.window.close(); for (const [key, descriptor] of previous) {
    if (descriptor) Object.defineProperty(globalThis, key, descriptor); else Reflect.deleteProperty(globalThis, key);
  } });
  return { dom, root: document.querySelector<HTMLElement>('#app')!, cleanup: (action: () => void) => cleanups.push(action) };
}

async function fixture(t: test.TestContext, options: { owner?: boolean; items?: TrashItem[]; canManage?: boolean;
  handler?: (call: Call) => Response | Promise<Response> | undefined } = {}) {
  const { root, dom, cleanup } = browser(t), calls: Call[] = [], notices: string[] = [], confirmations: string[] = [];
  let records = options.items ?? [item()], accepted = true;
  const policy: Policy = { retentionDays: 0, canManage: options.canManage ?? true, defaultRetentionDays: 30 };
  const fetcher = (async (input, init = {}) => {
    const call: Call = { path: String(input), method: init.method ?? 'GET', ...(init.body ? { body: JSON.parse(String(init.body)) } : {}) }; calls.push(call);
    const custom = options.handler?.(call); if (custom) return custom;
    const url = new URL(call.path, 'http://office.test');
    if (url.pathname.endsWith('/trash-policy')) {
      if (call.method === 'PUT') policy.retentionDays = (call.body as { retentionDays: number }).retentionDays;
      return json({ ...policy });
    }
    if (url.pathname.endsWith('/trash/batch-delete')) {
      const ids = (call.body as { batchIds: string[] }).batchIds;
      records = records.filter(record => !ids.includes(record.id)); return json(batchResult(ids));
    }
    if (call.path.startsWith('/api/trash-batches/')) {
      records = records.filter(record => !call.path.includes(`/${encodeURIComponent(record.id)}`)); return new Response(null, { status: 204 });
    }
    if (call.method === 'DELETE') {
      const removable = records.filter(record => record.capabilities.removePermanently).length;
      records = records.filter(record => !record.capabilities.removePermanently);
      return json({ removed: removable, blocked: records.length });
    }
    const offset = Number(url.searchParams.get('cursor') || 0), limit = Number(url.searchParams.get('limit') || 50);
    return json({ items: records.slice(offset, offset + limit), nextCursor: offset + limit < records.length ? String(offset + limit) : null });
  }) as typeof fetch;
  const view = new TrashBrowser(root, 'space/id', '设计团队', { owner: options.owner ?? true, fetcher,
    notify: message => notices.push(message), confirm: message => { confirmations.push(message); return accepted; } });
  cleanup(() => view.dispose()); await view.start();
  const button = (action: string) => root.querySelector<HTMLButtonElement>(`[data-trash-action="${action}"]`)!;
  const input = (part: string) => root.querySelector<HTMLInputElement>(`[data-trash-part="${part}"]`)!;
  const checkbox = (id: string) => [...root.querySelectorAll<HTMLInputElement>('[data-trash-select]')].find(input => input.dataset.batch === id)!;
  const choose = (id: string, checked = true) => { const field = checkbox(id); field.checked = checked; field.dispatchEvent(new Event('change', { bubbles: true })); };
  const selectLoaded = (checked = true) => { const field = root.querySelector<HTMLInputElement>('[data-trash-select-loaded]')!;
    field.checked = checked; field.dispatchEvent(new Event('change', { bubbles: true })); };
  const selectedIds = () => [...root.querySelectorAll<HTMLInputElement>('[data-trash-select]:checked')].map(input => input.dataset.batch!);
  const submit = () => root.querySelector('form')!.dispatchEvent(new Event('submit', { bubbles: true, cancelable: true }));
  const enable = (days = '30') => { input('enabled').checked = true; input('enabled').dispatchEvent(new Event('change', { bubbles: true }));
    input('days').value = days; input('days').dispatchEvent(new Event('input', { bubbles: true })); };
  return { root, dom, view, calls, notices, confirmations, button, input, checkbox, choose, selectLoaded, selectedIds, submit, enable,
    accept: (value: boolean) => { accepted = value; }, policy, setItems: (value: TrashItem[]) => { records = value; } };
}

test('upgrade leaves automatic deletion disabled and offers 30 days without saving it', async t => {
  const f = await fixture(t);
  assert.equal(f.input('enabled').checked, false); assert.equal(f.input('days').disabled, true); assert.equal(f.input('days').value, '30');
  assert.equal(f.calls.filter(call => call.method !== 'GET').length, 0);
  assert.match(f.root.textContent!, /下次启动执行/u); assert.match(f.root.textContent!, /无法恢复/u);
  assert.equal(f.root.querySelector('record'), null); assert.match(f.root.textContent!, /文件 <record>/u);
});

for (const options of [{ owner: false, canManage: true }, { owner: true, canManage: false }]) {
  test(`destructive controls require both ownership and current server permission ${JSON.stringify(options)}`, async t => {
    const f = await fixture(t, options);
    assert.equal(f.root.querySelector('[data-trash-action="delete"]'), null); assert.equal(f.root.querySelector('[data-trash-action="empty"]'), null);
    assert.equal(f.root.querySelector('form'), null); assert.equal(f.button('restore').disabled, false);
    assert.equal(f.root.querySelector('[data-trash-select]'), null); assert.equal(f.root.querySelector('[data-trash-select-loaded]'), null);
    assert.equal(f.root.querySelector('[data-trash-action="batch-delete"]'), null);
    f.button('restore').click(); await settle();
    assert.equal(f.calls.filter(call => call.method === 'POST').length, 1);
    assert.equal(f.calls.filter(call => call.method === 'DELETE' || call.method === 'PUT').length, 0);
  });
}

test('single permanent deletion requires an irreversible confirmation and deletes only the selected batch', async t => {
  const f = await fixture(t, { items: [item('one'), item('two')] });
  f.accept(false); f.button('delete').click(); await settle(); assert.equal(f.calls.some(call => call.method === 'DELETE'), false);
  assert.match(f.confirmations[0], /文件 <one>.*不可恢复/u);
  f.accept(true); f.button('delete').click(); await settle();
  assert.deepEqual(f.calls.filter(call => call.method === 'DELETE').map(call => call.path), ['/api/trash-batches/one']);
  assert.equal(f.root.querySelectorAll('.trash-row').length, 1); assert.match(f.root.textContent!, /文件 <two>/u);
});

test('emptying uses the entire current space and accurately reports blocked batches beyond the loaded page', async t => {
  const records = Array.from({ length: 102 }, (_, index) => item(String(index), index !== 101));
  const f = await fixture(t, { items: records });
  assert.equal(f.root.querySelectorAll('.trash-row').length, 100); assert.match(f.root.textContent!, /已加载 100 条.*更多/u);
  f.button('empty').click(); await settle();
  assert.match(f.confirmations[0], /设计团队.*当前空间.*尚未加载.*不可恢复/u);
  assert.deepEqual(f.calls.filter(call => call.method === 'DELETE').map(call => call.path), ['/api/spaces/space%2Fid/trash']);
  assert.match(f.notices[0], /101 条.*仍有 1 条/u); assert.doesNotMatch(f.notices[0], /已清空/u);
  assert.equal(f.root.querySelectorAll('.trash-row').length, 1); assert.equal(f.button('delete').disabled, true);
});

test('load more crosses the first page and background refresh keeps every loaded page', async t => {
  const f = await fixture(t, { items: Array.from({ length: 105 }, (_, index) => item(String(index))) });
  f.button('more').click(); await settle(); assert.equal(f.root.querySelectorAll('.trash-row').length, 105);
  assert.equal(f.root.querySelector('[data-trash-action="more"]'), null); assert.match(f.root.textContent!, /共 105 条/u);
  f.setItems(Array.from({ length: 106 }, (_, index) => item(`new-${index}`))); f.calls.length = 0; await f.view.refresh();
  assert.equal(f.root.querySelectorAll('.trash-row').length, 106);
  assert.equal(f.calls.filter(call => call.path.includes('cursor=100')).length, 1); assert.match(f.root.textContent!, /new-105/u);
});

test('enabling a policy explicitly saves days after confirmation; disabling explicitly writes zero', async t => {
  const f = await fixture(t); f.enable('45'); f.accept(false); f.submit(); await settle();
  assert.equal(f.calls.some(call => call.method === 'PUT'), false); assert.equal(f.input('days').value, '45');
  f.accept(true); f.submit(); await settle();
  assert.match(f.confirmations.at(-1)!, /45 天.*现有.*下次启动.*不可恢复/u);
  assert.deepEqual(f.calls.filter(call => call.method === 'PUT').map(call => call.body), [{ retentionDays: 45 }]);
  assert.match(f.notices.at(-1)!, /后续定时任务或下次启动/u);
  f.input('enabled').checked = false; f.input('enabled').dispatchEvent(new Event('change', { bubbles: true })); f.submit(); await settle();
  assert.deepEqual(f.calls.filter(call => call.method === 'PUT').at(-1)!.body, { retentionDays: 0 });
});

test('invalid enabled retention values never reach the API', async t => {
  const f = await fixture(t);
  for (const days of ['0', '-1', '1.5', '3651', '']) {
    f.enable(days); f.submit(); await settle(); assert.match(f.root.querySelector('[role="alert"]')!.textContent!, /1–3650/u);
  }
  assert.equal(f.calls.some(call => call.method === 'PUT'), false); assert.equal(f.confirmations.length, 0);
  for (const days of ['1', '3650']) { f.enable(days); f.submit(); await settle(); assert.equal(f.policy.retentionDays, Number(days)); }
});

test('automatic refresh preserves unsaved retention inputs and focus, including a remote policy update', async t => {
  const f = await fixture(t); f.enable('90'); f.input('days').focus(); const original = f.input('days');
  await f.view.refresh(); assert.equal(f.input('days'), original); assert.equal(document.activeElement, original); assert.equal(original.value, '90');
  f.policy.retentionDays = 60; await f.view.refresh();
  assert.equal(f.input('days').value, '90'); assert.equal(f.input('enabled').checked, true); assert.equal(document.activeElement, f.input('days'));
  assert.match(f.root.textContent!, /尚未保存/u); assert.equal(f.calls.some(call => call.method === 'PUT'), false);
  f.view.setOwner(false); assert.equal(f.root.querySelector('form'), null); assert.equal(f.root.querySelector('[data-trash-action="delete"]'), null);
});

test('a policy-read failure hides permanent operations while retaining permitted restore', async t => {
  const f = await fixture(t, { handler: call => call.path.endsWith('trash-policy') ? json({ error: { message: 'offline' } }, 503) : undefined });
  assert.match(f.root.textContent!, /设置暂时无法读取/u); assert.equal(f.root.querySelector('[data-trash-action="empty"]'), null);
  assert.equal(f.root.querySelector('[data-trash-action="delete"]'), null); assert.equal(f.button('restore').disabled, false);
});

test('loss of list access clears old actions and recovers on the next successful refresh', async t => {
  let denied = false;
  const f = await fixture(t, { handler: call => denied && call.path.includes('trash?') ? json({}, 403) : undefined });
  denied = true; await assert.rejects(f.view.refresh()); assert.equal(f.root.querySelector('.trash-row'), null);
  assert.equal(f.root.querySelector('[data-trash-action="empty"]'), null); assert.match(f.root.textContent!, /当前空间不可访问/u);
  denied = false; await f.view.refresh(); assert.equal(f.root.querySelectorAll('.trash-row').length, 1); assert.ok(f.button('empty'));
});

test('pending permanent deletion cannot be double-submitted and server denial preserves the record', async t => {
  let release!: (response: Response) => void;
  const f = await fixture(t, { handler: call => call.method === 'DELETE' ? new Promise<Response>(resolve => { release = resolve; }) : undefined });
  f.button('delete').click(); f.button('delete').click(); await settle();
  assert.equal(f.calls.filter(call => call.method === 'DELETE').length, 1); assert.equal(f.button('empty').disabled, true);
  release(json({}, 403)); await settle(); assert.equal(f.root.querySelectorAll('.trash-row').length, 1);
  assert.match(f.root.querySelector('[role="alert"]')!.textContent!, /没有执行此操作的权限/u); assert.equal(f.notices.length, 0);
});

test('a completed policy request cannot alter a different view after disposal', async t => {
  let release!: (response: Response) => void;
  const f = await fixture(t, { handler: call => call.method === 'PUT' ? new Promise<Response>(resolve => { release = resolve; }) : undefined });
  f.enable('30'); f.submit(); await settle(); f.view.dispose(); f.root.innerHTML = '<p>另一个空间</p>';
  release(json({ retentionDays: 30, canManage: true, defaultRetentionDays: 30 })); await settle();
  assert.equal(f.root.textContent, '另一个空间'); assert.equal(f.notices.length, 0);
});

test('selection excludes protected batches, spans loaded pages, and never implicitly selects unloaded batches', async t => {
  const f = await fixture(t, { items: Array.from({ length: 105 }, (_, index) => item(String(index), index !== 0)) });
  assert.equal(f.checkbox('0').disabled, true); assert.equal(f.button('batch-delete').disabled, true);
  assert.match(f.root.textContent!, /最多 500 条.*未加载的记录不会自动选中/u);
  f.selectLoaded(); assert.equal(f.selectedIds().length, 99); assert.equal(f.selectedIds().includes('0'), false);
  assert.equal(f.root.querySelector<HTMLInputElement>('[data-trash-select-loaded]')!.checked, true);
  f.button('more').click(); await settle(); assert.equal(f.selectedIds().length, 99);
  assert.equal(f.checkbox('104').checked, false);
  assert.equal(f.root.querySelector<HTMLInputElement>('[data-trash-select-loaded]')!.indeterminate, true);
  f.choose('104'); assert.equal(f.selectedIds().length, 100);
  f.selectLoaded(); assert.equal(f.selectedIds().length, 104);
  f.button('clear-selection').click(); assert.deepEqual(f.selectedIds(), []);
  assert.equal(f.button('batch-delete').disabled, true); assert.equal(f.button('empty').disabled, false);
  assert.equal(f.calls.some(call => call.method !== 'GET'), false);
});

test('selection changes preserve keyboard focus and expose partial selection on the master checkbox', async t => {
  const f = await fixture(t, { items: [item('one'), item('two')] });
  const rowCheckbox = f.checkbox('one'); rowCheckbox.focus(); f.choose('one');
  assert.equal(f.checkbox('one'), rowCheckbox); assert.equal(document.activeElement, rowCheckbox);
  assert.match(f.checkbox('one').getAttribute('aria-label')!, /文件 <one>/u);
  let master = f.root.querySelector<HTMLInputElement>('[data-trash-select-loaded]')!;
  assert.equal(master.indeterminate, true); master.focus(); f.selectLoaded();
  master = f.root.querySelector<HTMLInputElement>('[data-trash-select-loaded]')!;
  assert.equal(document.activeElement, master); assert.equal(master.checked, true); assert.equal(master.indeterminate, false);
  f.selectLoaded(false); assert.deepEqual(f.selectedIds(), []);
  assert.equal(document.activeElement, f.root.querySelector('[data-trash-select-loaded]'));
  f.checkbox('two').focus(); await f.view.refresh(); assert.equal(document.activeElement, f.checkbox('two'));
});

test('nested parent batches remain selectable with their child, while hard references stay protected and single deletion stays disabled', async t => {
  const parent: TrashItem = { ...item('parent', false), removeBlockedBy: { code: 'NESTED_TRASH_BATCH', trashBatchId: 'child' } };
  const child: TrashItem = { ...item('child'), removeBlockedBy: null };
  const protectedItem: TrashItem = { ...item('protected', false), removeBlockedBy: { code: 'ACTIVE_WORKTREE_RESOURCE_REFERENCE' } };
  const inconsistent: TrashItem = { ...item('hard-reference'), removeBlockedBy: { code: 'ACTIVE_WORKTREE_RESOURCE_REFERENCE' } };
  const f = await fixture(t, { items: [parent, child, protectedItem, inconsistent], handler: call => {
    if (!call.path.endsWith('/batch-delete')) return;
    const ids = (call.body as { batchIds: string[] }).batchIds;
    f.setItems([protectedItem, inconsistent]); return json(batchResult(ids));
  } });
  assert.equal(f.checkbox('parent').disabled, false); assert.equal(f.checkbox('protected').disabled, true);
  assert.equal(f.checkbox('hard-reference').disabled, true); assert.equal(f.button('delete').disabled, true);
  assert.match(f.checkbox('parent').title, /同时选择子项/u);
  f.selectLoaded(); assert.deepEqual(f.selectedIds(), ['parent', 'child']);
  f.button('batch-delete').click(); await settle();
  assert.deepEqual((f.calls.find(call => call.path.endsWith('/batch-delete'))!.body as { batchIds: string[] }).batchIds, ['parent', 'child']);
  assert.deepEqual(f.selectedIds(), []); assert.match(f.notices[0], /已永久删除 2 条/u);
  assert.equal(f.root.querySelectorAll('.trash-row').length, 2);
});

test('selecting only a nested parent reports its blocker and retains it for retry with the child', async t => {
  const parent: TrashItem = { ...item('parent', false), removeBlockedBy: { code: 'NESTED_TRASH_BATCH', trashBatchId: 'child' } };
  const f = await fixture(t, { items: [parent, item('child')], handler: call => {
    if (!call.path.endsWith('/batch-delete')) return;
    return json({ results: [{ id: 'parent', status: 'failed', code: 'NESTED_TRASH_BATCH' }], deleted: 0, covered: 0, failed: 1 });
  } });
  f.choose('parent'); f.button('batch-delete').click(); await settle();
  assert.deepEqual(f.selectedIds(), ['parent']); assert.equal(f.checkbox('parent').disabled, false);
  assert.equal(f.button('delete').disabled, true); assert.equal(f.button('batch-delete').disabled, false);
  assert.match(f.root.querySelector('[data-trash-part="batch-results"]')!.textContent!, /文件 <parent>.*独立的回收记录/u);
  assert.match(f.notices[0], /仍有 1 条未完成/u); f.choose('child'); assert.deepEqual(f.selectedIds(), ['parent', 'child']);
});

test('selecting all respects the 500-record limit across pages, and the batch request includes only that selection', async t => {
  const f = await fixture(t, { items: Array.from({ length: MAX_BATCH_ITEMS + 5 }, (_, index) => item(String(index))) });
  for (let page = 0; page < 5; page++) { f.button('more').click(); await settle(); }
  assert.equal(f.root.querySelectorAll('[data-trash-select]').length, 505);
  f.selectLoaded(); assert.equal(f.selectedIds().length, 500); assert.equal(f.checkbox('504').disabled, true);
  f.choose('504'); assert.equal(f.selectedIds().length, 500); assert.equal(f.checkbox('504').checked, false);
  assert.match(f.root.querySelector('[role="alert"]')!.textContent!, /最多选择 500/u);
  f.choose('0', false); assert.equal(f.checkbox('504').disabled, false); f.choose('504');
  f.button('batch-delete').click(); await settle();
  const post = f.calls.find(call => call.path.endsWith('/trash/batch-delete'))!;
  const ids = (post.body as { batchIds: string[] }).batchIds;
  assert.equal(ids.length, 500); assert.equal(new Set(ids).size, 500); assert.equal(ids.includes('0'), false); assert.equal(ids.includes('504'), true);
  assert.equal(post.method, 'POST'); assert.equal(f.selectedIds().length, 0);
  assert.equal(f.root.querySelectorAll('.trash-row').length, 5);
});

test('batch deletion cancellation preserves selection and needs an explicit irreversible folder and attachment confirmation', async t => {
  const f = await fixture(t, { items: [item('one'), { ...item('two'), nodeCount: 7 }, item('unselected')] });
  f.choose('one'); f.choose('one'); f.choose('two'); f.accept(false); f.button('batch-delete').click(); await settle();
  assert.deepEqual(f.selectedIds(), ['one', 'two']); assert.equal(f.calls.some(call => call.method === 'POST'), false);
  assert.match(f.confirmations.at(-1)!, /已选的 2 条.*包含 9 个项目.*文件夹.*图片和附件.*不可恢复/u);
  assert.equal(f.button('empty').disabled, false); f.accept(true); f.button('batch-delete').click(); await settle();
  assert.deepEqual(f.calls.filter(call => call.method === 'POST').map(call => [call.path, call.body]),
    [['/api/spaces/space%2Fid/trash/batch-delete', { batchIds: ['one', 'two'] }]]);
  assert.equal(f.calls.some(call => call.method === 'DELETE'), false);
  assert.match(f.root.querySelector('.trash-row')!.textContent!, /unselected/u); assert.deepEqual(f.selectedIds(), []);
  assert.match(f.notices.at(-1)!, /2 条.*本次没有失败记录/u); assert.doesNotMatch(f.notices.at(-1)!, /已清空/u);
});

test('refresh retains authorized selections, drops vanished or protected entries, and leaves unsaved policy inputs alone', async t => {
  const f = await fixture(t, { items: [item('one'), item('two'), item('three')] });
  f.selectLoaded(); f.enable('91'); f.input('days').focus();
  f.setItems([item('three'), item('one', false), item('new')]); await f.view.refresh();
  assert.deepEqual(f.selectedIds(), ['three']); assert.equal(f.checkbox('one').disabled, true); assert.equal(f.checkbox('new').checked, false);
  assert.equal(f.input('days').value, '91'); assert.equal(document.activeElement, f.input('days'));
  f.policy.canManage = false; await f.view.refresh();
  assert.equal(f.root.querySelector('[data-trash-select]'), null); assert.equal(f.root.querySelector('[data-trash-action="batch-delete"]'), null);
  f.policy.canManage = true; await f.view.refresh(); assert.deepEqual(f.selectedIds(), []); assert.equal(f.input('days').value, '91');
});

test('a selection made during a background read survives its response without enabling mutation before the read completes', async t => {
  let defer = false, release!: (response: Response) => void;
  const f = await fixture(t, { items: [item('one'), item('two')], handler: call => defer && call.path.includes('/trash?')
    ? new Promise<Response>(resolve => { release = resolve; }) : undefined });
  f.choose('one'); defer = true; const refresh = f.view.refresh(); await settle();
  f.choose('two'); assert.deepEqual(f.selectedIds(), ['one', 'two']); assert.equal(f.button('batch-delete').disabled, true);
  release(json({ items: [item('one'), item('two')], nextCursor: null })); await refresh;
  assert.deepEqual(f.selectedIds(), ['one', 'two']); assert.equal(f.button('batch-delete').disabled, false);
});

test('partial batch success clears only successful IDs, explains safe failure reasons, and retains second-page failures for retry', async t => {
  let requests = 0;
  const f = await fixture(t, { items: Array.from({ length: 102 }, (_, index) => item(String(index))), handler: call => {
    if (!call.path.endsWith('/trash/batch-delete')) return;
    const ids = (call.body as { batchIds: string[] }).batchIds; requests++;
    if (requests > 1) return undefined;
    f.setItems(Array.from({ length: 102 }, (_, index) => item(String(index))).filter(record => !['0', '1'].includes(record.id)));
    const result = batchResult(ids, { '0': 'deleted', '1': 'covered', '101': 'failed' });
    return json({ ...result, results: result.results.map(result => result.id === '101' ? { ...result, code: 'ACTIVE_UPLOAD_REFERENCE', message: '<img src=x onerror=alert(1)> private database failure' } : result) });
  } });
  f.button('more').click(); await settle(); f.choose('0'); f.choose('1'); f.choose('101'); f.enable('88');
  f.button('batch-delete').click(); await settle();
  assert.deepEqual(f.selectedIds(), ['101']); assert.equal(f.button('batch-delete').disabled, false);
  const report = f.root.querySelector<HTMLElement>('[data-trash-part="batch-results"]')!;
  assert.equal(report.hidden, false); assert.match(report.textContent!, /已永久删除 1 条.*1 条由.*1 条未完成/u);
  assert.match(report.textContent!, /文件 <101>.*未完成的上传/u); assert.doesNotMatch(report.textContent!, /private database|onerror/u); assert.equal(report.querySelector('img'), null);
  assert.equal(f.input('days').value, '88'); assert.match(f.notices[0], /仍有 1 条未完成/u);
  f.button('batch-delete').click(); await settle();
  assert.deepEqual((f.calls.filter(call => call.path.endsWith('/batch-delete'))[1].body as { batchIds: string[] }).batchIds, ['101']);
  assert.deepEqual(f.selectedIds(), []); assert.match(report.textContent!, /1 条回收记录.*0 条未完成/u);
});

test('all-failed batches keep the selection and map unknown server errors to a fixed safe message', async t => {
  const f = await fixture(t, { handler: call => {
    if (!call.path.endsWith('/batch-delete')) return;
    const result = batchResult(['record'], { record: 'failed' });
    return json({ ...result, results: [{ ...result.results[0], code: 'SQLITE_PRIVATE_ERROR', message: 'path=/secret/production secret=do-not-display' }] });
  } });
  f.choose('record'); f.button('batch-delete').click(); await settle();
  assert.deepEqual(f.selectedIds(), ['record']); assert.equal(f.button('batch-delete').disabled, false);
  assert.match(f.root.querySelector('[data-trash-part="batch-results"]')!.textContent!, /删除未完成，请刷新并稍后重试/u);
  assert.doesNotMatch(f.root.textContent!, /SQLITE_PRIVATE|production|do-not-display/u); assert.match(f.notices[0], /仍有 1 条未完成/u);
});

test('in-flight batch deletion blocks duplicate mutations and refresh, then updates the list without losing a dirty policy', async t => {
  let release!: (response: Response) => void;
  const f = await fixture(t, { items: [item('one'), item('two')], handler: call => call.path.endsWith('/batch-delete')
    ? new Promise<Response>(resolve => { release = resolve; }) : undefined });
  f.enable('73'); f.choose('one'); f.button('batch-delete').click(); f.button('batch-delete').click(); await settle();
  const callsBefore = f.calls.length; await f.view.refresh();
  assert.equal(f.calls.length, callsBefore); assert.equal(f.calls.filter(call => call.method === 'POST').length, 1);
  assert.equal(f.button('empty').disabled, true); assert.equal(f.button('restore').disabled, true); assert.equal(f.checkbox('two').disabled, true);
  assert.equal(f.input('days').disabled, true); f.setItems([item('two')]); release(json(batchResult(['one']))); await settle();
  assert.equal(f.input('days').value, '73'); assert.equal(f.input('days').disabled, false); assert.deepEqual(f.selectedIds(), []);
  assert.equal(f.button('empty').disabled, false); assert.match(f.root.querySelector('.trash-row')!.textContent!, /two/u);
});

test('network failure preserves selection and reloads authoritative rows before offering retry', async t => {
  const f = await fixture(t, { items: [item('one'), item('two')], handler: call => {
    if (call.path.endsWith('/batch-delete')) return Promise.reject(new Error('network offline'));
  } });
  f.choose('one'); f.calls.length = 0; f.button('batch-delete').click(); await settle();
  assert.deepEqual(f.selectedIds(), ['one']); assert.equal(f.button('batch-delete').disabled, false); assert.equal(f.notices.length, 0);
  assert.equal(f.calls[0].method, 'POST'); assert.equal(f.calls.filter(call => call.method === 'GET').length, 2);
  assert.match(f.root.querySelector('[role="alert"]')!.textContent!, /请求未完成.*刷新后确认/u);
  assert.equal(f.root.querySelector<HTMLElement>('[data-trash-part="batch-results"]')!.hidden, true);
});

test('HTTP failure messages are safe and a refreshed ownership denial clears the old selection', async t => {
  let forbidden = false;
  const f = await fixture(t, { handler: call => {
    if (!call.path.endsWith('/batch-delete')) return;
    if (forbidden) f.policy.canManage = false;
    return json({ error: { code: 'PRIVATE_ERROR', message: 'secret-production-path' } }, forbidden ? 403 : 500);
  } });
  f.choose('record'); f.button('batch-delete').click(); await settle();
  assert.deepEqual(f.selectedIds(), ['record']); assert.doesNotMatch(f.root.textContent!, /secret-production-path/u); assert.equal(f.notices.length, 0);
  forbidden = true; f.button('batch-delete').click(); await settle();
  assert.equal(f.root.querySelector('[data-trash-select]'), null); assert.equal(f.root.querySelector('[data-trash-action="batch-delete"]'), null);
  assert.match(f.root.querySelector('[role="alert"]')!.textContent!, /没有执行此操作的权限/u);
  f.policy.canManage = true; await f.view.refresh(); assert.deepEqual(f.selectedIds(), []);
});

test('invalid batch responses cannot clear selection or announce success and are followed by an authoritative refresh', async t => {
  const cases: unknown[] = [null, { ...batchResult(['one', 'two']), deleted: 1 },
    { ...batchResult(['one', 'two']), results: [{ id: 'one', status: 'deleted' }] },
    { ...batchResult(['one', 'two']), results: [{ id: 'one', status: 'deleted' }, { id: 'one', status: 'deleted' }] },
    { ...batchResult(['one', 'two']), results: [{ id: 'one', status: 'deleted' }, { id: 'outsider', status: 'deleted' }] },
    { ...batchResult(['one', 'two']), results: [{ id: 'one', status: 'deleted' }, { id: 'two', status: 'success' }] }];
  let response: unknown;
  const f = await fixture(t, { items: [item('one'), item('two')], handler: call => call.path.endsWith('/batch-delete') ? json(response) : undefined });
  f.selectLoaded();
  for (response of cases) {
    f.calls.length = 0; f.button('batch-delete').click(); await settle();
    assert.deepEqual(f.selectedIds(), ['one', 'two']); assert.equal(f.notices.length, 0);
    assert.equal(f.calls.filter(call => call.method === 'GET').length, 2);
    assert.match(f.root.querySelector('[role="alert"]')!.textContent!, /结果无效.*确认实际状态/u);
  }
});

for (const transition of ['owner', 'invalidate', 'dispose'] as const) {
  test(`a late batch response cannot revive selection or results after ${transition}`, async t => {
    let release!: (response: Response) => void;
    const f = await fixture(t, { handler: call => call.path.endsWith('/batch-delete') ? new Promise<Response>(resolve => { release = resolve; }) : undefined });
    f.choose('record'); f.button('batch-delete').click(); await settle();
    if (transition === 'owner') f.view.setOwner(false);
    if (transition === 'invalidate') f.view.invalidate('当前空间已失去权限。');
    if (transition === 'dispose') { f.view.dispose(); f.root.innerHTML = '<p>其他空间</p>'; }
    release(json(batchResult(['record']))); await settle(); assert.equal(f.notices.length, 0);
    if (transition === 'dispose') { assert.equal(f.root.textContent, '其他空间'); return; }
    assert.equal(f.root.querySelector('[data-trash-action="batch-delete"]'), null);
    assert.equal(f.root.querySelector<HTMLElement>('[data-trash-part="batch-results"]')!.hidden, true);
    if (transition === 'owner') f.view.setOwner(true);
    await f.view.refresh(); assert.deepEqual(f.selectedIds(), []); assert.ok(f.button('batch-delete'));
  });
}

test('a late list response after ownership loss cannot restore the previous selection', async t => {
  let defer = false, release!: (response: Response) => void;
  const f = await fixture(t, { handler: call => defer && call.path.includes('/trash?') ? new Promise<Response>(resolve => { release = resolve; }) : undefined });
  f.choose('record'); defer = true; const refresh = f.view.refresh(); await settle(); f.view.setOwner(false);
  release(json({ items: [item('late')], nextCursor: null })); await refresh;
  assert.equal(f.root.querySelector('[data-trash-select]'), null); assert.doesNotMatch(f.root.textContent!, /late/u);
  f.view.setOwner(true); assert.deepEqual(f.selectedIds(), []);
});

test('Workbench revalidates the trash view every three seconds and clears ownership controls when revoked', async t => {
  t.mock.timers.enable({ apis: ['setInterval'] });
  const { root, cleanup } = browser(t, '/?space=team&view=trash'); let owner = true, records = [item('original')]; const calls: string[] = [];
  const fetcher = (async (input) => {
    const path = String(input); calls.push(path);
    if (path === '/api/session') return json({ authenticated: true, user: { id: 'a', username: 'a', displayName: 'A' } });
    if (path === '/api/spaces') return json({ spaces: [{ id: 'team', name: '团队', type: 'team', role: owner ? 'owner' : 'editor', canCreate: true }] });
    if (path.endsWith('trash-policy')) return json({ retentionDays: 0, canManage: owner, defaultRetentionDays: 30 });
    return json({ items: records, nextCursor: null });
  }) as typeof fetch;
  const workbench = new Workbench(root, { fetcher }); cleanup(() => workbench.dispose()); await workbench.start();
  assert.match(root.textContent!, /original/u); assert.ok(root.querySelector('[data-trash-action="empty"]'));
  owner = false; records = [item('changed')]; t.mock.timers.tick(3000); await settle();
  assert.match(root.textContent!, /changed/u); assert.doesNotMatch(root.textContent!, /original/u);
  assert.equal(root.querySelector('[data-trash-action="empty"]'), null); assert.equal(root.querySelector('[data-trash-action="delete"]'), null);
  assert.equal(calls.filter(path => path === '/api/spaces/team/trash?limit=100').length, 2);
});

test('an older trash success cannot undo a parallel access denial, and a later authorized refresh recovers', async t => {
  t.mock.timers.enable({ apis: ['setInterval'] });
  const { root, cleanup } = browser(t, '/?space=team&view=trash');
  let denied = false, deferList = false, release!: (response: Response) => void;
  const fetcher = (async (input) => {
    const path = String(input);
    if (path === '/api/session') return json({ authenticated: true, user: { id: 'a', username: 'a', displayName: 'A' } });
    if (path === '/api/spaces') return denied ? json({}, 403)
      : json({ spaces: [{ id: 'team', name: '团队', type: 'team', role: 'owner', canCreate: true }] });
    if (path.endsWith('trash-policy')) return json({ retentionDays: 0, canManage: true, defaultRetentionDays: 30 });
    if (deferList) return new Promise<Response>(resolve => { release = resolve; });
    return json({ items: [item('authorized')], nextCursor: null });
  }) as typeof fetch;
  const workbench = new Workbench(root, { fetcher }); cleanup(() => workbench.dispose()); await workbench.start();
  assert.ok(root.querySelector('[data-trash-action="empty"]'));
  denied = true; deferList = true; t.mock.timers.tick(3000); await settle();
  assert.equal(root.querySelector('.trash-row'), null); assert.equal(root.querySelector('[data-trash-action="empty"]'), null);
  assert.match(root.querySelector('[data-trash-part="error"]')!.textContent!, /权限/u);
  release(json({ items: [item('late-success')], nextCursor: null })); await settle();
  assert.equal(root.querySelector('.trash-row'), null); assert.equal(root.querySelector('[data-trash-action="delete"]'), null);
  assert.equal(root.querySelector('[data-trash-action="empty"]'), null); assert.match(root.textContent!, /当前空间不可访问/u);
  assert.equal(root.querySelector<HTMLElement>('[data-trash-part="error"]')!.hidden, false);
  denied = false; deferList = false; t.mock.timers.tick(3000); await settle();
  assert.match(root.querySelector('.trash-row')!.textContent!, /authorized/u); assert.ok(root.querySelector('[data-trash-action="empty"]'));
});
