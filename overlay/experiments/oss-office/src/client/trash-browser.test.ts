import assert from 'node:assert/strict';
import test from 'node:test';
import { JSDOM } from 'jsdom';
import { TrashBrowser, type TrashItem } from './trash-browser.js';
import { Workbench } from './workbench.js';

const json = (body: unknown, status = 200) => new Response(JSON.stringify(body), { status, headers: { 'Content-Type': 'application/json' } });
const tick = () => new Promise<void>(resolve => setImmediate(resolve));
const settle = async () => { await tick(); await tick(); await tick(); };
const item = (id = 'record', removable = true): TrashItem => ({ id, root: { name: `文件 <${id}>` }, nodeCount: 2,
  trashedAt: '2026-11-28T00:00:00Z', capabilities: { restore: true, removePermanently: removable } });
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
  const submit = () => root.querySelector('form')!.dispatchEvent(new Event('submit', { bubbles: true, cancelable: true }));
  const enable = (days = '30') => { input('enabled').checked = true; input('enabled').dispatchEvent(new Event('change', { bubbles: true }));
    input('days').value = days; input('days').dispatchEvent(new Event('input', { bubbles: true })); };
  return { root, dom, view, calls, notices, confirmations, button, input, submit, enable,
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
