import assert from 'node:assert/strict';
import test from 'node:test';
import { JSDOM } from 'jsdom';
import { Workbench } from './workbench.js';
import { WorkspaceDialogs } from './workspace-dialogs.js';
import { OFFICE_FORMATS } from './workspace-api.js';

const reply = (body: unknown, status = 200) => new Response(JSON.stringify(body), { status, headers: { 'content-type': 'application/json' } });
const tick = () => new Promise<void>(resolve => setImmediate(resolve));

function browser(t: test.TestContext) {
  const dom = new JSDOM('<div id="app"></div>', { url: 'http://office.test/?space=personal&folder=parent' });
  const keys = ['window', 'document', 'location', 'history', 'navigator', 'HTMLElement', 'HTMLInputElement', 'Event', 'MouseEvent', 'FormData'];
  const previous = new Map(keys.map(key => [key, Object.getOwnPropertyDescriptor(globalThis, key)]));
  for (const key of keys) Object.defineProperty(globalThis, key, { configurable: true, value: Reflect.get(dom.window, key) });
  Object.defineProperty(dom.window.HTMLDialogElement.prototype, 'showModal', { value(this: HTMLDialogElement) { this.open = true; } });
  Object.defineProperty(dom.window.HTMLDialogElement.prototype, 'close', { value(this: HTMLDialogElement) { this.open = false; this.dispatchEvent(new dom.window.Event('close')); } });
  const owners: { dispose(): void }[] = [];
  t.after(() => { for (const owner of owners) owner.dispose(); dom.window.close(); for (const [key, descriptor] of previous) {
    if (descriptor) Object.defineProperty(globalThis, key, descriptor); else Reflect.deleteProperty(globalThis, key);
  } });
  return { dom, owners, root: document.querySelector<HTMLElement>('#app')! };
}

async function workbench(t: test.TestContext, handler: (path: string, init: RequestInit) => Response | Promise<Response>) {
  const f = browser(t), user = { id: 'alice', username: 'alice', displayName: 'Alice' };
  const fetcher = (async (input, init = {}) => {
    const path = String(input);
    if (path === '/api/session') return reply({ authenticated: true, user, passwordAuthEnabled: true, gitlabOAuthEnabled: false });
    if (path === '/api/spaces') return reply({ spaces: [{ id: 'personal', name: '个人空间', type: 'personal', role: 'owner', canCreate: true }] });
    if (path.startsWith('/api/nodes?')) return reply({ items: [], breadcrumbs: [{ id: 'parent', name: '资料' }], canCreate: true });
    if (path === '/poc/api/documents/new-document') return reply({ id: 'new-document', title: '未命名文档 (3)', kind: 'doc', role: 'editor', schemaVersion: 1, user, spaceId: 'personal', parentId: 'parent' });
    return handler(path, init);
  }) as typeof fetch;
  const app = new Workbench(f.root, { fetcher, mountEditor: () => ({ dispose() {}, canLeave: () => true }) });
  f.owners.push(app); await app.start(); return { ...f, app };
}

for (const kind of ['sheet', 'doc', 'slide', 'folder'] as const) test(`new ${kind} opens with the authoritative suggested name for the current directory`, async t => {
  const calls: unknown[] = []; let release!: (response: Response) => void;
  const f = await workbench(t, (path, init) => {
    assert.equal(path, '/api/nodes/suggest-name'); assert.equal(init.method, 'POST'); calls.push(JSON.parse(String(init.body)));
    return new Promise<Response>(resolve => { release = resolve; });
  });
  const button = f.root.querySelector<HTMLButtonElement>(`[data-action="create-${kind}"]`)!;
  button.click(); button.click(); await tick();
  assert.equal(calls.length, 1); assert.equal(document.querySelector('dialog'), null, 'Wait for the server rather than flashing the occupied default name.');
  const defaultName = kind === 'folder' ? '新建文件夹' : OFFICE_FORMATS[kind].defaultName;
  assert.deepEqual(calls[0], { spaceId: 'personal', parentId: 'parent', name: defaultName, kind });
  release(reply({ name: `${defaultName} (4)` })); await tick();
  const input = document.querySelector<HTMLInputElement>('dialog [name="name"]')!;
  assert.equal(input.value, `${defaultName} (4)`); assert.equal(input.maxLength, kind === 'folder' ? 255 : 180);
});

test('a suggestion for a previous directory cannot open or overwrite a new directory dialog', async t => {
  let releaseOld!: (response: Response) => void, count = 0;
  const f = await workbench(t, (path, init) => {
    assert.equal(path, '/api/nodes/suggest-name'); const body = JSON.parse(String(init.body)); count++;
    if (body.parentId === 'parent') return new Promise<Response>(resolve => { releaseOld = resolve; });
    assert.equal(body.parentId, 'new-parent'); return reply({ name: '新目录的可用名称' });
  });
  f.root.querySelector<HTMLButtonElement>('[data-action="create-doc"]')!.click(); await tick();
  await f.app.navigate({ space: 'personal', folder: 'new-parent' });
  f.root.querySelector<HTMLButtonElement>('[data-action="create-doc"]')!.click(); await tick();
  assert.equal(count, 2); const dialog = document.querySelector<HTMLDialogElement>('dialog')!;
  releaseOld(reply({ name: '旧目录名称 (2)' })); await tick();
  assert.equal(document.querySelectorAll('dialog').length, 1); assert.equal(document.querySelector('dialog'), dialog);
  assert.equal(dialog.querySelector<HTMLInputElement>('[name="name"]')!.value, '新目录的可用名称');
});

test('the new-file submit uses the suggested name while the final server response selects the canonical created title', async t => {
  const submitted: unknown[] = [];
  const f = await workbench(t, (path, init) => {
    if (path === '/api/nodes/suggest-name') return reply({ name: '未命名文档 (2)' });
    assert.equal(path, '/api/documents'); submitted.push(JSON.parse(String(init.body))); return reply({ id: 'new-document' }, 201);
  });
  f.root.querySelector<HTMLButtonElement>('[data-action="create-doc"]')!.click(); await tick();
  const dialog = document.querySelector<HTMLDialogElement>('dialog')!;
  dialog.querySelector('form')!.dispatchEvent(new Event('submit', { bubbles: true, cancelable: true })); await tick(); await tick();
  assert.deepEqual(submitted, [{ spaceId: 'personal', parentId: 'parent', name: '未命名文档 (2)', kind: 'doc' }]);
  assert.equal(document.querySelector('dialog'), null); assert.equal(f.root.querySelector('[data-part="document-title"]')!.textContent, '未命名文档 (3)');
});

test('a failed opening suggestion does not display an unsafe default or create a file', async t => {
  let calls = 0;
  const f = await workbench(t, path => { assert.equal(path, '/api/nodes/suggest-name'); calls++; return reply({ error: { code: 'FORBIDDEN', message: '没有权限。' } }, 403); });
  f.root.querySelector<HTMLButtonElement>('[data-action="create-doc"]')!.click(); await tick();
  assert.equal(calls, 1); assert.equal(document.querySelector('dialog'), null); assert.match(f.root.querySelector('[data-part="toast"]')!.textContent!, /权限/u);
});

test('edited names are suggested on blur and a late response never replaces newer typing', async t => {
  browser(t); const calls: string[] = [], releases: ((value: string) => void)[] = [];
  const dialogs = new WorkspaceDialogs(fetch, () => {});
  await dialogs.name('新建文档', '未命名文档 (2)', async () => {}, { suggest: name => {
    calls.push(name); return new Promise<string>(resolve => { releases.push(resolve); });
  } });
  const dialog = document.querySelector<HTMLDialogElement>('dialog')!, input = dialog.querySelector<HTMLInputElement>('[name="name"]')!;
  const button = dialog.querySelector<HTMLButtonElement>('[type="submit"]')!;
  input.focus(); button.focus(); assert.equal(calls.length, 0, 'The opening suggestion should not trigger another request just by losing focus.');
  input.focus(); input.value = '报告'; input.dispatchEvent(new Event('input', { bubbles: true })); assert.equal(calls.length, 0);
  button.focus(); assert.deepEqual(calls, ['报告']);
  input.focus(); input.value = '报告修订'; input.dispatchEvent(new Event('input', { bubbles: true }));
  releases[0]!('报告 (2)'); await tick(); assert.equal(input.value, '报告修订');
  button.focus(); releases[1]!('报告修订 (2)'); await tick(); assert.equal(input.value, '报告修订 (2)');
});

test('submitting while a blur suggestion is pending uses the visible name and ignores its late response', async t => {
  browser(t); let suggest!: (name: string) => void, finish!: () => void; const submitted: string[] = [];
  const dialogs = new WorkspaceDialogs(fetch, () => {});
  await dialogs.name('新建文档', '默认名称', name => { submitted.push(name); return new Promise<void>(resolve => { finish = resolve; }); }, {
    suggest: () => new Promise<string>(resolve => { suggest = resolve; }),
  });
  const dialog = document.querySelector<HTMLDialogElement>('dialog')!, input = dialog.querySelector<HTMLInputElement>('[name="name"]')!;
  input.focus(); input.value = '用户输入'; input.dispatchEvent(new Event('input', { bubbles: true })); dialog.querySelector<HTMLButtonElement>('[type="submit"]')!.focus();
  dialog.querySelector('form')!.dispatchEvent(new Event('submit', { bubbles: true, cancelable: true }));
  suggest('迟到的建议 (2)'); await tick(); assert.equal(input.value, '用户输入'); assert.deepEqual(submitted, ['用户输入']);
  finish(); await tick(); assert.equal(document.querySelector('dialog'), null);
});

test('closing a create dialog makes its pending suggestion harmless to the next dialog', async t => {
  browser(t); let release!: (name: string) => void; const dialogs = new WorkspaceDialogs(fetch, () => {});
  await dialogs.name('新建文档', '默认', async () => {}, { suggest: () => new Promise<string>(resolve => { release = resolve; }) });
  const old = document.querySelector<HTMLDialogElement>('dialog')!, input = old.querySelector<HTMLInputElement>('[name="name"]')!;
  input.focus(); input.value = '旧输入'; input.dispatchEvent(new Event('input', { bubbles: true })); old.querySelector<HTMLButtonElement>('[type="submit"]')!.focus();
  old.close(); await dialogs.name('重命名', '当前名称', async () => {}); release('旧建议 (2)'); await tick();
  assert.equal(document.querySelector<HTMLInputElement>('dialog [name="name"]')!.value, '当前名称'); assert.equal(document.querySelectorAll('dialog').length, 1);
});

test('a failed blur suggestion leaves the user name editable and the server create operation retryable', async t => {
  browser(t); const submitted: string[] = []; const dialogs = new WorkspaceDialogs(fetch, () => {});
  await dialogs.name('新建文档', '默认', async name => { submitted.push(name); }, { suggest: async () => { throw new Error('网络暂时不可用，请重试。'); } });
  const dialog = document.querySelector<HTMLDialogElement>('dialog')!, input = dialog.querySelector<HTMLInputElement>('[name="name"]')!;
  input.focus(); input.value = '保留我的名称'; input.dispatchEvent(new Event('input', { bubbles: true })); dialog.querySelector<HTMLButtonElement>('[type="submit"]')!.focus(); await tick();
  assert.equal(input.value, '保留我的名称'); assert.match(dialog.querySelector('[data-error]')!.textContent!, /网络暂时不可用/u);
  assert.equal(dialog.querySelector<HTMLButtonElement>('[type="submit"]')!.disabled, false);
  dialog.querySelector('form')!.dispatchEvent(new Event('submit', { bubbles: true, cancelable: true })); await tick();
  assert.deepEqual(submitted, ['保留我的名称']); assert.equal(document.querySelector('dialog'), null);
});
