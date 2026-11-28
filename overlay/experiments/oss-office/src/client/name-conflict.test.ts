import assert from 'node:assert/strict';
import test from 'node:test';
import { JSDOM } from 'jsdom';
import { WorkspaceDialogs } from './workspace-dialogs.js';
import { jsonBody, requestJson } from './workspace-api.js';

test('a name conflict keeps the rename dialog open and allows a corrected name to be submitted', async t => {
  const dom = new JSDOM('<main></main>', { url: 'http://office.test/' });
  const previous = Object.getOwnPropertyDescriptor(globalThis, 'document');
  Object.defineProperty(globalThis, 'document', { configurable: true, value: dom.window.document });
  Object.defineProperty(dom.window.HTMLDialogElement.prototype, 'showModal', { value(this: HTMLDialogElement) { this.open = true; } });
  Object.defineProperty(dom.window.HTMLDialogElement.prototype, 'close', { value(this: HTMLDialogElement) {
    this.open = false; this.dispatchEvent(new dom.window.Event('close'));
  } });
  t.after(() => {
    dom.window.close();
    if (previous) Object.defineProperty(globalThis, 'document', previous); else Reflect.deleteProperty(globalThis, 'document');
  });

  const message = '当前目录下已存在同名文件或文件夹，请使用其他名称。';
  const submitted: string[] = [];
  let releaseFirst!: (response: Response) => void;
  const firstResponse = new Promise<Response>(resolve => { releaseFirst = resolve; });
  const fetcher = (async (path, init) => {
    assert.equal(String(path), '/api/nodes/document-node');
    assert.equal(init?.method, 'PATCH');
    const { name } = JSON.parse(String(init?.body)) as { name: string };
    submitted.push(name);
    if (submitted.length === 1) return firstResponse;
    return new Response(JSON.stringify({ id: 'document-node', name }), { headers: { 'content-type': 'application/json' } });
  }) as typeof fetch;
  const dialogs = new WorkspaceDialogs(fetcher, () => {});
  await dialogs.name('重命名', '原标题', async name => {
    await requestJson('/api/nodes/document-node', { method: 'PATCH', ...jsonBody({ name }) }, fetcher);
  });

  const dialog = document.querySelector<HTMLDialogElement>('dialog')!;
  const input = dialog.querySelector<HTMLInputElement>('[name="name"]')!;
  const button = dialog.querySelector<HTMLButtonElement>('[type="submit"]')!;
  const form = dialog.querySelector('form')!;
  const submit = () => form.dispatchEvent(new dom.window.Event('submit', { bubbles: true, cancelable: true }));
  const tick = () => new Promise<void>(resolve => setImmediate(resolve));
  input.value = '  已有名称  '; submit();
  assert.equal(button.disabled, true, 'Keep the submit button disabled while waiting for the server.');
  releaseFirst(new Response(JSON.stringify({ error: { code: 'NAME_CONFLICT', message } }), {
    status: 409, headers: { 'content-type': 'application/json' },
  }));
  await tick();
  assert.equal(document.querySelector('dialog'), dialog);
  assert.equal(dialog.open, true);
  assert.equal(input.value, '  已有名称  ', 'The user should be able to edit their rejected value.');
  assert.equal(button.disabled, false);
  const error = dialog.querySelector<HTMLElement>('[data-error]')!;
  assert.equal(error.hidden, false); assert.equal(error.textContent, message);

  input.value = '  修正名称  '; submit(); await tick();
  assert.deepEqual(submitted, ['已有名称', '修正名称']);
  assert.equal(document.querySelector('dialog'), null);
});
