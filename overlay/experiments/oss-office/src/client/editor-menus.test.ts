import assert from 'node:assert/strict';
import test from 'node:test';
import { JSDOM } from 'jsdom';
import { createEditorMenus } from './editor-menus.js';

function environment(t: test.TestContext) {
  const dom = new JSDOM('<div id="controls"><details id="file"><summary>文件</summary><button>导出</button></details><details id="image"><summary>图片</summary><select><option>放入单元格</option></select></details></div><button id="outside">其他位置</button><iframe></iframe>', { url: 'http://office.test/' });
  const document = dom.window.document;
  const controls = document.querySelector<HTMLElement>('#controls')!;
  const file = document.querySelector<HTMLDetailsElement>('#file')!;
  const image = document.querySelector<HTMLDetailsElement>('#image')!;
  const frame = document.querySelector<HTMLIFrameElement>('iframe')!;
  const menus = createEditorMenus(controls);
  t.after(() => { menus.dispose(); dom.window.close(); });
  const pointer = (element: Element | Document) => element.dispatchEvent(new dom.window.Event('pointerdown', { bubbles: true, composed: true }));
  const key = (target: EventTarget, value: string) => target.dispatchEvent(new dom.window.KeyboardEvent('keydown', { key: value, bubbles: true }));
  return { dom, document, controls, file, image, frame, menus, pointer, key };
}

test('editor menus preserve inside interaction and close outside even when bubbling is stopped', t => {
  const { file, image, document, pointer } = environment(t);
  file.open = true;
  pointer(file.querySelector('summary')!); assert.equal(file.open, true);
  pointer(file.querySelector('button')!); assert.equal(file.open, true);
  const outside = document.querySelector('#outside')!;
  outside.addEventListener('pointerdown', event => event.stopPropagation());
  pointer(outside); assert.equal(file.open, false);
  image.open = true;
  pointer(image.querySelector('select')!); assert.equal(image.open, true);
  pointer(document); assert.equal(image.open, false);
});

test('Escape closes host menus and keyboard-opened details are mutually exclusive', t => {
  const { file, image, controls, dom, key } = environment(t);
  file.open = true;
  key(controls, 'Enter'); assert.equal(file.open, true);
  key(controls, 'Escape'); assert.equal(file.open, false);
  file.open = true; file.dispatchEvent(new dom.window.Event('toggle'));
  image.open = true; image.dispatchEvent(new dom.window.Event('toggle'));
  assert.equal(file.open, false); assert.equal(image.open, true);
});

test('pointer and Escape inside a same-origin iframe close host menus without swallowing frame keys', t => {
  const { file, frame, menus, pointer, key } = environment(t);
  menus.bindFrame(frame); menus.bindFrame(frame);
  const child = frame.contentDocument!;
  file.open = true; pointer(child.body); assert.equal(file.open, false);
  file.open = true; key(child, 'Enter'); assert.equal(file.open, true);
  let delivered = false;
  child.addEventListener('keydown', event => { if (event.key === 'Escape') delivered = true; });
  key(child, 'Escape'); assert.equal(file.open, false); assert.equal(delivered, true);
});

test('iframe reload rebinds its document and disposal removes host, frame, toggle and load listeners', t => {
  const { file, image, frame, menus, pointer, key, document, dom } = environment(t);
  const replacement = new JSDOM('<button>新页面</button>', { url: 'http://office.test/presentation/' });
  t.after(() => replacement.window.close());
  const old = frame.contentDocument!;
  let child = old;
  Object.defineProperty(frame, 'contentDocument', { configurable: true, get: () => child });
  menus.bindFrame(frame);
  child = replacement.window.document;
  frame.dispatchEvent(new dom.window.Event('load'));
  file.open = true; pointer(old); assert.equal(file.open, true);
  pointer(child); assert.equal(file.open, false);
  file.open = true; key(old, 'Escape'); assert.equal(file.open, true);
  key(child, 'Escape'); assert.equal(file.open, false);
  menus.dispose(); menus.dispose();
  file.open = true;
  pointer(document.querySelector('#outside')!); key(child, 'Escape'); key(document, 'Escape');
  assert.equal(file.open, true);
  image.open = true; image.dispatchEvent(new dom.window.Event('toggle'));
  assert.equal(file.open, true); assert.equal(image.open, true);
  frame.dispatchEvent(new dom.window.Event('load'));
  menus.bindFrame(frame); pointer(child);
  assert.equal(file.open, true); assert.equal(image.open, true);
});

test('cross-origin frames are safe and ordinary window blur never closes a summary interaction', t => {
  const { file, frame, menus, dom, document } = environment(t);
  Object.defineProperty(frame, 'contentDocument', { configurable: true, get: () => { throw new dom.window.DOMException('Forbidden', 'SecurityError'); } });
  assert.doesNotThrow(() => menus.bindFrame(frame));
  file.open = true;
  file.querySelector<HTMLElement>('summary')!.focus();
  dom.window.dispatchEvent(new dom.window.Event('blur'));
  assert.equal(file.open, true);
  frame.focus();
  document.dispatchEvent(new dom.window.Event('focusin', { bubbles: true }));
  assert.equal(file.open, false);
});
