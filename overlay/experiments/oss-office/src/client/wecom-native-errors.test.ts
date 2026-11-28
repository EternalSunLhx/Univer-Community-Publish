import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import test from 'node:test';
import { JSDOM } from 'jsdom';
import { WorkspaceDialogs } from './workspace-dialogs.js';
import { WecomShareClient, WECOM_SDK_PATH, WECOM_SDK_VERSION } from './wecom-share.js';
import type { NodeItem } from './workspace-api.js';

const tick = () => new Promise<void>(resolve => setImmediate(resolve));
const reply = (body: unknown, status = 200) => new Response(JSON.stringify(body), { status, headers: { 'content-type': 'application/json' } });
const secrets = ['secret-access-token', 'secret-jsapi-ticket', 'secret-nonce', 'secret-signature', 'https://private.example.test/callback?token=secret'];
const node: NodeItem = { id: 'file-node', documentId: 'document', name: '方案', kind: 'doc', spaceId: 'personal', parentId: null,
  updatedAt: '', role: 'viewer', canManage: false };
type NativeReply = Record<string, unknown>;

async function fixture(t: test.TestContext) {
  const dom = new JSDOM('<!doctype html><title>Native SDK errors</title>', {
    url: 'https://office.test:16666/?document=document', runScripts: 'outside-only',
  });
  const keys = ['window', 'document', 'location', 'navigator', 'HTMLElement', 'HTMLInputElement', 'Event', 'MouseEvent'];
  const previous = new Map(keys.map(key => [key, Object.getOwnPropertyDescriptor(globalThis, key)]));
  for (const key of keys) Object.defineProperty(globalThis, key, { configurable: true, value: Reflect.get(dom.window, key) });
  Object.defineProperty(dom.window.HTMLDialogElement.prototype, 'showModal', { value(this: HTMLDialogElement) { this.open = true; } });
  Object.defineProperty(dom.window.HTMLDialogElement.prototype, 'close', { value(this: HTMLDialogElement) {
    this.open = false; this.dispatchEvent(new dom.window.Event('close'));
  } });
  t.after(() => { dom.window.close(); for (const [key, descriptor] of previous) {
    if (descriptor) Object.defineProperty(globalThis, key, descriptor); else Reflect.deleteProperty(globalThis, key);
  } });
  const calls: string[] = [], requests: { path: string; method: string }[] = [], notices: string[] = [];
  let configError: NativeReply | undefined, checkError: NativeReply | undefined, signatureError = false;
  Object.defineProperty(dom.window, 'WeixinJSBridge', { configurable: true, value: {
    on() {},
    invoke(name: string, _params: unknown, done: (response: NativeReply) => void) {
      calls.push(name);
      const response = name === 'preVerifyJSAPI' ? configError ?? { err_msg: 'preVerifyJSAPI:ok', err_code: 0 }
        : name === 'checkJsApi' ? checkError ?? { err_msg: 'checkJsApi:ok', err_code: 0, checkResult: { shareAppMessage: true } }
          : { err_msg: `${name}:ok`, err_code: 0 };
      queueMicrotask(() => done(structuredClone(response)));
    },
  } });
  const bytes = await readFile(new URL(`../../public${WECOM_SDK_PATH}`, import.meta.url));
  dom.window.eval(bytes.toString('utf8'));
  const sdk = Reflect.get(dom.window, 'ww') as { SDK_VERSION: string; env: { isWeCom: boolean } };
  assert.equal(sdk.SDK_VERSION, WECOM_SDK_VERSION);
  // Keep the SDK's real register/config/check/invoke implementations. Only the
  // adapter's native-environment gate is enabled: the SDK was evaluated in jsdom's
  // ordinary UA, so config starts in awaited checkJsApi rather than register's
  // eager, unawaited browser background task. This avoids an SDK-level unhandled
  // Promise in Node without altering the vendored bytes or native error objects.
  sdk.env.isWeCom = true;
  const fetcher = (async (path, init = {}) => {
    requests.push({ path: String(path), method: init.method ?? 'GET' });
    if (String(path) === '/api/nodes/file-node/sharing') return reply({ ownerId: 'owner', role: 'viewer', canManage: false, grants: [] });
    if (String(path) === '/api/integrations/wecom') return reply({ enabled: true, corpId: 'ww-example' });
    assert.equal(String(path), '/api/integrations/wecom/signature'); assert.equal(init.method, 'POST');
    if (signatureError) return reply({ error: { code: 'SIGNATURE_FAILED', message: '请求签名失败。' } }, 502);
    return reply({ timestamp: 1795838000, nonceStr: secrets[2], signature: secrets[3] });
  }) as typeof fetch;
  const dialogs = new WorkspaceDialogs(fetcher, value => notices.push(value), new WecomShareClient(fetcher));
  await dialogs.share(node, []); await tick();
  const dialog = document.querySelector<HTMLDialogElement>('dialog')!, button = dialog.querySelector<HTMLButtonElement>('button[data-wecom-share]')!;
  assert.ok(button);
  function error() {
    const target = dialog.querySelector<HTMLElement>('[data-error]')!; assert.equal(target.hidden, false);
    return target.textContent!;
  }
  function safe(text: string) { for (const value of secrets) assert.equal(text.includes(value), false, `Must not expose ${value}.`); }
  async function click() { button.click(); await tick(); await tick(); }
  const sensitive = { access_token: secrets[0], jsapi_ticket: secrets[1], nonceStr: secrets[2], signature: secrets[3], url: secrets[4] };
  return { dom, dialog, button, calls, requests, notices, error, safe, click,
    config: (value?: NativeReply) => { configError = value ? { ...value, ...sensitive } : undefined; },
    check: (value?: NativeReply) => { checkError = value ? { ...value, ...sensitive } : undefined; },
    signature: (failed: boolean) => { signatureError = failed; } };
}

test('real SDK config rejection becomes a safe page-authentication error and a corrected retry opens the picker', async t => {
  const f = await fixture(t); f.config({ err_msg: 'preVerifyJSAPI:invalid_signature', err_code: 40093 }); await f.click();
  const message = f.error(); assert.match(message, /页面鉴权/u); assert.match(message, /签名/u); assert.match(message, /40093/u); f.safe(message);
  assert.deepEqual(f.calls, ['preVerifyJSAPI']); assert.equal(f.button.disabled, false);
  assert.equal(document.querySelector('dialog'), f.dialog); assert.equal(f.dialog.querySelector<HTMLButtonElement>('[data-copy]')!.disabled, false);
  f.config(); await f.click();
  assert.deepEqual(f.calls, ['preVerifyJSAPI', 'preVerifyJSAPI', 'checkJsApi', 'shareAppMessage']);
  assert.equal(f.button.disabled, false); assert.deepEqual(f.notices, ['已分享到企业微信。']);
});

test('real SDK capability rejection is attributed to interface detection after config succeeds and can be retried', async t => {
  const f = await fixture(t); f.check({ err_msg: 'checkJsApi:permission_denied', err_code: -10004 }); await f.click();
  const message = f.error(); assert.match(message, /接口检测/u); assert.match(message, /权限|授权/u); assert.match(message, /-10004/u); f.safe(message);
  assert.deepEqual(f.calls, ['preVerifyJSAPI', 'checkJsApi']); assert.equal(f.button.disabled, false);
  f.check(); await f.click(); assert.equal(f.calls.filter(name => name === 'shareAppMessage').length, 1);
  assert.deepEqual(f.notices, ['已分享到企业微信。']);
});

test('the signature-request failure keeps its more specific stage when the real SDK also reports onConfigFail', async t => {
  const f = await fixture(t); f.signature(true); await f.click();
  const message = f.error(); assert.match(message, /请求页面签名/u); f.safe(message);
  assert.deepEqual(f.calls, []); assert.equal(f.button.disabled, false);
  f.signature(false); await f.click(); assert.deepEqual(f.calls, ['preVerifyJSAPI', 'checkJsApi', 'shareAppMessage']);
});

test('an unrecognized native SDK message shows only its stage and code without echoing arbitrary response data', async t => {
  const f = await fixture(t); f.config({ errMsg: `preVerifyJSAPI:unknown ${secrets.join(' ')}`, errCode: 99123 }); await f.click();
  const message = f.error(); assert.match(message, /页面鉴权/u); assert.match(message, /99123/u); f.safe(message);
  assert.doesNotMatch(message, /preVerifyJSAPI|unknown/u); assert.equal(f.calls.includes('shareAppMessage'), false);
});
