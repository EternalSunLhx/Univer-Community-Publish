import assert from 'node:assert/strict';
import test from 'node:test';
import { JSDOM } from 'jsdom';
import { WorkspaceDialogs } from './workspace-dialogs.js';
import { WecomShareClient, WECOM_SDK_VERSION, WECOM_SDK_PATH, WECOM_SDK_INTEGRITY, type WecomSharing, type WecomSignature, type WecomShareLink } from './wecom-share.js';
import type { NodeItem } from './workspace-api.js';

const reply = (body: unknown, status = 200) => new Response(JSON.stringify(body), { status, headers: { 'content-type': 'application/json' } });
const tick = () => new Promise<void>(resolve => setImmediate(resolve));
const link: WecomShareLink = { title: '项目方案', link: 'https://office.test:16666/?document=document' };
const signature: WecomSignature = { timestamp: 1795838000, nonceStr: 'nonce', signature: 'signed-page' };
const node: NodeItem = { id: 'node', documentId: 'document', name: link.title, kind: 'doc', spaceId: 'personal', parentId: null,
  updatedAt: '', role: 'viewer', canRename: false, canDelete: false, canManage: false };

function browser(t: test.TestContext) {
  const dom = new JSDOM('<div></div>', { url: 'https://office.test:16666/?space=personal&folder=folder' });
  const keys = ['window', 'document', 'location', 'navigator', 'HTMLElement', 'HTMLInputElement', 'Event', 'MouseEvent'];
  const previous = new Map(keys.map(key => [key, Object.getOwnPropertyDescriptor(globalThis, key)]));
  for (const key of keys) Object.defineProperty(globalThis, key, { configurable: true, value: Reflect.get(dom.window, key) });
  Object.defineProperty(dom.window.HTMLDialogElement.prototype, 'showModal', { value(this: HTMLDialogElement) { this.open = true; } });
  Object.defineProperty(dom.window.HTMLDialogElement.prototype, 'close', { value(this: HTMLDialogElement) { this.open = false; this.dispatchEvent(new dom.window.Event('close')); } });
  const copied: string[] = [];
  Object.defineProperty(dom.window.navigator, 'clipboard', { configurable: true, value: { writeText: async (value: string) => { copied.push(value); } } });
  t.after(() => { dom.window.close(); for (const [key, descriptor] of previous) {
    if (descriptor) Object.defineProperty(globalThis, key, descriptor); else Reflect.deleteProperty(globalThis, key);
  } });
  return { dom, copied };
}

function sdk(options: { wecom?: boolean; supported?: boolean; outcome?: 'success' | 'cancel' | 'fail' } = {}) {
  const registrations: { corpId: string; jsApiList: string[]; getConfigSignature(url: string): Promise<WecomSignature> }[] = [];
  const shares: unknown[] = [], checks: unknown[] = [];
  const value = {
    SDK_VERSION: WECOM_SDK_VERSION, env: { isWeCom: options.wecom ?? true },
    register: (input: typeof registrations[number]) => { registrations.push(input); },
    async checkJsApi(input: unknown) { checks.push(input); return { errMsg: 'checkJsApi:ok', errCode: 0, checkResult: { shareAppMessage: options.supported ?? true } }; },
    async shareAppMessage(input: unknown) {
      shares.push(input);
      if (options.outcome === 'cancel') throw { errMsg: 'shareAppMessage:cancel', errCode: 0 };
      if (options.outcome === 'fail') throw { errMsg: 'shareAppMessage:fail permission denied', errCode: -1 };
      return { errMsg: 'shareAppMessage:ok', errCode: 0 };
    },
  };
  return { value, registrations, shares, checks };
}
function installSdk(value: unknown) { Object.defineProperty(window, 'ww', { configurable: true, value }); }

test('disabled WeCom configuration never loads a native SDK or requests a signature', async t => {
  browser(t); const paths: string[] = []; let loaded = 0;
  const client = new WecomShareClient((async path => { paths.push(String(path)); return reply({ enabled: false }); }) as typeof fetch,
    async () => { loaded++; throw new Error('must not load'); });
  assert.deepEqual(await client.configuration(), { enabled: false }); await assert.rejects(client.share(link), /尚未启用/u);
  assert.deepEqual(paths, ['/api/integrations/wecom']); assert.equal(loaded, 0); assert.equal(document.querySelector('script'), null);
});

test('configured native sharing uses only the authenticated corp signature route and never grants access or sends backend messages', async t => {
  browser(t); const calls: { path: string; init: RequestInit }[] = []; let loads = 0; const shared: WecomShareLink[] = [];
  const client = new WecomShareClient((async (input, init = {}) => {
    const path = String(input); calls.push({ path, init });
    return path === '/api/integrations/wecom' ? reply({ enabled: true, corpId: 'ww-example' }) : reply(signature);
  }) as typeof fetch, async (corpId, sign) => {
    loads++; assert.equal(corpId, 'ww-example'); assert.deepEqual(await sign(location.href), signature);
    return { share: async value => { shared.push(value); return 'shared'; } };
  });
  await client.configuration(); assert.equal(loads, 0, 'Opening a dialog must not open the native picker.');
  assert.equal(await client.share(link), 'shared'); assert.equal(await client.share(link), 'shared');
  assert.equal(loads, 1); assert.deepEqual(shared, [link, link]);
  assert.deepEqual(calls.map(call => call.path), ['/api/integrations/wecom', '/api/integrations/wecom/signature']);
  assert.equal(calls[1]!.init.method, 'POST'); assert.equal(calls[1]!.init.credentials, 'same-origin');
  assert.deepEqual(JSON.parse(String(calls[1]!.init.body)), { url: location.href });
});

test('the native driver loads the fixed same-origin SDK lazily with integrity and opens the built-in recipient picker', async t => {
  const f = browser(t), native = sdk();
  const client = new WecomShareClient((async () => reply({ enabled: true, corpId: 'ww-example' })) as typeof fetch);
  await client.configuration(); assert.equal(document.querySelector('script'), null);
  const sharing = client.share(link); await tick();
  const script = document.querySelector<HTMLScriptElement>('script[data-wecom-sdk]')!;
  assert.equal(script.src, new URL(WECOM_SDK_PATH, location.origin).href); assert.equal(script.integrity, WECOM_SDK_INTEGRITY);
  assert.equal(script.dataset.wecomSdk, WECOM_SDK_VERSION);
  assert.equal(script.crossOrigin, 'anonymous'); assert.equal(script.async, true);
  installSdk(native.value); script.dispatchEvent(new f.dom.window.Event('load'));
  assert.equal(await sharing, 'shared');
  assert.equal(native.registrations.length, 1); assert.equal(native.registrations[0]!.corpId, 'ww-example');
  assert.deepEqual(native.registrations[0]!.jsApiList, ['shareAppMessage']); assert.deepEqual(native.checks, [{ jsApiList: ['shareAppMessage'] }]);
  assert.deepEqual(native.shares, [{ ...link, desc: '打开文件后仍需登录并具备访问权限。', imgUrl: 'https://office.test:16666/share-icon.png' }]);
});

test('ordinary browsers and unsupported native clients keep the copy-link fallback without invoking a picker', async t => {
  browser(t); const native = sdk({ wecom: false }); installSdk(native.value);
  const client = new WecomShareClient((async () => reply({ enabled: true, corpId: 'ww-example' })) as typeof fetch);
  await assert.rejects(client.share(link), /企业微信客户端/u); assert.equal(native.registrations.length, 0); assert.equal(native.shares.length, 0);
  const old = sdk({ supported: false }); installSdk(old.value);
  await assert.rejects(client.share(link), /不支持/u); assert.equal(old.shares.length, 0);
});

test('native user cancellation is a normal result while other native failures remain retryable errors', async t => {
  browser(t); const native = sdk({ outcome: 'cancel' }); installSdk(native.value);
  const fetcher = (async () => reply({ enabled: true, corpId: 'ww-example' })) as typeof fetch;
  assert.equal(await new WecomShareClient(fetcher).share(link), 'cancelled');
  const failed = sdk({ outcome: 'fail' }); installSdk(failed.value);
  await assert.rejects(new WecomShareClient(fetcher).share(link), /分享未完成/u);
});

test('a failed script load can be retried without retaining a failed loader or duplicate scripts', async t => {
  const f = browser(t), client = new WecomShareClient((async () => reply({ enabled: true, corpId: 'ww-example' })) as typeof fetch);
  const first = client.share(link); await tick(); document.querySelector('script')!.dispatchEvent(new f.dom.window.Event('error'));
  await assert.rejects(first, /未能加载/u); assert.equal(document.querySelectorAll('script').length, 0);
  const second = client.share(link); await tick(); const native = sdk(); installSdk(native.value);
  const script = document.querySelector('script')!; script.dispatchEvent(new f.dom.window.Event('load'));
  assert.equal(await second, 'shared'); assert.equal(document.querySelectorAll('script').length, 1);
});

test('external links and incomplete enabled configuration cannot reach the native driver', async t => {
  browser(t); let calls = 0;
  const loader = async () => { calls++; return { share: async () => 'shared' as const }; };
  const incomplete = new WecomShareClient((async () => reply({ enabled: true })) as typeof fetch, loader);
  await assert.rejects(incomplete.share(link), /配置不完整/u);
  const configured = new WecomShareClient((async () => reply({ enabled: true, corpId: 'ww-example' })) as typeof fetch, loader);
  await assert.rejects(configured.share({ ...link, link: 'https://external.test/' }), /当前工作台/u); assert.equal(calls, 0);
});

test('the share dialog only shows the WeCom button when configured and preserves the original copy-link and ACL behavior', async t => {
  const f = browser(t); const requests: string[] = [], notices: string[] = [];
  const fetcher = (async (path, init = {}) => { requests.push(`${init.method ?? 'GET'} ${String(path)}`); return reply({ ownerId: 'owner', role: 'viewer', canManage: false, grants: [] }); }) as typeof fetch;
  const disabled: WecomSharing = { configuration: async () => ({ enabled: false }), share: async () => { assert.fail('must not share'); } };
  const dialogs = new WorkspaceDialogs(fetcher, value => notices.push(value), disabled); await dialogs.share(node, []); await tick();
  assert.equal(document.querySelector('button[data-wecom-share]'), null); assert.equal(document.querySelector('[data-invite]'), null);
  document.querySelector<HTMLButtonElement>('[data-copy]')!.click(); await tick();
  assert.deepEqual(f.copied, [link.link]); assert.match(notices[0]!, /已复制/u);
  assert.deepEqual(requests, ['GET /api/nodes/node/sharing']); assert.match(document.querySelector('dialog')!.textContent!, /仍需要登录并具备访问权限/u);
});

test('a viewer can share a protected link through the native picker and only confirmed success closes its dialog', async t => {
  browser(t); const calls: WecomShareLink[] = [], notices: string[] = [], paths: string[] = []; let finish!: () => void;
  const sharing: WecomSharing = { configuration: async () => ({ enabled: true, corpId: 'ww-example' }), share: value => {
    calls.push(value); return new Promise(resolve => { finish = () => resolve('shared'); });
  } };
  const dialogs = new WorkspaceDialogs((async path => { paths.push(String(path)); return reply({ ownerId: 'owner', role: 'viewer', canManage: false, grants: [] }); }) as typeof fetch,
    value => notices.push(value), sharing);
  await dialogs.share(node, []); await tick(); const dialog = document.querySelector<HTMLDialogElement>('dialog')!;
  const button = dialog.querySelector<HTMLButtonElement>('button[data-wecom-share]')!; assert.equal(calls.length, 0);
  button.click(); button.click(); assert.equal(calls.length, 1); assert.equal(button.disabled, true);
  assert.deepEqual(calls[0], { title: node.name, link: link.link, desc: '打开文件后仍需登录并具备访问权限。' });
  finish(); await tick(); assert.equal(button.disabled, false); assert.equal(document.querySelector('dialog'), null);
  assert.equal(dialog.open, false); assert.equal(dialog.isConnected, false);
  assert.deepEqual(notices, ['已分享到企业微信。']); assert.deepEqual(paths, ['/api/nodes/node/sharing']);
});

test('native cancellation or failure leaves the share window and copy fallback usable, and closing ignores a late config', async t => {
  browser(t); let attempt = 0; const notices: string[] = [];
  const fetcher = (async () => reply({ ownerId: 'owner', role: 'viewer', canManage: false, grants: [] })) as typeof fetch;
  const sharing: WecomSharing = { configuration: async () => ({ enabled: true, corpId: 'ww-example' }), share: async () => {
    if (++attempt === 1) return 'cancelled'; throw new Error('企业微信暂不可用，请复制链接。');
  } };
  const dialogs = new WorkspaceDialogs(fetcher, value => notices.push(value), sharing); await dialogs.share(node, []); await tick();
  const dialog = document.querySelector<HTMLDialogElement>('dialog')!, button = dialog.querySelector<HTMLButtonElement>('button[data-wecom-share]')!;
  button.click(); await tick(); assert.deepEqual(notices, []); assert.equal(dialog.querySelector<HTMLElement>('[data-error]')!.hidden, true);
  assert.equal(document.querySelector('dialog'), dialog); assert.equal(dialog.open, true);
  button.click(); await tick(); assert.match(dialog.querySelector('[data-error]')!.textContent!, /复制链接/u); assert.equal(button.disabled, false);
  assert.equal(document.querySelector('dialog'), dialog); assert.equal(dialog.open, true);
  assert.equal(dialog.querySelector<HTMLButtonElement>('[data-copy]')!.disabled, false); dialog.close();
  let release!: (config: { enabled: boolean }) => void;
  const pending: WecomSharing = { configuration: () => new Promise(resolve => { release = resolve; }), share: async () => 'shared' };
  await new WorkspaceDialogs(fetcher, () => {}, pending).share(node, []); document.querySelector<HTMLDialogElement>('dialog')!.close();
  release({ enabled: true }); await tick(); assert.equal(document.querySelector('dialog'), null); assert.equal(document.querySelector('button[data-wecom-share]'), null);
});

test('success from a dismissed share dialog cannot close a later document dialog or produce a stale notification', async t => {
  browser(t); const notices: string[] = [], completed: (() => void)[] = [];
  const sharing: WecomSharing = { configuration: async () => ({ enabled: true, corpId: 'ww-example' }), share: () => new Promise(resolve => {
    completed.push(() => resolve('shared'));
  }) };
  const dialogs = new WorkspaceDialogs((async () => reply({ ownerId: 'owner', role: 'viewer', canManage: false, grants: [] })) as typeof fetch,
    value => notices.push(value), sharing);
  await dialogs.share(node, []); await tick();
  const first = document.querySelector<HTMLDialogElement>('dialog')!;
  first.querySelector<HTMLButtonElement>('button[data-wecom-share]')!.click(); first.close();
  await dialogs.share({ ...node, id: 'second-node', documentId: 'second-document', name: '另一份文件' }, []); await tick();
  const second = document.querySelector<HTMLDialogElement>('dialog')!;
  completed[0]!(); await tick();
  assert.equal(document.querySelector('dialog'), second); assert.equal(second.open, true); assert.deepEqual(notices, []);
  assert.match(second.querySelector('h2')!.textContent!, /另一份文件/u);
  second.querySelector<HTMLButtonElement>('button[data-wecom-share]')!.click(); completed[1]!(); await tick();
  assert.equal(document.querySelector('dialog'), null); assert.deepEqual(notices, ['已分享到企业微信。']);
});

test('a successful in-flight share closes only its own captured dialog when another dialog is also open', async t => {
  browser(t); let complete!: () => void;
  const sharing: WecomSharing = { configuration: async () => ({ enabled: true, corpId: 'ww-example' }), share: () => new Promise(resolve => {
    complete = () => resolve('shared');
  }) };
  const dialogs = new WorkspaceDialogs((async () => reply({ ownerId: 'owner', role: 'viewer', canManage: false, grants: [] })) as typeof fetch, () => {}, sharing);
  await dialogs.share(node, []); await tick(); const first = document.querySelector<HTMLDialogElement>('dialog')!;
  first.querySelector<HTMLButtonElement>('button[data-wecom-share]')!.click();
  await dialogs.share({ ...node, id: 'later-node', documentId: 'later-document', name: '当前文件' }, []); await tick();
  const second = [...document.querySelectorAll<HTMLDialogElement>('dialog')].find(dialog => dialog !== first)!;
  assert.equal(second.open, true); complete(); await tick();
  assert.equal(first.isConnected, false); assert.equal(document.querySelector('dialog'), second); assert.equal(second.open, true);
});
