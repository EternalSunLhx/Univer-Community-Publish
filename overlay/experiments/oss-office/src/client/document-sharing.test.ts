import assert from 'node:assert/strict';
import test from 'node:test';
import { JSDOM } from 'jsdom';
import { WorkspaceDialogs } from './workspace-dialogs.js';
import type { NodeItem, Sharing } from './workspace-api.js';
import type { WecomSharing } from './wecom-share.js';

const reply = (body: unknown, status = 200) => new Response(JSON.stringify(body), { status, headers: { 'Content-Type': 'application/json' } });
const tick = () => new Promise<void>(resolve => setImmediate(resolve));
const node: NodeItem = { id: 'node', documentId: 'document', name: '团队方案', kind: 'sheet', spaceId: 'team', parentId: null, updatedAt: '', role: 'admin', canManage: true };
const metadata = (overrides: Partial<Sharing> = {}): Sharing => ({ ownerId: 'owner', role: 'admin', canManage: true, scope: 'team', grants: [],
  policy: { mode: 'restricted', role: 'viewer', userIds: [], groupIds: [] }, users: [], groups: [], groupProvider: 'gitlab', groupsEnabled: true, gitlabGroupsEnabled: true, ...overrides });

function browser(t: test.TestContext) {
  const dom = new JSDOM('<div></div>', { url: 'https://office.test/?document=document' });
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
  return { copied };
}
function change(selector: string, value: string) {
  const select = document.querySelector<HTMLSelectElement>(selector)!; select.value = value; select.dispatchEvent(new Event('change', { bubbles: true }));
}
function submit() { document.querySelector('[data-sharing-policy]')!.dispatchEvent(new Event('submit', { bubbles: true, cancelable: true })); }
const disabledWecom: WecomSharing = { configuration: async () => ({ enabled: false }), share: async () => { throw new Error('must not share'); } };

for (const kind of ['sheet', 'doc', 'slide'] as const) test(`${kind} team administrators explicitly save a document-only link policy before copying or native sharing`, async t => {
  const fixture = browser(t), writes: unknown[] = [], native: unknown[] = [];
  let finish!: () => void;
  const dialogs = new WorkspaceDialogs((async (_path, init = {}) => {
    if (init.method !== 'PUT') return reply(metadata());
    const payload = JSON.parse(String(init.body)); writes.push(payload);
    await new Promise<void>(resolve => { finish = resolve; });
    return reply(metadata({ policy: { ...payload, userIds: [], groupIds: [] } }));
  }) as typeof fetch, () => {}, { configuration: async () => ({ enabled: true, corpId: 'test' }), share: async value => { native.push(value); return 'shared'; } });
  await dialogs.share({ ...node, kind }, [{ id: 'team', name: '团队', type: 'team', role: 'admin', canCreate: true }]); await tick();
  assert.match(document.querySelector('dialog')!.textContent!, /不会将接收者加入团队/u);
  assert.match(document.querySelector('dialog')!.textContent!, /已有团队成员权限不会降低/u);
  const modes = document.querySelector<HTMLSelectElement>('[data-share-mode]')!;
  assert.deepEqual([...modes.options].map(option => option.value), ['restricted', 'link', 'users', 'groups']);
  change('[data-share-mode]', 'link'); change('[data-share-role]', 'editor');
  const copy = document.querySelector<HTMLButtonElement>('[data-copy]')!, share = document.querySelector<HTMLButtonElement>('[data-wecom-share]')!;
  assert.equal(copy.disabled, true); assert.equal(share.disabled, true); assert.deepEqual(writes, []);
  copy.click(); share.click(); await tick(); assert.deepEqual(fixture.copied, []); assert.deepEqual(native, []);
  submit(); await tick(); assert.deepEqual(writes, [{ mode: 'link', role: 'editor' }]); assert.equal(copy.disabled, true);
  finish(); await tick(); assert.equal(copy.disabled, false); assert.equal(share.disabled, false);
  copy.click(); await tick(); assert.deepEqual(fixture.copied, ['https://office.test/?document=document']);
  share.click(); await tick(); assert.equal(native.length, 1); assert.equal(document.querySelector('dialog'), null);
});

test('selected OfficeLab accounts are explicit removable chips and share a single saved role', async t => {
  browser(t); t.mock.timers.enable({ apis: ['setTimeout'] }); const writes: unknown[] = [];
  const dialogs = new WorkspaceDialogs((async (input, init = {}) => {
    if (String(input).startsWith('/api/users')) return reply({ users: [{ id: 'owner', username: 'owner', displayName: '所有者' }, { id: 'bob', username: 'bob', displayName: 'Bob <安全>' }] });
    if (init.method === 'PUT') { const payload = JSON.parse(String(init.body)); writes.push(payload); return reply(metadata({ policy: { ...payload, groupIds: [] } })); }
    return reply(metadata());
  }) as typeof fetch, () => {}, disabledWecom);
  await dialogs.share(node, []); change('[data-share-mode]', 'users');
  const input = document.querySelector<HTMLInputElement>('[data-policy-user-query]')!; input.value = 'bo'; input.dispatchEvent(new Event('input', { bubbles: true }));
  t.mock.timers.tick(200); await tick();
  assert.equal(document.querySelector('[data-policy-user-result] option[value="owner"]'), null);
  change('[data-policy-user-result]', 'bob'); document.querySelector<HTMLButtonElement>('[data-add-policy-user]')!.click();
  assert.match(document.querySelector('[data-selected-users]')!.textContent!, /Bob <安全>/u); assert.equal(document.querySelector('安全'), null);
  document.querySelector<HTMLButtonElement>('[data-remove-policy-user="bob"]')!.click();
  assert.equal(document.querySelector('[data-remove-policy-user]'), null); assert.deepEqual(writes, []);
  change('[data-policy-user-result]', 'bob'); document.querySelector<HTMLButtonElement>('[data-add-policy-user]')!.click(); change('[data-share-role]', 'editor'); submit(); await tick();
  assert.deepEqual(writes, [{ mode: 'users', role: 'editor', userIds: ['bob'] }]);
});

test('GitLab group scope failures offer actor-bound reauthorization, and successful candidates become removable chips', async t => {
  browser(t); t.mock.timers.enable({ apis: ['setTimeout'] }); let authorized = false; const writes: unknown[] = [];
  const dialogs = new WorkspaceDialogs((async (input, init = {}) => {
    if (String(input).startsWith('/api/integrations/groups')) return authorized ? reply({ groups: [{ id: '42', fullPath: 'design/platform' }] }) : reply({ error: { code: 'GITLAB_REAUTH_REQUIRED', message: 'server message' } }, 401);
    if (init.method === 'PUT') { const payload = JSON.parse(String(init.body)); writes.push(payload); return reply(metadata({ policy: { ...payload, userIds: [] } })); }
    return reply(metadata());
  }) as typeof fetch, () => {}, disabledWecom);
  await dialogs.share(node, []); change('[data-share-mode]', 'groups'); await tick();
  assert.match(document.querySelector('[data-group-message]')!.textContent!, /read_api/u);
  const reauthorize = document.querySelector<HTMLAnchorElement>('[data-gitlab-reauthorize]')!;
  assert.equal(reauthorize.hidden, false); assert.equal(new URL(reauthorize.href).pathname, '/api/auth/gitlab/link');
  assert.equal(new URL(reauthorize.href).searchParams.get('returnTo'), '/?document=document');
  authorized = true; const input = document.querySelector<HTMLInputElement>('[data-policy-group-query]')!; input.value = 'design'; input.dispatchEvent(new Event('input', { bubbles: true }));
  t.mock.timers.tick(200); await tick();
  assert.equal(reauthorize.hidden, true); change('[data-policy-group-result]', '42'); document.querySelector<HTMLButtonElement>('[data-add-policy-group]')!.click();
  assert.match(document.querySelector('[data-selected-groups]')!.textContent!, /design\/platform/u);
  document.querySelector<HTMLButtonElement>('[data-remove-policy-group="42"]')!.click(); assert.equal(document.querySelector('[data-remove-policy-group]'), null);
  change('[data-policy-group-result]', '42'); document.querySelector<HTMLButtonElement>('[data-add-policy-group]')!.click(); submit(); await tick();
  assert.deepEqual(writes, [{ mode: 'groups', role: 'viewer', groupIds: ['42'] }]);
});

test('authorized viewers can copy saved document links but never receive policy controls', async t => {
  const fixture = browser(t), calls: string[] = [];
  await new WorkspaceDialogs((async (path, init = {}) => { calls.push(`${init.method ?? 'GET'} ${String(path)}`); return reply(metadata({ canManage: false, role: 'viewer' })); }) as typeof fetch, () => {}, disabledWecom).share({ ...node, canManage: false, role: 'viewer' }, []);
  assert.equal(document.querySelector('[data-sharing-policy]'), null);
  document.querySelector<HTMLButtonElement>('[data-copy]')!.click(); await tick();
  assert.equal(fixture.copied.length, 1); assert.deepEqual(calls, ['GET /api/nodes/node/sharing']);
});

test('WeCom group sharing uses generic directory candidates and explains administrator permissions without a GitLab link', async t => {
  browser(t); t.mock.timers.enable({ apis: ['setTimeout'] }); let available = false; const writes: unknown[] = [];
  const details = metadata({ groupProvider: 'wecom', groupsEnabled: true, gitlabGroupsEnabled: false });
  const dialogs = new WorkspaceDialogs((async (input, init = {}) => {
    if (String(input).startsWith('/api/integrations/groups')) return available ? reply({ groups: [{ id: 'department:42', fullPath: '设计部/平台组' }] }) : reply({ error: { code: 'WECOM_DIRECTORY_FORBIDDEN', message: 'server message' } }, 403);
    if (init.method === 'PUT') { const payload = JSON.parse(String(init.body)); writes.push(payload); return reply({ ...details, policy: { ...payload, userIds: [] } }); }
    return reply(details);
  }) as typeof fetch, () => {}, disabledWecom);
  await dialogs.share(node, []); change('[data-share-mode]', 'groups'); await tick();
  assert.match(document.querySelector('[data-groups-picker]')!.textContent!, /企业微信部门或标签/u);
  assert.match(document.querySelector('[data-group-message]')!.textContent!, /可见范围和通讯录权限/u);
  assert.equal(document.querySelector('[data-gitlab-reauthorize]'), null);
  available = true; const input = document.querySelector<HTMLInputElement>('[data-policy-group-query]')!; input.value = '平台'; input.dispatchEvent(new Event('input', { bubbles: true }));
  t.mock.timers.tick(200); await tick(); change('[data-policy-group-result]', 'department:42'); document.querySelector<HTMLButtonElement>('[data-add-policy-group]')!.click();
  assert.match(document.querySelector('[data-selected-groups]')!.textContent!, /设计部\/平台组/u); submit(); await tick();
  assert.deepEqual(writes, [{ mode: 'groups', role: 'viewer', groupIds: ['department:42'] }]);
});

test('failed policy saves keep unsaved changes and block both copy and native sharing', async t => {
  const fixture = browser(t); let shared = 0;
  await new WorkspaceDialogs((async (_path, init = {}) => init.method === 'PUT' ? reply({ error: { message: '保存失败，请重试。' } }, 409) : reply(metadata())) as typeof fetch, () => {},
    { configuration: async () => ({ enabled: true, corpId: 'test' }), share: async () => { shared++; return 'shared'; } }).share(node, []);
  await tick(); change('[data-share-mode]', 'link'); submit(); await tick();
  assert.match(document.querySelector('[data-error]')!.textContent!, /保存失败/u);
  assert.equal(document.querySelector<HTMLButtonElement>('[data-copy]')!.disabled, true);
  assert.equal(document.querySelector<HTMLButtonElement>('[data-wecom-share]')!.disabled, true);
  document.querySelector<HTMLButtonElement>('[data-copy]')!.click(); document.querySelector<HTMLButtonElement>('[data-wecom-share]')!.click(); await tick();
  assert.deepEqual(fixture.copied, []); assert.equal(shared, 0); assert.equal(document.querySelector<HTMLButtonElement>('[data-save-sharing]')!.disabled, false);
});

test('unlinked WeCom group access offers its own actor-bound link route', async t => {
  browser(t);
  await new WorkspaceDialogs((async input => String(input).startsWith('/api/integrations/groups')
    ? reply({ error: { code: 'WECOM_LINK_REQUIRED', message: 'server message' } }, 403)
    : reply(metadata({ groupProvider: 'wecom', groupsEnabled: true, gitlabGroupsEnabled: false }))) as typeof fetch, () => {}, disabledWecom).share(node, []);
  change('[data-share-mode]', 'groups'); await tick();
  assert.match(document.querySelector('[data-group-message]')!.textContent!, /绑定企业微信/u);
  const bind = document.querySelector<HTMLAnchorElement>('[data-wecom-link]')!;
  assert.equal(bind.hidden, false); assert.equal(new URL(bind.href).pathname, '/api/auth/wecom/link');
  assert.equal(new URL(bind.href).searchParams.get('returnTo'), '/?document=document');
  assert.equal(document.querySelector('[data-gitlab-reauthorize]'), null);
});

test('legacy direct roles are displayed accurately and an unchanged restricted policy can explicitly replace them before copying', async t => {
  const fixture = browser(t), writes: unknown[] = []; let finish!: () => void;
  const before = metadata({ hasLegacySharing: true, grants: [
    { userId: 'bob', username: 'bob', displayName: 'Bob', role: 'editor' },
    { userId: 'carol', username: 'carol', displayName: 'Carol', role: 'viewer' },
  ] });
  await new WorkspaceDialogs((async (_path, init = {}) => {
    if (init.method !== 'PUT') return reply(before);
    writes.push(JSON.parse(String(init.body))); await new Promise<void>(resolve => { finish = resolve; });
    return reply(metadata({ hasLegacySharing: false }));
  }) as typeof fetch, () => {}, disabledWecom).share({ ...node, spaceId: 'personal' }, []);
  const warning = document.querySelector<HTMLElement>('[data-legacy-sharing]')!, copy = document.querySelector<HTMLButtonElement>('[data-copy]')!, save = document.querySelector<HTMLButtonElement>('[data-save-sharing]')!;
  assert.equal(warning.hidden, false); assert.match(warning.textContent!, /保存将替换此文档旧版直接分享/u);
  assert.equal(document.querySelector('[data-legacy-user="bob"] .role-badge')!.textContent, '可编辑');
  assert.equal(document.querySelector('[data-legacy-user="carol"] .role-badge')!.textContent, '只读');
  assert.equal(save.disabled, false); assert.equal(save.textContent, '保存并替换旧版分享'); assert.equal(copy.disabled, true); assert.deepEqual(writes, []);
  submit(); await tick(); assert.deepEqual(writes, [{ mode: 'restricted', role: 'viewer' }]); assert.equal(copy.disabled, true);
  finish(); await tick(); assert.equal(warning.hidden, true); assert.equal(warning.textContent, ''); assert.equal(copy.disabled, false);
  copy.click(); await tick(); assert.equal(fixture.copied.length, 1);
});

test('legacy direct sharing does not force an authorized viewer to manage or migrate it before copying', async t => {
  const fixture = browser(t);
  await new WorkspaceDialogs((async () => reply(metadata({ hasLegacySharing: true, canManage: false, role: 'viewer', grants: [] }))) as typeof fetch, () => {}, disabledWecom).share({ ...node, canManage: false }, []);
  assert.equal(document.querySelector('[data-sharing-policy]'), null); assert.equal(document.querySelector<HTMLElement>('[data-legacy-sharing]')!.hidden, true);
  document.querySelector<HTMLButtonElement>('[data-copy]')!.click(); await tick(); assert.equal(fixture.copied.length, 1);
});
