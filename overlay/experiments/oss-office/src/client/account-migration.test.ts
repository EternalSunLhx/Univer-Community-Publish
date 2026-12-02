import assert from 'node:assert/strict';
import test from 'node:test';
import { JSDOM } from 'jsdom';
import { Workbench } from './workbench.js';
import { WorkspaceDialogs } from './workspace-dialogs.js';
import type { AccountMigrationReview, AccountMigrationState, WorkspaceSession } from './workspace-api.js';

const source = { id: 'wecom-new', username: 'wecom-member', displayName: '企业微信成员' };
const target = { id: 'gitlab-original', username: 'original-member', displayName: '原用户 <img src=x>' };
const session: WorkspaceSession = {
  authenticated: true, user: source, passwordAuthEnabled: false, identityProvider: 'wecom',
  gitlabOAuthEnabled: false, wecomOAuthEnabled: true, gitlabAccountLinkEnabled: true,
  wecomIdentity: { corpId: 'corp', userId: 'member', displayName: source.displayName },
  authenticationMethods: { password: false, email: null, externalIdentities: [] },
};
const review = (changes: Partial<AccountMigrationReview> = {}): AccountMigrationReview => ({
  id: 'opaque-review', source, target, sourceEmpty: true, blockers: [], expiresAt: Date.now() + 60_000, ...changes,
});
const state = (changes: Partial<AccountMigrationState> = {}): AccountMigrationState => ({ enabled: true, status: 'review', review: review(), ...changes });
const json = (body: unknown, status = 200) => new Response(JSON.stringify(body), { status, headers: { 'Content-Type': 'application/json' } });
const tick = () => new Promise<void>(resolve => setImmediate(resolve));
const owners = new WeakMap<HTMLElement, () => void>();
const fetcher = (handler: (path: string, init: RequestInit) => Response | Promise<Response>): typeof fetch =>
  (async (path, init = {}) => handler(String(path), init)) as typeof fetch;

function browser(t: test.TestContext, path = '/home') {
  const dom = new JSDOM('<div id="app"></div>', { url: `http://office.test${path}` });
  const keys = ['window', 'document', 'location', 'history', 'navigator', 'HTMLElement', 'HTMLInputElement', 'FormData', 'Event', 'MouseEvent'];
  const previous = new Map(keys.map(key => [key, Object.getOwnPropertyDescriptor(globalThis, key)]));
  for (const key of keys) Object.defineProperty(globalThis, key, { configurable: true, value: Reflect.get(dom.window, key) });
  Object.defineProperty(dom.window.HTMLDialogElement.prototype, 'showModal', { value(this: HTMLDialogElement) { this.open = true; } });
  Object.defineProperty(dom.window.HTMLDialogElement.prototype, 'close', { value(this: HTMLDialogElement) { this.open = false; this.dispatchEvent(new dom.window.Event('close')); } });
  const root = dom.window.document.querySelector<HTMLElement>('#app')!;
  t.after(() => {
    owners.get(root)?.();
    dom.window.document.querySelectorAll('dialog').forEach(dialog => dialog.close());
    dom.window.close();
    for (const [key, descriptor] of previous) { if (descriptor) Object.defineProperty(globalThis, key, descriptor); else Reflect.deleteProperty(globalThis, key); }
  });
  return root;
}

test('WeCom settings offer the original-account flow without enabling ordinary GitLab login or unlink', t => {
  browser(t);
  const dialogs = new WorkspaceDialogs(fetcher(() => { throw new Error('Settings must not mutate account data.'); }), () => {});
  dialogs.account(session, () => {});
  const entry = document.querySelector<HTMLAnchorElement>('[data-account-migration-start]')!;
  assert.equal(entry.textContent, '关联原GitLab账号');
  assert.equal(new URL(entry.href).pathname, '/api/auth/account-migration/gitlab/start');
  assert.equal(new URL(entry.href).searchParams.get('returnTo'), '/home');
  assert.equal(document.querySelector('[data-gitlab]'), null);
  assert.equal(document.querySelector('a[href^="/api/auth/gitlab/login"]'), null);
  assert.equal(document.querySelector<HTMLButtonElement>('[data-wecom]')!.disabled, true);
  assert.match(document.querySelector('[data-account-migration]')!.textContent!, /先验证原 GitLab 身份，再确认/u);
  assert.match(document.querySelector('[data-account-migration]')!.textContent!, /不会自动合并或删除/u);
});

test('account migration entry requires both the retained GitLab configuration and a bound WeCom identity', t => {
  browser(t);
  const dialogs = new WorkspaceDialogs(fetcher(() => { throw new Error('Unexpected request.'); }), () => {});
  dialogs.account({ ...session, gitlabAccountLinkEnabled: false }, () => {});
  assert.equal(document.querySelector('[data-account-migration-start]'), null);
  assert.match(document.querySelector('[data-account-migration]')!.textContent!, /GITLAB_ISSUER_URL \/ GITLAB_CLIENT_ID \/ GITLAB_CLIENT_SECRET/u);
  document.querySelector<HTMLDialogElement>('dialog')!.close();
  dialogs.account({ ...session, wecomIdentity: null }, () => {});
  assert.equal(document.querySelector('[data-account-migration-start]'), null);
  assert.match(document.querySelector('[data-account-migration]')!.textContent!, /请先绑定企业微信/u);
  document.querySelector<HTMLDialogElement>('dialog')!.close();
  dialogs.account({ ...session, identityProvider: 'gitlab', gitlabOAuthEnabled: true }, () => {});
  assert.equal(document.querySelector('[data-account-migration]'), null);
});

test('review only reads account state until one explicit confirmation POST succeeds', async t => {
  browser(t);
  const calls: { path: string; init: RequestInit }[] = [];
  let release!: (response: Response) => void, refreshed = 0;
  const pending = new Promise<Response>(resolve => { release = resolve; });
  const dialogs = new WorkspaceDialogs(fetcher((path, init) => {
    calls.push({ path, init });
    if (path === '/api/auth/account-migration') return json(state());
    assert.equal(path, '/api/auth/account-migration/confirm'); return pending;
  }), () => {});
  await dialogs.accountMigration(session, async () => { refreshed++; });
  const dialog = document.querySelector<HTMLDialogElement>('dialog')!;
  assert.deepEqual(calls.map(call => [call.init.method ?? 'GET', call.path]), [['GET', '/api/auth/account-migration']]);
  assert.match(dialog.textContent!, /wecom-new/u); assert.match(dialog.textContent!, /gitlab-original/u);
  assert.match(dialog.textContent!, /@wecom-member/u); assert.match(dialog.textContent!, /@original-member/u);
  assert.match(dialog.textContent!, /原用户 <img src=x>/u); assert.equal(dialog.querySelector('img'), null);
  assert.match(dialog.textContent!, /保留原账号的全部文件、团队和访问权限/u);
  const confirm = dialog.querySelector<HTMLButtonElement>('[data-confirm-account-migration]')!;
  confirm.click(); confirm.click();
  assert.equal(calls.length, 2); assert.equal(confirm.disabled, true); assert.equal(refreshed, 0);
  assert.equal(calls[1]!.init.method, 'POST'); assert.equal(calls[1]!.init.credentials, 'same-origin');
  assert.deepEqual(JSON.parse(String(calls[1]!.init.body)), { reviewId: 'opaque-review' });
  release(json({ migrated: true, user: target })); await tick();
  assert.equal(refreshed, 1); assert.equal(document.querySelector('dialog'), null);
});

for (const [name, data, message] of [
  ['nonempty current account', state({ review: review({ sourceEmpty: false, blockers: ['当前账号仍拥有文件 <img src=x>'] }) }), '当前新账号已有内容'],
  ['server blocker', state({ status: 'blocked', review: review({ blockers: ['原账号已绑定其他企业微信成员'] }) }), '原账号已绑定其他企业微信成员'],
  ['blocked status without details', state({ status: 'blocked' }), '账号状态暂不满足关联条件'],
  ['expired review', state({ review: review({ expiresAt: Date.now() - 1 }) }), '确认信息已过期'],
] as const) {
  test(`migration review blocks confirmation for ${name}`, async t => {
    browser(t); let calls = 0;
    const dialogs = new WorkspaceDialogs(fetcher((path, init) => {
      calls++; assert.equal(path, '/api/auth/account-migration'); assert.equal(init.method, undefined); return json(data);
    }), () => {});
    await dialogs.accountMigration(session, async () => { assert.fail('A blocked review cannot switch accounts.'); });
    assert.match(document.querySelector('dialog')!.textContent!, new RegExp(message, 'u'));
    assert.equal(document.querySelector('img'), null);
    const confirm = document.querySelector<HTMLButtonElement>('[data-confirm-account-migration]')!;
    assert.equal(confirm.disabled, true); confirm.click(); await tick(); assert.equal(calls, 1);
  });
}

test('a missing original local account shows the server explanation without a confirmation action', async t => {
  browser(t);
  const dialogs = new WorkspaceDialogs(fetcher(() => json(state({ status: 'blocked', review: undefined,
    error: { code: 'MIGRATION_TARGET_NOT_FOUND', message: '此 GitLab 身份尚未关联原 OfficeLab 账号 <img src=x>' } }))), () => {});
  await dialogs.accountMigration(session, async () => { assert.fail('Missing target cannot migrate.'); });
  assert.match(document.querySelector('dialog')!.textContent!, /此 GitLab 身份尚未关联原 OfficeLab 账号 <img src=x>/u);
  assert.equal(document.querySelector('img'), null);
  assert.equal(document.querySelector('[data-confirm-account-migration]'), null);
  assert.ok(document.querySelector('[data-account-migration-start]'));
});

test('a failed confirmation stays in the current account and displays the server error safely', async t => {
  browser(t); let refreshed = false;
  const dialogs = new WorkspaceDialogs(fetcher(path => path === '/api/auth/account-migration' ? json(state())
    : json({ error: { code: 'MIGRATION_SOURCE_NOT_EMPTY', message: '当前账号状态已变化 <img src=x>' } }, 409)), () => {});
  await dialogs.accountMigration(session, async () => { refreshed = true; });
  const confirm = document.querySelector<HTMLButtonElement>('[data-confirm-account-migration]')!;
  confirm.click(); await tick();
  assert.equal(refreshed, false); assert.equal(confirm.disabled, false);
  assert.match(document.querySelector('[data-error]')!.textContent!, /当前账号状态已变化 <img src=x>/u);
  assert.equal(document.querySelector('img'), null);
});

test('already-linked original accounts may contain files and accept an idempotent success response', async t => {
  browser(t); let refreshed = 0;
  const dialogs = new WorkspaceDialogs(fetcher(path => path === '/api/auth/account-migration'
    ? json(state({ review: review({ source: target, target, alreadyLinked: true, sourceEmpty: false }) }))
    : json({ migrated: false, alreadyLinked: true, user: target })), () => {});
  await dialogs.accountMigration({ ...session, user: target }, async () => { refreshed++; });
  const confirm = document.querySelector<HTMLButtonElement>('[data-confirm-account-migration]')!;
  assert.equal(confirm.disabled, false); assert.match(confirm.textContent!, /保留现有关联/u);
  confirm.click(); await tick(); assert.equal(refreshed, 1); assert.equal(document.querySelector('dialog'), null);
});

test('callback review cleans its marker and confirmation reloads the authoritative cookie session and original files', async t => {
  const root = browser(t, '/home?accountMigration=review&space=new-space&folder=new-folder');
  const calls: string[] = []; let switched = false, sessionReads = 0;
  const workbench = new Workbench(root, { fetcher: fetcher((path, init) => {
    calls.push(`${init.method ?? 'GET'} ${path}`);
    if (path === '/api/session') { sessionReads++; return json(switched ? { ...session, user: target } : session); }
    if (path === '/api/spaces') return json({ spaces: [{ id: switched ? 'original-space' : 'new-space', name: '个人空间', type: 'personal', role: 'owner', canCreate: true }] });
    if (path.startsWith('/api/nodes?')) return json({ items: switched ? [{ id: 'old-node', name: '原账号已有文档', kind: 'doc', documentId: 'old-doc', spaceId: 'original-space', parentId: null, updatedAt: '', role: 'owner' }] : [], breadcrumbs: [], canCreate: true });
    if (path === '/api/auth/account-migration') return json(state());
    if (path === '/api/auth/account-migration/confirm') {
      switched = true;
      return json({ migrated: true, user: { id: 'untrusted-return-user', username: 'ignored', displayName: '忽略返回快照' } });
    }
    assert.fail(`Unexpected request: ${path}`);
  }) });
  owners.set(root, () => workbench.dispose()); await workbench.start();
  assert.equal(new URL(location.href).searchParams.has('accountMigration'), false);
  assert.equal(new URL(location.href).searchParams.get('folder'), 'new-folder');
  assert.equal(calls.some(call => call.startsWith('POST ')), false);
  document.querySelector<HTMLButtonElement>('[data-confirm-account-migration]')!.click(); await tick(); await tick();
  assert.equal(sessionReads, 2); assert.equal(location.pathname, '/'); assert.equal(location.search, '');
  assert.match(root.querySelector('.account-label')!.textContent!, /原用户 <img src=x>/u);
  assert.match(root.textContent!, /原账号已有文档/u); assert.doesNotMatch(root.textContent!, /忽略返回快照/u);
  const confirmation = calls.indexOf('POST /api/auth/account-migration/confirm');
  assert.deepEqual(calls.slice(confirmation + 1), ['GET /api/session', 'GET /api/spaces', 'GET /api/nodes?spaceId=original-space']);
});

test('a failed callback opens a useful retry message without submitting or switching the session', async t => {
  const root = browser(t, '/home?accountMigration=failed'); let writes = 0;
  const workbench = new Workbench(root, { fetcher: fetcher((path, init) => {
    if (init.method && init.method !== 'GET') writes++;
    if (path === '/api/session') return json(session);
    if (path === '/api/spaces') return json({ spaces: [] });
    if (path === '/api/auth/account-migration') return json({ enabled: true, status: 'idle' });
    assert.fail(`Unexpected request: ${path}`);
  }) });
  owners.set(root, () => workbench.dispose()); await workbench.start();
  assert.equal(writes, 0); assert.equal(new URL(location.href).searchParams.has('accountMigration'), false);
  assert.match(document.querySelector('dialog')!.textContent!, /身份验证未完成/u);
  assert.ok(document.querySelector('[data-account-migration-start]'));
  assert.equal(document.querySelector('[data-confirm-account-migration]'), null);
});
