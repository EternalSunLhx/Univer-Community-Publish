import assert from 'node:assert/strict';
import test from 'node:test';
import { JSDOM } from 'jsdom';
import { Workbench, parseRoute, routeHref } from './workbench.js';
import { WorkspaceDialogs } from './workspace-dialogs.js';
import { canUnlinkGitLab, type NodeItem, type WorkspaceSession } from './workspace-api.js';

const user = { id: 'alice', username: 'alice', displayName: 'Alice' };
const session: WorkspaceSession = { authenticated: true, user, passwordAuthEnabled: true, gitlabOAuthEnabled: true,
  authenticationMethods: { password: true, email: null, externalIdentities: [{ provider: 'gitlab', providerUsername: 'alice' }] } };
const personal = { id: 'personal', name: 'Alice', type: 'personal', role: 'owner', canCreate: true };
const team = { id: 'team', name: '设计团队', type: 'team', role: 'viewer', canCreate: false };
const folder: NodeItem = { id: 'folder', name: '资料 <安全>', kind: 'folder', spaceId: 'personal', parentId: null,
  updatedAt: '2026-11-27T00:00:00Z', role: 'owner', canRename: true, canDelete: true, canManage: true };
const sheet: NodeItem = { id: 'node', documentId: 'doc', name: '周报', kind: 'sheet', spaceId: 'personal', parentId: 'folder',
  updatedAt: '2026-11-27T00:00:00Z', role: 'viewer', canRename: false, canDelete: false, canManage: false };
const json = (body: unknown, status = 200) => new Response(JSON.stringify(body), { status, headers: { 'Content-Type': 'application/json' } });
const tick = () => new Promise<void>(resolve => setImmediate(resolve));
const owners = new WeakMap<HTMLElement, () => void>();

function browser(t: test.TestContext, path = '/') {
  const dom = new JSDOM('<div id="app"></div>', { url: `http://office.test${path}` });
  const keys = ['window', 'document', 'location', 'history', 'navigator', 'HTMLElement', 'HTMLInputElement', 'FormData', 'Event', 'MouseEvent'];
  const previous = new Map(keys.map(key => [key, Object.getOwnPropertyDescriptor(globalThis, key)]));
  for (const key of keys) Object.defineProperty(globalThis, key, { configurable: true, value: Reflect.get(dom.window, key) });
  Object.defineProperty(dom.window.HTMLDialogElement.prototype, 'showModal', { value(this: HTMLDialogElement) { this.open = true; } });
  Object.defineProperty(dom.window.HTMLDialogElement.prototype, 'close', { value(this: HTMLDialogElement) { this.open = false; this.dispatchEvent(new dom.window.Event('close')); } });
  const root = dom.window.document.querySelector<HTMLElement>('#app')!;
  t.after(() => { owners.get(root)?.(); dom.window.close(); for (const [key, descriptor] of previous) { if (descriptor) Object.defineProperty(globalThis, key, descriptor); else Reflect.deleteProperty(globalThis, key); } });
  return root;
}

function fetcher(handler: (path: string, init: RequestInit) => Response | Promise<Response>): typeof fetch {
  return (async (path, init = {}) => handler(String(path), init)) as typeof fetch;
}
function shellFetch(handler: (path: string, init: RequestInit) => Response | Promise<Response>): typeof fetch {
  return fetcher((path, init) => path === '/api/session' ? json(session) : path === '/api/spaces' ? json({ spaces: [personal, team] }) : handler(path, init));
}

test('GitLab-only login keeps the document return path and shows a friendly OAuth error', async t => {
  const root = browser(t, '/?document=private&oauthError=GITLAB_OAUTH_FAILED');
  const workbench = new Workbench(root, { fetcher: fetcher(() => json({ ...session, authenticated: false, passwordAuthEnabled: false })) });
  owners.set(root, () => workbench.dispose()); await workbench.start();
  assert.equal(root.querySelector('form'), null);
  const login = root.querySelector<HTMLAnchorElement>('.gitlab-button')!;
  assert.equal(new URL(login.href).pathname, '/api/auth/gitlab/login');
  assert.match(new URL(login.href).searchParams.get('returnTo')!, /document=private/u);
  assert.match(root.textContent!, /GitLab 登录未完成/u);
});

test('the file browser escapes names and follows server capabilities and team trash context', async t => {
  const root = browser(t); const paths: string[] = [];
  const workbench = new Workbench(root, { fetcher: shellFetch(path => {
    paths.push(path);
    if (path.startsWith('/api/spaces/team/trash')) return json({ items: [] });
    if (path.includes('parentId=folder')) return json({ items: [sheet], breadcrumbs: [{ id: 'folder', name: folder.name }], canCreate: false });
    return json({ items: [folder], breadcrumbs: [], canCreate: true });
  }) });
  owners.set(root, () => workbench.dispose()); await workbench.start();
  assert.match(root.querySelector('.file-name')!.textContent!, /资料 <安全>/u);
  assert.equal(root.querySelector('安全'), null);
  assert.equal(root.querySelector('[data-action="create-sheet"]')!.getAttribute('aria-label'), '新建表格');
  root.querySelector<HTMLAnchorElement>('.file-name')!.click(); await tick();
  assert.ok(paths.some(path => path.includes('parentId=folder')));
  assert.equal(root.querySelector('[data-action="rename-node"]'), null);
  assert.equal(root.querySelector('[data-action="delete-node"]'), null);
  assert.equal(root.querySelector('.new-menu'), null);
  await workbench.navigate({ space: 'team' });
  assert.match(root.querySelector<HTMLAnchorElement>('[data-view="trash"]')!.href, /space=team/u);
  root.querySelector<HTMLAnchorElement>('[data-view="trash"]')!.click(); await tick();
  assert.ok(paths.includes('/api/spaces/team/trash'));
});

test('new folders submit the current parent and refresh only after server success', async t => {
  const root = browser(t, '/?space=personal&folder=folder'); let submitted: unknown;
  const workbench = new Workbench(root, { fetcher: shellFetch((path, init) => {
    if (path === '/api/folders') { submitted = JSON.parse(String(init.body)); return json({ id: 'created' }, 201); }
    return json({ items: [], breadcrumbs: [{ id: 'folder', name: '资料' }], canCreate: true });
  }) });
  owners.set(root, () => workbench.dispose()); await workbench.start();
  root.querySelector<HTMLButtonElement>('[data-action="create-folder"]')!.click(); await tick();
  const dialog = document.querySelector<HTMLDialogElement>('dialog')!;
  dialog.querySelector<HTMLInputElement>('[name="name"]')!.value = '新资料';
  dialog.querySelector('form')!.dispatchEvent(new Event('submit', { bubbles: true, cancelable: true })); await tick();
  assert.deepEqual(submitted, { spaceId: 'personal', parentId: 'folder', name: '新资料' });
  assert.equal(document.querySelector('dialog'), null);
});

test('personal sharing changes only the selected user grant and team sharing has no per-file invite', async t => {
  browser(t); const calls: { path: string; body?: unknown }[] = [];
  let grants = [{ userId: 'bob', username: 'bob', displayName: 'Bob', role: 'viewer' }];
  const dialogs = new WorkspaceDialogs(fetcher((path, init) => {
    calls.push({ path, ...(init.body ? { body: JSON.parse(String(init.body)) } : {}) });
    if (init.method === 'PUT') grants = [{ ...grants[0]!, role: 'editor' }];
    return json({ ownerId: user.id, role: 'owner', canManage: true, grants, ...(path.includes('team-node') ? { scope: 'team' } : {}) });
  }), () => {});
  await dialogs.share(folder, []);
  const select = document.querySelector<HTMLSelectElement>('[data-grant-role="bob"]')!; select.value = 'editor';
  select.dispatchEvent(new Event('change', { bubbles: true })); await tick();
  assert.deepEqual(calls.at(-1), { path: '/api/nodes/folder/sharing', body: { userId: 'bob', role: 'editor' } });
  document.querySelector<HTMLDialogElement>('dialog')!.close();
  await dialogs.share({ ...sheet, id: 'team-node', spaceId: 'team' }, [{ ...team, type: 'team' }]);
  assert.equal(document.querySelector('[data-invite]'), null);
  assert.match(document.querySelector('dialog')!.textContent!, /继承团队空间的成员权限/u);
});

test('GitLab can only be unlinked when another enabled login method exists', t => {
  browser(t);
  const onlyGitLab = { ...session, passwordAuthEnabled: false, emailAuthEnabled: false,
    authenticationMethods: { password: true, email: 'alice@example.test', externalIdentities: [
      { provider: 'gitlab', providerUsername: 'alice' }, { provider: 'github', providerUsername: 'old' },
    ] } };
  assert.equal(canUnlinkGitLab(onlyGitLab), false);
  const dialogs = new WorkspaceDialogs(fetcher(() => { throw new Error('must not unlink'); }), () => {});
  dialogs.account(onlyGitLab, () => {});
  assert.equal(document.querySelector<HTMLButtonElement>('[data-gitlab]')!.disabled, true);
  assert.equal(canUnlinkGitLab({ ...onlyGitLab, passwordAuthEnabled: true }), true);
  assert.equal(canUnlinkGitLab({ ...onlyGitLab, githubOAuthEnabled: true }), true);
});

test('document runtime is disposed when navigation wins an asynchronous mount', async t => {
  const root = browser(t); let mounted = false; let disposed = 0; let release!: () => void;
  const mounting = new Promise<void>(resolve => { release = resolve; });
  const workbench = new Workbench(root, { fetcher: shellFetch(path => path === '/poc/api/documents/doc'
    ? json({ id: 'doc', title: sheet.name, role: 'viewer', user, schemaVersion: 1, websocketUrl: '/poc/ws/doc', node: sheet })
    : json({ items: [], breadcrumbs: [], canCreate: true })),
  mountEditor: async () => { mounted = true; await mounting; return { canLeave: () => true, dispose: () => { disposed++; } }; } });
  owners.set(root, () => workbench.dispose()); await workbench.start();
  const opening = workbench.navigate({ document: 'doc' }); await tick(); assert.equal(mounted, true);
  await workbench.navigate({ space: 'personal' }); release(); await opening;
  assert.equal(disposed, 1); assert.ok(root.querySelector('.file-browser'));
});

test('route helpers keep explicit views and ignore unknown view values', () => {
  assert.deepEqual(parseRoute('http://office.test/?space=team&folder=f&view=trash'), { space: 'team', folder: 'f', view: 'trash' });
  assert.deepEqual(parseRoute('http://office.test/?view=untrusted'), {});
  assert.equal(routeHref({ space: 'space with spaces', view: 'trash' }), '/?space=space+with+spaces&view=trash');
});
