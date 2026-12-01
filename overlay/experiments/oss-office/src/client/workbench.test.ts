import assert from 'node:assert/strict';
import test from 'node:test';
import { JSDOM } from 'jsdom';
import { Workbench, parseRoute, routeHref } from './workbench.js';
import { WorkspaceDialogs } from './workspace-dialogs.js';
import { canUnlinkGitLab, canUnlinkProvider, officeKindFromFilename, OFFICE_FORMATS, type NodeItem, type OfficeKind, type WorkspaceSession } from './workspace-api.js';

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
  return fetcher((path, init) => path === '/api/session' ? json(session) : path === '/api/spaces' ? json({ spaces: [personal, team] })
    : path === '/api/nodes/suggest-name' ? json({ name: (JSON.parse(String(init.body)) as { name: string }).name }) : handler(path, init));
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

test('WeCom identity selection shows only its login route and preserves the document return path', async t => {
  const root = browser(t, '/?document=private&oauthError=WECOM_OAUTH_FAILED');
  const workbench = new Workbench(root, { fetcher: fetcher(() => json({ ...session, authenticated: false, passwordAuthEnabled: false,
    identityProvider: 'wecom', wecomOAuthEnabled: true, gitlabOAuthEnabled: true })) });
  owners.set(root, () => workbench.dispose()); await workbench.start();
  assert.equal(root.querySelector('.gitlab-button'), null); assert.equal(root.querySelector('form'), null);
  const login = root.querySelector<HTMLAnchorElement>('.wecom-button')!;
  assert.equal(new URL(login.href).pathname, '/api/auth/wecom/login');
  assert.match(new URL(login.href).searchParams.get('returnTo')!, /document=private/u);
  assert.match(root.textContent!, /企业微信 登录未完成/u);
});

test('a disabled active WeCom provider never falls back to an inactive GitLab login button', async t => {
  const root = browser(t);
  const workbench = new Workbench(root, { fetcher: fetcher(() => json({ ...session, authenticated: false, passwordAuthEnabled: false,
    identityProvider: 'wecom', wecomOAuthEnabled: false, gitlabOAuthEnabled: true })) });
  owners.set(root, () => workbench.dispose()); await workbench.start();
  assert.equal(root.querySelector('.gitlab-button'), null); assert.equal(root.querySelector('.wecom-button'), null);
});

test('WeCom account controls follow the active provider and cannot unlink its sole enabled identity', async t => {
  browser(t);
  const onlyWecom: WorkspaceSession = { ...session, identityProvider: 'wecom', passwordAuthEnabled: false, wecomOAuthEnabled: true,
    wecomIdentity: { corpId: 'corp', userId: 'member', displayName: '企业成员' },
    authenticationMethods: { password: true, email: null, externalIdentities: [
      { provider: 'gitlab', providerUsername: 'old-user' },
    ] } };
  assert.equal(canUnlinkProvider(onlyWecom, 'wecom'), false, 'Inactive GitLab credentials are not a fallback.');
  new WorkspaceDialogs(fetcher(() => { throw new Error('must not unlink'); }), () => {}).account(onlyWecom, () => {});
  assert.equal(document.querySelector('[data-gitlab]'), null);
  assert.equal(document.querySelector<HTMLButtonElement>('[data-wecom]')!.disabled, true);
  assert.equal(new URL(document.querySelector<HTMLAnchorElement>('[data-provider-reauthorize]')!.href).pathname, '/api/auth/wecom/link');
  assert.match(document.querySelector('.account-provider')!.textContent!, /企业成员/u);
  assert.equal(canUnlinkProvider({ ...onlyWecom, passwordAuthEnabled: true }, 'wecom'), true);
});

test('WeCom unlink uses its separate identity field and route when a password fallback exists', async t => {
  browser(t); const calls: string[] = []; let changed: WorkspaceSession | undefined;
  const linked: WorkspaceSession = { ...session, identityProvider: 'wecom', wecomOAuthEnabled: true,
    wecomIdentity: { corpId: 'corp', userId: 'member', displayName: '成员' } };
  new WorkspaceDialogs(fetcher((path, init) => { calls.push(`${init.method ?? 'GET'} ${path}`); return json(path === '/api/session' ? { ...linked, wecomIdentity: null } : { ok: true }); }), () => {}).account(linked, next => { changed = next; });
  document.querySelector<HTMLButtonElement>('[data-wecom]')!.click(); await tick();
  assert.deepEqual(calls, ['DELETE /api/auth/wecom', 'GET /api/session']); assert.equal(changed?.wecomIdentity, null);
  assert.equal(document.querySelector('dialog'), null);
});

test('a direct document grant without folder metadata returns to shared files and never reads its team directory', async t => {
  const root = browser(t, '/?document=direct'); const paths: string[] = []; let disposed = 0;
  const workbench = new Workbench(root, { fetcher: fetcher((path) => {
    paths.push(path);
    if (path === '/api/session') return json(session);
    if (path === '/api/spaces') return json({ spaces: [personal] });
    if (path === '/poc/api/documents/direct') return json({ id: 'direct', title: '单独授权文档', kind: 'doc', role: 'viewer', user, schemaVersion: 1, nodeId: 'direct-node', canManage: false, canRename: false });
    if (path === '/api/nodes/direct-node/sharing') return json({ ownerId: 'other', role: 'viewer', canManage: false, scope: 'team', grants: [], policy: { mode: 'link', role: 'viewer', userIds: [], groupIds: [] } });
    if (path === '/api/integrations/wecom') return json({ enabled: false });
    if (path === '/api/shared') return json({ items: [] });
    assert.fail(`Unexpected directory request: ${path}`);
  }), mountEditor: () => ({ dispose: () => { disposed++; }, canLeave: () => true }) });
  owners.set(root, () => workbench.dispose()); await workbench.start();
  const breadcrumb = root.querySelector<HTMLAnchorElement>('[data-part="breadcrumbs"] a')!, back = root.querySelector<HTMLAnchorElement>('[aria-label="返回文件列表"]')!;
  assert.equal(breadcrumb.textContent, '共享给我'); assert.equal(new URL(back.href).search, '?view=shared');
  assert.equal(new URL(breadcrumb.href).search, '?view=shared'); assert.equal(root.querySelector('[data-action="rename-current"]'), null);
  assert.equal(root.textContent!.includes('设计团队'), false); assert.equal(paths.some(path => path.startsWith('/api/nodes?')), false);
  root.querySelector<HTMLButtonElement>('[data-action="share-current"]')!.click(); await tick();
  assert.equal(document.querySelector('[data-sharing-policy]'), null); assert.equal(document.querySelector<HTMLButtonElement>('[data-copy]')!.disabled, false);
  document.querySelector<HTMLDialogElement>('dialog')!.close(); back.click(); await tick();
  assert.equal(root.querySelector('.page-heading h1')!.textContent, '共享给我'); assert.ok(paths.includes('/api/shared')); assert.equal(disposed, 1);
  assert.equal(paths.some(path => path.startsWith('/api/nodes?')), false);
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
  assert.equal(root.querySelector('[data-action="create-sheet"]')!.getAttribute('aria-label'), '新建Excel 表格');
  assert.equal(root.querySelector('[data-action="create-doc"]')!.getAttribute('aria-label'), '新建Word 文档');
  assert.equal(root.querySelector('[data-action="create-slide"]')!.getAttribute('aria-label'), '新建PPT 演示');
  root.querySelector<HTMLAnchorElement>('.file-name')!.click(); await tick();
  assert.ok(paths.some(path => path.includes('parentId=folder')));
  assert.equal(root.querySelector('[data-action="rename-node"]'), null);
  assert.equal(root.querySelector('[data-action="delete-node"]'), null);
  assert.equal(root.querySelector('.new-menu'), null);
  assert.equal(root.querySelector('[data-action="import-office"]'), null);
  await workbench.navigate({ space: 'team' });
  assert.match(root.querySelector<HTMLAnchorElement>('[data-view="trash"]')!.href, /space=team/u);
  root.querySelector<HTMLAnchorElement>('[data-view="trash"]')!.click(); await tick();
  assert.ok(paths.includes('/api/spaces/team/trash?limit=100'));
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
  assert.equal(new URL(document.querySelector<HTMLAnchorElement>('[data-provider-reauthorize]')!.href).pathname, '/api/auth/gitlab/link');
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

test('Office import recognizes only supported OOXML filename extensions', () => {
  assert.equal(officeKindFromFilename('预算.XLSX'), 'sheet');
  assert.equal(officeKindFromFilename('方案.最终.DOCX'), 'doc');
  assert.equal(officeKindFromFilename('汇报.pptx'), 'slide');
  for (const name of ['xlsx', 'test.doc', 'test.ppt', 'test.xlsx.exe', 'test.docx ', '']) assert.equal(officeKindFromFilename(name), null);
});

for (const kind of ['sheet', 'doc', 'slide'] as OfficeKind[]) {
  test(`creating a ${kind} preserves its parent, sends its kind and mounts the matching file`, async t => {
    const root = browser(t, '/?space=personal&folder=folder'); let submitted: unknown; let mountedKind: OfficeKind | undefined;
    const workbench = new Workbench(root, { fetcher: shellFetch((path, init) => {
      if (path === '/api/documents') { submitted = JSON.parse(String(init.body)); return json({ id: `${kind}-document`, kind }, 201); }
      if (path === `/poc/api/documents/${kind}-document`) return json({ id: `${kind}-document`, kind, title: '新文件', role: 'editor', user,
        schemaVersion: 1, transport: kind === 'sheet' ? 'yjs' : 'snapshot', spaceId: 'personal', parentId: 'folder' });
      return json({ items: [], breadcrumbs: [{ id: 'folder', name: '资料' }], canCreate: true });
    }), mountEditor: (_host, bootstrap) => { mountedKind = bootstrap.kind; return { dispose() {}, canLeave: () => true }; } });
    owners.set(root, () => workbench.dispose()); await workbench.start();
    root.querySelector<HTMLButtonElement>(`[data-action="create-${kind}"]`)!.click(); await tick();
    const dialog = document.querySelector<HTMLDialogElement>('dialog')!;
    assert.equal(dialog.querySelector<HTMLInputElement>('[name="name"]')!.value, OFFICE_FORMATS[kind].defaultName);
    dialog.querySelector<HTMLInputElement>('[name="name"]')!.value = '新文件';
    dialog.querySelector('form')!.dispatchEvent(new Event('submit', { bubbles: true, cancelable: true })); await tick();
    assert.deepEqual(submitted, { spaceId: 'personal', parentId: 'folder', name: '新文件', kind });
    assert.equal(mountedKind, kind);
    assert.ok(root.querySelector(`.document-heading .file-icon.${kind}`));
    assert.equal(root.querySelector('[data-office-kind]')!.getAttribute('data-office-kind'), kind);
  });

  test(`importing ${kind} creates the correct type and forwards the actual file once`, async t => {
    const root = browser(t, '/?space=personal&folder=folder'); let submitted: unknown;
    const imports: { file: File; options?: { confirmReplace?: boolean } }[] = [];
    const workbench = new Workbench(root, { fetcher: shellFetch((path, init) => {
      if (path === '/api/documents') { submitted = JSON.parse(String(init.body)); return json({ documentId: 'imported', id: 'node-id' }, 201); }
      if (path === '/poc/api/documents/imported') return json({ id: 'imported', kind, title: '导入文件', role: 'editor', user, schemaVersion: 1, spaceId: 'personal' });
      return json({ items: [], breadcrumbs: [], canCreate: true });
    }), mountEditor: (_host, bootstrap) => {
      assert.equal(bootstrap.kind, kind);
      return { dispose() {}, canLeave: () => true, async importFile(file, options) { imports.push({ file, options }); } };
    } });
    owners.set(root, () => workbench.dispose()); await workbench.start();
    const input = root.querySelector<HTMLInputElement>('[data-office-import]')!;
    assert.equal(input.accept, '.xlsx,.docx,.pptx');
    const file = new File(['actual OOXML bytes belong to converter tests'], `导入文件.${OFFICE_FORMATS[kind].extension}`);
    Object.defineProperty(input, 'files', { configurable: true, value: [file] });
    input.dispatchEvent(new Event('change', { bubbles: true })); await tick();
    assert.deepEqual(submitted, { spaceId: 'personal', parentId: 'folder', name: '导入文件', kind });
    assert.deepEqual(imports, [{ file, options: { confirmReplace: false } }]);
    assert.match(root.querySelector('[data-part="toast"]')!.textContent!, /已导入/u);
    assert.equal(new URL(location.href).searchParams.get('document'), 'imported');
  });

  test(`${kind} file rows and sharing use a document route instead of a folder route`, async t => {
    const root = browser(t);
    const node: NodeItem = { ...sheet, id: `${kind}-node`, kind, documentId: `${kind}-id` };
    const workbench = new Workbench(root, { fetcher: shellFetch(path => path.endsWith('/sharing')
      ? json({ ownerId: user.id, role: 'viewer', canManage: false, grants: [] })
      : json({ items: [node], breadcrumbs: [], canCreate: false })) });
    owners.set(root, () => workbench.dispose()); await workbench.start();
    assert.ok(root.querySelector(`.file-icon.${kind}`));
    assert.equal(new URL(root.querySelector<HTMLAnchorElement>('.file-name')!.href).searchParams.get('document'), `${kind}-id`);
    root.querySelector<HTMLButtonElement>('[data-action="share-node"]')!.click(); await tick();
    const link = new URL(document.querySelector<HTMLInputElement>('[data-link]')!.value);
    assert.equal(link.searchParams.get('document'), `${kind}-id`);
    assert.equal(link.searchParams.has('folder'), false);
    document.querySelector<HTMLDialogElement>('dialog')!.close();
  });
}

test('an unsupported import creates nothing and a failed converter never reports success', async t => {
  const root = browser(t); let creations = 0;
  const workbench = new Workbench(root, { fetcher: shellFetch(path => {
    if (path === '/api/documents') { creations++; return json({ id: 'failed-import' }, 201); }
    if (path === '/poc/api/documents/failed-import') return json({ id: 'failed-import', kind: 'doc', title: '失败文档', role: 'editor', user, schemaVersion: 1, spaceId: 'personal' });
    return json({ items: [], breadcrumbs: [], canCreate: true });
  }), mountEditor: () => ({ dispose() {}, canLeave: () => true, async importFile() { throw new Error('DOCX 内容不受支持。'); } }) });
  owners.set(root, () => workbench.dispose()); await workbench.start();
  const input = root.querySelector<HTMLInputElement>('[data-office-import]')!;
  Object.defineProperty(input, 'files', { configurable: true, value: [new File(['bad'], 'test.exe')] });
  input.dispatchEvent(new Event('change', { bubbles: true })); await tick();
  assert.equal(creations, 0); assert.match(root.querySelector('[data-part="toast"]')!.textContent!, /请选择 XLSX、DOCX 或 PPTX/u);
  Object.defineProperty(input, 'files', { configurable: true, value: [new File(['bad'], '失败文档.docx')] });
  input.dispatchEvent(new Event('change', { bubbles: true })); await tick();
  assert.equal(creations, 1);
  const toast = root.querySelector('[data-part="toast"]')!.textContent!;
  assert.match(toast, /DOCX 内容不受支持/u); assert.match(toast, /新文件已保留/u); assert.doesNotMatch(toast, /已导入/u);
});

test('file import blocks a second import and navigation until the editor finishes parsing', async t => {
  const root = browser(t); let release!: () => void; let imports = 0;
  const importing = new Promise<void>(resolve => { release = resolve; });
  const workbench = new Workbench(root, { fetcher: shellFetch(path => path === '/api/documents'
    ? json({ id: 'imported' }, 201) : path === '/poc/api/documents/imported'
      ? json({ id: 'imported', kind: 'slide', title: '演示', role: 'editor', user, schemaVersion: 1, spaceId: 'personal' })
      : json({ items: [], breadcrumbs: [], canCreate: true })), mountEditor: () => ({ dispose() {}, canLeave: () => true,
        async importFile() { imports++; await importing; } }) });
  owners.set(root, () => workbench.dispose()); await workbench.start();
  const input = root.querySelector<HTMLInputElement>('[data-office-import]')!;
  Object.defineProperty(input, 'files', { value: [new File(['pptx'], '演示.pptx')] });
  input.dispatchEvent(new Event('change', { bubbles: true })); input.dispatchEvent(new Event('change', { bubbles: true })); await tick();
  assert.equal(imports, 1);
  await workbench.navigate({ space: 'personal' });
  assert.equal(new URL(location.href).searchParams.get('document'), 'imported');
  assert.match(root.querySelector('[data-part="toast"]')!.textContent!, /正在导入/u);
  release(); await tick(); await workbench.navigate({ space: 'personal' });
  assert.ok(root.querySelector('.file-browser'));
});
