import { WorkspaceDialogs } from './workspace-dialogs.js';
import { escapeHtml as html, jsonBody, requestJson, roleLabel, WorkspaceError, OFFICE_FORMATS, officeKindFromFilename,
  type DocumentBootstrap, type NodeItem, type NodePage, type OfficeKind, type SpaceItem, type WorkspaceSession } from './workspace-api.js';

export interface EditorHandle {
  dispose(): void; canLeave(): boolean;
  importFile?(file: File, options?: { confirmReplace?: boolean }): Promise<void>;
  setTitle?(name: string): void;
}
export interface WorkbenchOptions {
  fetcher?: typeof fetch;
  mountEditor?: (container: HTMLElement, bootstrap: DocumentBootstrap, changed: (name: string) => void) => EditorHandle | Promise<EditorHandle>;
}
interface Route { space?: string; folder?: string; document?: string; view?: 'shared' | 'trash' }
const emptySession: WorkspaceSession = { authenticated: false, passwordAuthEnabled: false, gitlabOAuthEnabled: false };
const symbols = { folder: '▰', sheet: '▦', doc: 'W', slide: 'P', home: '⌂', shared: '♧', trash: '♲' };

export function parseRoute(value: string): Route {
  const url = new URL(value, 'http://workspace.local');
  return { ...(url.searchParams.get('space') ? { space: url.searchParams.get('space')! } : {}),
    ...(url.searchParams.get('folder') ? { folder: url.searchParams.get('folder')! } : {}),
    ...(url.searchParams.get('document') ? { document: url.searchParams.get('document')! } : {}),
    ...(url.searchParams.get('view') === 'shared' || url.searchParams.get('view') === 'trash'
      ? { view: url.searchParams.get('view') as 'shared' | 'trash' } : {}) };
}

export function routeHref(route: Route): string {
  const query = new URLSearchParams();
  for (const [key, value] of Object.entries(route)) if (value) query.set(key, value);
  return `/${query.size ? `?${query}` : ''}`;
}

function date(value: string) {
  const parsed = new Date(value); return Number.isNaN(parsed.valueOf()) ? '—' : new Intl.DateTimeFormat('zh-CN', { dateStyle: 'medium', timeStyle: 'short' }).format(parsed);
}

/** Product navigation only; each Office runtime is loaded when its file is opened. */
export class Workbench {
  private session = emptySession;
  private spaces: SpaceItem[] = [];
  private route: Route = {};
  private page: NodePage = { items: [], breadcrumbs: [], canCreate: false };
  private currentNode: NodeItem | null = null;
  private editor: EditorHandle | null = null;
  private importing = false;
  private routeVersion = 0;
  private search = '';
  private readonly fetcher;
  private readonly dialogs;
  private readonly beforeUnload = (event: BeforeUnloadEvent) => {
    if (this.importing) { event.preventDefault(); event.returnValue = ''; }
  };
  private readonly popstate = () => {
    if (this.importing) { history.pushState(null, '', routeHref(this.route)); this.notify('正在导入文件，请稍候。'); return; }
    if (this.editor && !this.editor.canLeave()) { history.pushState(null, '', routeHref(this.route)); return; }
    void this.openRoute(parseRoute(location.href));
  };

  constructor(private readonly root: HTMLElement, private readonly options: WorkbenchOptions = {}) {
    this.fetcher = options.fetcher ?? fetch;
    this.dialogs = new WorkspaceDialogs(this.fetcher, (message) => this.notify(message));
    window.addEventListener('popstate', this.popstate);
    window.addEventListener('beforeunload', this.beforeUnload);
  }

  private request<T>(path: string, init?: RequestInit) { return requestJson<T>(path, init, this.fetcher); }
  private part<T extends HTMLElement = HTMLElement>(name: string): T { return this.root.querySelector<T>(`[data-part="${name}"]`)!; }

  async start() {
    this.root.innerHTML = '<main class="app-loading" role="status">正在打开 OfficeLab…</main>';
    try {
      this.session = await this.request<WorkspaceSession>('/api/session');
      if (!this.session.authenticated) { this.renderLogin(); return; }
      await this.loadSpaces(); this.renderShell();
      await this.openRoute(parseRoute(location.href));
    } catch (error) { this.root.innerHTML = `<main class="app-loading"><p class="ws-error">${html(error instanceof Error ? error.message : '无法连接服务器。')}</p><button class="ws-button" data-retry>重新连接</button></main>`; this.root.querySelector('[data-retry]')!.addEventListener('click', () => { void this.start(); }); }
  }

  private async loadSpaces() { this.spaces = (await this.request<{ spaces: SpaceItem[] }>('/api/spaces')).spaces; }

  private renderLogin(register = false) {
    this.editor?.dispose(); this.editor = null;
    const oauthFailure = new URL(location.href).searchParams.has('oauthError');
    this.root.innerHTML = `<main class="auth-page"><div class="auth-card"><div class="brand-mark large">O</div><h1>OfficeLab</h1><p class="ws-muted">登录后，继续访问你的文件与团队空间。</p>
      ${this.session.passwordAuthEnabled ? `<form data-auth-form><label class="ws-field">用户名<input class="ws-input" name="username" autocomplete="username" required maxlength="40" autofocus></label>${register ? '<label class="ws-field">显示名称<input class="ws-input" name="displayName" autocomplete="name" maxlength="100"></label>' : ''}<label class="ws-field">密码<input class="ws-input" name="password" type="password" autocomplete="${register ? 'new-password' : 'current-password'}" required maxlength="200"></label><p class="ws-error" data-auth-error ${oauthFailure ? '' : 'hidden'}>${oauthFailure ? 'GitLab 登录未完成，请重试；如仍失败，请联系管理员。' : ''}</p><button class="ws-button primary" type="submit">${register ? '创建账户' : '登录'}</button></form>` : `<p class="ws-error" data-auth-error ${oauthFailure ? '' : 'hidden'}>${oauthFailure ? 'GitLab 登录未完成，请重试。' : ''}</p>`}
      ${this.session.gitlabOAuthEnabled ? `<div class="auth-divider">${this.session.passwordAuthEnabled ? '<span>或</span>' : ''}</div><a class="ws-button gitlab-button" href="/api/auth/gitlab/login?returnTo=${encodeURIComponent(location.pathname + location.search)}">使用 GitLab 继续</a>` : ''}
      ${this.session.passwordAuthEnabled ? `<button class="auth-switch" data-auth-switch>${register ? '已有账户？返回登录' : '还没有账户？创建账户'}</button>` : ''}</div></main>`;
    this.root.querySelector('[data-auth-switch]')?.addEventListener('click', () => this.renderLogin(!register));
    this.root.querySelector<HTMLFormElement>('[data-auth-form]')?.addEventListener('submit', async (event) => {
      event.preventDefault(); const form = event.currentTarget as HTMLFormElement;
      const button = form.querySelector<HTMLButtonElement>('[type="submit"]')!; button.disabled = true;
      const fields = new FormData(form); const username = String(fields.get('username'));
      try {
        this.session = await this.request<WorkspaceSession>(`/api/auth/password/${register ? 'register' : 'login'}`, {
          method: 'POST', ...jsonBody({ username, password: String(fields.get('password')), ...(register ? { displayName: String(fields.get('displayName') || username) } : {}) }),
        });
        await this.loadSpaces(); this.renderShell(); await this.openRoute(parseRoute(location.href));
      } catch (error) {
        const target = this.root.querySelector<HTMLElement>('[data-auth-error]')!;
        target.textContent = error instanceof WorkspaceError && error.status === 401 ? '用户名或密码不正确。' : error instanceof Error ? error.message : '登录失败。'; target.hidden = false;
      } finally { button.disabled = false; }
    });
  }

  private renderShell() {
    const user = this.session.user!;
    this.root.innerHTML = `<div class="workspace-app"><aside class="workspace-sidebar" data-part="sidebar"><a class="workspace-brand" href="/" data-nav>${'<span class="brand-mark">O</span>'}<b>OfficeLab</b></a>
      <nav aria-label="工作台导航"><a class="workspace-nav" href="/" data-nav data-view="files"><span>${symbols.home}</span>我的文件</a><a class="workspace-nav" href="/?view=shared" data-nav data-view="shared"><span>${symbols.shared}</span>共享给我</a>
      <div class="nav-label">个人空间</div><div data-part="personal-spaces"></div><div class="nav-label"><span>团队空间</span><button class="ws-icon-button" data-action="create-team" aria-label="新建团队空间" title="新建团队空间">＋</button></div><div data-part="team-spaces"></div>
      <a class="workspace-nav trash-nav" href="/?view=trash" data-nav data-view="trash"><span>${symbols.trash}</span>回收站</a></nav><div class="sidebar-footer">文件与团队协作</div></aside>
      <div class="workspace-body"><header class="workspace-topbar"><button class="ws-icon-button mobile-sidebar-toggle" data-action="toggle-sidebar" aria-label="展开导航">☰</button><nav class="workspace-breadcrumbs" data-part="breadcrumbs" aria-label="文件路径"></nav>
      <details class="account-menu"><summary><span class="avatar">${html(user.displayName.slice(0, 1))}</span><span class="account-label">${html(user.displayName)}</span><span>⌄</span></summary><div class="account-popup"><b>${html(user.displayName)}</b><small>@${html(user.username)}</small><button data-action="account" aria-label="个人设置">个人设置</button><button data-action="logout" aria-label="退出登录">退出登录</button></div></details></header>
      <div class="workspace-toast" data-part="toast" role="status" hidden></div><main class="workspace-content" data-part="content"></main></div></div>`;
    this.renderSpaces();
    this.root.addEventListener('click', this.onClick);
    this.root.addEventListener('input', this.onInput);
    this.root.addEventListener('change', this.onChange);
  }

  private renderSpaces() {
    const render = (spaces: SpaceItem[]) => spaces.map((space) => `<a class="workspace-nav space-nav" href="${routeHref({ space: space.id })}" data-nav data-space="${html(space.id)}"><span>${space.type === 'team' ? '♧' : '▰'}</span><span class="truncate">${html(space.type === 'personal' ? '个人空间' : space.name)}</span></a>`).join('');
    this.part('personal-spaces').innerHTML = render(this.spaces.filter((space) => space.type !== 'team'));
    this.part('team-spaces').innerHTML = render(this.spaces.filter((space) => space.type === 'team')) || '<p class="nav-empty">还没有团队空间</p>';
  }

  private onInput = (event: Event) => {
    const input = (event.target as HTMLElement).closest<HTMLInputElement>('[data-file-search]');
    if (input) { this.search = input.value; this.renderRows(); }
  };

  private onChange = (event: Event) => {
    const input = event.target as HTMLInputElement;
    if (!input.matches('[data-office-import]')) return;
    const file = input.files?.[0]; input.value = '';
    if (file) void this.importOfficeFile(file).catch((error: unknown) => this.handleError(error));
  };

  private onClick = (event: MouseEvent) => {
    const target = event.target as HTMLElement;
    const link = target.closest<HTMLAnchorElement>('a[data-nav]');
    if (link && !event.metaKey && !event.ctrlKey && !event.shiftKey && event.button === 0) {
      event.preventDefault(); void this.navigate(parseRoute(link.href)); return;
    }
    const button = target.closest<HTMLElement>('[data-action]'); if (!button) return;
    const action = button.dataset.action!;
    const nodeId = button.dataset.node;
    void this.action(action, nodeId).catch((error: unknown) => this.handleError(error));
  };

  async navigate(route: Route) {
    if (this.importing) { this.notify('正在导入文件，请稍候。'); return; }
    if (this.editor && !this.editor.canLeave()) return;
    history.pushState(null, '', routeHref(route)); await this.openRoute(route);
  }

  private async openRoute(route: Route) {
    const generation = ++this.routeVersion;
    this.editor?.dispose(); this.editor = null; this.currentNode = null; this.route = route; this.search = '';
    this.part('sidebar').classList.remove('mobile-open');
    this.part('content').innerHTML = '<div class="content-loading" role="status">正在打开…</div>';
    this.updateNavigation();
    try {
      if (route.document) { await this.openDocument(route.document, generation); return; }
      if (route.view === 'trash') { await this.openTrash(generation); return; }
      if (route.view === 'shared') {
        const data = await this.request<{ items: NodeItem[] }>('/api/shared');
        if (generation !== this.routeVersion) return;
        this.page = { items: data.items, breadcrumbs: [], canCreate: false }; this.renderBrowser('共享给我'); return;
      }
      const spaceId = route.space ?? this.spaces.find((space) => space.type === 'personal')?.id ?? this.spaces[0]?.id;
      if (!spaceId) { this.part('content').innerHTML = '<div class="empty-state"><h2>你的工作台已准备就绪</h2><p>新建团队空间，开始管理文件。</p><button class="ws-button primary" data-action="create-team">新建团队空间</button></div>'; return; }
      this.route = { ...route, space: spaceId };
      const query = new URLSearchParams({ spaceId }); if (route.folder) query.set('parentId', route.folder);
      const page = await this.request<NodePage>(`/api/nodes?${query}`);
      if (generation !== this.routeVersion) return;
      this.page = page; this.renderBrowser(this.spaceName(spaceId)); this.updateNavigation();
    } catch (error) { if (generation === this.routeVersion) this.handleError(error); }
  }

  private spaceName(id?: string) { const space = this.spaces.find((item) => item.id === id); return space?.type === 'personal' ? '个人空间' : space?.name ?? '文件'; }

  private updateNavigation() {
    const trashLink = this.root.querySelector<HTMLAnchorElement>('[data-view="trash"]');
    if (trashLink) trashLink.href = routeHref({ view: 'trash', ...(this.route.space ? { space: this.route.space } : {}) });
    this.root.querySelectorAll<HTMLElement>('[data-space]').forEach((item) => item.toggleAttribute('data-selected', item.dataset.space === this.route.space && !this.route.view));
    this.root.querySelectorAll<HTMLElement>('[data-view]').forEach((item) => item.toggleAttribute('data-selected', item.dataset.view === (this.route.view ?? 'files') && !this.route.folder && !this.route.document));
    if (!this.route.document) this.part('breadcrumbs').innerHTML = `<a href="${routeHref(this.route.view ? { view: this.route.view, ...(this.route.space ? { space: this.route.space } : {}) } : { space: this.route.space })}" data-nav>${html(this.route.view === 'shared' ? '共享给我' : this.route.view === 'trash' ? '回收站' : this.spaceName(this.route.space))}</a>`;
  }

  private renderBrowser(title: string) {
    const space = this.spaces.find((item) => item.id === this.route.space);
    document.title = `${title} · OfficeLab`;
    const crumbs = this.page.breadcrumbs.map((crumb) => `<span class="crumb-separator">/</span><a href="${routeHref({ space: this.route.space, folder: crumb.id })}" data-nav>${html(crumb.name)}</a>`).join('');
    this.part('breadcrumbs').innerHTML = `<a href="${routeHref(this.route.view === 'shared' ? { view: 'shared' } : { space: this.route.space })}" data-nav>${html(title)}</a>${crumbs}`;
    this.part('content').innerHTML = `<section class="file-browser"><div class="page-heading"><div><h1>${html(this.page.breadcrumbs.at(-1)?.name ?? title)}</h1><p class="ws-muted">${this.route.view === 'shared' ? '与你共享的文件和文件夹' : '管理文件，与同事共同编辑'}</p></div><div class="heading-actions">${space?.type === 'team' ? '<button class="ws-button" data-action="team-members">团队成员</button>' : ''}<button class="ws-icon-button" data-action="refresh" aria-label="刷新文件列表" title="刷新">↻</button>${this.page.canCreate ? `<button class="ws-button" data-action="import-office" aria-label="导入 Office 文件">导入文件</button><input data-office-import type="file" accept=".xlsx,.docx,.pptx" hidden><details class="new-menu"><summary class="ws-button primary">＋ 新建</summary><div>${(Object.keys(OFFICE_FORMATS) as OfficeKind[]).map(kind => `<button data-action="create-${kind}" aria-label="新建${OFFICE_FORMATS[kind].label}">${OFFICE_FORMATS[kind].label}</button>`).join('')}<button data-action="create-folder" aria-label="新建文件夹">文件夹</button></div></details>` : ''}</div></div>
      <div class="file-card"><div class="file-card-toolbar"><label class="file-search"><span>⌕</span><input class="ws-input" data-file-search placeholder="搜索当前文件夹" aria-label="搜索文件"></label><span class="ws-muted" data-part="file-count"></span></div><div class="file-table-heading"><span>名称</span><span>访问权限</span><span>修改时间</span><span class="visually-hidden">操作</span></div><div data-part="rows" class="file-table" role="list"></div></div></section>`;
    this.renderRows();
  }

  private renderRows() {
    const target = this.root.querySelector<HTMLElement>('[data-part="rows"]'); if (!target) return;
    const items = this.page.items.filter((item) => item.name.toLocaleLowerCase().includes(this.search.trim().toLocaleLowerCase()));
    this.part('file-count').textContent = `${items.length} 个项目`;
    target.innerHTML = items.length ? items.map((item) => {
      const link = item.kind === 'folder' ? routeHref({ space: item.spaceId, folder: item.id }) : routeHref({ document: item.documentId });
      return `<div class="file-row" role="listitem"><a class="file-name" href="${link}" data-nav><span class="file-icon ${item.kind}">${symbols[item.kind]}</span><span>${html(item.name)}</span></a><span class="access-column"><span class="role-badge ${item.role === 'viewer' ? '' : 'editable'}">${roleLabel(item.role)}</span></span><span class="date-column">${html(date(item.updatedAt))}</span><details class="row-actions"><summary class="ws-icon-button" aria-label="${html(item.name)}的操作">⋯</summary><div><button aria-label="分享" data-action="share-node" data-node="${html(item.id)}">分享</button>${item.canRename ? `<button aria-label="重命名" data-action="rename-node" data-node="${html(item.id)}">重命名</button>` : ''}${item.canDelete ? `<button class="danger-text" aria-label="移到回收站" data-action="delete-node" data-node="${html(item.id)}">移到回收站</button>` : ''}</div></details></div>`;
    }).join('') : `<div class="empty-state"><span class="empty-icon">▱</span><h2>${this.search ? '没有找到匹配文件' : '这里还没有文件'}</h2><p>${this.search ? '换一个名称试试。' : this.page.canCreate ? '从右上角新建表格、文档、演示，或导入已有文件。' : '获得文件授权后，即可在这里打开。'}</p></div>`;
  }

  private async openDocument(id: string, generation: number) {
    const bootstrap = await this.request<DocumentBootstrap>(`/poc/api/documents/${encodeURIComponent(id)}`);
    if (generation !== this.routeVersion) return;
    const kind = bootstrap.kind ?? (bootstrap.node?.kind === 'folder' ? undefined : bootstrap.node?.kind) ?? 'sheet';
    if (!Object.hasOwn(OFFICE_FORMATS, kind)) throw new Error('此文件类型暂不支持打开。');
    bootstrap.kind = kind;
    this.currentNode = bootstrap.node ?? { id: bootstrap.nodeId ?? id, name: bootstrap.title, kind, documentId: id,
      spaceId: bootstrap.spaceId ?? '', parentId: bootstrap.parentId ?? null, updatedAt: '', role: bootstrap.role,
      canRename: bootstrap.canRename, canManage: bootstrap.canManage };
    this.route = { ...this.route, space: this.currentNode.spaceId };
    const folderRoute = { space: this.currentNode.spaceId, ...(this.currentNode.parentId ? { folder: this.currentNode.parentId } : {}) };
    this.part('breadcrumbs').innerHTML = `<a href="${routeHref(folderRoute)}" data-nav>${html(this.spaceName(this.currentNode.spaceId))}</a><span class="crumb-separator">/</span><span data-part="document-crumb">${html(bootstrap.title)}</span>`;
    this.part('content').innerHTML = `<section class="document-workspace" data-office-kind="${kind}"><div class="document-heading"><a class="ws-icon-button" href="${routeHref(folderRoute)}" data-nav aria-label="返回文件列表">‹</a><span class="file-icon ${kind}" title="${OFFICE_FORMATS[kind].label}">${symbols[kind]}</span><h1 data-part="document-title">${html(bootstrap.title)}</h1><span class="role-badge">${roleLabel(bootstrap.role)}</span><span class="heading-spacer"></span>${this.currentNode.canRename ? '<button class="ws-button subtle" data-action="rename-current">重命名</button>' : ''}<button class="ws-button" data-action="share-current">分享</button></div><div data-part="editor-host" class="editor-host"></div></section>`;
    document.title = `${bootstrap.title} · OfficeLab`; this.updateNavigation();
    const mount = this.options.mountEditor ?? (async (container, data, changed) => {
      if (data.kind === 'doc') { const { DocumentSession } = await import('./document-session.js'); return new DocumentSession(container, data, changed); }
      if (data.kind === 'slide') { const { PresentationSession } = await import('./presentation-session.js'); return new PresentationSession(container, data, changed); }
      const { EditorSession } = await import('./editor-session.js'); return new EditorSession(container, data, changed);
    });
    const editor = await mount(this.part('editor-host'), bootstrap, (name) => {
      if (generation !== this.routeVersion) return;
      this.currentNode!.name = name; this.part('document-title').textContent = name; this.part('document-crumb').textContent = name;
      document.title = `${name} · OfficeLab`;
    });
    if (generation !== this.routeVersion) editor.dispose(); else this.editor = editor;
  }

  private async importOfficeFile(file: File) {
    if (this.importing) return;
    if (!this.page.canCreate || !this.route.space || this.route.document || this.route.view) throw new Error('当前目录没有新建文件的权限。');
    const kind = officeKindFromFilename(file.name);
    if (!kind) throw new Error('请选择 XLSX、DOCX 或 PPTX 文件。');
    const name = file.name.slice(0, -(OFFICE_FORMATS[kind].extension.length + 1)).trim() || OFFICE_FORMATS[kind].defaultName;
    const generation = this.routeVersion;
    this.importing = true;
    this.notify(`正在导入“${file.name}”…`);
    let created = false;
    try {
      const result = await this.request<{ id: string; documentId?: string }>('/api/documents', { method: 'POST', ...jsonBody({
        spaceId: this.route.space, parentId: this.route.folder ?? null, name, kind,
      }) });
      created = true;
      if (generation !== this.routeVersion) throw new Error('文件已创建，但页面已关闭，尚未导入内容。');
      const route = { document: result.documentId ?? result.id };
      history.pushState(null, '', routeHref(route)); await this.openRoute(route);
      const editor = this.editor;
      if (!editor?.importFile) throw new Error('编辑器未就绪，尚未导入内容。');
      await editor.importFile(file, { confirmReplace: false });
      if (editor === this.editor) this.notify(`已导入“${file.name}”。`);
    } catch (error) {
      const message = error instanceof Error ? error.message : '导入未能完成。';
      throw new Error(created ? `${message} 新文件已保留；请重新导入，或将空文件移到回收站。` : message);
    } finally { this.importing = false; }
  }

  private async openTrash(generation: number) {
    const spaceId = this.route.space ?? this.spaces[0]?.id;
    if (!spaceId) { this.page = { items: [], breadcrumbs: [], canCreate: false }; this.renderBrowser('回收站'); return; }
    this.route.space = spaceId;
    type TrashItem = { id: string; root: { name: string }; trashedAt: string; nodeCount: number; capabilities: { restore: boolean } };
    const data = await this.request<{ items: TrashItem[] }>(`/api/spaces/${encodeURIComponent(spaceId)}/trash`);
    if (generation !== this.routeVersion) return;
    this.part('breadcrumbs').textContent = `${this.spaceName(spaceId)} / 回收站`;
    this.part('content').innerHTML = `<section class="file-browser"><div class="page-heading"><div><h1>回收站</h1><p class="ws-muted">恢复文件后将回到原来的位置。</p></div></div><div class="file-card">${data.items.length ? data.items.map((item) => `<div class="trash-row"><span>${html(item.root.name)} <small class="ws-muted">${item.nodeCount} 个项目</small></span><span class="ws-muted">${html(date(item.trashedAt))}</span><button class="ws-button" data-action="restore-trash" data-node="${html(item.id)}" ${item.capabilities.restore ? '' : 'disabled'}>恢复</button></div>`).join('') : '<div class="empty-state"><h2>回收站是空的</h2></div>'}</div></section>`;
  }

  private async action(action: string, nodeId?: string) {
    this.root.querySelectorAll<HTMLDetailsElement>('details[open]').forEach((item) => { item.open = false; });
    if (action === 'toggle-sidebar') { this.part('sidebar').classList.toggle('mobile-open'); return; }
    if (this.importing) { this.notify('正在导入文件，请稍候。'); return; }
    if (action === 'import-office') { this.root.querySelector<HTMLInputElement>('[data-office-import]')?.click(); return; }
    if (action === 'refresh') { if (!this.editor || this.editor.canLeave()) await this.openRoute(this.route); return; }
    if (action === 'account') { this.dialogs.account(this.session, (session) => { this.session = session; }); return; }
    if (action === 'logout') {
      if (this.editor && !this.editor.canLeave()) return;
      await this.request('/api/auth/logout', { method: 'POST' }); this.editor?.dispose(); this.editor = null;
      this.session = await this.request<WorkspaceSession>('/api/session'); this.root.removeEventListener('click', this.onClick); this.root.removeEventListener('input', this.onInput); this.root.removeEventListener('change', this.onChange); this.renderLogin(); return;
    }
    if (action === 'create-team') { await this.dialogs.name('新建团队空间', '', async (name) => {
      const space = await this.request<SpaceItem>('/api/team-spaces', { method: 'POST', ...jsonBody({ name, publicRead: false }) });
      await this.loadSpaces(); this.renderSpaces(); await this.navigate({ space: space.id });
    }); return; }
    if (action === 'team-members') { const space = this.spaces.find((item) => item.id === this.route.space); if (space) await this.dialogs.team(space); return; }
    const createKind = (Object.keys(OFFICE_FORMATS) as OfficeKind[]).find(kind => action === `create-${kind}`);
    if (createKind || action === 'create-folder') {
      if (!this.page.canCreate || !this.route.space || this.route.view || this.route.document) throw new Error('当前目录没有新建文件的权限。');
      const destination = { spaceId: this.route.space, parentId: this.route.folder ?? null };
      await this.dialogs.name(createKind ? `新建${OFFICE_FORMATS[createKind].label}` : '新建文件夹', createKind ? OFFICE_FORMATS[createKind].defaultName : '新建文件夹', async (name) => {
      if (action === 'create-folder') { await this.request('/api/folders', { method: 'POST', ...jsonBody({ ...destination, name }) }); await this.navigate({ space: destination.spaceId, ...(destination.parentId ? { folder: destination.parentId } : {}) }); }
      else { const result = await this.request<{ id: string; documentId?: string }>('/api/documents', { method: 'POST', ...jsonBody({ ...destination, name, kind: createKind }) }); await this.navigate({ document: result.documentId ?? result.id }); }
    }); return; }
    if (action === 'restore-trash' && nodeId) { await this.request(`/api/trash-batches/${encodeURIComponent(nodeId)}/restore`, { method: 'POST', ...jsonBody({}) }); await this.openRoute(this.route); this.notify('文件已恢复。'); return; }
    const node = action.endsWith('current') ? this.currentNode : this.page.items.find((item) => item.id === nodeId);
    if (!node) return;
    if (action.startsWith('share-')) { await this.dialogs.share(node, this.spaces); return; }
    if (action.startsWith('rename-')) { await this.dialogs.name('重命名', node.name, async (name) => {
      await this.request(`/api/nodes/${encodeURIComponent(node.id)}`, { method: 'PATCH', ...jsonBody({ name }) });
      if (!this.route.document) await this.openRoute(this.route); else { node.name = name; this.part('document-title').textContent = name; this.part('document-crumb').textContent = name; this.editor?.setTitle?.(name); document.title = `${name} · OfficeLab`; }
    }); return; }
    if (action === 'delete-node' && confirm(`将“${node.name}”移到回收站？`)) {
      await this.request(`/api/nodes/${encodeURIComponent(node.id)}`, { method: 'DELETE' }); await this.openRoute(this.route); this.notify('已移到回收站。');
    }
  }

  private handleError(error: unknown) {
    if (error instanceof WorkspaceError && error.status === 401) {
      this.editor?.dispose(); this.editor = null; this.root.removeEventListener('click', this.onClick); this.root.removeEventListener('input', this.onInput);
      this.root.removeEventListener('change', this.onChange);
      this.session = { ...this.session, authenticated: false }; this.renderLogin(); return;
    }
    this.notify(error instanceof Error ? error.message : '操作未能完成，请重试。');
    if (this.part('content').querySelector('.content-loading')) this.part('content').innerHTML = '<div class="empty-state"><h2>暂时无法打开</h2><p>请确认访问权限，或稍后重试。</p><button class="ws-button" data-action="refresh">重试</button></div>';
  }

  private notify(message: string) { const toast = this.root.querySelector<HTMLElement>('[data-part="toast"]'); if (toast) { toast.textContent = message; toast.hidden = false; } }

  dispose() {
    this.routeVersion++; this.editor?.dispose(); this.editor = null;
    this.root.removeEventListener('click', this.onClick); this.root.removeEventListener('input', this.onInput);
    this.root.removeEventListener('change', this.onChange);
    window.removeEventListener('popstate', this.popstate); window.removeEventListener('beforeunload', this.beforeUnload); this.root.replaceChildren();
  }
}
