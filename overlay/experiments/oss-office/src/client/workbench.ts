import { WorkspaceDialogs } from './workspace-dialogs.js';
import { TrashBrowser } from './trash-browser.js';
import { MAX_BATCH_ITEMS, parseBatchResult } from '../shared/batch-operation.js';
import { escapeHtml as html, jsonBody, requestJson, roleLabel, WorkspaceError, OFFICE_FORMATS, officeKindFromFilename,
  type DocumentBootstrap, type NodeItem, type NodePage, type OfficeKind, type SpaceItem, type WorkspaceSession } from './workspace-api.js';

export interface EditorHandle {
  dispose(): void; canLeave(): boolean;
  importFile?(file: File, options?: { confirmReplace?: boolean }): Promise<void>;
  setTitle?(name: string): void;
  rename?(operation: () => Promise<string>): Promise<string>;
  accessState?(): unknown;
  revalidateAccess?(bootstrap: DocumentBootstrap, expectedState?: unknown): boolean | void | Promise<boolean | void>;
  blockAccess?(message: string): void;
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
  private batchBusy = false;
  private batchController?: AbortController;
  private readonly selected = new Set<string>();
  private batchFeedback: { summary: string; failures: { name: string; reason: string }[] } | null = null;
  private openingCreate: number | null = null;
  private routeVersion = 0;
  private search = '';
  private listingUnavailable = false;
  private trashBrowser: TrashBrowser | null = null;
  private disposed = false;
  private readonly refreshTimer: ReturnType<typeof setInterval>;
  private refreshController?: AbortController;
  private readonly visibility = () => {
    if (document.visibilityState !== 'hidden') void this.revalidate();
    else { this.refreshController?.abort(); this.refreshController = undefined; }
  };
  private readonly fetcher;
  private readonly dialogs;
  private readonly beforeUnload = (event: BeforeUnloadEvent) => {
    if (this.importing || this.batchBusy) { event.preventDefault(); event.returnValue = ''; }
  };
  private readonly popstate = () => {
    if (this.importing) { history.pushState(null, '', routeHref(this.route)); this.notify('正在导入文件，请稍候。'); return; }
    if (this.batchBusy) { history.pushState(null, '', routeHref(this.route)); this.notify('正在批量移到回收站，请稍候。'); return; }
    if (this.editor && !this.editor.canLeave()) { history.pushState(null, '', routeHref(this.route)); return; }
    void this.openRoute(parseRoute(location.href));
  };

  constructor(private readonly root: HTMLElement, private readonly options: WorkbenchOptions = {}) {
    this.fetcher = options.fetcher ?? fetch;
    this.dialogs = new WorkspaceDialogs(this.fetcher, (message) => this.notify(message));
    window.addEventListener('popstate', this.popstate);
    window.addEventListener('beforeunload', this.beforeUnload);
    document.addEventListener('visibilitychange', this.visibility);
    this.refreshTimer = setInterval(() => { void this.revalidate(); }, 3000);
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
      const url = new URL(location.href), migration = url.searchParams.get('accountMigration');
      if (migration === 'review' || migration === 'failed') {
        url.searchParams.delete('accountMigration');
        history.replaceState(null, '', url.pathname + url.search + url.hash);
        await this.dialogs.accountMigration(this.session, () => this.reloadAccount(), migration === 'failed');
      }
    } catch (error) { this.root.innerHTML = `<main class="app-loading"><p class="ws-error">${html(error instanceof Error ? error.message : '无法连接服务器。')}</p><button class="ws-button" data-retry>重新连接</button></main>`; this.root.querySelector('[data-retry]')!.addEventListener('click', () => { void this.start(); }); }
  }

  private async loadSpaces() { this.spaces = (await this.request<{ spaces: SpaceItem[] }>('/api/spaces')).spaces; }

  private async reloadAccount() {
    if (this.disposed) return;
    this.refreshController?.abort(); this.refreshController = undefined;
    this.batchController?.abort(); this.batchController = undefined; this.batchBusy = false;
    this.routeVersion++; this.editor?.dispose(); this.editor = null;
    this.trashBrowser?.dispose(); this.trashBrowser = null;
    this.currentNode = null; this.session = emptySession; this.spaces = []; this.route = {};
    this.importing = false; this.openingCreate = null; this.search = ''; this.listingUnavailable = false;
    this.page = { items: [], breadcrumbs: [], canCreate: false }; this.selected.clear(); this.batchFeedback = null;
    this.root.removeEventListener('click', this.onClick); this.root.removeEventListener('input', this.onInput); this.root.removeEventListener('change', this.onChange);
    history.replaceState(null, '', '/');
    await this.start();
    if (!this.disposed && this.session.authenticated) this.notify('企业微信已关联到原 OfficeLab 账号。');
  }

  private renderLogin(register = false) {
    this.selected.clear(); this.batchFeedback = null; this.batchController?.abort(); this.batchController = undefined; this.batchBusy = false;
    this.editor?.dispose(); this.editor = null;
    this.trashBrowser?.dispose(); this.trashBrowser = null;
    const oauthFailure = new URL(location.href).searchParams.has('oauthError');
    const provider = this.session.identityProvider ?? 'gitlab', providerName = provider === 'wecom' ? '企业微信' : 'GitLab';
    const providerEnabled = provider === 'wecom' ? this.session.wecomOAuthEnabled : this.session.gitlabOAuthEnabled;
    const oauthError = `${providerName} 登录未完成，请重试；如仍失败，请联系管理员。`;
    this.root.innerHTML = `<main class="auth-page"><div class="auth-card"><div class="brand-mark large">O</div><h1>OfficeLab</h1><p class="ws-muted">登录后，继续访问你的文件与团队空间。</p>
      ${this.session.passwordAuthEnabled ? `<form data-auth-form><label class="ws-field">用户名<input class="ws-input" name="username" autocomplete="username" required maxlength="40" autofocus></label>${register ? '<label class="ws-field">显示名称<input class="ws-input" name="displayName" autocomplete="name" maxlength="100"></label>' : ''}<label class="ws-field">密码<input class="ws-input" name="password" type="password" autocomplete="${register ? 'new-password' : 'current-password'}" required maxlength="200"></label><p class="ws-error" data-auth-error ${oauthFailure ? '' : 'hidden'}>${oauthFailure ? html(oauthError) : ''}</p><button class="ws-button primary" type="submit">${register ? '创建账户' : '登录'}</button></form>` : `<p class="ws-error" data-auth-error ${oauthFailure ? '' : 'hidden'}>${oauthFailure ? html(oauthError) : ''}</p>`}
      ${providerEnabled ? `<div class="auth-divider">${this.session.passwordAuthEnabled ? '<span>或</span>' : ''}</div><a class="ws-button ${provider}-button" href="/api/auth/${provider}/login?returnTo=${encodeURIComponent(location.pathname + location.search)}">使用 ${providerName} 继续</a>` : ''}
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
      <div class="workspace-toast" data-part="toast" role="status" hidden></div><div class="workspace-toast" data-part="live-status" role="status" aria-live="polite" hidden></div><main class="workspace-content" data-part="content"></main></div></div>`;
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
    if (input) { if (this.batchBusy) { input.value = this.search; return; } this.search = input.value; this.renderRows(); }
  };

  private onChange = (event: Event) => {
    const input = event.target as HTMLInputElement;
    if (input.matches('[data-file-select],[data-file-select-all]')) {
      if (this.batchBusy) { this.renderSelection(); return; }
      const allowed = this.visibleItems().filter(item => item.canDelete);
      if (input.matches('[data-file-select-all]')) {
        if (this.selected.size === Math.min(allowed.length, MAX_BATCH_ITEMS)) this.selected.clear();
        else { this.selected.clear(); for (const item of allowed.slice(0, MAX_BATCH_ITEMS)) this.selected.add(item.id);
          if (allowed.length > MAX_BATCH_ITEMS) this.notify(`一次最多选择 ${MAX_BATCH_ITEMS} 项，已选择当前显示的前 ${MAX_BATCH_ITEMS} 个可删除项目。`); }
      } else if (input.checked && allowed.some(item => item.id === input.dataset.fileSelect)) {
        if (this.selected.size < MAX_BATCH_ITEMS) this.selected.add(input.dataset.fileSelect!);
        else this.notify(`一次最多选择 ${MAX_BATCH_ITEMS} 项。`);
      } else this.selected.delete(input.dataset.fileSelect!);
      this.renderSelection(); return;
    }
    if (!input.matches('[data-office-import]')) return;
    const file = input.files?.[0]; input.value = '';
    if (this.batchBusy) { this.notify('正在批量移到回收站，请稍候再导入文件。'); return; }
    if (file) void this.importOfficeFile(file).catch((error: unknown) => this.handleError(error));
  };

  private onClick = (event: MouseEvent) => {
    const target = event.target as HTMLElement;
    if (this.batchBusy) { event.preventDefault(); this.notify('正在批量移到回收站，请稍候。'); return; }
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
    if (this.batchBusy) { this.notify('正在批量移到回收站，请稍候。'); return; }
    if (this.editor && !this.editor.canLeave()) return;
    history.pushState(null, '', routeHref(route)); await this.openRoute(route);
  }

  private async openRoute(route: Route) {
    this.selected.clear(); this.batchFeedback = null;
    this.refreshController?.abort(); this.refreshController = undefined;
    this.trashBrowser?.dispose(); this.trashBrowser = null;
    const generation = ++this.routeVersion;
    this.editor?.dispose(); this.editor = null; this.currentNode = null; this.route = route; this.search = ''; this.listingUnavailable = false;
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
      <div class="file-card file-selection-table"><div class="file-card-toolbar"><label class="file-search"><span>⌕</span><input class="ws-input" data-file-search placeholder="搜索当前文件夹" aria-label="搜索文件"></label><span class="ws-muted" data-part="file-count"></span></div><div class="file-batch-actions" data-part="batch-actions" hidden><span data-part="selected-count" role="status"></span><button class="ws-button" data-action="clear-selection">取消选择</button><button class="ws-button danger-text" data-action="batch-trash">批量移到回收站</button></div><div class="file-batch-result" data-part="batch-result" role="status" hidden></div><div class="file-table-heading"><label class="file-selection"><input type="checkbox" data-file-select-all aria-label="全选当前显示的可删除项目"></label><span>名称</span><span>访问权限</span><span>修改时间</span><span class="visually-hidden">操作</span></div><div data-part="rows" class="file-table" role="list"></div></div></section>`;
    this.part('content').querySelector<HTMLInputElement>('[data-file-search]')!.value = this.search;
    this.renderRows();
  }

  private liveStatus(message?: string) {
    const target = this.root.querySelector<HTMLElement>('[data-part="live-status"]');
    if (target) { target.hidden = !message; target.textContent = message ?? ''; }
  }

  /** Revalidate metadata without navigating or discarding a mounted editor or local draft. */
  private async revalidate(afterBatch = false) {
    if (this.disposed || !this.session.authenticated || document.visibilityState === 'hidden' || this.refreshController
      || this.importing || this.batchBusy && !afterBatch || !this.root.querySelector('.workspace-app') || this.root.querySelector('.content-loading')) return;
    const controller = new AbortController(); this.refreshController = controller;
    const generation = this.routeVersion, route = { ...this.route }, editor = this.editor;
    const current = () => !this.disposed && !controller.signal.aborted && generation === this.routeVersion && editor === this.editor;
    const request = <T>(path: string) => this.request<T>(path, { signal: AbortSignal.any([controller.signal, AbortSignal.timeout(8000)]) });
    try {
      if (route.document) {
        if (!editor) return;
        const state = editor.accessState?.();
        const access = await request<DocumentBootstrap>(`/poc/api/documents/${encodeURIComponent(route.document)}`);
        if (!current()) return;
        if (await editor.revalidateAccess?.(access, state) === false) return;
        if (!current()) return;
        const node: NodeItem = access.node ?? { id: access.nodeId ?? route.document, name: access.title, kind: access.kind ?? 'sheet',
          documentId: route.document, spaceId: access.spaceId ?? '', parentId: access.parentId ?? null,
          updatedAt: '', role: access.role, canRename: access.canRename, canManage: access.canManage };
        if (this.currentNode) Object.assign(this.currentNode, node); else this.currentNode = node;
        this.route.space = node.spaceId || undefined;
        this.part('document-title').textContent = access.title;
        this.part('document-crumb').textContent = access.title;
        document.title = `${access.title} · OfficeLab`;
        const heading = this.root.querySelector<HTMLElement>('.document-heading')!;
        const folderRoute: Route = node.spaceId ? { space: node.spaceId, ...(node.parentId ? { folder: node.parentId } : {}) } : { view: 'shared' };
        heading.querySelector<HTMLAnchorElement>('[aria-label="返回文件列表"]')!.href = routeHref(folderRoute);
        const breadcrumb = this.part('breadcrumbs').querySelector<HTMLAnchorElement>('a[data-nav]');
        if (breadcrumb) { breadcrumb.href = routeHref(folderRoute); breadcrumb.textContent = node.spaceId ? this.spaceName(node.spaceId) : '共享给我'; }
        heading.querySelector('.role-badge')!.textContent = roleLabel(access.role);
        const rename = heading.querySelector<HTMLButtonElement>('[data-action="rename-current"]');
        if (!node.canRename) rename?.remove();
        else if (!rename) { const button = document.createElement('button'); button.className = 'ws-button subtle'; button.dataset.action = 'rename-current'; button.textContent = '重命名'; heading.querySelector('[data-action="share-current"]')!.before(button); }
        this.updateNavigation(); this.liveStatus();
        return;
      }
      if (route.view === 'trash') {
        const browser = this.trashBrowser;
        if (!browser) return;
        const [, spaces] = await Promise.all([browser.refresh(controller.signal), request<{ spaces: SpaceItem[] }>('/api/spaces')]);
        if (!current() || browser !== this.trashBrowser) return;
        this.spaces = spaces.spaces; this.renderSpaces(); this.updateNavigation();
        browser.setOwner(this.spaces.some(space => space.id === route.space && space.role === 'owner'));
        this.liveStatus(); return;
      }
      let path: string;
      if (route.view === 'shared') path = '/api/shared';
      else {
        if (!route.space) return;
        const query = new URLSearchParams({ spaceId: route.space }); if (route.folder) query.set('parentId', route.folder);
        path = `/api/nodes?${query}`;
      }
      const [data, spaces] = await Promise.all([request<NodePage>(path), request<{ spaces: SpaceItem[] }>('/api/spaces')]);
      if (!current()) return;
      this.liveStatus();
      // A background refresh must not dismiss a menu or a dialog the user is working in.
      if (document.querySelector('dialog[open]') || this.root.querySelector('details[open]')) return;
      if (JSON.stringify(spaces.spaces) !== JSON.stringify(this.spaces)) { this.spaces = spaces.spaces; this.renderSpaces(); this.updateNavigation(); }
      const page: NodePage = route.view === 'shared' ? { items: data.items, breadcrumbs: [], canCreate: false } : data;
      if (!this.listingUnavailable && JSON.stringify(page) === JSON.stringify(this.page)) return;
      this.listingUnavailable = false;
      const input = this.root.querySelector<HTMLInputElement>('[data-file-search]');
      const focused = document.activeElement === input, start = input?.selectionStart, end = input?.selectionEnd;
      this.page = page; this.renderBrowser(route.view === 'shared' ? '共享给我' : this.spaceName(route.space)); this.updateNavigation();
      if (focused) {
        const next = this.root.querySelector<HTMLInputElement>('[data-file-search]')!; next.focus({ preventScroll: true });
        if (start !== null && start !== undefined && end !== null && end !== undefined) next.setSelectionRange(start, end);
      }
    } catch (error) {
      if (!current()) return;
      if (error instanceof WorkspaceError && [401, 403, 404, 410].includes(error.status)) {
        const message = error.status === 401 ? '登录已失效。请保留编辑草稿，重新登录后再打开文件。'
          : route.document ? '文件已被删除、移动到无权访问的位置，或权限已撤销。编辑草稿仍在本页，请先保留草稿。'
            : '当前目录已被删除或权限已变化，请返回文件列表。';
        editor?.blockAccess?.(message);
        if (!route.document) {
          this.selected.clear();
          this.page = { items: [], breadcrumbs: [], canCreate: false }; this.listingUnavailable = true;
          if (route.view === 'trash' && this.trashBrowser) this.trashBrowser.invalidate(message);
          else this.part('content').innerHTML = `<div class="empty-state"><h2>当前目录不可访问</h2><p>${html(message)}</p><a class="ws-button" href="/" data-nav>返回我的文件</a></div>`;
        }
        this.root.querySelectorAll<HTMLButtonElement>('[data-action="rename-current"],[data-action="share-current"]').forEach(button => { button.disabled = true; });
        this.liveStatus(message);
      } else this.liveStatus('暂时无法确认最新文件和权限，正在重试。未确认的编辑请保留在本页。');
    } finally { if (this.refreshController === controller) this.refreshController = undefined; }
  }

  private renderRows() {
    const target = this.root.querySelector<HTMLElement>('[data-part="rows"]'); if (!target) return;
    const items = this.visibleItems();
    const allowed = new Set(items.filter(item => item.canDelete).map(item => item.id));
    for (const id of this.selected) if (!allowed.has(id)) this.selected.delete(id);
    this.part('file-count').textContent = `${items.length} 个项目`;
    target.innerHTML = items.length ? items.map((item) => {
      const link = item.kind === 'folder' ? routeHref({ space: item.spaceId, folder: item.id }) : routeHref({ document: item.documentId });
      return `<div class="file-row" role="listitem"><label class="file-selection"><input type="checkbox" data-file-select="${html(item.id)}" aria-label="选择${html(item.name)}" ${item.canDelete ? '' : 'disabled title="没有移到回收站的权限"'}></label><a class="file-name" href="${link}" data-nav><span class="file-icon ${item.kind}">${symbols[item.kind]}</span><span>${html(item.name)}</span></a><span class="access-column"><span class="role-badge ${item.role === 'viewer' ? '' : 'editable'}">${roleLabel(item.role)}</span></span><span class="date-column">${html(date(item.updatedAt))}</span><details class="row-actions"><summary class="ws-icon-button" aria-label="${html(item.name)}的操作">⋯</summary><div><button aria-label="分享" data-action="share-node" data-node="${html(item.id)}">分享</button>${item.canRename ? `<button aria-label="重命名" data-action="rename-node" data-node="${html(item.id)}">重命名</button>` : ''}${item.canDelete ? `<button class="danger-text" aria-label="移到回收站" data-action="delete-node" data-node="${html(item.id)}">移到回收站</button>` : ''}</div></details></div>`;
    }).join('') : `<div class="empty-state"><span class="empty-icon">▱</span><h2>${this.search ? '没有找到匹配文件' : '这里还没有文件'}</h2><p>${this.search ? '换一个名称试试。' : this.page.canCreate ? '从右上角新建表格、文档、演示，或导入已有文件。' : '获得文件授权后，即可在这里打开。'}</p></div>`;
    this.renderSelection(); this.renderBatchFeedback();
  }

  private visibleItems() { return this.page.items.filter(item => item.name.toLocaleLowerCase().includes(this.search.trim().toLocaleLowerCase())); }

  private renderSelection() {
    const allowed = this.visibleItems().filter(item => item.canDelete), allowedIds = new Set(allowed.map(item => item.id));
    this.root.querySelectorAll<HTMLInputElement>('[data-file-select]').forEach(input => {
      input.checked = this.selected.has(input.dataset.fileSelect!);
      input.disabled = this.batchBusy || !allowedIds.has(input.dataset.fileSelect!);
      input.closest('.file-row')?.toggleAttribute('data-file-selected', input.checked);
    });
    const all = this.root.querySelector<HTMLInputElement>('[data-file-select-all]');
    if (all) { all.checked = !!allowed.length && this.selected.size === allowed.length;
      all.indeterminate = !!this.selected.size && !all.checked; all.disabled = this.batchBusy || !allowed.length; }
    const actions = this.root.querySelector<HTMLElement>('[data-part="batch-actions"]');
    if (actions) { actions.hidden = !this.selected.size; this.part('selected-count').textContent = `已选择 ${this.selected.size} 项`; }
    const app = this.root.querySelector('.workspace-app'); app?.toggleAttribute('data-batch-busy', this.batchBusy);
    this.root.querySelectorAll<HTMLButtonElement>('.file-browser button,[data-action="create-team"],[data-action="logout"]').forEach(button => { button.disabled = this.batchBusy; });
    const search = this.root.querySelector<HTMLInputElement>('[data-file-search]'); if (search) search.disabled = this.batchBusy;
  }

  private renderBatchFeedback() {
    const target = this.root.querySelector<HTMLElement>('[data-part="batch-result"]'); if (!target) return;
    target.hidden = !this.batchFeedback;
    target.innerHTML = this.batchFeedback ? `<p>${html(this.batchFeedback.summary)}</p>${this.batchFeedback.failures.length
      ? `<ul>${this.batchFeedback.failures.map(failure => `<li>${html(failure.name)}：${html(failure.reason)}</li>`).join('')}</ul>` : ''}` : '';
  }

  private async batchTrash() {
    if (this.batchBusy || this.importing || this.disposed || this.route.document || this.route.view === 'trash' || this.listingUnavailable) return;
    if (this.openingCreate !== null || document.querySelector('dialog[open]')) { this.notify('请先完成或关闭当前弹窗。'); return; }
    this.renderRows();
    const nodes = [...this.selected].map(id => this.visibleItems().find(item => item.id === id && item.canDelete)!).filter(Boolean);
    if (!nodes.length) return;
    if (!window.confirm(`将选中的 ${nodes.length} 个文档或文件夹移到回收站？所选文件夹中的子项目也会一起移入，可在回收站恢复。`)) return;
    const generation = this.routeVersion, controller = new AbortController();
    const current = () => !this.disposed && generation === this.routeVersion && this.batchController === controller;
    this.batchController = controller; this.batchBusy = true; this.batchFeedback = null;
    this.refreshController?.abort(); this.refreshController = undefined; this.renderSelection(); this.renderBatchFeedback();
    try {
      try {
        const ids = nodes.map(node => node.id);
        const result = parseBatchResult(await this.request<unknown>('/api/nodes/batch-trash', {
          method: 'POST', ...jsonBody({ nodeIds: ids }), signal: AbortSignal.any([controller.signal, AbortSignal.timeout(30_000)]),
        }), ids);
        if (!current()) return;
        const done = new Set(result.results.filter(item => item.status !== 'failed').map(item => item.id));
        for (const id of done) this.selected.delete(id);
        this.page = { ...this.page, items: this.page.items.filter(item => !done.has(item.id)) };
        const reason = (code?: string) => code === 'FORBIDDEN' ? '没有移到回收站的权限，或权限已变化。'
          : code === 'NOT_FOUND' ? '项目已不存在或不再可访问。'
            : ['DEPENDENCY_BLOCKED', 'NESTED_TRASH_BATCH', 'ACTIVE_WORKTREE_RESOURCE_REFERENCE', 'ACTIVE_UPLOAD_REFERENCE'].includes(code ?? '') ? '存在关联记录或引用，暂时无法处理。'
              : code === 'CONFLICT' ? '项目状态已变化，请刷新后重试。' : '未能移到回收站，请确认最新状态后重试。';
        this.batchFeedback = { summary: `已移入回收站 ${result.deleted} 项，已由所选文件夹包含 ${result.covered} 项，失败 ${result.failed} 项。`,
          failures: result.results.filter(item => item.status === 'failed').map(item => ({ name: nodes.find(node => node.id === item.id)!.name, reason: reason(item.code) })) };
      } catch (error) {
        if (!current()) return;
        if (error instanceof WorkspaceError && error.status === 401) { this.handleError(error); return; }
        this.batchFeedback = { summary: '批量移动结果尚未确认，正在刷新实际状态。仍存在且有权限的所选项将保留，请确认后重试。', failures: [] };
      }
      if (!current()) return;
      this.renderBrowser(this.route.view === 'shared' ? '共享给我' : this.spaceName(this.route.space));
      await this.revalidate(true);
    } finally {
      if (this.batchController === controller) { this.batchBusy = false; this.batchController = undefined; if (!this.disposed) this.renderSelection(); }
    }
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
    this.route = { ...this.route, space: this.currentNode.spaceId || undefined };
    const folderRoute: Route = this.currentNode.spaceId ? { space: this.currentNode.spaceId, ...(this.currentNode.parentId ? { folder: this.currentNode.parentId } : {}) } : { view: 'shared' };
    this.part('breadcrumbs').innerHTML = `<a href="${routeHref(folderRoute)}" data-nav>${html(this.currentNode.spaceId ? this.spaceName(this.currentNode.spaceId) : '共享给我')}</a><span class="crumb-separator">/</span><span data-part="document-crumb">${html(bootstrap.title)}</span>`;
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
    if (this.importing || this.batchBusy) return;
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
    this.part('breadcrumbs').textContent = `${this.spaceName(this.route.space)} / 回收站`;
    const browser = this.trashBrowser = new TrashBrowser(this.part('content'), spaceId, this.spaceName(spaceId), {
      fetcher: this.fetcher, owner: this.spaces.some(space => space.id === spaceId && space.role === 'owner'),
      notify: message => { if (generation === this.routeVersion && !this.disposed) this.notify(message); },
    });
    try { await browser.start(); }
    catch (error) {
      if (generation === this.routeVersion && !this.disposed) browser.invalidate(error instanceof Error ? error.message : '暂时无法读取回收站，请重试。');
    }
  }

  private async action(action: string, nodeId?: string) {
    this.root.querySelectorAll<HTMLDetailsElement>('details[open]').forEach((item) => { item.open = false; });
    if (action === 'toggle-sidebar') { this.part('sidebar').classList.toggle('mobile-open'); return; }
    if (this.importing) { this.notify('正在导入文件，请稍候。'); return; }
    if (this.batchBusy) { this.notify('正在批量移到回收站，请稍候。'); return; }
    if (action === 'clear-selection') { this.selected.clear(); this.renderSelection(); return; }
    if (action === 'batch-trash') { await this.batchTrash(); return; }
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
      if (this.openingCreate === this.routeVersion) return;
      const destination = { spaceId: this.route.space, parentId: this.route.folder ?? null };
      const generation = this.routeVersion, kind = createKind ?? 'folder';
      const suggest = async (name: string) => (await this.request<{ name: string }>('/api/nodes/suggest-name', {
        method: 'POST', ...jsonBody({ ...destination, name, kind }), signal: AbortSignal.timeout(8000),
      })).name;
      this.openingCreate = generation;
      try {
        const initial = await suggest(createKind ? OFFICE_FORMATS[createKind].defaultName : '新建文件夹');
        if (generation !== this.routeVersion || this.disposed) return;
        await this.dialogs.name(createKind ? `新建${OFFICE_FORMATS[createKind].label}` : '新建文件夹', initial, async (name) => {
          if (generation !== this.routeVersion || this.disposed) throw new Error('当前目录已变化，请重新打开新建窗口。');
          if (action === 'create-folder') { await this.request('/api/folders', { method: 'POST', ...jsonBody({ ...destination, name }) }); if (generation === this.routeVersion && !this.disposed) await this.navigate({ space: destination.spaceId, ...(destination.parentId ? { folder: destination.parentId } : {}) }); }
          else { const result = await this.request<{ id: string; documentId?: string }>('/api/documents', { method: 'POST', ...jsonBody({ ...destination, name, kind: createKind }) }); if (generation === this.routeVersion && !this.disposed) await this.navigate({ document: result.documentId ?? result.id }); }
        }, { suggest, maxLength: kind === 'folder' ? 255 : 180 });
      } finally { if (this.openingCreate === generation) this.openingCreate = null; }
      return;
    }
    const node = action.endsWith('current') ? this.currentNode : this.page.items.find((item) => item.id === nodeId);
    if (!node) return;
    if (action.startsWith('share-')) { await this.dialogs.share(node, this.spaces); return; }
    if (action.startsWith('rename-')) { const editor = this.editor, documentId = this.route.document, generation = this.routeVersion;
    await this.dialogs.name('重命名', node.name, async (name) => {
      this.refreshController?.abort(); this.refreshController = undefined;
      const rename = async () => (await this.request<NodeItem>(`/api/nodes/${encodeURIComponent(node.id)}`, { method: 'PATCH', ...jsonBody({ name }) })).name;
      const actualName = documentId && editor?.rename ? await editor.rename(rename) : await rename();
      if (generation !== this.routeVersion || documentId && editor !== this.editor) return;
      if (!documentId) await this.openRoute(this.route); else {
        node.name = actualName; this.part('document-title').textContent = actualName; this.part('document-crumb').textContent = actualName;
        if (!editor?.rename) editor?.setTitle?.(actualName);
        document.title = `${actualName} · OfficeLab`;
      }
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
    this.selected.clear(); this.batchController?.abort(); this.batchController = undefined; this.batchBusy = false;
    this.disposed = true; clearInterval(this.refreshTimer); this.refreshController?.abort(); this.refreshController = undefined;
    document.removeEventListener('visibilitychange', this.visibility);
    this.routeVersion++; this.editor?.dispose(); this.editor = null;
    this.trashBrowser?.dispose(); this.trashBrowser = null;
    this.root.removeEventListener('click', this.onClick); this.root.removeEventListener('input', this.onInput);
    this.root.removeEventListener('change', this.onChange);
    window.removeEventListener('popstate', this.popstate); window.removeEventListener('beforeunload', this.beforeUnload); this.root.replaceChildren();
  }
}
