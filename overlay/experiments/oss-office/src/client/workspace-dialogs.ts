import { canUnlinkGitLab, documentUrl, escapeHtml as html, jsonBody, requestJson, roleLabel,
  type NodeItem, type Sharing, type SpaceItem, type WorkspaceSession, type WorkspaceUser } from './workspace-api.js';
import { WecomShareClient, type WecomSharing } from './wecom-share.js';

export function createDialog(title: string, body: string): HTMLDialogElement {
  const dialog = document.createElement('dialog'); dialog.className = 'ws-dialog';
  dialog.innerHTML = `<div class="dialog-heading"><h2>${html(title)}</h2><button type="button" class="ws-icon-button" data-close aria-label="关闭">×</button></div><div data-dialog-body>${body}</div>`;
  dialog.querySelector('[data-close]')!.addEventListener('click', () => dialog.close());
  dialog.addEventListener('close', () => dialog.remove());
  document.body.append(dialog); dialog.showModal(); return dialog;
}
function dialogError(dialog: HTMLDialogElement, error: unknown) {
  const target = dialog.querySelector<HTMLElement>('[data-error]');
  if (target) { target.textContent = error instanceof Error ? error.message : '操作失败，请重试。'; target.hidden = false; }
}

export class WorkspaceDialogs {
  private readonly wecom: WecomSharing;
  constructor(private readonly fetcher: typeof fetch, private readonly notify: (message: string) => void, wecom?: WecomSharing) {
    this.wecom = wecom ?? new WecomShareClient(fetcher);
  }
  private request<T>(path: string, init?: RequestInit) { return requestJson<T>(path, init, this.fetcher); }

  async name(title: string, current: string, submit: (value: string) => Promise<void>, options: {
    suggest?: (value: string) => Promise<string>; maxLength?: number;
  } = {}) {
    const dialog = createDialog(title, `<form data-name-form><label class="ws-field">名称<input class="ws-input" name="name" maxlength="${options.maxLength ?? 120}" value="${html(current)}" required autofocus></label><p class="ws-error" data-error hidden></p><div class="dialog-footer"><button type="button" class="ws-button" data-cancel>取消</button><button class="ws-button primary" type="submit">确定</button></div></form>`);
    const input = dialog.querySelector<HTMLInputElement>('[name="name"]')!;
    let generation = 0, submitting = false, suggested = current;
    input.addEventListener('input', () => { generation++; });
    if (options.suggest) input.addEventListener('blur', () => {
      const value = input.value, name = value.trim();
      if (!name || name === suggested || submitting) return;
      const request = ++generation;
      void options.suggest!(name).then(next => {
        if (!dialog.isConnected || submitting || request !== generation || input.value !== value || document.activeElement === input) return;
        input.value = next; suggested = next;
        dialog.querySelector<HTMLElement>('[data-error]')!.hidden = true;
      }).catch((error: unknown) => {
        if (dialog.isConnected && !submitting && request === generation && input.value === value) dialogError(dialog, error);
      });
    });
    dialog.querySelector('[data-cancel]')!.addEventListener('click', () => dialog.close());
    dialog.querySelector('form')!.addEventListener('submit', (event) => {
      event.preventDefault();
      if (submitting) return;
      submitting = true; generation++;
      const button = dialog.querySelector<HTMLButtonElement>('[type="submit"]')!; button.disabled = true;
      const value = input.value.trim();
      void submit(value).then(() => dialog.close()).catch((error: unknown) => dialogError(dialog, error)).finally(() => { submitting = false; button.disabled = false; });
    });
  }

  async share(node: NodeItem, spaces: SpaceItem[]) {
    const dialog = createDialog(`分享“${node.name}”`, '<p class="ws-muted">正在读取访问权限…</p>');
    const body = dialog.querySelector<HTMLElement>('[data-dialog-body]')!;
    try {
      let sharing = await this.request<Sharing & { scope?: string }>(`/api/nodes/${encodeURIComponent(node.id)}/sharing`);
      if (!dialog.isConnected) return;
      const team = sharing.scope === 'team' || spaces.find((space) => space.id === node.spaceId)?.type === 'team';
      const link = node.kind !== 'folder' && node.documentId ? documentUrl(node.documentId)
        : (() => { const value = new URL(location.href); value.search = ''; value.searchParams.set('space', node.spaceId); value.searchParams.set('folder', node.id); return value.href; })();
      body.innerHTML = `<p class="ws-muted">${team ? '此文件继承团队空间的成员权限，请在团队成员中管理访问。' : '邀请成员查看或编辑此文件。目录中的子文件会继承相应权限。'}</p>
        ${!team && sharing.canManage ? '<form data-invite class="ws-invite"><label class="ws-field">添加成员<input class="ws-input" data-user-query placeholder="搜索姓名或用户名" autocomplete="off"></label><select class="ws-select" data-user-result aria-label="选择用户"><option value="">请输入至少两个字符</option></select><select class="ws-select" data-role aria-label="访问权限"><option value="viewer">只读</option><option value="editor">可编辑</option></select><button class="ws-button primary" type="submit">邀请</button></form>' : ''}
        <p class="ws-error" data-error hidden></p><div data-grants></div><div class="share-link"><label class="ws-field">文件链接<input class="ws-input" data-link readonly></label><button class="ws-button" data-copy>复制链接</button></div><p class="ws-muted">获得链接的用户仍需要登录并具备访问权限。</p><div class="dialog-footer" data-wecom-share-slot hidden></div>`;
      (body.querySelector('[data-link]') as HTMLInputElement).value = link;
      body.querySelector('[data-copy]')!.addEventListener('click', () => { void navigator.clipboard.writeText(link).then(() => this.notify('文件链接已复制。')).catch((error: unknown) => dialogError(dialog, error)); });
      void this.wecom.configuration().then(config => {
        if (!config.enabled || !dialog.isConnected) return;
        const button = document.createElement('button'); button.type = 'button'; button.className = 'ws-button';
        button.dataset.wecomShare = ''; button.textContent = '分享到企业微信';
        const slot = body.querySelector<HTMLElement>('[data-wecom-share-slot]')!; slot.append(button); slot.hidden = false;
        button.addEventListener('click', () => {
          if (button.disabled) return;
          body.querySelector<HTMLElement>('[data-error]')!.hidden = true;
          button.disabled = true; button.setAttribute('aria-busy', 'true');
          void this.wecom.share({ title: node.name, link, desc: '打开文件后仍需登录并具备访问权限。' }).then(result => {
            if (result === 'shared' && dialog.isConnected && dialog.open) {
              this.notify('已分享到企业微信。'); dialog.close();
            }
          }).catch((error: unknown) => { if (dialog.isConnected) dialogError(dialog, error); })
            .finally(() => { button.disabled = false; button.removeAttribute('aria-busy'); });
        });
      }).catch(() => {});
      const drawGrants = () => {
        body.querySelector('[data-grants]')!.innerHTML = team ? '' : sharing.grants.length ? sharing.grants.map((grant) => `<div class="member-row"><span class="avatar small">${html(grant.displayName.slice(0, 1))}</span><span class="member-name"><b>${html(grant.displayName)}</b><small>@${html(grant.username)}</small></span>${sharing.canManage ? `<select class="ws-select" data-grant-role="${html(grant.userId)}" aria-label="${html(grant.displayName)}的权限"><option value="viewer" ${grant.role === 'viewer' ? 'selected' : ''}>只读</option><option value="editor" ${grant.role === 'editor' ? 'selected' : ''}>可编辑</option></select><button class="ws-button subtle" data-remove-grant="${html(grant.userId)}">移除</button>` : `<span class="role-badge">${roleLabel(grant.role)}</span>`}</div>`).join('') : '<p class="ws-muted">尚未添加单独的访问授权。</p>';
      };
      drawGrants();
      let searchId = 0;
      body.querySelector('[data-user-query]')?.addEventListener('input', async (event) => {
        const query = (event.currentTarget as HTMLInputElement).value.trim(); const generation = ++searchId;
        const result = body.querySelector<HTMLSelectElement>('[data-user-result]')!;
        if (query.length < 2) { result.innerHTML = '<option value="">请输入至少两个字符</option>'; return; }
        try {
          const data = await this.request<{ users: WorkspaceUser[] }>(`/api/users?query=${encodeURIComponent(query)}`);
          if (generation !== searchId || !dialog.isConnected) return;
          result.innerHTML = data.users.filter((user) => user.id !== sharing.ownerId).map((user) => `<option value="${html(user.id)}">${html(user.displayName)} (@${html(user.username)})</option>`).join('') || '<option value="">没有匹配用户</option>';
        } catch (error) { dialogError(dialog, error); }
      });
      const update = async (userId: string, role: 'viewer' | 'editor' | null) => {
        sharing = await this.request<Sharing>(`/api/nodes/${encodeURIComponent(node.id)}/sharing`, { method: 'PUT', ...jsonBody({ userId, role }) }); drawGrants();
      };
      body.querySelector('[data-invite]')?.addEventListener('submit', (event) => {
        event.preventDefault();
        const userId = body.querySelector<HTMLSelectElement>('[data-user-result]')!.value;
        if (!userId) { dialogError(dialog, new Error('请先选择一个用户。')); return; }
        void update(userId, body.querySelector<HTMLSelectElement>('[data-role]')!.value as 'viewer' | 'editor').catch((error: unknown) => dialogError(dialog, error));
      });
      body.addEventListener('change', (event) => {
        const select = (event.target as HTMLElement).closest<HTMLSelectElement>('[data-grant-role]');
        if (select) void update(select.dataset.grantRole!, select.value as 'viewer' | 'editor').catch((error: unknown) => dialogError(dialog, error));
      });
      body.addEventListener('click', (event) => {
        const button = (event.target as HTMLElement).closest<HTMLButtonElement>('[data-remove-grant]');
        if (button) void update(button.dataset.removeGrant!, null).catch((error: unknown) => dialogError(dialog, error));
      });
    } catch (error) { body.innerHTML = `<p class="ws-error">${html(error instanceof Error ? error.message : '无法读取共享设置。')}</p>`; }
  }

  account(session: WorkspaceSession, changed: (session: WorkspaceSession) => void) {
    const user = session.user!;
    const linked = session.authenticationMethods?.externalIdentities.find((identity) => identity.provider === 'gitlab');
    const dialog = createDialog('个人设置', `<div class="profile-summary"><span class="avatar large">${html(user.displayName.slice(0, 1))}</span><div><h3>${html(user.displayName)}</h3><p class="ws-muted">@${html(user.username)}</p></div></div>
      <dl class="profile-details"><dt>用户 ID</dt><dd>${html(user.id)}</dd></dl>
      ${session.gitlabOAuthEnabled ? `<div class="account-provider"><h3>GitLab</h3><p>${linked ? `已绑定 @${html(linked.providerUsername)}` : '绑定后可使用 GitLab 登录同一个账户。'}</p><button class="ws-button" data-gitlab ${linked && !canUnlinkGitLab(session) ? 'disabled' : ''}>${linked ? '解绑 GitLab' : '绑定 GitLab'}</button>${linked && !canUnlinkGitLab(session) ? '<p class="ws-muted">GitLab 是当前唯一可用的登录方式，不能解绑。</p>' : ''}</div>` : ''}<p class="ws-error" data-error hidden></p>`);
    dialog.querySelector('[data-gitlab]')?.addEventListener('click', async () => {
      if (!linked) { location.assign(`/api/auth/gitlab/link?returnTo=${encodeURIComponent(location.pathname + location.search)}`); return; }
      try { await this.request('/api/auth/gitlab', { method: 'DELETE' }); changed(await this.request<WorkspaceSession>('/api/session')); this.notify('GitLab 已解绑。'); dialog.close(); }
      catch (error) { dialogError(dialog, error); }
    });
  }

  async team(space: SpaceItem) {
    const dialog = createDialog(`${space.name} · 团队成员`, '<p class="ws-muted">正在读取团队成员…</p>');
    const body = dialog.querySelector<HTMLElement>('[data-dialog-body]')!;
    const canManage = space.role === 'owner' || space.role === 'admin';
    try {
      type Members = { owner: WorkspaceUser; members: { user: WorkspaceUser; role: string }[] };
      let data = await this.request<Members>(`/api/team-spaces/${encodeURIComponent(space.id)}/members`);
      if (!dialog.isConnected) return;
      const render = () => {
        body.innerHTML = `<p class="ws-muted">团队文件使用此成员列表的访问权限。</p>${canManage ? '<form data-add-member class="ws-invite"><input class="ws-input" data-team-query placeholder="搜索用户名或姓名" aria-label="搜索团队成员"><select class="ws-select" data-team-user aria-label="添加团队成员"></select><select class="ws-select" data-team-role aria-label="成员角色"><option value="viewer">只读</option><option value="editor">可编辑</option>' + (space.role === 'owner' ? '<option value="admin">管理员</option>' : '') + '</select><button class="ws-button primary">添加成员</button></form>' : ''}<p class="ws-error" data-error hidden></p><div class="member-row"><span class="avatar small">${html(data.owner.displayName.slice(0, 1))}</span><span class="member-name">${html(data.owner.displayName)}</span><span class="role-badge">所有者</span></div>${data.members.map((member) => `<div class="member-row"><span class="avatar small">${html(member.user.displayName.slice(0, 1))}</span><span class="member-name">${html(member.user.displayName)} <small>@${html(member.user.username)}</small></span><span class="role-badge">${member.role === 'admin' ? '管理员' : roleLabel(member.role)}</span>${canManage && (space.role === 'owner' || member.role !== 'admin') ? `<button class="ws-button subtle" data-remove-member="${html(member.user.id)}">移除</button>` : ''}</div>`).join('')}`;
      };
      render();
      body.addEventListener('input', async (event) => {
        const input = (event.target as HTMLElement).closest<HTMLInputElement>('[data-team-query]'); if (!input || input.value.trim().length < 2) return;
        const query = input.value.trim();
        try { const users = await this.request<{ users: WorkspaceUser[] }>(`/api/users?query=${encodeURIComponent(query)}`);
          if (input.value.trim() !== query) return;
          body.querySelector('[data-team-user]')!.innerHTML = users.users.filter((user) => user.id !== data.owner.id && !data.members.some((member) => member.user.id === user.id)).map((user) => `<option value="${html(user.id)}">${html(user.displayName)} (@${html(user.username)})</option>`).join('');
        } catch (error) { dialogError(dialog, error); }
      });
      body.addEventListener('submit', (event) => {
        event.preventDefault();
        const userId = body.querySelector<HTMLSelectElement>('[data-team-user]')!.value;
        const role = body.querySelector<HTMLSelectElement>('[data-team-role]')!.value;
        if (!userId) { dialogError(dialog, new Error('请先选择一个成员。')); return; }
        void this.request(`/api/team-spaces/${encodeURIComponent(space.id)}/members/${encodeURIComponent(userId)}`, { method: 'PUT', ...jsonBody({ role }) })
          .then(async () => { data = await this.request<Members>(`/api/team-spaces/${encodeURIComponent(space.id)}/members`); render(); }).catch((error: unknown) => dialogError(dialog, error));
      });
      body.addEventListener('click', (event) => {
        const button = (event.target as HTMLElement).closest<HTMLElement>('[data-remove-member]'); if (!button) return;
        void this.request(`/api/team-spaces/${encodeURIComponent(space.id)}/members/${encodeURIComponent(button.dataset.removeMember!)}`, { method: 'DELETE' })
          .then(async () => { data = await this.request<Members>(`/api/team-spaces/${encodeURIComponent(space.id)}/members`); render(); }).catch((error: unknown) => dialogError(dialog, error));
      });
    } catch (error) { body.innerHTML = `<p class="ws-error">${html(error instanceof Error ? error.message : '无法读取团队成员。')}</p>`; }
  }
}
