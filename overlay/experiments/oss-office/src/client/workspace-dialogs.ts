import { canUnlinkProvider, documentUrl, escapeHtml as html, jsonBody, requestJson, roleLabel, WorkspaceError,
  type DocumentShareMode, type DocumentShareRole, type DocumentSharingPolicy, type DirectorySharingGroup,
  type AccountMigrationState, type NodeItem, type Sharing, type SpaceItem, type WorkspaceSession, type WorkspaceUser } from './workspace-api.js';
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
    if (node.kind !== 'folder') { await this.shareDocument(node, spaces); return; }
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

  private async shareDocument(node: NodeItem, spaces: SpaceItem[]) {
    const dialog = createDialog(`分享“${node.name}”`, '<p class="ws-muted">正在读取访问权限…</p>');
    const body = dialog.querySelector<HTMLElement>('[data-dialog-body]')!;
    try {
      let sharing = await this.request<Sharing>(`/api/nodes/${encodeURIComponent(node.id)}/sharing`);
      if (!dialog.isConnected) return;
      const team = sharing.scope === 'team' || spaces.find(space => space.id === node.spaceId)?.type === 'team';
      const link = documentUrl(node.documentId ?? node.id);
      const normalize = (policy?: DocumentSharingPolicy): DocumentSharingPolicy => ({
        mode: policy?.mode ?? 'restricted', role: policy?.role ?? 'viewer',
        userIds: [...new Set(policy?.userIds ?? [])], groupIds: [...new Set(policy?.groupIds ?? [])],
      });
      const signature = (policy: DocumentSharingPolicy) => JSON.stringify({ mode: policy.mode, role: policy.role,
        userIds: policy.mode === 'users' ? [...policy.userIds].sort() : [], groupIds: policy.mode === 'groups' ? [...policy.groupIds].sort() : [] });
      let draft = normalize(sharing.policy), saved = signature(draft), saving = false, wecomBusy = false;
      let userSearch = 0, groupSearch = 0, userTimer: ReturnType<typeof setTimeout> | undefined, groupTimer: ReturnType<typeof setTimeout> | undefined;
      let userAbort: AbortController | undefined, groupAbort: AbortController | undefined;
      const users = new Map((sharing.users ?? []).map(user => [user.id, user]));
      for (const grant of sharing.grants) if (!users.has(grant.userId)) users.set(grant.userId, { id: grant.userId, username: grant.username, displayName: grant.displayName });
      const groups = new Map((sharing.groups ?? []).map(group => [group.id, group]));
      const groupProvider = sharing.groupProvider ?? 'gitlab', groupName = groupProvider === 'wecom' ? '企业微信部门或标签' : 'GitLab 群组';
      const groupsEnabled = () => sharing.groupsEnabled ?? sharing.gitlabGroupsEnabled ?? false;
      const modes: Record<DocumentShareMode, string> = { restricted: '仅已有权限的人', link: '拿到链接的人（仍需登录）', users: '指定 OfficeLab 账号', groups: `指定${groupName}` };
      body.innerHTML = `<p class="ws-muted">${team ? '此文档继承团队空间的成员权限。这里只授予当前文档的权限，不会将接收者加入团队；已有团队成员权限不会降低。' : '这里只设置当前文档的直接分享，不包含所在文件夹或其他文档；空间成员及祖先目录授予的基础权限仍然保留。'}</p>
        <p class="ws-muted">你的当前权限：${html(roleLabel(sharing.effectiveRole ?? sharing.role))}</p>
        <div data-legacy-sharing hidden></div>
        ${sharing.canManage ? `<form data-sharing-policy>
          <div class="share-policy-fields"><label class="ws-field">分享范围<select class="ws-select" data-share-mode>${Object.entries(modes).map(([mode, label]) => `<option value="${mode}" ${mode === 'groups' && !groupsEnabled() ? 'disabled' : ''}>${label}</option>`).join('')}</select></label><label class="ws-field">本次分享权限<select class="ws-select" data-share-role><option value="viewer">只读</option><option value="editor">可编辑</option></select></label></div>
          <div data-users-picker hidden><div class="ws-invite"><label class="ws-field">指定 OfficeLab 账号<input class="ws-input" data-policy-user-query placeholder="搜索姓名或用户名" autocomplete="off"></label><select class="ws-select" data-policy-user-result aria-label="选择 OfficeLab 账号"><option value="">请输入至少两个字符</option></select><button type="button" class="ws-button" data-add-policy-user>添加</button></div><div class="share-policy-chips" data-selected-users></div></div>
          <div data-groups-picker hidden><div class="ws-invite"><label class="ws-field">指定${html(groupName)}<input class="ws-input" data-policy-group-query placeholder="搜索可用的${html(groupName)}" autocomplete="off"></label><select class="ws-select" data-policy-group-result aria-label="选择${html(groupName)}"><option value="">正在读取可选范围…</option></select><button type="button" class="ws-button" data-add-policy-group>添加</button></div><div class="share-policy-chips" data-selected-groups></div><p class="ws-muted" data-group-message></p>${groupProvider === 'gitlab' ? '<a class="ws-button" data-gitlab-reauthorize hidden>重新授权 GitLab</a>' : '<a class="ws-button" data-wecom-link hidden>绑定企业微信</a>'}</div>
          <p class="ws-muted" data-policy-status role="status"></p><button class="ws-button primary" type="submit" data-save-sharing>保存分享设置</button>
        </form>` : `<p class="share-policy-summary">分享范围：${html(modes[draft.mode])} · ${html(roleLabel(draft.role))}</p><p class="ws-muted">只有文档所有者或有管理权限的成员可以修改分享设置。</p>`}
        <p class="ws-error" data-error hidden></p><div class="share-link"><label class="ws-field">文件链接<input class="ws-input" data-link readonly></label><button class="ws-button" data-copy>复制链接</button></div><p class="ws-muted" data-link-hint></p><div class="dialog-footer" data-wecom-share-slot hidden></div>`;
      body.querySelector<HTMLInputElement>('[data-link]')!.value = link;
      const reauthorize = body.querySelector<HTMLAnchorElement>('[data-gitlab-reauthorize],[data-wecom-link]');
      if (reauthorize) reauthorize.href = `/api/auth/${groupProvider}/link?returnTo=${encodeURIComponent(location.pathname + location.search)}`;
      const editable = () => sharing.canManage && !saving && !wecomBusy;
      const legacy = () => sharing.canManage && sharing.hasLegacySharing === true;
      const dirty = () => signature(draft) !== saved || legacy();
      const blocked = () => saving || wecomBusy || dirty();
      const sync = () => {
        const warning = body.querySelector<HTMLElement>('[data-legacy-sharing]')!;
        warning.hidden = !legacy();
        warning.innerHTML = legacy() ? `<p class="ws-muted">保存将替换此文档旧版直接分享；空间成员及祖先目录权限保留。请核对以下旧版直接成员及其原权限；旧版链接分享如有启用，也会一并替换。</p>${sharing.grants.length ? sharing.grants.map(grant => `<div class="member-row" data-legacy-user="${html(grant.userId)}"><span class="member-name"><b>${html(grant.displayName)}</b><small>@${html(grant.username)}</small></span><span class="role-badge">${roleLabel(grant.role)}</span></div>`).join('') : '<p class="ws-muted">此文档存在旧版链接分享。</p>'}` : '';
        const mode = body.querySelector<HTMLSelectElement>('[data-share-mode]'), role = body.querySelector<HTMLSelectElement>('[data-share-role]');
        if (mode) mode.value = draft.mode;
        if (role) role.value = draft.role;
        body.querySelector<HTMLElement>('[data-users-picker]')?.toggleAttribute('hidden', draft.mode !== 'users');
        body.querySelector<HTMLElement>('[data-groups-picker]')?.toggleAttribute('hidden', draft.mode !== 'groups');
        for (const control of body.querySelectorAll<HTMLInputElement | HTMLSelectElement | HTMLButtonElement>('[data-sharing-policy] input,[data-sharing-policy] select,[data-sharing-policy] button')) control.disabled = !editable();
        const missing = draft.mode === 'users' && !draft.userIds.length ? '请选择至少一个 OfficeLab 账号。'
          : draft.mode === 'groups' && !draft.groupIds.length ? `请选择至少一个${groupName}。`
            : draft.mode === 'groups' && !groupsEnabled() ? `当前部署尚未启用${groupName}分享。` : '';
        const save = body.querySelector<HTMLButtonElement>('[data-save-sharing]');
        if (save) { save.disabled = !editable() || !dirty() || Boolean(missing); save.textContent = saving ? '正在保存…' : legacy() ? '保存并替换旧版分享' : '保存分享设置'; }
        const status = body.querySelector<HTMLElement>('[data-policy-status]');
        if (status) status.textContent = saving ? '正在保存分享设置…' : dirty() ? missing || '分享设置尚未保存，请先保存再复制链接或分享到企业微信。' : '当前分享设置已保存，可以复制链接或分享到企业微信。';
        const userResult = body.querySelector<HTMLSelectElement>('[data-policy-user-result]'), groupResult = body.querySelector<HTMLSelectElement>('[data-policy-group-result]');
        const addUser = body.querySelector<HTMLButtonElement>('[data-add-policy-user]'), addGroup = body.querySelector<HTMLButtonElement>('[data-add-policy-group]');
        if (addUser) addUser.disabled = !editable() || !userResult?.value || draft.userIds.includes(userResult.value);
        if (addGroup) addGroup.disabled = !editable() || !groupsEnabled() || !groupResult?.value || draft.groupIds.includes(groupResult.value);
        body.querySelector<HTMLButtonElement>('[data-copy]')!.disabled = blocked();
        const native = body.querySelector<HTMLButtonElement>('[data-wecom-share]'); if (native) native.disabled = blocked();
        body.querySelector<HTMLElement>('[data-link-hint]')!.textContent = dirty() ? '请先保存分享设置，再使用下面的分享操作。'
          : draft.mode === 'link' ? `获得链接的用户登录后，可按“${roleLabel(draft.role)}”权限访问此文档。`
            : draft.mode === 'users' ? '指定账号登录后可访问此文档；空间成员及祖先目录的基础权限仍然有效。'
              : draft.mode === 'groups' ? `指定${groupName}的成员登录并完成校验后可访问此文档；空间成员及祖先目录的基础权限仍然有效。`
                : '获得链接的用户仍需要登录并具备访问权限。';
      };
      const drawChips = () => {
        const userChips = body.querySelector<HTMLElement>('[data-selected-users]'), groupChips = body.querySelector<HTMLElement>('[data-selected-groups]');
        if (userChips) userChips.innerHTML = draft.userIds.map(id => { const user = users.get(id); const label = user ? `${user.displayName} (@${user.username})` : `账号 ${id}`;
          return `<span class="share-policy-chip">${html(label)}<button class="ws-icon-button" type="button" data-remove-policy-user="${html(id)}" aria-label="移除 ${html(label)}">×</button></span>`; }).join('') || '<small class="ws-muted">尚未选择账号。</small>';
        if (groupChips) groupChips.innerHTML = draft.groupIds.map(id => { const label = groups.get(id)?.fullPath ?? `群组 ${id}`;
          return `<span class="share-policy-chip">${html(label)}<button class="ws-icon-button" type="button" data-remove-policy-group="${html(id)}" aria-label="移除 ${html(label)}">×</button></span>`; }).join('') || '<small class="ws-muted">尚未选择群组。</small>';
        sync();
      };
      const searchGroups = async () => {
        if (!sharing.canManage || !groupsEnabled()) {
          const message = body.querySelector<HTMLElement>('[data-group-message]'); if (message) message.textContent = `当前部署尚未启用${groupName}分享。`; return;
        }
        const query = body.querySelector<HTMLInputElement>('[data-policy-group-query]')!.value.trim(), generation = ++groupSearch;
        groupAbort?.abort(); const controller = new AbortController(); groupAbort = controller;
        const result = body.querySelector<HTMLSelectElement>('[data-policy-group-result]')!;
        result.innerHTML = '<option value="">正在读取可选群组…</option>'; sync();
        try {
          const data = await this.request<{ groups: DirectorySharingGroup[] }>(`/api/integrations/groups?query=${encodeURIComponent(query)}`, { signal: controller.signal });
          if (!dialog.isConnected || generation !== groupSearch) return;
          for (const group of data.groups) groups.set(group.id, group);
          result.innerHTML = '<option value="">请选择群组</option>' + data.groups.filter(group => !draft.groupIds.includes(group.id)).map(group => `<option value="${html(group.id)}">${html(group.fullPath)}</option>`).join('');
          body.querySelector<HTMLElement>('[data-group-message]')!.textContent = data.groups.length ? groupProvider === 'wecom' ? '部门范围含子部门；标签仅匹配明确成员或标签引用的直属部门。' : '只列出你在 GitLab 中可见的成员群组。' : '没有匹配的可用范围。';
          if (reauthorize) reauthorize.hidden = true;
          drawChips();
        } catch (error) {
          if (!dialog.isConnected || generation !== groupSearch || controller.signal.aborted) return;
          result.innerHTML = '<option value="">暂时无法读取群组</option>';
          body.querySelector<HTMLElement>('[data-group-message]')!.textContent = error instanceof Error ? error.message : `无法读取${groupName}，请稍后重试。`;
          if (reauthorize) reauthorize.hidden = !(error instanceof WorkspaceError && (groupProvider === 'gitlab' && error.code === 'GITLAB_REAUTH_REQUIRED' || groupProvider === 'wecom' && error.code === 'WECOM_LINK_REQUIRED'));
          sync();
        }
      };
      body.querySelector('[data-share-mode]')?.addEventListener('change', event => {
        if (!editable()) { sync(); return; }
        draft.mode = (event.currentTarget as HTMLSelectElement).value as DocumentShareMode;
        sync(); if (draft.mode === 'groups') void searchGroups();
      });
      body.querySelector('[data-share-role]')?.addEventListener('change', event => { if (editable()) draft.role = (event.currentTarget as HTMLSelectElement).value as DocumentShareRole; sync(); });
      body.querySelector('[data-policy-user-query]')?.addEventListener('input', event => {
        const query = (event.currentTarget as HTMLInputElement).value.trim(), generation = ++userSearch;
        if (userTimer) clearTimeout(userTimer); userAbort?.abort();
        const result = body.querySelector<HTMLSelectElement>('[data-policy-user-result]')!;
        result.innerHTML = '<option value="">请输入至少两个字符</option>'; sync();
        if (query.length < 2) return;
        userTimer = setTimeout(() => {
          userAbort = new AbortController();
          void this.request<{ users: WorkspaceUser[] }>(`/api/users?query=${encodeURIComponent(query)}`, { signal: userAbort.signal }).then(data => {
            if (!dialog.isConnected || generation !== userSearch) return;
            for (const user of data.users) users.set(user.id, user);
            const options = data.users.filter(user => user.id !== sharing.ownerId && !draft.userIds.includes(user.id));
            result.innerHTML = '<option value="">请选择账号</option>' + options.map(user => `<option value="${html(user.id)}">${html(user.displayName)} (@${html(user.username)})</option>`).join('');
            if (!options.length) result.innerHTML = '<option value="">没有匹配账号</option>'; drawChips();
          }).catch((error: unknown) => { if (dialog.isConnected && generation === userSearch && !userAbort?.signal.aborted) dialogError(dialog, error); });
        }, 200);
      });
      body.querySelector('[data-policy-group-query]')?.addEventListener('input', () => { groupSearch++; groupAbort?.abort(); if (groupTimer) clearTimeout(groupTimer); groupTimer = setTimeout(() => { void searchGroups(); }, 200); });
      for (const selector of ['[data-policy-user-result]', '[data-policy-group-result]']) body.querySelector(selector)?.addEventListener('change', sync);
      body.addEventListener('click', event => {
        if (!editable()) return;
        const target = event.target as HTMLElement;
        const userRemove = target.closest<HTMLButtonElement>('[data-remove-policy-user]'), groupRemove = target.closest<HTMLButtonElement>('[data-remove-policy-group]');
        if (userRemove) { draft.userIds = draft.userIds.filter(id => id !== userRemove.dataset.removePolicyUser); drawChips(); body.querySelector<HTMLInputElement>('[data-policy-user-query]')?.focus(); }
        else if (groupRemove) { draft.groupIds = draft.groupIds.filter(id => id !== groupRemove.dataset.removePolicyGroup); drawChips(); body.querySelector<HTMLInputElement>('[data-policy-group-query]')?.focus(); }
        else if (target.closest('[data-add-policy-user]')) { const id = body.querySelector<HTMLSelectElement>('[data-policy-user-result]')!.value; if (id && !draft.userIds.includes(id)) { draft.userIds.push(id); drawChips(); } }
        else if (target.closest('[data-add-policy-group]')) { const id = body.querySelector<HTMLSelectElement>('[data-policy-group-result]')!.value; if (id && groupsEnabled() && !draft.groupIds.includes(id)) { draft.groupIds.push(id); drawChips(); } }
      });
      body.querySelector('[data-sharing-policy]')?.addEventListener('submit', event => {
        event.preventDefault();
        if (!editable() || !dirty()) return;
        if (draft.mode === 'users' && !draft.userIds.length || draft.mode === 'groups' && (!groupsEnabled() || !draft.groupIds.length)) { dialogError(dialog, new Error('请先选择要授权的账号或群组。')); return; }
        const submitted = normalize(draft);
        const payload = { mode: submitted.mode, role: submitted.role, ...(submitted.mode === 'users' ? { userIds: submitted.userIds } : {}), ...(submitted.mode === 'groups' ? { groupIds: submitted.groupIds } : {}) };
        saving = true; body.querySelector<HTMLElement>('[data-error]')!.hidden = true; sync();
        void this.request<Sharing>(`/api/nodes/${encodeURIComponent(node.id)}/sharing`, { method: 'PUT', ...jsonBody(payload) }).then(next => {
          if (!dialog.isConnected) return;
          sharing = next; draft = normalize(next.policy ?? submitted); saved = signature(draft);
          for (const user of next.users ?? []) users.set(user.id, user);
          for (const group of next.groups ?? []) groups.set(group.id, group);
          drawChips(); this.notify('分享设置已保存。');
        }).catch((error: unknown) => { if (dialog.isConnected) dialogError(dialog, error); }).finally(() => { saving = false; if (dialog.isConnected) sync(); });
      });
      body.querySelector('[data-copy]')!.addEventListener('click', () => {
        if (blocked()) return;
        void navigator.clipboard.writeText(link).then(() => { if (dialog.isConnected) this.notify('文件链接已复制。'); }).catch((error: unknown) => { if (dialog.isConnected) dialogError(dialog, error); });
      });
      void this.wecom.configuration().then(config => {
        if (!config.enabled || !dialog.isConnected) return;
        const button = document.createElement('button'); button.type = 'button'; button.className = 'ws-button'; button.dataset.wecomShare = ''; button.textContent = '分享到企业微信';
        const slot = body.querySelector<HTMLElement>('[data-wecom-share-slot]')!; slot.append(button); slot.hidden = false;
        button.addEventListener('click', () => {
          if (blocked() || !dialog.isConnected) return;
          wecomBusy = true; button.setAttribute('aria-busy', 'true'); body.querySelector<HTMLElement>('[data-error]')!.hidden = true; sync();
          void this.wecom.share({ title: node.name, link, desc: '打开文件后仍需登录并具备访问权限。' }).then(result => {
            if (result === 'shared' && dialog.isConnected && dialog.open) { this.notify('已分享到企业微信。'); dialog.close(); }
          }).catch((error: unknown) => { if (dialog.isConnected) dialogError(dialog, error); }).finally(() => { wecomBusy = false; button.removeAttribute('aria-busy'); button.disabled = false; if (dialog.isConnected) sync(); });
        }); sync();
      }).catch(() => {});
      dialog.addEventListener('close', () => { userSearch++; groupSearch++; if (userTimer) clearTimeout(userTimer); if (groupTimer) clearTimeout(groupTimer); userAbort?.abort(); groupAbort?.abort(); });
      drawChips(); if (draft.mode === 'groups' && sharing.canManage) void searchGroups();
    } catch (error) { if (dialog.isConnected) body.innerHTML = `<p class="ws-error">${html(error instanceof Error ? error.message : '无法读取共享设置。')}</p>`; }
  }

  account(session: WorkspaceSession, changed: (session: WorkspaceSession) => void) {
    const user = session.user!;
    const provider = session.identityProvider ?? 'gitlab', providerName = provider === 'wecom' ? '企业微信' : 'GitLab';
    const providerEnabled = provider === 'wecom' ? session.wecomOAuthEnabled : session.gitlabOAuthEnabled;
    const linked = provider === 'wecom' && session.wecomIdentity ? { providerUsername: session.wecomIdentity.displayName || session.wecomIdentity.userId }
      : session.authenticationMethods?.externalIdentities.find((identity) => identity.provider === provider);
    const canUnlink = canUnlinkProvider(session, provider);
    const migrationDisabled = session.gitlabAccountLinkError ?? '管理员需保留 GITLAB_ISSUER_URL / GITLAB_CLIENT_ID / GITLAB_CLIENT_SECRET 配置，才能验证原 GitLab 身份。';
    const migration = provider === 'wecom' ? `<div class="account-provider" data-account-migration><h3>找回原 OfficeLab 账号</h3><p>如果你曾用 GitLab 登录 OfficeLab，可先验证原 GitLab 身份，再确认将企业微信登录关联到原账号，找回原来的文件、团队和访问权限。</p><p class="ws-muted">这是切换回原账号；不会把原 GitLab 身份或文件搬到当前新账号，也不会自动合并或删除账号数据。无需先解绑企业微信。</p>${session.gitlabAccountLinkEnabled && session.wecomIdentity ? '<a class="ws-button" data-account-migration-start href="/api/auth/account-migration/gitlab/start?returnTo=%2Fhome">关联原GitLab账号</a>' : `<p class="ws-muted">${!session.wecomIdentity ? '请先绑定企业微信，再关联原 GitLab 账号。' : html(migrationDisabled)}</p>`}</div>` : '';
    const dialog = createDialog('个人设置', `<div class="profile-summary"><span class="avatar large">${html(user.displayName.slice(0, 1))}</span><div><h3>${html(user.displayName)}</h3><p class="ws-muted">@${html(user.username)}</p></div></div>
      <dl class="profile-details"><dt>用户 ID</dt><dd>${html(user.id)}</dd></dl>
      ${providerEnabled ? `<div class="account-provider"><h3>${providerName}</h3><p>${linked ? `已绑定 @${html(linked.providerUsername)}` : `绑定后可使用${providerName}登录当前 OfficeLab 账户，不会自动合并其他账户。`}</p><button class="ws-button" data-${provider} ${linked && !canUnlink ? 'disabled' : ''}>${linked ? `解绑${providerName}` : `绑定${providerName}`}</button>${linked ? ` <a class="ws-button subtle" data-provider-reauthorize href="/api/auth/${provider}/link?returnTo=${html(encodeURIComponent(location.pathname + location.search))}">重新授权</a>` : ''}${linked && !canUnlink ? `<p class="ws-muted">${providerName}是当前唯一可用的登录方式，不能解绑。</p>` : ''}</div>` : ''}${migration}<p class="ws-error" data-error hidden></p>`);
    dialog.querySelector(`[data-${provider}]`)?.addEventListener('click', async () => {
      if (!linked) { location.assign(`/api/auth/${provider}/link?returnTo=${encodeURIComponent(location.pathname + location.search)}`); return; }
      try { await this.request(`/api/auth/${provider}`, { method: 'DELETE' }); changed(await this.request<WorkspaceSession>('/api/session')); this.notify(`${providerName}已解绑。`); dialog.close(); }
      catch (error) { dialogError(dialog, error); }
    });
  }

  async accountMigration(session: WorkspaceSession, migrated: () => Promise<void>, failed = false) {
    const dialog = createDialog('关联原GitLab账号', '<p class="ws-muted" role="status">正在读取账号确认信息…</p>');
    const body = dialog.querySelector<HTMLElement>('[data-dialog-body]')!;
    const start = '<a class="ws-button" data-account-migration-start href="/api/auth/account-migration/gitlab/start?returnTo=%2Fhome">重新验证原 GitLab 身份</a>';
    const disabled = session.gitlabAccountLinkError ?? '管理员需保留 GITLAB_ISSUER_URL / GITLAB_CLIENT_ID / GITLAB_CLIENT_SECRET 配置，才能验证原 GitLab 身份。';
    try {
      if (session.identityProvider !== 'wecom' || !session.wecomIdentity) {
        body.innerHTML = '<p class="ws-error">请先使用已绑定的企业微信身份登录，再关联原 GitLab 账号。</p>'; return;
      }
      const state = await this.request<AccountMigrationState>('/api/auth/account-migration');
      if (!dialog.isConnected) return;
      if (!session.gitlabAccountLinkEnabled || !state.enabled) { body.innerHTML = `<p class="ws-muted">${html(disabled)}</p>`; return; }
      const review = state.review;
      if (!review || state.status === 'idle') {
        body.innerHTML = `<p class="${failed || state.error || state.status === 'blocked' ? 'ws-error' : 'ws-muted'}">${html(state.error?.message ?? (failed ? '原 GitLab 身份验证未完成，请重试；如仍失败，请联系管理员。' : state.status === 'blocked' ? '账号状态暂不满足关联条件，请联系管理员。' : '没有待确认的账号关联，确认信息可能已过期。请重新验证原 GitLab 身份。'))}</p><div class="dialog-footer">${start}</div>`; return;
      }
      const alreadyLinked = review.source.id === review.target.id;
      const blocked = state.status === 'blocked' || (!alreadyLinked && !review.sourceEmpty) || review.blockers.length > 0;
      const expired = () => !Number.isFinite(review.expiresAt) || review.expiresAt <= Date.now();
      const summary = (title: string, user: WorkspaceUser) => `<section class="migration-account"><h3>${title}</h3><dl class="profile-details"><dt>显示名称</dt><dd>${html(user.displayName)}</dd><dt>用户名</dt><dd>@${html(user.username)}</dd><dt>用户 ID</dt><dd>${html(user.id)}</dd></dl></section>`;
      body.innerHTML = `<p>已验证原 GitLab 身份。请核对两个 OfficeLab 账号，确认后才会切换登录关联。</p><div class="migration-accounts">${summary('当前企业微信登录的账号', review.source)}${summary('将找回的原 GitLab 账号', review.target)}</div><p>${alreadyLinked ? '当前账号已是原 GitLab 对应的 OfficeLab 账号。确认后保留现有企业微信登录关联，无需迁移数据。' : '企业微信登录将关联到原 GitLab 对应的 OfficeLab 账号。之后使用企业微信登录该原账号，保留原账号的全部文件、团队和访问权限。'}</p><p class="ws-muted">当前新账号不会与原账号合并，原 GitLab 身份不会转移到新账号，旧数据不会自动删除。无需先解绑任何登录方式。</p>${blocked ? `<div class="migration-blockers" role="alert"><p>暂时无法关联。${!alreadyLinked && !review.sourceEmpty ? '当前新账号已有内容或关联记录，不能自动切换或合并；请联系管理员处理。' : '账号状态暂不满足关联条件。'}</p>${review.blockers.length ? `<ul>${review.blockers.map(blocker => `<li>${html(blocker)}</li>`).join('')}</ul>` : ''}</div>` : ''}<p class="ws-error" data-migration-expired ${expired() ? '' : 'hidden'}>确认信息已过期，请重新验证原 GitLab 身份。</p><div data-migration-retry ${blocked || expired() ? '' : 'hidden'}>${start}</div><p class="ws-error" data-error hidden></p><div class="dialog-footer"><button type="button" class="ws-button" data-cancel>取消</button><button type="button" class="ws-button primary" data-confirm-account-migration ${blocked || expired() ? 'disabled' : ''}>${alreadyLinked ? '确认保留现有关联' : '确认找回并切换到原账号'}</button></div>`;
      const confirm = body.querySelector<HTMLButtonElement>('[data-confirm-account-migration]')!;
      body.querySelector('[data-cancel]')!.addEventListener('click', () => dialog.close());
      let submitting = false, confirmed = false;
      const timer = setTimeout(() => {
        confirm.disabled = true;
        body.querySelector<HTMLElement>('[data-migration-expired]')!.hidden = false;
        body.querySelector<HTMLElement>('[data-migration-retry]')!.hidden = false;
      }, Math.min(Math.max(review.expiresAt - Date.now(), 0), 2_147_483_647));
      dialog.addEventListener('close', () => clearTimeout(timer));
      confirm.addEventListener('click', () => {
        if (submitting || confirmed || blocked || expired()) return;
        submitting = true; confirm.disabled = true; confirm.setAttribute('aria-busy', 'true');
        body.querySelector<HTMLElement>('[data-error]')!.hidden = true;
        void this.request<{ migrated: boolean; alreadyLinked?: boolean; user: WorkspaceUser }>('/api/auth/account-migration/confirm', { method: 'POST', ...jsonBody({ reviewId: review.id }) })
          .then(async result => {
            if (!result.migrated && !result.alreadyLinked) throw new Error('账号关联尚未完成，请刷新后重试。');
            confirmed = true; dialog.close(); await migrated();
          }).catch((error: unknown) => { if (dialog.isConnected) dialogError(dialog, error); })
          .finally(() => { submitting = false; confirm.disabled = confirmed || blocked || expired(); confirm.removeAttribute('aria-busy'); });
      });
    } catch (error) {
      if (dialog.isConnected) body.innerHTML = `<p class="ws-error">${html(error instanceof Error ? error.message : '无法读取账号确认信息，请稍后重试。')}</p>`;
    }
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
