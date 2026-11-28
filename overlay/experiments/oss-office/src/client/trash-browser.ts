import { escapeHtml as html, jsonBody, requestJson, WorkspaceError } from './workspace-api.js';
import { MAX_BATCH_ITEMS, parseBatchResult } from '../shared/batch-operation.js';

export interface TrashItem {
  id: string; root: { name: string }; trashedAt: string; nodeCount: number;
  capabilities: { restore: boolean; removePermanently?: boolean };
  removeBlockedBy?: { code: string; trashBatchId?: string } | null;
}
interface TrashPage { items: TrashItem[]; nextCursor?: string | null }
interface TrashPolicy { retentionDays: number; canManage: boolean; defaultRetentionDays: number }
interface Options { fetcher: typeof fetch; owner: boolean; notify(message: string): void; confirm?(message: string): boolean }
interface BatchReport { deleted: number; covered: number; failed: number; failures: { id: string; name: string; message: string }[] }
const batchFailureMessages: Readonly<Record<string, string>> = {
  NOT_FOUND: '记录已不存在或当前无权访问，请刷新确认。',
  NESTED_TRASH_BATCH: '文件夹内还有独立的回收记录，请先选择或处理这些子项。',
  ACTIVE_WORKTREE_RESOURCE_REFERENCE: '记录仍受关联引用保护，请处理相关操作后重试。',
  ACTIVE_UPLOAD_REFERENCE: '目录中仍有未完成的上传，请等待上传结束后重试。',
  DELETE_FAILED: '删除未完成，请刷新并稍后重试。',
};
const batchFailureMessage = (code?: string) => code && Object.hasOwn(batchFailureMessages, code)
  ? batchFailureMessages[code] : '删除未完成，请刷新并稍后重试。';
const validDays = (value: unknown): value is number => Number.isInteger(value) && Number(value) >= 0 && Number(value) <= 3650;
const validPolicy = (value: TrashPolicy) => value && validDays(value.retentionDays) && typeof value.canManage === 'boolean'
  && Number.isInteger(value.defaultRetentionDays) && value.defaultRetentionDays > 0 && value.defaultRetentionDays <= 3650;

/** One space's trash view; server capabilities remain authoritative for every mutation. */
export class TrashBrowser {
  private disposed = false;
  private owner: boolean;
  private policy?: TrashPolicy;
  private policyDirty = false;
  private draft = { enabled: false, days: '30' };
  private policyMessage = '';
  private items: TrashItem[] = [];
  private readonly selected = new Set<string>();
  private batchReport?: BatchReport;
  private unavailable = false;
  private nextCursor: string | null = null;
  private pagesLoaded = 1;
  private busy = false;
  private loading = false;
  private generation = 0;
  private refreshController?: AbortController;
  private readonly lifetime = new AbortController();
  private readonly click = (event: MouseEvent) => {
    const button = (event.target as HTMLElement).closest<HTMLButtonElement>('[data-trash-action]');
    if (!button || !this.root.contains(button)) return;
    event.stopPropagation();
    if (!button.disabled) void this.action(button.dataset.trashAction!, button.dataset.batch).catch(error => this.error(error));
  };
  private readonly change = (event: Event) => {
    const input = event.target as HTMLInputElement;
    if (input.matches('[data-trash-select],[data-trash-select-loaded]')) {
      if (event.type !== 'change') return;
      if (!this.canManage || this.busy) { this.updateSelectionControls(); return; }
      if (input.matches('[data-trash-select-loaded]')) {
        if (!input.checked) this.selected.clear();
        else for (const item of this.items) {
          if (this.selected.size >= MAX_BATCH_ITEMS) break;
          if (this.canSelect(item)) this.selected.add(item.id);
        }
      } else {
        const item = this.items.find(value => value.id === input.dataset.batch);
        if (!item || !this.canSelect(item)) { this.updateSelectionControls(); return; }
        if (!input.checked) this.selected.delete(item.id);
        else if (this.selected.size < MAX_BATCH_ITEMS) this.selected.add(item.id);
        else this.error(new Error(`每次最多选择 ${MAX_BATCH_ITEMS} 条回收记录。请先取消部分选择或分批删除。`));
      }
      this.updateSelectionControls(); return;
    }
    if (!input.matches('[data-retention-enabled],[data-retention-days]')) return;
    this.policyDirty = true;
    this.draft = { enabled: this.part<HTMLInputElement>('enabled').checked, days: this.part<HTMLInputElement>('days').value };
    this.part<HTMLInputElement>('days').disabled = !this.draft.enabled || this.busy;
    this.part('policy-state').textContent = '当前修改尚未保存。';
  };
  private readonly submit = (event: Event) => {
    if (!(event.target as HTMLElement).matches('[data-trash-policy-form]')) return;
    event.preventDefault(); event.stopPropagation();
    void this.savePolicy().catch(error => this.error(error));
  };

  constructor(private readonly root: HTMLElement, readonly spaceId: string, private readonly spaceName: string, private readonly options: Options) {
    this.owner = options.owner;
    root.innerHTML = `<section class="file-browser" data-trash-view><div class="page-heading"><div><h1>回收站</h1><p class="ws-muted">${html(spaceName)}：恢复文件后将回到原来的位置。</p></div><div class="heading-actions"><button class="ws-icon-button" data-trash-action="refresh" aria-label="刷新回收站">↻</button><span data-trash-part="management"></span></div></div>
      <p class="ws-error" role="alert" data-trash-part="error" hidden></p><div data-trash-part="policy"></div>
      <div class="trash-selection" data-trash-part="selection"></div><div class="trash-batch-results" data-trash-part="batch-results" role="status" hidden></div>
      <div class="file-card" data-trash-part="rows"><div class="content-loading">正在读取回收站…</div></div><div class="trash-pagination" data-trash-part="pagination"></div></section>`;
    root.addEventListener('click', this.click); root.addEventListener('change', this.change);
    root.addEventListener('input', this.change); root.addEventListener('submit', this.submit);
  }
  private part<T extends HTMLElement = HTMLElement>(name: string) { return this.root.querySelector<T>(`[data-trash-part="${name}"]`)!; }
  private get canManage() { return this.owner && this.policy?.canManage === true; }
  private canSelect(item: TrashItem) {
    return this.canManage && (item.removeBlockedBy ? item.removeBlockedBy.code === 'NESTED_TRASH_BATCH' : item.capabilities.removePermanently === true);
  }
  private request<T>(path: string, init: RequestInit = {}, signal?: AbortSignal) {
    return requestJson<T>(path, { ...init, signal: AbortSignal.any([this.lifetime.signal, ...(signal ? [signal] : []), AbortSignal.timeout(30_000)]) }, this.options.fetcher);
  }
  private get path() { return `/api/spaces/${encodeURIComponent(this.spaceId)}/trash`; }
  private confirm(message: string) { return (this.options.confirm ?? window.confirm.bind(window))(message); }
  private error(error: unknown) {
    if (this.disposed) return;
    this.part('error').textContent = error instanceof Error ? error.message : '操作失败，请重试。'; this.part('error').hidden = false;
  }
  private clearError() { this.part('error').hidden = true; }
  setOwner(owner: boolean) {
    if (this.disposed || owner === this.owner) return;
    this.owner = owner;
    if (!owner) {
      this.selected.clear(); this.batchReport = undefined;
      this.generation++; this.refreshController?.abort(); this.refreshController = undefined; this.loading = false;
    }
    this.renderPolicy(); this.renderRows();
  }
  invalidate(message: string) {
    if (this.disposed) return;
    // A parallel access check can fail before this view's older list request completes.
    this.generation++; this.refreshController?.abort(); this.refreshController = undefined; this.loading = false;
    this.unavailable = true;
    this.items = []; this.selected.clear(); this.batchReport = undefined; this.nextCursor = null; this.policy = undefined; this.policyMessage = '当前空间不可访问，请返回文件列表或重试。';
    this.renderPolicy(); this.renderRows(); this.error(new Error(message));
  }
  async start() { await this.refresh(undefined, true); }

  async refresh(signal?: AbortSignal, initial = false) {
    if (this.disposed || this.busy || this.loading || !initial && document.visibilityState === 'hidden') return;
    this.loading = true; const generation = ++this.generation, controller = new AbortController(); this.refreshController = controller;
    const combined = signal ? AbortSignal.any([controller.signal, signal]) : controller.signal;
    try {
      const [pages, policy] = await Promise.allSettled([this.readPages(this.pagesLoaded, combined),
        this.request<TrashPolicy>(this.path + '-policy', {}, combined)]);
      if (this.disposed || generation !== this.generation || combined.aborted) return;
      if (pages.status === 'rejected') throw pages.reason;
      this.items = pages.value.items; this.nextCursor = pages.value.nextCursor; this.unavailable = false;
      const nextPolicy = policy.status === 'fulfilled' && validPolicy(policy.value) ? policy.value : undefined;
      const changed = JSON.stringify(nextPolicy) !== JSON.stringify(this.policy);
      this.policy = nextPolicy;
      this.reconcileSelection();
      this.policyMessage = nextPolicy ? '' : '保留设置暂时无法读取，永久删除及清空操作不可用。';
      if (nextPolicy && !this.policyDirty) this.draft = { enabled: nextPolicy.retentionDays > 0, days: String(nextPolicy.retentionDays || nextPolicy.defaultRetentionDays) };
      if (changed || !this.part('policy').textContent) this.renderPolicy();
      this.renderRows(); this.clearError();
    } catch (error) {
      if (!this.disposed && generation === this.generation && !combined.aborted && error instanceof WorkspaceError
        && [401, 403, 404, 410].includes(error.status)) this.invalidate(error.message);
      throw error;
    } finally {
      if (generation === this.generation) { this.loading = false; this.refreshController = undefined; this.pending(); }
    }
  }
  private async readPage(cursor: string | null, signal?: AbortSignal): Promise<TrashPage> {
    const query = new URLSearchParams({ limit: '100' }); if (cursor) query.set('cursor', cursor);
    const page = await this.request<TrashPage>(`${this.path}?${query}`, {}, signal);
    if (!Array.isArray(page.items) || page.nextCursor != null && typeof page.nextCursor !== 'string' || cursor && page.nextCursor === cursor) throw new Error('回收站分页信息无效，请刷新后重试。');
    return page;
  }
  private async readPages(count: number, signal: AbortSignal) {
    const items = new Map<string, TrashItem>(); let cursor: string | null = null;
    const seen = new Set<string>();
    for (let page = 0; page < count; page++) {
      const result = await this.readPage(cursor, signal); for (const item of result.items) items.set(item.id, item);
      cursor = result.nextCursor ?? null;
      if (!cursor) break;
      if (seen.has(cursor)) throw new Error('回收站分页信息重复，请刷新后重试。'); seen.add(cursor);
    }
    return { items: [...items.values()], nextCursor: cursor };
  }
  private renderPolicy() {
    if (this.disposed) return;
    const focused = document.activeElement as HTMLInputElement | null;
    const focusPart = focused && this.root.contains(focused) ? focused.dataset.trashPart : undefined;
    const management = this.part('management');
    management.innerHTML = this.canManage ? '<button class="ws-button danger-text" data-trash-action="empty">清空当前空间</button>' : '';
    if (!this.policy) { this.part('policy').innerHTML = `<p class="ws-muted">${html(this.policyMessage)}</p>`; return; }
    const state = this.policy.retentionDays === 0 ? '当前空间的自动清理已关闭。' : `当前空间超过 ${this.policy.retentionDays} 天的回收记录会自动永久删除。`;
    this.part('policy').innerHTML = this.canManage ? `<form class="trash-policy" data-trash-policy-form><h2>当前空间的保留设置</h2><p class="ws-muted">只有空间所有者可修改。保存后由后续定时清理或下次启动执行，已超过保留期限的现有记录也会被永久删除，无法恢复。</p>
      <div class="trash-policy-fields"><label><input type="checkbox" data-retention-enabled data-trash-part="enabled" ${this.draft.enabled ? 'checked' : ''}> 启用自动永久删除</label>
      <label>保留天数 <input class="ws-input" type="number" min="1" max="3650" step="1" value="${html(this.draft.days)}" data-retention-days data-trash-part="days" ${this.draft.enabled ? '' : 'disabled'}> 天</label><button class="ws-button" type="submit">保存设置</button></div>
      <p class="ws-muted" data-trash-part="policy-state">${html(this.policyDirty ? '当前修改尚未保存。' : state)} 建议 ${this.policy.defaultRetentionDays} 天；取消勾选并保存即可关闭（0 天）。</p></form>`
      : `<p class="ws-muted">${html(state)}保留设置由空间所有者管理。</p>`;
    this.pending();
    if (focusPart === 'enabled' || focusPart === 'days') this.root.querySelector<HTMLInputElement>(`[data-trash-part="${focusPart}"]`)?.focus({ preventScroll: true });
  }
  private renderRows() {
    const focused = document.activeElement as HTMLInputElement | null;
    const selectedFocus = focused && this.root.contains(focused) && focused.matches('[data-trash-select]') ? focused.dataset.batch : undefined;
    const loadedFocus = focused && this.root.contains(focused) && focused.matches('[data-trash-select-loaded]');
    this.part('rows').innerHTML = this.items.length ? this.items.map(item => {
      const time = new Date(item.trashedAt); const label = Number.isNaN(time.valueOf()) ? '—' : time.toLocaleString('zh-CN');
      const name = `<span>${html(item.root.name)} <small class="ws-muted">${item.nodeCount} 个项目</small></span>`;
      return `<div class="trash-row">${this.canManage ? `<label class="trash-row-name"><input type="checkbox" data-trash-select data-batch="${html(item.id)}" aria-label="选择 ${html(item.root.name)}" ${this.selected.has(item.id) ? 'checked' : ''}>${name}</label>` : name}<span class="ws-muted">${html(label)}</span><div class="trash-actions"><button class="ws-button" data-trash-action="restore" data-action="restore-trash" data-batch="${html(item.id)}" ${item.capabilities.restore ? '' : 'disabled'}>恢复</button>${this.canManage ? `<button class="ws-button danger-text" data-trash-action="delete" data-batch="${html(item.id)}" ${item.capabilities.removePermanently ? '' : 'disabled title="存在关联记录或引用，暂不能永久删除"'}>永久删除</button>` : ''}</div></div>`;
    }).join('') : this.unavailable ? '<div class="empty-state"><h2>当前空间不可访问</h2><a class="ws-button" href="/" data-nav>返回我的文件</a></div>' : '<div class="empty-state"><h2>回收站是空的</h2></div>';
    this.part('pagination').innerHTML = this.unavailable ? '' : `<span class="ws-muted">${this.nextCursor ? '已加载' : '共'} ${this.items.length} 条回收记录${this.nextCursor ? '，仍有更多记录' : ''}</span>${this.nextCursor ? '<button class="ws-button" data-trash-action="more">加载更多</button>' : ''}`;
    this.renderSelection(); this.renderBatchReport(); this.pending();
    const focus = loadedFocus ? this.root.querySelector<HTMLInputElement>('[data-trash-select-loaded]')
      : selectedFocus ? [...this.root.querySelectorAll<HTMLInputElement>('[data-trash-select]')].find(input => input.dataset.batch === selectedFocus) : undefined;
    if (focus && !focus.disabled) focus.focus({ preventScroll: true });
  }
  private reconcileSelection() {
    const allowed = new Set(this.items.filter(item => this.canSelect(item)).map(item => item.id));
    for (const id of this.selected) if (!allowed.has(id)) this.selected.delete(id);
    if (!this.canManage) this.batchReport = undefined;
  }
  private renderSelection() {
    const focused = document.activeElement === this.root.querySelector('[data-trash-select-loaded]');
    this.part('selection').innerHTML = this.canManage ? `<label><input type="checkbox" data-trash-select-loaded> 全选当前已加载的可选回收记录</label>
      <span aria-live="polite">已选 ${this.selected.size} 条</span><button class="ws-button" data-trash-action="clear-selection">取消选择</button>
      <button class="ws-button danger-text" data-trash-action="batch-delete">批量永久删除</button>
      <p class="ws-muted">每次最多 ${MAX_BATCH_ITEMS} 条；只选择当前已加载的记录，未加载的记录不会自动选中。存在独立子项的文件夹可与子项一起选择；其他受保护项不可选。加载更多后可继续选择。</p>` : '';
    const all = this.root.querySelector<HTMLInputElement>('[data-trash-select-loaded]');
    if (all) {
      const selectable = this.items.filter(item => this.canSelect(item));
      all.checked = selectable.length > 0 && selectable.every(item => this.selected.has(item.id));
      all.indeterminate = this.selected.size > 0 && !all.checked;
    }
    this.pending();
    if (focused && all && !all.disabled) all.focus({ preventScroll: true });
  }
  private updateSelectionControls() {
    this.root.querySelectorAll<HTMLInputElement>('[data-trash-select]').forEach(input => { input.checked = this.selected.has(input.dataset.batch!); });
    this.renderSelection();
  }
  private renderBatchReport() {
    const report = this.batchReport, panel = this.part('batch-results');
    panel.hidden = !report || !this.canManage;
    panel.innerHTML = report && this.canManage ? `<p>已永久删除 ${report.deleted} 条回收记录，${report.covered} 条由所选父项覆盖，${report.failed} 条未完成。</p>${report.failures.length ? `<ul>${report.failures.map(failure => `<li>${html(failure.name)}：${html(failure.message)}</li>`).join('')}</ul><p>未完成且仍可选择的记录会保留选择，可处理原因后重试。</p>` : ''}` : '';
  }
  private pending() {
    if (this.disposed) return;
    const byId = new Map(this.items.map(item => [item.id, item]));
    this.root.querySelectorAll<HTMLButtonElement>('[data-trash-action]').forEach(button => {
      const action = button.dataset.trashAction;
      const item = byId.get(button.dataset.batch!);
      button.disabled = this.busy || this.loading && ['more', 'refresh'].includes(action!)
        || action === 'restore' && !item?.capabilities.restore || action === 'delete' && (!this.canManage || !item?.capabilities.removePermanently)
        || action === 'empty' && !this.canManage
        || ['batch-delete', 'clear-selection'].includes(action!) && (!this.canManage || this.selected.size === 0 || this.loading);
    });
    this.root.querySelectorAll<HTMLInputElement>('[data-trash-select]').forEach(input => {
      const item = byId.get(input.dataset.batch!);
      input.disabled = this.busy || !item || !this.canSelect(item)
        || this.selected.size >= MAX_BATCH_ITEMS && !this.selected.has(item.id);
      input.title = item?.removeBlockedBy?.code === 'NESTED_TRASH_BATCH' ? '目录内仍有独立回收记录，可同时选择子项；只选择文件夹可能删除失败。'
        : !item || !this.canSelect(item) ? '存在关联记录或引用，暂不能永久删除'
        : this.selected.size >= MAX_BATCH_ITEMS && !this.selected.has(item.id) ? `每次最多选择 ${MAX_BATCH_ITEMS} 条` : '';
    });
    const all = this.root.querySelector<HTMLInputElement>('[data-trash-select-loaded]');
    if (all) all.disabled = this.busy || !this.items.some(item => this.canSelect(item));
    this.root.querySelectorAll<HTMLButtonElement>('[data-trash-policy-form] button').forEach(button => { button.disabled = this.busy || !this.canManage; });
    const enabled = this.root.querySelector<HTMLInputElement>('[data-retention-enabled]'); if (enabled) enabled.disabled = this.busy;
    const days = this.root.querySelector<HTMLInputElement>('[data-retention-days]'); if (days) days.disabled = this.busy || !this.draft.enabled;
  }
  private async mutate(operation: (current: () => boolean) => Promise<string>, refreshOnFailure = false) {
    if (this.busy || this.disposed) return;
    this.generation++; this.refreshController?.abort(); this.refreshController = undefined; this.loading = false;
    const generation = this.generation, current = () => !this.disposed && generation === this.generation;
    this.busy = true; this.clearError(); this.pending();
    let message = '', failure: unknown, failed = false;
    try { message = await operation(current); }
    catch (error) { failed = true; failure = error; }
    finally { this.busy = false; if (!this.disposed) this.pending(); }
    if (!current()) return;
    if (failed) {
      if (refreshOnFailure) { try { await this.refresh(); } catch { /* Keep the original operation error. */ } }
      throw failure;
    }
    this.options.notify(message);
    try { await this.refresh(); } catch { this.error(new Error('操作已完成，但回收站列表暂未更新，请刷新后查看。')); }
  }
  private async savePolicy() {
    if (!this.canManage || this.busy) return;
    const enabled = this.part<HTMLInputElement>('enabled').checked, raw = this.part<HTMLInputElement>('days').value;
    const days = enabled && /^\d+$/u.test(raw) ? Number(raw) : enabled ? NaN : 0;
    if (!validDays(days) || enabled && days === 0) throw new Error('保留天数请输入 1–3650 的整数；关闭自动清理请取消勾选。');
    if (days > 0 && !this.confirm(`保存“${this.spaceName}”的自动清理设置？超过 ${days} 天的现有和以后回收记录，将由后续定时清理或下次启动永久删除，且不可恢复。`)) return;
    await this.mutate(async current => {
      const policy = await this.request<TrashPolicy>(this.path + '-policy', { method: 'PUT', ...jsonBody({ retentionDays: days }) });
      if (!validPolicy(policy)) throw new Error('保留设置响应无效，请刷新后确认是否保存。');
      if (!current()) return '';
      this.policy = policy; this.policyDirty = false; this.draft = { enabled: policy.retentionDays > 0, days: String(policy.retentionDays || policy.defaultRetentionDays) };
      this.renderPolicy();
      return days ? `已保存当前空间的保留设置：${days} 天。清理将在后续定时任务或下次启动执行。` : '当前空间的自动清理已关闭。';
    });
  }
  private async action(action: string, id?: string) {
    if (this.busy) return;
    if (action === 'clear-selection' && this.canManage) { this.selected.clear(); this.updateSelectionControls(); return; }
    if (action === 'batch-delete' && this.canManage && !this.loading && this.selected.size > 0) {
      this.reconcileSelection();
      const batchIds = [...this.selected]; if (!batchIds.length) { this.renderRows(); return; }
      const selectedItems = this.items.filter(item => this.selected.has(item.id));
      const count = selectedItems.reduce((sum, item) => sum + item.nodeCount, 0);
      if (!this.confirm(`永久删除已选的 ${batchIds.length} 条回收记录（包含 ${count} 个项目）？所选文件夹及其文件、图片和附件将不可恢复；未选中的独立子回收记录可能阻止删除。`)) return;
      const names = new Map(selectedItems.map(item => [item.id, item.root.name]));
      this.batchReport = undefined; this.renderBatchReport();
      await this.mutate(async current => {
        const response = await this.request<unknown>(`${this.path}/batch-delete`, { method: 'POST', ...jsonBody({ batchIds }) }).catch(error => {
          if (error instanceof WorkspaceError && [401, 403].includes(error.status)) throw error;
          throw new Error('批量删除请求未完成，请检查网络并刷新后确认实际状态。');
        });
        const result = parseBatchResult(response, batchIds);
        if (!current() || !this.canManage) return '';
        for (const item of result.results) if (item.status !== 'failed') this.selected.delete(item.id);
        this.batchReport = { ...result, failures: result.results.filter(item => item.status === 'failed').map(item => ({ id: item.id,
          name: names.get(item.id)!, message: batchFailureMessage(item.code) })) };
        this.renderRows();
        return `已永久删除 ${result.deleted} 条回收记录，${result.covered} 条由所选父项覆盖；${result.failed ? `仍有 ${result.failed} 条未完成，请查看原因后重试。` : '本次没有失败记录。'}`;
      }, true); return;
    }
    if (action === 'refresh') { await this.refresh(); return; }
    if (action === 'more') {
      if (this.loading || !this.nextCursor) return;
      this.loading = true; this.pending(); const generation = ++this.generation;
      try {
        const page = await this.readPage(this.nextCursor);
        if (this.disposed || generation !== this.generation) return;
        this.items = [...new Map([...this.items, ...page.items].map(item => [item.id, item])).values()];
        this.nextCursor = page.nextCursor ?? null; this.pagesLoaded++; this.renderRows(); this.clearError();
      } finally { if (generation === this.generation) { this.loading = false; this.pending(); } }
      return;
    }
    const item = this.items.find(value => value.id === id);
    if (action === 'restore' && item?.capabilities.restore) {
      await this.mutate(async () => { await this.request(`/api/trash-batches/${encodeURIComponent(item.id)}/restore`, { method: 'POST', ...jsonBody({}) }); return '文件已恢复到原来的位置。'; }); return;
    }
    if (action === 'delete' && item && this.canManage && item.capabilities.removePermanently) {
      if (!this.confirm(`永久删除“${item.root.name}”（共 ${item.nodeCount} 个项目）？此操作不可恢复。`)) return;
      await this.mutate(async () => { await this.request(`/api/trash-batches/${encodeURIComponent(item.id)}`, { method: 'DELETE' }); return '已永久删除所选回收记录，无法恢复。'; }); return;
    }
    if (action === 'empty' && this.canManage) {
      if (!this.confirm(`清空“${this.spaceName}”的回收站？这将永久删除当前空间所有可删除的回收记录，包括尚未加载的记录，且不可恢复；其他空间不会被清空。`)) return;
      await this.mutate(async () => {
        const result = await this.request<{ removed: number; blocked: number }>(this.path, { method: 'DELETE' });
        if (![result.removed, result.blocked].every(value => Number.isSafeInteger(value) && value >= 0)) throw new Error('清空结果无效，请刷新后确认实际状态。');
        return `已永久删除 ${result.removed} 条回收记录。${result.blocked ? `仍有 ${result.blocked} 条记录受依赖约束，未被删除，请先处理关联记录。` : '本次没有受阻记录。'}`;
      });
    }
  }
  dispose() {
    this.disposed = true; this.generation++; this.lifetime.abort(); this.refreshController?.abort();
    this.selected.clear(); this.batchReport = undefined;
    this.root.removeEventListener('click', this.click); this.root.removeEventListener('change', this.change);
    this.root.removeEventListener('input', this.change); this.root.removeEventListener('submit', this.submit);
  }
}
