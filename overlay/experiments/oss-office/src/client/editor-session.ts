import * as Y from 'yjs';
import { readDocument } from '../shared/model.js';
import { ModelBinding } from './model-binding.js';
import { RoomSync, newId, type SyncStatus } from './sync.js';
import { UniverView } from './univer-view.js';
import { requestJson, type DocumentBootstrap } from './workspace-api.js';
import { createEditorMenus, type EditorMenus } from './editor-menus.js';

/** Owns one mounted document and releases all subscriptions when navigation changes. */
export class EditorSession {
  readonly binding: ModelBinding;
  readonly sync: RoomSync;
  readonly view: UniverView;
  private readonly doc = new Y.Doc();
  private busy = false;
  private disposed = false;
  private accessBlocked = false;
  private metadataTitle?: string;
  private historyGeneration = 0;
  private readonly beforeUnload = (event: BeforeUnloadEvent) => {
    if (this.status.pending || this.busy || this.view?.isEditing) { event.preventDefault(); event.returnValue = ''; }
  };
  private status: SyncStatus = { connected: false, ready: false, pending: 0, terminal: false, historyGeneration: 0, message: '正在打开文档…' };
  private readonly paste = (event: ClipboardEvent) => this.onPaste(event);
  private readonly controls: HTMLElement;
  private readonly menus: EditorMenus;
  private readonly onActionClick = (event: MouseEvent) => {
    const action = (event.target as HTMLElement).closest<HTMLElement>('[data-action]')?.dataset.action;
    if (!action) return;
    event.stopPropagation();
    for (const menu of this.controls.querySelectorAll<HTMLDetailsElement>('details[open]')) menu.open = false;
    void this.action(action).catch((error: Error) => this.notice(error.message));
  };

  constructor(readonly root: HTMLElement, readonly bootstrap: DocumentBootstrap, private readonly changed: (name: string) => void) {
    if (!bootstrap.websocketUrl || bootstrap.kind && bootstrap.kind !== 'sheet') throw new Error('表格连接信息不完整，请刷新后重试。');
    root.innerHTML = `<div class="editor-file-actions"><span data-part="status" class="save-status" role="status" aria-live="polite">正在打开…</span>
      <span class="editor-action-spacer"></span>
      <details class="editor-menu"><summary class="ws-button subtle">文件<span aria-hidden="true">⌄</span></summary><div class="editor-menu-popup"><button data-action="import">导入 XLSX…</button><button data-action="export">导出 XLSX</button></div></details>
      <details class="editor-menu"><summary class="ws-button subtle">图片<span aria-hidden="true">⌄</span></summary><div class="editor-menu-popup image-menu-popup"><label>粘贴图片时<select class="ws-select" data-part="image-mode" aria-label="图片粘贴方式"><option value="cell">放入单元格</option><option value="floating">作为浮动图片</option></select></label></div></details></div>
      <div class="editor-notice" data-part="notice" role="alert" hidden></div><div class="editor-notice" data-part="image-notice" role="alert" hidden></div>
      <textarea class="ws-input recovery-draft" data-part="recovery" aria-label="未提交的编辑草稿" readonly hidden></textarea>
      <div class="native-editor" data-part="canvas" aria-label="表格编辑器"></div>
      <input data-part="image-file" type="file" accept="image/png,image/jpeg,image/gif" hidden><input data-part="xlsx-file" type="file" accept=".xlsx" hidden>
      `;
    this.controls = root.querySelector<HTMLElement>('.editor-file-actions')!;
    root.closest('.document-workspace')?.querySelector('.heading-spacer')?.replaceWith(this.controls);
    this.binding = new ModelBinding(this.doc, () => this.editable(), {
      getVersion: () => this.sync?.currentVersion ?? bootstrap.version ?? '',
      getEpoch: () => this.sync?.currentEpoch ?? bootstrap.epoch ?? 0,
      committer: async input => {
        this.busy = true; this.refresh();
        try { await this.sync.commitAtomic(input); }
        finally { this.busy = false; this.refresh(); }
      },
    });
    this.sync = new RoomSync(this.doc, bootstrap.websocketUrl, bootstrap.role,
      `office-workspace:${bootstrap.user.id}:${bootstrap.id}`, (status) => {
        this.status = status;
        const historyGeneration = status.historyGeneration ?? 0;
        if (historyGeneration !== this.historyGeneration) {
          this.historyGeneration = historyGeneration;
          this.binding.undo.clear();
          this.notice('连接已恢复，编辑器已读取服务器状态。重新连接期间的撤销记录已重置。');
        }
        if (status.recovery) {
          this.part<HTMLTextAreaElement>('recovery').value = status.recovery;
          this.part('recovery').hidden = false;
        }
        if (status.connected && status.ready && !status.pending && !status.terminal && this.sync
          && (this.binding.version !== this.sync.currentVersion || this.binding.epoch !== this.sync.currentEpoch)) this.view?.refreshRevision();
        this.refresh();
      });
    this.view = new UniverView(this.part('canvas'), this.binding, bootstrap.id, () => this.editable() && !this.busy,
      (message, draft) => this.notice(message, draft), () => this.refresh(), (message) => {
        if (this.disposed) return;
        this.part('image-notice').textContent = message ?? '';
        this.part('image-notice').hidden = !message;
      }, { insertImage: (kind) => this.chooseImage(kind), user: bootstrap.user, role: bootstrap.role,
        getRevision: () => ({ version: this.sync.currentVersion, epoch: this.sync.currentEpoch }) });
    this.root.addEventListener('click', this.onActionClick);
    if (!this.root.contains(this.controls)) this.controls.addEventListener('click', this.onActionClick);
    this.menus = createEditorMenus(this.controls);
    this.part<HTMLInputElement>('image-file').addEventListener('change', (event) => {
      const input = event.currentTarget as HTMLInputElement;
      const file = input.files?.[0]; input.value = '';
      if (file) void this.uploadImage(file).catch((error: Error) => this.notice(error.message));
    });
    this.part<HTMLInputElement>('xlsx-file').addEventListener('change', (event) => {
      const input = event.currentTarget as HTMLInputElement;
      const file = input.files?.[0]; input.value = '';
      if (file) void this.importFile(file).catch((error: Error) => this.notice(error.message));
    });
    this.doc.on('afterTransaction', this.onDocumentChanged);
    document.addEventListener('paste', this.paste, true);
    window.addEventListener('beforeunload', this.beforeUnload);
    this.sync.start();
    this.refresh();
  }

  private part<T extends HTMLElement = HTMLElement>(name: string): T { return (this.root.querySelector<T>(`[data-part="${name}"]`) ?? this.controls.querySelector<T>(`[data-part="${name}"]`))!; }
  private button(action: string) { return (this.root.querySelector<HTMLButtonElement>(`[data-action="${action}"]`) ?? this.controls.querySelector<HTMLButtonElement>(`[data-action="${action}"]`))!; }
  private editable() { return !this.accessBlocked && this.bootstrap.role === 'editor' && this.status.ready && !this.status.terminal; }
  private available() { return this.editable() && !this.busy && !this.view?.isEditing && !this.view?.isProjecting; }
  canLeave(): boolean { return !this.status.pending && !this.busy && !this.view?.isEditing || confirm('仍有未确认、未同步的编辑，或文件操作未完成。离开前请保留草稿，继续离开吗？'); }

  private onDocumentChanged = () => {
    if (this.disposed) return;
    const name = readDocument(this.doc).name;
    if (name === this.metadataTitle) this.metadataTitle = undefined;
    this.changed(this.metadataTitle ?? name);
    this.refresh();
  };

  private refresh() {
    if (this.disposed) return;
    const projecting = Boolean(this.view?.isProjecting);
    const editing = Boolean(this.view?.isEditing);
    const status = this.part('status');
    const detail = this.busy ? '正在处理文件…' : projecting ? '正在更新编辑器…' : editing ? '正在编辑，按 Enter 确认后保存' : this.status.message;
    status.textContent = this.accessBlocked || this.status.terminal ? '同步异常' : this.bootstrap.role === 'viewer' ? '只读' : this.busy ? '处理中…' : projecting ? '更新中…' : editing ? '编辑中' : !this.status.connected ? '连接中…' : this.status.pending ? '保存中…' : '已保存';
    status.title = detail; status.setAttribute('aria-label', detail);
    status.dataset.state = this.status.terminal ? 'error' : this.status.connected && !this.status.pending && !this.busy && !editing ? 'saved' : 'pending';
    status.setAttribute('aria-busy', String(this.busy || projecting || editing));
    this.root.setAttribute('aria-busy', String(this.busy || projecting || editing));
    this.button('import').disabled = !this.available() || !this.sync?.isSaved;
    this.button('export').disabled = this.accessBlocked || this.busy || this.bootstrap.role !== 'viewer' && !this.sync?.isSaved;
    this.view?.refreshMenuState();
  }

  blockAccess(message: string) {
    if (this.disposed || this.accessBlocked) return;
    let draft: string;
    try { draft = JSON.stringify({ document: readDocument(this.doc), editor: this.view.recoverySnapshot() }, null, 2); }
    catch { draft = JSON.stringify(readDocument(this.doc), null, 2); }
    this.accessBlocked = true; this.view.blockAccess();
    this.sync.block(message, draft); this.notice(message, draft); this.refresh();
  }

  accessState() { return this.sync.currentVersion; }
  async revalidateAccess(access: DocumentBootstrap, expectedState?: unknown) {
    if (this.disposed || this.accessBlocked) return;
    if (access.role !== this.bootstrap.role) {
      if (this.status.pending || this.busy || this.view.isEditing || this.view.isProjecting) {
        this.blockAccess('文件权限已变化。未确认的编辑和单元格输入已保留为草稿，请先复制草稿，再重新打开文件。'); return;
      }
      this.bootstrap.role = access.role;
      this.sync.setRole(access.role);
      await this.view.setRole(access.role);
      this.notice(access.role === 'viewer' ? '文件权限已改为只读，可以继续阅读和导出。' : '文件权限已更新，正在重新确认协同连接。');
      this.refresh();
    }
    if (expectedState !== undefined && expectedState !== this.sync.currentVersion) return false;
    this.metadataTitle = access.title; this.bootstrap.title = access.title; this.changed(access.title);
  }

  private notice(message: string, draft?: string) {
    if (this.disposed) return;
    this.part('notice').textContent = message; this.part('notice').hidden = false;
    if (draft) { this.part<HTMLTextAreaElement>('recovery').value = draft; this.part('recovery').hidden = false; }
  }

  private chooseImage(kind: 'cell' | 'floating') {
    if (!this.available()) { this.notice('请先完成当前单元格编辑，或等待编辑器就绪。'); return; }
    this.part<HTMLSelectElement>('image-mode').value = kind;
    this.part<HTMLInputElement>('image-file').click();
  }

  private async action(action: string) {
    if (action === 'import' && this.available() && this.sync.isSaved) this.part<HTMLInputElement>('xlsx-file').click();
    if (action === 'export') await this.exportFile();
  }

  private onPaste(event: ClipboardEvent) {
    if (!this.editable() || this.disposed) return;
    const target = event.target as HTMLElement | null;
    if (target && !this.root.contains(target) && target.closest('input,textarea,[contenteditable="true"]')) return;
    const items = Array.from(event.clipboardData?.items ?? []).filter((item) => item.type.startsWith('image/'));
    if (items.length !== 1 || event.clipboardData?.getData('text/plain').trim()
      || /<table(?:\s|>)/iu.test(event.clipboardData?.getData('text/html') ?? '')) return;
    const file = items[0]!.getAsFile(); if (!file) return;
    event.preventDefault(); event.stopImmediatePropagation();
    void this.uploadImage(file).catch((error: Error) => this.notice(error.message));
  }

  private async uploadImage(file: File) {
    if (!this.available()) throw new Error('请先完成当前单元格编辑，并等待编辑器就绪。');
    if (!['image/png', 'image/jpeg', 'image/gif'].includes(file.type) || file.size > 5 * 1024 * 1024) throw new Error('请选择不超过 5 MiB 的 PNG、JPEG 或 GIF 图片。');
    const target = this.view.activeCell();
    const targetEpoch = this.sync.currentEpoch;
    const kind = this.part<HTMLSelectElement>('image-mode').value === 'cell' ? 'cell' : 'floating';
    this.busy = true; this.refresh();
    try {
      const asset = await requestJson<{ id: string; url: string }>(`/poc/api/documents/${encodeURIComponent(this.bootstrap.id)}/assets`, {
        method: 'POST', headers: { 'Content-Type': file.type }, body: file,
      });
      if (this.disposed) return;
      const bitmap = await createImageBitmap(file);
      if (this.disposed) { bitmap.close(); return; }
      const scale = Math.min(1, 320 / bitmap.width, 240 / bitmap.height);
      const width = Math.max(1, Math.round(bitmap.width * scale));
      const height = Math.max(1, Math.round(bitmap.height * scale)); bitmap.close();
      if (this.sync.currentEpoch !== targetEpoch) throw new Error('上传期间工作表位置已被其他成员修改，图片尚未插入，请在最新位置重试。');
      await this.binding.forSheet(target.sheetId).putImage({ id: newId(), kind,
        assetId: asset.id, url: asset.url, rowId: target.rowId, colId: target.colId,
        width, height, offsetX: 0, offsetY: 0, anchorMode: 'oneCell', altText: file.name || '粘贴图片' });
    } finally { this.busy = false; this.refresh(); }
  }

  private async exportFile() {
    if (this.accessBlocked || this.busy || this.bootstrap.role !== 'viewer' && !this.sync.isSaved) return;
    this.busy = true; this.refresh();
    try {
      const response = await fetch(`/poc/api/documents/${encodeURIComponent(this.bootstrap.id)}/export`, { credentials: 'same-origin' });
      if (!response.ok) {
        const body = await response.json() as { error?: { message?: string } };
        throw new Error(body.error?.message ?? '导出失败。');
      }
      const url = URL.createObjectURL(await response.blob());
      const link = document.createElement('a'); link.href = url;
      link.download = `${readDocument(this.doc).name.replace(/[\\/:*?"<>|]/gu, '_')}.xlsx`; link.click();
      setTimeout(() => URL.revokeObjectURL(url), 60_000);
    } finally { this.busy = false; this.refresh(); }
  }

  async importFile(file: File, options: { confirmReplace?: boolean } = {}) {
    if (!/\.xlsx$/iu.test(file.name)) throw new Error('表格编辑器只能导入 XLSX 文件。');
    if (this.bootstrap.role !== 'editor') throw new Error('没有导入此文件的权限。');
    const deadline = Date.now() + 20_000;
    while (!this.available() || !this.sync.isSaved) {
      if (this.disposed || this.status.terminal) throw new Error('编辑器连接已关闭，请重新打开文件后导入。');
      if (Date.now() >= deadline) throw new Error('编辑器尚未就绪，请等待连接恢复后重新导入。');
      await new Promise(resolve => setTimeout(resolve, 100));
    }
    if (options.confirmReplace !== false && !confirm('导入将替换当前文件的全部表格内容，是否继续？')) return;
    this.busy = true; this.refresh();
    try {
      const result = await requestJson<{ warnings?: string[] }>(`/poc/api/documents/${encodeURIComponent(this.bootstrap.id)}/import`, {
        method: 'POST', headers: { 'Content-Type': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }, body: file,
      });
      if (this.disposed) return;
      this.binding.undo.clear(); this.notice(result.warnings?.length ? result.warnings.join('；') : '已导入文件。');
    } finally { this.busy = false; this.refresh(); }
  }

  dispose() {
    this.disposed = true;
    document.removeEventListener('paste', this.paste, true);
    window.removeEventListener('beforeunload', this.beforeUnload);
    this.menus.dispose();
    this.root.removeEventListener('click', this.onActionClick);
    this.controls.removeEventListener('click', this.onActionClick);
    this.controls.remove();
    this.doc.off('afterTransaction', this.onDocumentChanged);
    this.sync.dispose(); this.view.dispose(); this.binding.dispose(); this.doc.destroy();
  }
}
