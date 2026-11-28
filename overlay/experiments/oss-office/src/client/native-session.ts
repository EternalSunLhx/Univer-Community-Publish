import type { NativeOfficeModel } from '../shared/office-model.js';
import { requestJson, WorkspaceError, type DocumentBootstrap } from './workspace-api.js';
import { createEditorMenus, type EditorMenus } from './editor-menus.js';

export interface NativeContent {
  kind: 'doc' | 'slide'; model: NativeOfficeModel; version: string; revision: number;
}

function stable(value: unknown): string {
  if (Array.isArray(value)) return `[${value.map(stable).join(',')}]`;
  if (value && typeof value === 'object') return `{${Object.keys(value).sort().map(key => `${JSON.stringify(key)}:${stable((value as Record<string, unknown>)[key])}`).join(',')}}`;
  return JSON.stringify(value);
}
const hiddenDocument = () => document.visibilityState === 'hidden';

export function downloadBlob(blob: Blob, filename: string) {
  const url = URL.createObjectURL(blob), link = document.createElement('a');
  link.href = url; link.download = filename.replace(/[\\/:*?"<>|]/gu, '_'); link.click();
  setTimeout(() => URL.revokeObjectURL(url), 60_000);
}

/** Native editor snapshots use durable compare-and-swap, never last-writer-wins. */
export abstract class NativeSession {
  protected disposed = false;
  protected applying = false;
  protected readonly canvas: HTMLElement;
  protected readonly ready: Promise<void>;
  protected model!: NativeOfficeModel;
  protected version = '';
  protected readonly kind: 'doc' | 'slide';
  private revision = 0;
  private baseline = '';
  private current = '';
  private generation = 0;
  private busy = false;
  private blocked = false;
  private initialized = false;
  private inFlight: Promise<void> | null = null;
  private retry?: { baseVersion: string; operationId: string; sent: string; generation: number };
  private timer: ReturnType<typeof setTimeout> | undefined;
  private poll: ReturnType<typeof setInterval> | undefined;
  private polling = false;
  private readonly controls: HTMLElement;
  private readonly menus: EditorMenus;
  private readonly unload = (event: BeforeUnloadEvent) => {
    if (this.hasDraft || this.busy || this.inFlight) { event.preventDefault(); event.returnValue = ''; }
  };
  private readonly click = (event: Event) => {
    const action = (event.target as HTMLElement).closest<HTMLElement>('[data-native-action]')?.dataset.nativeAction;
    if (!action) return;
    for (const menu of this.controls.querySelectorAll<HTMLDetailsElement>('details[open]')) menu.open = false;
    void this.action(action).catch(error => this.notice((error as Error).message));
  };

  constructor(readonly root: HTMLElement, readonly bootstrap: DocumentBootstrap,
    protected readonly changed: (name: string) => void, kind: 'doc' | 'slide') {
    this.kind = kind;
    if (bootstrap.kind && bootstrap.kind !== kind) throw new Error('文件类型与编辑器不匹配。');
    const extension = kind === 'doc' ? 'DOCX' : 'PPTX';
    root.innerHTML = `<div class="editor-file-actions"><span data-native-part="status" class="save-status" role="status" aria-live="polite">正在打开…</span><span class="editor-action-spacer"></span>
      <details class="editor-menu"><summary class="ws-button subtle">文件<span aria-hidden="true">⌄</span></summary><div class="editor-menu-popup">
      <button data-native-action="import">导入 ${extension}…</button><button data-native-action="export">导出 ${extension}</button>
      <button data-native-action="save">保存 / 重试保存</button>
      <button data-native-action="draft">下载编辑草稿</button><button data-native-action="reload">重新读取服务器版本</button></div></details></div>
      <div class="editor-notice" data-native-part="notice" role="alert" hidden></div>
      <div class="native-editor native-${kind}-editor" data-native-part="canvas" aria-label="${kind === 'doc' ? '文字文档' : '演示文稿'}编辑器"></div>
      <input data-native-part="file" type="file" accept=".${extension.toLowerCase()}" hidden>`;
    this.canvas = this.part('canvas');
    this.controls = root.querySelector('.editor-file-actions')!;
    root.closest('.document-workspace')?.querySelector('.heading-spacer')?.replaceWith(this.controls);
    this.menus = createEditorMenus(this.controls);
    this.controls.addEventListener('click', this.click);
    this.part<HTMLInputElement>('file').addEventListener('change', event => {
      const input = event.currentTarget as HTMLInputElement, file = input.files?.[0]; input.value = '';
      if (file) void this.importFile(file).catch(error => this.notice((error as Error).message));
    });
    window.addEventListener('beforeunload', this.unload);
    // Subclass fields exist before the first asynchronous mount starts.
    this.ready = Promise.resolve().then(() => this.load()).catch(error => {
      this.blocked = true; this.notice((error as Error).message); this.refresh(); throw error;
    });
    void this.ready.catch(() => {});
  }

  protected part<T extends HTMLElement = HTMLElement>(name: string): T {
    return (this.root.querySelector<T>(`[data-native-part="${name}"]`) ?? this.controls?.querySelector<T>(`[data-native-part="${name}"]`))!;
  }
  protected notice(message: string) { if (!this.disposed) { this.part('notice').textContent = message; this.part('notice').hidden = false; } }
  protected bindMenuFrame(frame: HTMLIFrameElement) { this.menus.bindFrame(frame); }
  protected abstract mountSnapshot(model: NativeOfficeModel): Promise<void>;
  protected abstract readSnapshot(): NativeOfficeModel;
  protected async prepareSnapshot() { this.capture(); }
  protected abstract releaseEditor(): void;
  protected abstract exportNative(): Promise<void>;
  abstract importFile(file: File, options?: { confirmReplace?: boolean }): Promise<void>;
  protected get editable() { return this.bootstrap.role === 'editor' && !this.blocked && !this.disposed; }
  private get dirty() { return this.current !== this.baseline; }
  private get hasDraft() { return this.dirty || this.retry || this.blocked && this.initialized && stable(this.readSnapshot()) !== this.baseline; }

  private async load() {
    const content = await requestJson<NativeContent>(`${this.endpoint}/content`);
    await this.project(content);
    if (this.disposed) return;
    this.initialized = true;
    this.poll = setInterval(() => { void this.pollServer(); }, 3000);
    this.refresh();
  }
  protected get endpoint() { return `/poc/api/documents/${encodeURIComponent(this.bootstrap.id)}`; }
  private async project(content: NativeContent) {
    if (this.disposed) return;
    if (content.kind !== this.kind || content.model.kind !== this.kind) throw new Error('服务器返回了不匹配的文件类型。');
    this.applying = true;
    this.canvas.inert = true;
    try {
      this.model = structuredClone(content.model);
      this.bootstrap.title = String(this.model.snapshot.title ?? this.bootstrap.title);
      await this.mountSnapshot(this.model);
      if (this.disposed) return;
      this.version = content.version; this.revision = content.revision;
      this.current = this.baseline = stable(this.readSnapshot());
      this.changed(String(this.model.snapshot.title ?? this.bootstrap.title));
    } finally { this.applying = false; this.canvas.inert = this.busy || this.blocked; }
  }

  /** Called by the editor only after an actual document change. */
  protected capture = () => {
    if (!this.initialized || this.applying || !this.editable) return;
    const model = this.readSnapshot(), next = stable(model);
    if (next === this.current) return;
    this.model = model; this.current = next; this.generation++;
    this.refresh();
    clearTimeout(this.timer);
    if (this.dirty) this.timer = setTimeout(() => { void this.flush().catch(() => {}); }, 650);
  };

  protected async flush(): Promise<void> {
    await this.ready;
    clearTimeout(this.timer);
    if (this.inFlight) { await this.inFlight; if (this.dirty || this.retry) return this.flush(); return; }
    if (!this.dirty && !this.retry) return;
    if (!this.editable) throw new Error('当前更改尚未保存。请下载草稿，或重新打开服务器版本。');
    const operation = this.retry ?? { baseVersion: this.version, operationId: crypto.randomUUID(), sent: this.current, generation: this.generation };
    this.retry = operation;
    const serial = operation.generation, sent = operation.sent;
    this.inFlight = (async () => {
      try {
        const result = await requestJson<NativeContent>(`${this.endpoint}/content`, { method: 'PUT',
          headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ baseVersion: operation.baseVersion,
            operationId: operation.operationId, model: JSON.parse(sent) }) });
        if (this.disposed) return;
        this.version = result.version; this.revision = result.revision;
        this.retry = undefined;
        // Never discard changes typed while a request was in flight.
        this.baseline = sent;
        if (serial === this.generation) {
          this.model = result.model;
          const canonical = stable(result.model);
          if (canonical !== sent) await this.project(result);
        }
      } catch (error) {
        if (error instanceof WorkspaceError && error.status < 500) this.retry = undefined;
        if (error instanceof WorkspaceError && [401, 403, 404, 409, 410].includes(error.status)) {
          this.blocked = true;
          this.notice(error.status === 409 ? '其他成员已保存了更新版本。你的编辑草稿仍在本页，请先下载草稿，再重新读取服务器版本。' : `${error.message} 未保存的草稿仍在本页。`);
        } else this.notice(`保存失败：${(error as Error).message}。请重试或下载草稿后再离开。`);
        throw error;
      } finally { this.inFlight = null; this.refresh(); }
    })();
    this.refresh(); await this.inFlight;
    if (this.dirty && this.editable) await this.flush();
  }

  private async pollServer() {
    if (hiddenDocument() || this.polling || this.disposed || this.busy || this.inFlight || this.dirty || this.retry || this.blocked || !this.initialized) return;
    this.polling = true;
    const generation = this.generation, version = this.version;
    try {
      const content = await requestJson<NativeContent>(`${this.endpoint}/content`, { signal: AbortSignal.timeout(8000) });
      if (this.disposed || hiddenDocument() || generation !== this.generation || version !== this.version
        || this.dirty || this.inFlight || this.busy || this.blocked || this.applying) return;
      if (content.version !== this.version) await this.project(content);
    } catch (error) {
      if (error instanceof WorkspaceError && [401, 403, 404, 410].includes(error.status)) {
        this.blockAccess(`${error.message} 编辑草稿仍在本页，请先保留草稿。`);
      }
    } finally { this.polling = false; }
  }

  blockAccess(message: string) {
    if (this.disposed) return;
    this.capture(); this.blocked = true; clearTimeout(this.timer); this.notice(message); this.refresh();
  }

  accessState() { return this.version; }
  async revalidateAccess(access: DocumentBootstrap, expectedState?: unknown) {
    if (this.disposed || !this.initialized) return;
    this.capture();
    const pending = this.dirty || this.retry || this.inFlight || this.busy || this.applying;
    if (access.role !== this.bootstrap.role) {
      if (pending || this.blocked) {
        this.blockAccess('文件权限已变化，编辑草稿仍在本页。请先下载草稿，再重新打开文件。'); this.bootstrap.role = access.role; return;
      }
      this.bootstrap.role = access.role; this.busy = true; this.refresh();
      try { await this.project(await requestJson<NativeContent>(`${this.endpoint}/content`, { signal: AbortSignal.timeout(8000) })); }
      catch (error) { this.blockAccess('文件权限已变化，但未能同步服务器状态。请重新打开文件后继续。'); throw error; }
      finally { this.busy = false; this.refresh(); }
      return;
    }
    if (expectedState !== undefined && expectedState !== this.version) return false;
    if (this.blocked || this.busy || this.inFlight || this.applying) return;
    if (this.dirty || this.retry) {
      if (access.title !== this.bootstrap.title || access.version && access.version !== this.version) this.blockAccess('其他成员已修改文件或名称。你的编辑草稿仍在本页，请先下载草稿，再重新读取服务器版本。');
      return;
    }
    await this.pollServer();
  }

  protected async replaceFromImport(file: File, mime: string, options: { confirmReplace?: boolean } = {}) {
    await this.ready;
    if (!this.editable || this.busy) throw new Error('当前文件不可导入或尚在处理其他操作。');
    if (options.confirmReplace !== false && !confirm('导入会替换当前文件内容，是否继续？')) return;
    await this.flush();
    this.busy = true; this.refresh();
    try {
      await requestJson(`${this.endpoint}/import`, { method: 'POST', headers: { 'Content-Type': mime, 'X-Office-Base-Version': this.version }, body: file });
      await this.project(await requestJson<NativeContent>(`${this.endpoint}/content`));
      this.notice('已导入文件。复杂 Office 排版请检查后再使用。');
    } finally { this.busy = false; this.refresh(); }
  }

  protected async runFileOperation(action: () => Promise<void>) {
    await this.ready; await this.flush();
    if (this.busy) throw new Error('请等待当前文件操作完成。');
    this.busy = true; this.refresh();
    try { await action(); } finally { this.busy = false; this.refresh(); }
  }
  /** Catalog renames also advance the native snapshot version. Keep edits and its CAS base together. */
  async rename(operation: () => Promise<string>): Promise<string> {
    await this.ready;
    if (this.busy || !this.editable) throw new Error('当前文件不可重命名或尚在处理其他操作。');
    this.busy = true; this.refresh();
    let renamed = false;
    try {
      await this.prepareSnapshot();
      await this.flush();
      this.applying = true;
      await operation(); renamed = true;
      await this.project(await requestJson<NativeContent>(`${this.endpoint}/content`));
      return this.bootstrap.title;
    } catch (error) {
      if (renamed) {
        this.blocked = true;
        this.notice('文件已重命名，但未能同步服务器版本。编辑草稿仍在本页，请重新读取服务器版本后继续编辑。');
      } else if (error instanceof WorkspaceError && [401, 403, 404, 410].includes(error.status)) {
        this.blocked = true; this.notice(`${error.message} 编辑草稿仍在本页，请先下载草稿再离开。`);
      }
      throw error;
    } finally { this.applying = false; this.busy = false; this.refresh(); }
  }
  private async action(action: string) {
    if (action === 'save') await this.flush();
    if (action === 'import') this.part<HTMLInputElement>('file').click();
    if (action === 'export') await this.runFileOperation(() => this.exportNative());
    if (action === 'draft') {
      await this.ready;
      await this.prepareSnapshot();
      const draft = this.readSnapshot();
      downloadBlob(new Blob([JSON.stringify(draft, null, 2)], { type: 'application/json' }), `${this.bootstrap.title}-未保存草稿.json`);
    }
    if (action === 'reload') {
      if ((this.dirty || this.retry || this.blocked) && !confirm('将丢弃本页尚未保存的编辑。已下载草稿后再继续，是否重新读取？')) return;
      if (this.inFlight || this.busy) throw new Error('请等待当前请求完成。');
      this.blocked = false; this.retry = undefined;
      try { await this.project(await requestJson<NativeContent>(`${this.endpoint}/content`)); this.part('notice').hidden = true; }
      catch (error) { this.blocked = true; throw error; }
      finally { this.refresh(); }
    }
  }
  protected refresh() {
    if (this.disposed) return;
    const status = this.part('status');
    status.textContent = this.blocked ? '未保存' : !this.initialized ? '正在打开…' : this.busy ? '处理中…' : this.inFlight || this.dirty ? '保存中…' : '已保存';
    status.dataset.state = this.blocked ? 'error' : this.busy || this.inFlight || this.dirty ? 'pending' : 'saved';
    this.canvas.inert = this.busy || this.blocked;
    status.title = `${this.bootstrap.role === 'viewer' ? '只读；' : ''}Word/PPT 使用整份文档保存；并发修改会提示冲突，不会覆盖他人版本。服务器版本 ${this.revision}`;
    for (const button of this.controls.querySelectorAll<HTMLButtonElement>('[data-native-action]')) {
      button.disabled = !this.initialized || this.busy || button.dataset.nativeAction === 'import' && !this.editable;
    }
  }
  setTitle(title: string) { this.bootstrap.title = title; if (this.model) this.model.snapshot.title = title; }
  canLeave() { this.capture(); return !this.hasDraft && !this.busy && !this.inFlight || confirm('仍有尚未保存的编辑。请先下载草稿或等待保存，继续离开吗？'); }
  dispose() {
    this.disposed = true; clearTimeout(this.timer); clearInterval(this.poll);
    window.removeEventListener('beforeunload', this.unload); this.controls.removeEventListener('click', this.click);
    this.menus.dispose();
    this.releaseEditor(); this.controls.remove();
  }
}
