import type { NativeOfficeModel } from '../shared/office-model.js';
import { requestJson, type DocumentBootstrap } from './workspace-api.js';
import { NativeSession, downloadBlob } from './native-session.js';

const CHANNEL = 'office-presentation-v1';
interface BridgeMessage {
  channel: string; token: string; type: string; id?: string;
  snapshot?: NativeOfficeModel['snapshot']; bytes?: ArrayBuffer; error?: string;
}

/** The presentation component owns rendering; the host owns authentication and storage. */
export class PresentationSession extends NativeSession {
  private frame?: HTMLIFrameElement;
  private token = '';
  private latest?: NativeOfficeModel['snapshot'];
  private readyBridge?: Promise<void>;
  private resolveBridge?: () => void;
  private rejectBridge?: (error: Error) => void;
  private readonly pending = new Map<string, { resolve(value: BridgeMessage): void; reject(error: Error): void; timer: ReturnType<typeof setTimeout> }>();
  private readonly message = (event: MessageEvent<unknown>) => {
    if (this.disposed || event.origin !== location.origin || event.source !== this.frame?.contentWindow) return;
    const value = event.data as Partial<BridgeMessage> | null;
    if (!value || value.channel !== CHANNEL || value.token !== this.token) return;
    if (value.type === 'ready') { this.resolveBridge?.(); return; }
    if (value.type === 'changed' && value.snapshot && typeof value.snapshot === 'object') {
      if (this.applying || this.bootstrap.role !== 'editor') return;
      this.latest = structuredClone(value.snapshot); this.capture(); return;
    }
    if (value.type !== 'result' || typeof value.id !== 'string') return;
    const pending = this.pending.get(value.id); if (!pending) return;
    clearTimeout(pending.timer); this.pending.delete(value.id);
    if (value.error) pending.reject(new Error(value.error));
    else pending.resolve(value as BridgeMessage);
  };

  constructor(root: HTMLElement, bootstrap: DocumentBootstrap, changed: (title: string) => void) {
    super(root, bootstrap, changed, 'slide');
    window.addEventListener('message', this.message);
  }
  protected async mountSnapshot(model: NativeOfficeModel) {
    if (!this.frame) {
      this.token = crypto.randomUUID();
      this.readyBridge = new Promise<void>((resolve, reject) => { this.resolveBridge = resolve; this.rejectBridge = reject; });
      const frame = document.createElement('iframe');
      frame.className = 'office-presentation-frame'; frame.title = 'PPTist 演示文稿编辑器';
      frame.setAttribute('sandbox', 'allow-scripts allow-same-origin allow-downloads');
      frame.referrerPolicy = 'no-referrer';
      frame.src = `/presentation/index.html#token=${encodeURIComponent(this.token)}`;
      this.frame = frame; this.canvas.replaceChildren(frame);
      this.bindMenuFrame(frame);
      const timeout = setTimeout(() => this.rejectBridge?.(new Error('PPT 编辑器未能加载。请检查本地构建是否包含 presentation 组件。')), 30_000);
      try { await this.readyBridge; } finally { clearTimeout(timeout); }
    }
    const response = await this.call('load', { snapshot: model.snapshot, readOnly: this.bootstrap.role === 'viewer' });
    this.latest = structuredClone(response.snapshot ?? model.snapshot);
  }
  private async call(type: string, payload: Record<string, unknown> = {}) {
    await this.readyBridge;
    if (this.disposed || !this.frame?.contentWindow) throw new Error('PPT 编辑器已关闭。');
    const id = crypto.randomUUID();
    const response = new Promise<BridgeMessage>((resolve, reject) => {
      const timer = setTimeout(() => { this.pending.delete(id); reject(new Error('PPT 文件操作超时，请重试。')); }, 60_000);
      this.pending.set(id, { resolve, reject, timer });
    });
    this.frame.contentWindow.postMessage({ channel: CHANNEL, token: this.token, id, type, ...payload }, location.origin);
    return response;
  }
  protected readSnapshot(): NativeOfficeModel {
    const snapshot = structuredClone(this.latest ?? this.model.snapshot);
    snapshot.title = this.bootstrap.title;
    return { schemaVersion: 1, kind: 'slide', snapshot };
  }
  protected override async prepareSnapshot() {
    const current = await this.call('snapshot');
    if (!current.snapshot) throw new Error('PPT 编辑器未返回当前编辑内容，尚未重命名。');
    this.latest = structuredClone(current.snapshot);
    this.capture();
  }
  override blockAccess(message: string) {
    super.blockAccess(message);
    if (this.frame) void this.call('snapshot').then(current => {
      if (!this.disposed && current.snapshot) this.latest = structuredClone(current.snapshot);
    }).catch(() => {});
  }
  async importFile(file: File, options: { confirmReplace?: boolean } = {}) {
    await this.ready;
    if (!/\.pptx$/iu.test(file.name)) throw new Error('演示文稿编辑器只能导入 PPTX 文件。');
    if (file.size > 25 * 1024 * 1024) throw new Error('PPTX 文件不能超过 25 MiB。');
    if (!this.editable) throw new Error('你没有导入此文件的权限。');
    if (options.confirmReplace !== false && !confirm('导入会替换当前演示文稿，是否继续？')) return;
    await this.runFileOperation(async () => {
      await requestJson(`${this.endpoint}/validate-pptx`, { method: 'POST',
        headers: { 'Content-Type': 'application/vnd.openxmlformats-officedocument.presentationml.presentation' }, body: file });
      const result = await this.call('import', { file });
      if (!result.snapshot) throw new Error('PPTX 转换没有返回文稿内容。');
      this.latest = result.snapshot;
      this.capture();
    });
    await this.flush();
    this.notice('已导入 PPTX。请检查字体和排版；复杂动画、SmartArt 等内容不能保证完整保留。');
  }
  protected async exportNative() {
    // PPTX conversion is local to the frame, so it cannot rely on a save to
    // authorize an unchanged document. Recheck before and after conversion.
    await requestJson<DocumentBootstrap>(this.endpoint);
    const current = await this.call('snapshot');
    if (current.snapshot) { this.latest = current.snapshot; this.capture(); await this.flush(); }
    const result = await this.call('export');
    if (!(result.bytes instanceof ArrayBuffer)) throw new Error('PPTX 导出未返回文件内容。');
    await requestJson<DocumentBootstrap>(this.endpoint);
    downloadBlob(new Blob([result.bytes], { type: 'application/vnd.openxmlformats-officedocument.presentationml.presentation' }), `${this.bootstrap.title}.pptx`);
  }
  override setTitle(title: string) {
    super.setTitle(title);
    if (this.latest) this.latest.title = title;
    if (this.frame) void this.call('title', { title }).catch(error => this.notice((error as Error).message));
  }
  protected releaseEditor() {
    window.removeEventListener('message', this.message);
    this.rejectBridge?.(new Error('PPT 编辑器已关闭。'));
    for (const operation of this.pending.values()) { clearTimeout(operation.timer); operation.reject(new Error('PPT 编辑器已关闭。')); }
    this.pending.clear(); this.frame?.remove(); this.frame = undefined;
  }
}
