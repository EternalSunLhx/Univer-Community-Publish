import { CommandType, LocaleType, type IDocumentData } from '@univerjs/core';
import { createUniver, mergeLocales } from '@univerjs/presets';
import { UniverDocsCorePreset } from '@univerjs/preset-docs-core';
import { UniverDocsDrawingPreset } from '@univerjs/preset-docs-drawing';
import { UniverDocsHyperLinkPreset } from '@univerjs/preset-docs-hyper-link';
import { UniverDocsThreadCommentPreset } from '@univerjs/preset-docs-thread-comment';
import CoreZhCN from '@univerjs/preset-docs-core/locales/zh-CN';
import DrawingZhCN from '@univerjs/preset-docs-drawing/locales/zh-CN';
import LinkZhCN from '@univerjs/preset-docs-hyper-link/locales/zh-CN';
import CommentZhCN from '@univerjs/preset-docs-thread-comment/locales/zh-CN';
import { greenTheme } from '@univerjs/themes';
import '@univerjs/preset-docs-core/lib/index.css';
import '@univerjs/preset-docs-drawing/lib/index.css';
import '@univerjs/preset-docs-hyper-link/lib/index.css';
import '@univerjs/preset-docs-thread-comment/lib/index.css';
import type { NativeOfficeModel } from '../shared/office-model.js';
import type { DocumentBootstrap } from './workspace-api.js';
import { NativeSession, downloadBlob } from './native-session.js';
import { OfficeIdentityPlugin } from './identity-plugin.js';

export class DocumentSession extends NativeSession {
  private editor?: ReturnType<typeof createUniver>;
  private commands?: { dispose(): void };
  private captureTimer?: ReturnType<typeof setTimeout>;

  constructor(root: HTMLElement, bootstrap: DocumentBootstrap, changed: (title: string) => void) { super(root, bootstrap, changed, 'doc'); }

  protected async mountSnapshot(model: NativeOfficeModel) {
    this.releaseEditor();
    if (this.disposed) return;
    this.canvas.replaceChildren();
    this.editor = createUniver({ locale: LocaleType.ZH_CN, theme: greenTheme,
      locales: { [LocaleType.ZH_CN]: mergeLocales(CoreZhCN, DrawingZhCN, LinkZhCN, CommentZhCN) },
      presets: [UniverDocsCorePreset({ container: this.canvas, ribbonType: 'grid', header: true, toolbar: true, footer: true, contextMenu: true }),
        UniverDocsDrawingPreset(), UniverDocsHyperLinkPreset(), UniverDocsThreadCommentPreset()] });
    const api = this.editor.univerAPI;
    this.editor.univer.registerPlugin(OfficeIdentityPlugin, { user: this.bootstrap.user });
    const doc = api.createDocument(structuredClone(model.snapshot) as unknown as IDocumentData);
    if (this.bootstrap.role === 'viewer') await doc.getPermission().setReadOnly();
    else await doc.getPermission().setEditable();
    this.commands = api.addEvent(api.Event.CommandExecuted, event => {
      if (this.applying || this.disposed || event.type !== CommandType.MUTATION) return;
      this.capture();
    });
  }

  protected readSnapshot(): NativeOfficeModel {
    const snapshot = this.editor?.univerAPI.getActiveDocument()?.save();
    if (!snapshot) return structuredClone(this.model);
    snapshot.title = this.bootstrap.title;
    return { schemaVersion: 1, kind: 'doc', snapshot: JSON.parse(JSON.stringify(snapshot)) };
  }
  protected releaseEditor() {
    clearTimeout(this.captureTimer); this.commands?.dispose(); this.commands = undefined;
    this.editor?.univer.dispose(); this.editor = undefined;
  }
  async importFile(file: File, options?: { confirmReplace?: boolean }) {
    if (!/\.docx$/iu.test(file.name)) throw new Error('文字文档编辑器只能导入 DOCX 文件。');
    await this.replaceFromImport(file, 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', options);
  }
  protected async exportNative() {
    const response = await fetch(`${this.endpoint}/export`, { credentials: 'same-origin' });
    if (!response.ok) {
      const body = await response.json().catch(() => ({}));
      throw new Error(body.error?.message ?? 'DOCX 导出失败。');
    }
    downloadBlob(await response.blob(), `${this.bootstrap.title}.docx`);
  }
  override setTitle(title: string) { super.setTitle(title); this.editor?.univerAPI.getActiveDocument()?.setName(title); }
}
