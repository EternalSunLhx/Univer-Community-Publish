import { CommandType, LifecycleStages, LocaleType, RedoCommand, UndoCommand, type IRange } from '@univerjs/core';
import { SheetDrawingAnchorType } from '@univerjs/sheets-drawing';
import { ContextMenuGroup, ContextMenuPosition, RibbonStartGroup } from '@univerjs/ui';
import { createUniver } from '@univerjs/presets';
import type { FWorksheet } from '@univerjs/sheets/facade';
import '@univerjs/sheets-ui/facade';
import '@univerjs/sheets-drawing/facade';
import '@univerjs/sheets-drawing-ui/facade';
import { getSheet, listSheets, readDocument, PRIMARY_SHEET_ID, splitCellKey, visibleImages,
  type NormalizedDoc, type NormalizedSheet, type OfficeImage } from '../shared/model.js';
import { ModelBinding } from './model-binding.js';
import { classifyNativeCommand, NATIVE_MENU_CONFIG, NATIVE_WRITING_COMMAND_IDS } from './native-policy.js';
import { officeLocales, officePresets, officeTheme } from './presets.js';
import { nativeCell, workbookSnapshot, normalizeWorkbookSnapshot, identitiesFromModel,
  type WorkbookIdentities, equalSnapshot as equal } from './workbook-codec.js';
import { OfficeIdentityPlugin } from './identity-plugin.js';
import type { WorkspaceUser } from './workspace-api.js';
import { interceptNativeHistory } from './native-history.js';
export { workbookSnapshot } from './workbook-codec.js';

const imageKey = (sheetId: string, id: string) => JSON.stringify([sheetId, id]);
const splitImageKey = (key: string) => JSON.parse(key) as [string, string];
const structure = (model: NormalizedDoc) => ({ resources: model.resources ?? [], sheets: listSheets(model).map(({ id, sheet }) => ({
  id, name: sheet.name, rows: sheet.rows, columns: sheet.columns, merges: sheet.merges, freeze: sheet.freeze,
  hidden: sheet.hidden, rowHidden: sheet.rowHidden, columnHidden: sheet.columnHidden,
})) });

export class UniverView {
  readonly api;
  private readonly univer;
  private readonly unitId: string;
  private previous: NormalizedDoc | null = null;
  private depth = 0;
  private projecting = false;
  private committing = false;
  private queued = false;
  private dirty = false;
  private editing = false;
  private accessBlocked = false;
  private disposed = false;
  private forceReset = false;
  private menuState = '';
  private projectedVersion = '';
  private projectedEpoch = 0;
  private nativeBase: NormalizedDoc | null = null;
  private nativeIdentities: WorkbookIdentities = {};
  private copySources: Record<string, string> = {};
  private nativeVersion = '';
  private nativeEpoch = 0;
  private captureFrame: number | null = null;
  private finishRenderWait: (() => void) | null = null;
  private nativeImages = new Map<string, ReturnType<FWorksheet['getImages']>[number]>();
  private failedImages = new Map<string, number>();
  private retryTimer: ReturnType<typeof setTimeout> | null = null;
  private readonly disposables: { dispose(): void }[] = [];

  constructor(private readonly container: HTMLElement, readonly binding: ModelBinding, documentId: string,
    private readonly canEdit: () => boolean, private readonly notice: (message: string, draft?: string) => void,
    private readonly onState: () => void, private readonly imageNotice: (message: string | null) => void,
    private readonly actions: { insertImage(kind: 'cell' | 'floating'): void; user?: WorkspaceUser; role?: 'editor' | 'viewer'; getRevision?: () => { version: string; epoch: number } }) {
    this.unitId = `oss-${documentId}`;
    const { univer, univerAPI } = createUniver({ locale: LocaleType.ZH_CN, theme: officeTheme,
      locales: { [LocaleType.ZH_CN]: officeLocales }, presets: officePresets(container, NATIVE_MENU_CONFIG) });
    this.univer = univer; this.api = univerAPI;
    if (actions.user) univer.registerPlugin(OfficeIdentityPlugin, { user: actions.user });
    this.disposables.push(interceptNativeHistory(this.api, operation => {
      if (this.depth || this.disposed) return;
      if (this.editing) { this.notice('请先按 Enter 确认当前单元格，再撤销已提交的编辑。'); return; }
      void this.runHistory(operation);
    }));
    this.api.createMenu({ id: 'office.command.delete-image', title: '删除图片', order: 10,
      action: () => { if (this.writable()) this.deleteSelectedImages(); } }).appendTo([ContextMenuPosition.DRAWING, ContextMenuGroup.OTHERS]);
    for (const [operation, row, icon, title, key] of [['undo', 1, 'UndoIcon', '撤销', 'Z'], ['redo', 2, 'RedoIcon', '重做', 'Y']] as const) {
      this.api.createMenu({ id: `office.command.${operation}`, title, icon, tooltip: `${title} (Ctrl+${key})`, order: row - 1,
        gridLayout: { row, column: 1, iconSize: 18 }, action: () => { void this.runHistory(operation); } }).appendTo(RibbonStartGroup.HISTORY);
    }
    this.disposables.push(this.api.addEvent(this.api.Event.BeforeSheetEditStart, event => { if (!this.writable()) event.cancel = true; }));
    this.disposables.push(this.api.addEvent(this.api.Event.SheetEditStarted, () => { this.editing = true; this.onState(); }));
    this.disposables.push(this.api.addEvent(this.api.Event.SheetEditEnded, () => { this.editing = false; this.scheduleCapture(); this.queueProjection(); this.onState(); }));
    this.disposables.push(this.api.addEvent(this.api.Event.SelectionChanged, () => { this.refreshMenuState(); this.onState(); }));
    this.disposables.push(this.api.addEvent(this.api.Event.BeforeCommandExecute, event => {
      if (this.depth || !this.previous) return;
      const params = event.params as { unitId?: string; subUnitId?: string; range?: IRange } | undefined;
      if (params?.unitId && params.unitId !== this.unitId) return;
      const id = event.id;
      if (id === 'sheet.operation.edit-sheet-image' || id === 'sidebar.operation.sheet-image') { event.cancel = true; this.notice('图片可直接拖动、缩放；其他图片效果暂不可用。'); return; }
      const insert = id === 'sheet.command.insert-cell-image' ? 'cell' : id === 'sheet.command.insert-float-image' ? 'floating' : null;
      if (insert) { event.cancel = true; if (this.writable()) this.actions.insertImage(insert); return; }
      if (id === 'sheet.command.delete-drawing' || id === 'sheet.command.remove-sheet-image') { event.cancel = true; if (this.writable()) this.deleteSelectedImages(); return; }
      const policy = classifyNativeCommand(id);
      if (policy.kind === 'pass') return;
      if (!this.writable()) { event.cancel = true; return; }
      if (policy.kind === 'blocked') { event.cancel = true; this.notice('此功能暂不可用，当前更改未提交。'); return; }
      if ((id === 'sheet.command.set-text-wrap') && (event.params as { value?: number } | undefined)?.value === 2) {
        event.cancel = true; this.notice('暂不支持截断文字，请选择换行或溢出。'); return;
      }
      const targetId = params?.subUnitId ?? this.nativeSheetId();
      if (/remove-sheet/u.test(id) && targetId === PRIMARY_SHEET_ID) { event.cancel = true; this.notice('请保留第一张工作表；可以重命名或调整它的顺序。'); return; }
      if (id === 'sheet.command.set-sheet-image' && !this.supportsImagePatch(event.params)) { event.cancel = true; this.notice('暂不支持裁剪、旋转、透明度或替换图片。'); return; }
      if (id === 'sheet.command.set-drawing-placement' && (event.params as { drawings?: { placement?: { kind?: string } }[] } | undefined)?.drawings?.some(item => item.placement?.kind !== SheetDrawingAnchorType.Position)) {
        event.cancel = true; this.notice('暂不支持更改图片的定位方式。'); return;
      }
      if (/row.*height|col.*width/u.test(id)) {
        const reason = this.binding.forSheet(this.activeSheetId).dimensionDisabledReason();
        if (reason) { event.cancel = true; this.notice(reason); return; }
      }
      this.beginNative();
      try { if (event.type === CommandType.MUTATION && params) this.trackIdentities(id, params); }
      catch (error) { event.cancel = true; this.notice((error as Error).message); this.rejectNative(); }
    }));
    this.disposables.push(this.api.addEvent(this.api.Event.CommandExecuted, event => {
      if (this.depth || !this.previous) return;
      const params = event.params as { unitId?: string } | undefined;
      if (params?.unitId && params.unitId !== this.unitId) return;
      const policy = classifyNativeCommand(event.id);
      if (policy.kind !== 'pass' && policy.kind !== 'blocked') { this.beginNative(); this.scheduleCapture(); }
    }));
    binding.doc.on('afterTransaction', this.queueProjection);
    for (const event of ['stack-item-added', 'stack-item-popped', 'stack-cleared', 'stack-item-updated'] as const) binding.undo.on(event, this.updateUndoState);
    window.addEventListener('keydown', this.onKeyDown, true);
    this.queueProjection();
  }

  get isEditing() { return this.editing; }
  blockAccess() { this.accessBlocked = true; this.container.inert = true; this.refreshMenuState(); }
  async setRole(role: 'editor' | 'viewer') {
    this.actions.role = role;
    await this.api.getWorkbook(this.unitId)?.getWorkbookPermission().setMode(role);
    this.refreshMenuState();
  }
  recoverySnapshot() {
    const inputs = [...this.container.querySelectorAll<HTMLElement>('input,textarea,[contenteditable="true"]')]
      .map(input => ({ label: input.getAttribute('aria-label') ?? '', value: 'value' in input ? String(input.value) : input.textContent ?? '' })).filter(input => input.value);
    return { workbook: this.api.getWorkbook(this.unitId)?.save(), pendingInputs: inputs };
  }
  /** An ordinary durable ACK advances the revision without changing Y.Doc. */
  refreshRevision() { this.queueProjection(); }
  get isProjecting() { return this.projecting || this.committing || Boolean(this.nativeBase); }
  private nativeSheetId() { return this.api.getWorkbook(this.unitId)?.getActiveSheet()?.getSheetId() ?? PRIMARY_SHEET_ID; }
  get activeSheetId() { const id = this.nativeSheetId(); return id === PRIMARY_SHEET_ID || this.previous?.extraSheets?.[id] ? id : PRIMARY_SHEET_ID; }
  private sheet(id = this.nativeSheetId()) { return this.api.getWorkbook(this.unitId)?.getSheetBySheetId(id); }
  private writable() { return !this.accessBlocked && this.canEdit() && !this.projecting && !this.committing && !this.disposed; }
  activeCell() {
    if (!this.previous) throw new Error('编辑器尚未就绪。');
    const sheetId = this.activeSheetId; const model = getSheet(this.previous, sheetId); const range = this.sheet(sheetId)?.getActiveRange();
    const row = range?.getRow() ?? 0; const column = range?.getColumn() ?? 0;
    return { sheetId, row, column, rowId: model.rows[row]!, colId: model.columns[column]! };
  }

  private beginNative() {
    if (this.nativeBase || !this.previous) return;
    this.nativeBase = structuredClone(this.previous); this.nativeIdentities = identitiesFromModel(this.previous);
    this.nativeVersion = this.projectedVersion; this.nativeEpoch = this.projectedEpoch;
  }
  private trackIdentities(id: string, params: { subUnitId?: string; range?: IRange; isCopy?: boolean; sheet?: { id?: string } }) {
    if (id === 'sheet.mutation.insert-sheet' && params.isCopy && params.sheet?.id) this.copySources[params.sheet.id] = this.nativeSheetId();
    const sheetId = params.subUnitId ?? this.nativeSheetId(); const ids = this.nativeIdentities[sheetId]; if (!ids || !params.range) return;
    const axis = id === 'sheet.mutation.insert-row' || id === 'sheet.mutation.remove-rows' ? 'rows'
      : id === 'sheet.mutation.insert-col' || id === 'sheet.mutation.remove-col' ? 'columns' : null;
    if (!axis) return;
    const start = axis === 'rows' ? params.range.startRow : params.range.startColumn;
    const end = axis === 'rows' ? params.range.endRow : params.range.endColumn; const count = end - start + 1;
    if (!Number.isInteger(start) || count < 1 || start < 0) throw new Error('行列位置无效。');
    if (id.includes('insert')) ids[axis].splice(start, 0, ...Array.from({ length: count }, () => crypto.randomUUID()));
    else { if (count >= ids[axis].length) throw new Error('工作表至少需要保留一行和一列。'); ids[axis].splice(start, count); }
  }
  private scheduleCapture() {
    if (!this.nativeBase || this.captureFrame !== null || this.disposed) return;
    this.captureFrame = requestAnimationFrame(() => { this.captureFrame = null; if (!this.editing) void this.captureNative(); });
  }
  private async captureNative() {
    if (this.accessBlocked || !this.nativeBase || this.committing || this.editing || this.disposed) return;
    const base = this.nativeBase; const revision = { baseVersion: this.nativeVersion, epoch: this.nativeEpoch };
    let attempted: NormalizedDoc | null = null;
    try {
      const book = this.api.getWorkbook(this.unitId); if (!book) return;
      const snapshot = book.save();
      const next = normalizeWorkbookSnapshot(snapshot, base, this.nativeIdentities, () => crypto.randomUUID(), this.copySources);
      this.captureImages(next);
      attempted = next;
      this.committing = true; this.onState();
      await this.binding.applyWorkbook(next, base, revision);
      if (this.disposed) return;
      // Our accepted command is already projected by the SDK. Recreating its
      // workbook here closes live note/comment/table editors. A genuinely newer
      // remote structure is still compared against this baseline in project().
      this.previous = next;
      // Copied SDK drawings have fresh native IDs. Rebuild this case once so the
      // canonical image IDs can again be used for drag/delete persistence.
      if (Object.values(this.copySources).some(source => visibleImages(getSheet(base, source)).some(image => image.kind === 'floating'))) this.forceReset = true;
    } catch (error) { this.notice((error as Error).message, JSON.stringify(attempted ?? this.nativeBase)); this.forceReset = true; }
    finally { this.nativeBase = null; this.nativeIdentities = {}; this.copySources = {}; this.committing = false; if (!this.disposed) { this.onState(); this.queueProjection(); } }
  }
  private rejectNative() { this.nativeBase = null; this.nativeIdentities = {}; this.copySources = {}; this.forceReset = true; this.queueProjection(); }

  refreshMenuState() {
    if (this.disposed) return;
    const disabled = !this.writable();
    const config: Record<string, { hidden?: boolean; disabled?: boolean }> = { ...NATIVE_MENU_CONFIG,
      [UndoCommand.id]: { hidden: true }, [RedoCommand.id]: { hidden: true },
      'office.command.undo': { disabled: disabled || this.editing || !this.binding.undo.canUndo() },
      'office.command.redo': { disabled: disabled || this.editing || !this.binding.undo.canRedo() },
      'office.command.delete-image': { disabled: disabled || this.editing },
      'sheet.command.insert-cell-image': { disabled: disabled || this.editing }, 'sheet.command.insert-float-image': { disabled: disabled || this.editing },
      'sheet.command.set-workbook-name': { hidden: true }, 'sheet.operation.edit-sheet-image': { hidden: true }, 'sidebar.operation.sheet-image': { hidden: true },
      'contextMenu.drawing-group': { hidden: true }, 'contextMenu.drawing-arrange': { hidden: true }, 'contextMenu.drawing-align': { hidden: true },
    };
    for (const id of NATIVE_WRITING_COMMAND_IDS) config[id] = { ...config[id], disabled };
    for (const id of ['sheet.command.remove-sheet', 'sheet.command.remove-sheet-confirm']) config[id] = { disabled: disabled || this.nativeSheetId() === PRIMARY_SHEET_ID };
    const encoded = JSON.stringify(config); if (encoded !== this.menuState) { this.menuState = encoded; this.api.updateMenuConfig(config); }
  }
  private updateUndoState = () => { this.refreshMenuState(); };
  private async runHistory(operation: 'undo' | 'redo') {
    if (!this.writable() || this.editing || this.nativeBase) return;
    this.committing = true; this.onState();
    try { if (operation === 'undo') await this.binding.undoLast(); else await this.binding.redoLast(); }
    catch (error) { this.notice((error as Error).message); }
    finally { this.committing = false; this.forceReset = true; if (!this.disposed) { this.queueProjection(); this.onState(); } }
  }
  private onKeyDown = (event: KeyboardEvent) => {
    // Recreating the native canvas after history replay returns focus to BODY.
    // Keep subsequent shortcuts on canonical history while leaving other input
    // fields (such as notes, comments and dialogs) to manage their own text undo.
    const focused = document.activeElement;
    if (!(event.ctrlKey || event.metaKey) || !['z', 'y'].includes(event.key.toLowerCase())
      || !(this.container.contains(focused) || focused === document.body)) return;
    event.preventDefault(); event.stopImmediatePropagation();
    if (this.editing) { this.notice('请先按 Enter 确认当前单元格，再撤销已提交的编辑。'); return; }
    void this.runHistory(event.key.toLowerCase() === 'y' || event.shiftKey ? 'redo' : 'undo');
  };

  private deleteSelectedImages() {
    const selected = new Set(this.sheet()?.getActiveImages().map(image => image.getId()));
    for (const [key, native] of this.nativeImages) if (selected.has(native.getId())) {
      const [sheetId, id] = splitImageKey(key); void Promise.resolve(this.binding.forSheet(sheetId).deleteImage(id)).catch(error => this.notice((error as Error).message));
    }
  }
  private captureImages(next: NormalizedDoc) {
    for (const [key, native] of this.nativeImages) {
      const [sheetId, id] = splitImageKey(key); if (sheetId !== PRIMARY_SHEET_ID && !next.extraSheets?.[sheetId]) continue;
      const sheet = getSheet(next, sheetId); const prior = sheet.images[id]; if (!prior || prior.kind !== 'floating') continue;
      const p = native.getPlacement(); if (p.kind !== SheetDrawingAnchorType.Position) throw new Error('暂不支持更改图片的定位方式。');
      if (prior.anchorMode && prior.anchorMode !== 'oneCell') continue;
      const rowId = sheet.rows[p.from.row]; const colId = sheet.columns[p.from.column];
      if (!rowId || !colId || [p.width, p.height].some(v => !Number.isFinite(v) || v <= 0 || v > 4096)) throw new Error('图片必须位于表格内，且宽高不超过4096像素。');
      sheet.images[id] = { ...prior, rowId, colId, width: p.width, height: p.height, offsetX: p.from.columnOffset, offsetY: p.from.rowOffset };
    }
  }
  private supportsImagePatch(value: unknown) {
    const params = value as { drawings?: Record<string, unknown>[] } | undefined;
    return Array.isArray(params?.drawings) && params.drawings.every(drawing => {
      const native = [...this.nativeImages.values()].find(image => image.getId() === drawing.drawingId); if (!native) return false;
      if (drawing.source !== undefined && drawing.source !== native.toBuilder().getSource()) return false;
      if (drawing.opacity !== undefined && drawing.opacity !== 1 || drawing.srcRect || drawing.crop) return false;
      const transform = drawing.transform as Record<string, unknown> | undefined;
      return !transform || ['angle', 'skewX', 'skewY', 'flipX', 'flipY'].every(key => transform[key] === undefined || !transform[key]);
    });
  }

  private queueProjection = () => {
    this.dirty = true;
    if (this.accessBlocked || this.queued || this.projecting || this.committing || this.editing || this.nativeBase || this.disposed) return;
    this.queued = true; queueMicrotask(() => { this.queued = false; void this.project(); });
  };
  private async project() {
    if (this.accessBlocked || this.projecting || this.committing || this.editing || this.nativeBase || this.disposed) return;
    this.dirty = false; this.projecting = true; this.container.inert = true; this.depth++; this.onState();
    try {
      const revision = this.actions.getRevision?.() ?? { version: this.binding.version, epoch: this.binding.epoch };
      const { version, epoch } = revision; const model = readDocument(this.binding.doc);
      if (!model.rows.length || !model.columns.length) return;
      const before = this.previous; const selected = this.nativeSheetId(); const active = this.sheet()?.getActiveRange()?.getRange();
      const reset = this.forceReset || !before || !equal(structure(before), structure(model)); this.forceReset = false;
      if (reset) {
        if (this.api.getWorkbook(this.unitId)) this.api.disposeUnit(this.unitId);
        this.nativeImages.clear(); this.failedImages.clear(); this.api.createWorkbook(workbookSnapshot(model, this.unitId));
        await this.renderReady(); if (this.disposed) return;
        const workbook = this.api.getWorkbook(this.unitId)!;
        const role = this.actions.role ?? (this.canEdit() ? 'editor' : 'viewer');
        await workbook.getWorkbookPermission().setMode(role);
        if (role === 'editor') for (const { id } of listSheets(model)) await this.sheet(id)!.getWorksheetPermission().unprotect();
        if (listSheets(model).some(({ sheet }) => Object.values(sheet.cells).some(cell => cell.f || cell.si))) {
          const formula = this.api.getFormula();
          const applied = formula.onCalculationResultApplied(10000);
          formula.executeCalculation();
          await applied;
          if (this.disposed) return;
        }
        const target = this.sheet(selected) ?? this.sheet(PRIMARY_SHEET_ID);
        if (target) {
          workbook.setActiveSheet(target);
          if (active) {
            const grid = getSheet(model, target.getSheetId());
            const startRow = Math.max(0, Math.min(active.startRow, grid.rows.length - 1));
            const startColumn = Math.max(0, Math.min(active.startColumn, grid.columns.length - 1));
            const endRow = Math.max(startRow, Math.min(active.endRow, grid.rows.length - 1));
            const endColumn = Math.max(startColumn, Math.min(active.endColumn, grid.columns.length - 1));
            target.setActiveRange(target.getRange(startRow, startColumn, endRow - startRow + 1, endColumn - startColumn + 1));
          }
        }
      } else {
        for (const { id, sheet: grid } of listSheets(model)) {
          const prior = getSheet(before, id); const native = this.sheet(id); if (!native) throw new Error('工作表未能初始化。');
          for (const key of new Set([...Object.keys(prior.cells), ...Object.keys(grid.cells)])) {
            if (equal(prior.cells[key], grid.cells[key])) continue;
            const [rowId, colId] = splitCellKey(key); const row = grid.rows.indexOf(rowId); const col = grid.columns.indexOf(colId); if (row < 0 || col < 0) continue;
            const value = grid.cells[key]; native.getRange(row, col).setValue(value?.imageId ? { s: value.s ? structuredClone(value.s) : null } : nativeCell(value ?? {}));
          }
          grid.rows.forEach((rowId, index) => { if (prior.rowHeights[rowId] !== grid.rowHeights[rowId]) native.setRowHeightsForced(index, 1, grid.rowHeights[rowId] ?? 28); });
          grid.columns.forEach((colId, index) => { if (prior.columnWidths[colId] !== grid.columnWidths[colId]) native.setColumnWidth(index, grid.columnWidths[colId] ?? 100); });
        }
      }
      this.previous = model;
      const afterImages = new Map<string, { sheetId: string; image: OfficeImage; grid: NormalizedSheet }>();
      for (const { id, sheet } of listSheets(model)) for (const image of visibleImages(sheet)) afterImages.set(imageKey(id, image.id), { sheetId: id, image, grid: sheet });
      for (const [key, native] of this.nativeImages) {
        const [sheetId, id] = splitImageKey(key); const prior = before && (sheetId === PRIMARY_SHEET_ID || before.extraSheets?.[sheetId]) ? getSheet(before, sheetId).images[id] : undefined;
        if (!afterImages.has(key) || !equal(prior, afterImages.get(key)?.image)) { this.sheet(sheetId)?.deleteImages([native]); this.nativeImages.delete(key); }
      }
      for (const [key, item] of afterImages) {
        const prior = before && (item.sheetId === PRIMARY_SHEET_ID || before.extraSheets?.[item.sheetId]) ? getSheet(before, item.sheetId).images[item.image.id] : undefined;
        if (!reset && !this.failedImages.has(key) && equal(prior, item.image)) continue;
        try { await this.projectImage(this.sheet(item.sheetId)!, item.image, item.grid, key); if (this.disposed) return; this.failedImages.delete(key); }
        catch (error) { const attempts = (this.failedImages.get(key) ?? 0) + 1; this.failedImages.set(key, attempts);
          if (attempts >= 3) { if (attempts === 3) console.warn('[office] image projection failed', error); this.imageNotice('部分图片暂时无法显示，图片记录仍保留。请刷新页面重试。'); }
          if (attempts < 3 && !this.retryTimer) this.retryTimer = setTimeout(() => { this.retryTimer = null; this.queueProjection(); }, 300);
        }
      }
      if (![...afterImages.keys()].some(key => this.failedImages.has(key))) this.imageNotice(null);
      this.projectedVersion = version; this.projectedEpoch = epoch; this.binding.setViewRevision(version, epoch);
    } catch (error) { if (!this.disposed) { console.warn('[office] native projection failed', error); this.notice('编辑器暂时无法更新，请先保留草稿，再刷新页面重试。'); } }
    finally { this.depth--; this.projecting = false; this.container.inert = this.accessBlocked; if (!this.disposed) this.onState(); if (this.dirty) this.queueProjection(); }
  }
  private async renderReady() {
    if (this.api.getCurrentLifecycleStage() < LifecycleStages.Steady) await new Promise<void>((resolve, reject) => {
      let subscription: { dispose(): void } | undefined;
      const finish = () => { clearTimeout(timer); subscription?.dispose(); this.finishRenderWait = null; resolve(); };
      const timer = setTimeout(() => { subscription?.dispose(); this.finishRenderWait = null; reject(new Error('Editor lifecycle timed out')); }, 10000);
      subscription = this.api.addEvent(this.api.Event.LifeCycleChanged, ({ stage }) => { if (stage >= LifecycleStages.Steady) finish(); });
      this.finishRenderWait = finish; if (this.api.getCurrentLifecycleStage() >= LifecycleStages.Steady) finish();
    });
    await new Promise<void>(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve())));
  }
  private async projectImage(sheet: FWorksheet, image: OfficeImage, model: NormalizedSheet, key: string) {
    const url = new URL(image.url, window.location.href);
    if (url.origin !== window.location.origin || !url.pathname.startsWith('/poc/api/documents/')) throw new Error('图片地址必须来自当前文件服务。');
    const row = model.rows.indexOf(image.rowId); const col = model.columns.indexOf(image.colId);
    if (image.kind === 'cell') { if (!await sheet.getRange(row, col).insertCellImageAsync(url.href)) throw new Error('单元格图片未能加载。'); }
    else {
      const old = this.nativeImages.get(key); if (old) sheet.deleteImages([old]);
      const value = await sheet.newOverGridImage().setSource(url.href, this.api.Enum.ImageSourceType.URL).setAnchorType(SheetDrawingAnchorType.Position)
        .setRow(row).setColumn(col).setWidth(image.width).setHeight(image.height).setRowOffset(image.offsetY).setColumnOffset(image.offsetX).buildAsync();
      if (this.disposed) return; sheet.insertImages([value]); const native = sheet.getImageById(value.drawingId);
      if (!native) throw new Error('浮动图片未能创建。'); this.nativeImages.set(key, native);
    }
  }
  dispose() {
    this.disposed = true; this.finishRenderWait?.(); if (this.retryTimer) clearTimeout(this.retryTimer); if (this.captureFrame !== null) cancelAnimationFrame(this.captureFrame);
    this.binding.doc.off('afterTransaction', this.queueProjection);
    for (const event of ['stack-item-added', 'stack-item-popped', 'stack-cleared', 'stack-item-updated'] as const) this.binding.undo.off(event, this.updateUndoState);
    window.removeEventListener('keydown', this.onKeyDown, true); for (const disposable of this.disposables) disposable.dispose(); this.univer.dispose();
  }
}
