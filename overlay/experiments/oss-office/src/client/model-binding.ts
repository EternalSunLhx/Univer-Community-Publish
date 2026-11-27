import * as Y from 'yjs';
import {
  cellImageId, cellKey, documentTypes, getSheet, LIMITS, listSheets, modelValueEqual, patchDocument, PRIMARY_SHEET_ID, readDocument,
  splitCellKey, validateDocument, visibleImages, type CellData, type NormalizedDoc, type OfficeImage,
} from '../shared/model.js';
import { joinPluginResources, splitPluginResources } from '../shared/plugin-resources.js';

export const LOCAL_ORIGIN = Symbol('local-editor');

/** A local edit keeps the revision of the actual native view, including while offline. */
export class LocalEditOrigin {
  constructor(readonly epoch: number, readonly baseVersion?: string, readonly operationId?: string) {}
}

export interface AtomicCommit {
  operationId: string;
  baseVersion: string;
  update: Uint8Array;
  reason?: string;
  captureHistory?: boolean;
}
export interface BindingOptions {
  committer?: (operation: AtomicCommit) => Promise<void>;
  getVersion?: () => string;
  getEpoch?: () => number;
}
export interface WorkbookRevision { baseVersion: string; epoch: number; reason?: string; captureHistory?: boolean }

const FORMULA_FIELDS = ['f', 'si', 'ft', 'fd', 'ref', 'xf'] as const;
const GRID_MAPS = ['cells', 'images', 'rowHeights', 'columnWidths', 'rowHidden', 'columnHidden'] as const;
const GRID_SCALARS = ['rows', 'columns', 'merges', 'protectedRowId', 'protectedColId', 'freeze', 'hidden'] as const;

/** Position-dependent and cross-range operations must use a versioned server transaction. */
export function requiresAtomicChange(base: NormalizedDoc, next: NormalizedDoc): boolean {
  const ids = listSheets(base).map(item => item.id), nextIds = listSheets(next).map(item => item.id);
  if (!modelValueEqual(ids, nextIds) || base.name !== next.name) return true;
  let changedCells = 0;
  for (const id of ids) {
    const before = getSheet(base, id), after = getSheet(next, id);
    if (before.name !== after.name || GRID_SCALARS.some(key => !modelValueEqual(before[key], after[key]))
      || !modelValueEqual(before.rowHidden, after.rowHidden) || !modelValueEqual(before.columnHidden, after.columnHidden)) return true;
    for (const key of new Set([...Object.keys(before.cells), ...Object.keys(after.cells)])) {
      if (modelValueEqual(before.cells[key], after.cells[key])) continue;
      changedCells++;
      if (FORMULA_FIELDS.some(field => !modelValueEqual(before.cells[key]?.[field], after.cells[key]?.[field]))) return true;
    }
  }
  if (changedCells > 1) return true;
  const beforeResources = splitPluginResources(base.resources ?? []), afterResources = splitPluginResources(next.resources ?? []);
  return [...new Set([...Object.keys(beforeResources), ...Object.keys(afterResources)])].some(key => {
    const entry = afterResources[key] ?? beforeResources[key];
    return Boolean(entry) && !modelValueEqual(beforeResources[key], afterResources[key]);
  });
}

interface FieldChange { path: string[]; before: unknown; after: unknown; strict: boolean }
interface HistorySide {
  formulas: Record<string, Record<string, Partial<CellData>>>;
  resources: ReturnType<typeof splitPluginResources>;
  removedAxisContents: Record<string, { cells: Record<string, CellData>; images: Record<string, OfficeImage> }>;
}
interface PositionHistory { before: HistorySide; after: HistorySide }

function formulaContext(model: NormalizedDoc): HistorySide['formulas'] {
  const result: HistorySide['formulas'] = {};
  for (const { id, sheet } of listSheets(model)) {
    const rows = new Set(sheet.rows), columns = new Set(sheet.columns);
    result[id] = {};
    for (const [key, cell] of Object.entries(sheet.cells)) {
      const [row, column] = splitCellKey(key);
      if (!rows.has(row) || !columns.has(column)) continue;
      const formula = Object.fromEntries(FORMULA_FIELDS.filter(field => cell[field] != null).map(field => [field, cell[field]]));
      if (Object.keys(formula).length) result[id]![key] = formula;
    }
  }
  return result;
}

function positionHistory(before: NormalizedDoc, after: NormalizedDoc): PositionHistory | undefined {
  const topology = (model: NormalizedDoc) => listSheets(model).map(({ id, sheet }) => ({
    id, name: sheet.name, rows: sheet.rows, columns: sheet.columns, merges: sheet.merges,
  }));
  if (modelValueEqual(topology(before), topology(after))) return;
  const affected = new Map<string, { rows: Set<string>; columns: Set<string> }>();
  for (const { id, sheet } of listSheets(before)) {
    if (id !== PRIMARY_SHEET_ID && !after.extraSheets?.[id]) continue;
    const next = getSheet(after, id);
    affected.set(id, {
      rows: new Set([...sheet.rows.filter(key => !next.rows.includes(key)), ...next.rows.filter(key => !sheet.rows.includes(key))]),
      columns: new Set([...sheet.columns.filter(key => !next.columns.includes(key)), ...next.columns.filter(key => !sheet.columns.includes(key))]),
    });
  }
  const side = (model: NormalizedDoc): HistorySide => {
    const removedAxisContents: HistorySide['removedAxisContents'] = {};
    for (const { id, sheet } of listSheets(model)) {
      const rows = new Set(sheet.rows), columns = new Set(sheet.columns), axes = affected.get(id);
      const contents = { cells: {} as Record<string, CellData>, images: {} as Record<string, OfficeImage> };
      for (const [key, cell] of Object.entries(sheet.cells)) {
        const [row, column] = splitCellKey(key);
        if (!rows.has(row) || !columns.has(column)) continue;
        if (axes && (axes.rows.has(row) || axes.columns.has(column))) contents.cells[key] = structuredClone(cell);
      }
      if (axes) {
        for (const image of visibleImages(sheet)) if (axes.rows.has(image.rowId) || axes.columns.has(image.colId)) {
          contents.images[image.id] = structuredClone(image);
        }
        removedAxisContents[id] = contents;
      }
    }
    return { formulas: formulaContext(model), resources: splitPluginResources(model.resources ?? []), removedAxisContents };
  };
  return { before: side(before), after: side(after) };
}

function assertPositionHistory(current: NormalizedDoc, next: NormalizedDoc, expected: HistorySide): void {
  if (!modelValueEqual(formulaContext(current), expected.formulas)
    || !modelValueEqual(splitPluginResources(current.resources ?? []), expected.resources)) {
    throw new Error('文档中的公式或规则已被其他用户修改，请刷新后再撤销或重做结构操作。');
  }
  for (const { id, sheet } of listSheets(current)) {
    if (id !== PRIMARY_SHEET_ID && !next.extraSheets?.[id]) continue; // Whole-sheet records already have a strict content comparison.
    const after = getSheet(next, id), rows = new Set(sheet.rows), columns = new Set(sheet.columns);
    const removedRows = new Set(sheet.rows.filter(key => !after.rows.includes(key)));
    const removedColumns = new Set(sheet.columns.filter(key => !after.columns.includes(key)));
    if (!removedRows.size && !removedColumns.size) continue;
    const content = expected.removedAxisContents[id];
    for (const [key, cell] of Object.entries(sheet.cells)) {
      const [row, column] = splitCellKey(key);
      if (!rows.has(row) || !columns.has(column) || !Object.keys(cell).length
        || !removedRows.has(row) && !removedColumns.has(column)) continue;
      if (!modelValueEqual(cell, content?.cells[key])) throw new Error('将移除的行列中已有其他用户的新内容，本次撤销或重做未执行。');
    }
    for (const image of visibleImages(sheet)) {
      if ((removedRows.has(image.rowId) || removedColumns.has(image.colId))
        && !modelValueEqual(image, content?.images[image.id])) throw new Error('将移除的行列中已有其他用户的新图片，本次撤销或重做未执行。');
    }
  }
}

function historyDelta(before: NormalizedDoc, after: NormalizedDoc): FieldChange[] {
  const result: FieldChange[] = [];
  const add = (path: string[], left: unknown, right: unknown, strict = false) => {
    if (!modelValueEqual(left, right)) result.push({ path, before: structuredClone(left), after: structuredClone(right), strict });
  };
  const grid = (prefix: string[], left: ReturnType<typeof getSheet>, right: ReturnType<typeof getSheet>) => {
    for (const key of GRID_SCALARS) add([...prefix, key], left[key], right[key], ['rows', 'columns', 'merges', 'protectedRowId', 'protectedColId'].includes(key));
    for (const map of GRID_MAPS) for (const key of new Set([...Object.keys(left[map] ?? {}), ...Object.keys(right[map] ?? {})])) {
      add([...prefix, map, key], (left[map] as Record<string, unknown> | undefined)?.[key], (right[map] as Record<string, unknown> | undefined)?.[key]);
    }
  };
  grid([], getSheet(before), getSheet(after));
  add(['sheetName'], getSheet(before).name, getSheet(after).name);
  add(['sheetOrder'], listSheets(before).map(item => item.id), listSheets(after).map(item => item.id), true);
  for (const id of new Set([...Object.keys(before.extraSheets ?? {}), ...Object.keys(after.extraSheets ?? {})])) {
    const left = before.extraSheets?.[id], right = after.extraSheets?.[id];
    if (!left || !right) add(['extraSheets', id], left, right, true);
    else { grid(['extraSheets', id], left, right); add(['extraSheets', id, 'name'], left.name, right.name); }
  }
  const left = splitPluginResources(before.resources ?? []), right = splitPluginResources(after.resources ?? []);
  for (const key of new Set([...Object.keys(left), ...Object.keys(right)])) add(['resourceEntities', key], left[key], right[key]);
  return result;
}

function replayDelta(current: NormalizedDoc, delta: FieldChange[], operation: 'undo' | 'redo'): NormalizedDoc {
  const next = structuredClone(current);
  const entities = splitPluginResources(current.resources ?? []);
  const target = { ...next, resourceEntities: entities } as unknown as Record<string, unknown>;
  for (const change of delta) {
    let owner = target;
    for (const key of change.path.slice(0, -1)) {
      if (!owner[key]) owner[key] = {};
      owner = owner[key] as Record<string, unknown>;
    }
    const key = change.path.at(-1)!;
    const expected = operation === 'undo' ? change.after : change.before;
    const desired = operation === 'undo' ? change.before : change.after;
    if (!modelValueEqual(owner[key], expected)) {
      if (change.strict) throw new Error('文档结构已被其他用户修改，请刷新后再撤销或重做。');
      continue; // A later remote map edit wins, matching selective Yjs undo semantics.
    }
    if (desired === undefined) delete owner[key]; else owner[key] = structuredClone(desired);
  }
  delete target.resourceEntities;
  const output = target as unknown as NormalizedDoc;
  const resources = joinPluginResources(entities);
  if (resources.length) output.resources = resources; else delete output.resources;
  validateDocument(output);
  return output;
}

interface SharedBinding {
  undo: Y.UndoManager;
  options: BindingOptions;
  version: string;
  epoch: number;
  replaying: boolean;
  baseline: string;
  before?: NormalizedDoc;
  bindings: Map<string, ModelBinding>;
}

/** The CRDT owns content. Univer is a projection addressed through stable identities. */
export class ModelBinding {
  private readonly shared: SharedBinding;
  get types() { return documentTypes(this.doc, this.sheetId); }
  get undo() { return this.shared.undo; }
  get version() { return this.shared.version; }
  get epoch() { return this.shared.epoch; }

  constructor(readonly doc: Y.Doc, private readonly canEdit: () => boolean, options: BindingOptions = {},
    readonly sheetId = PRIMARY_SHEET_ID, shared?: SharedBinding) {
    if (shared) { this.shared = shared; shared.bindings.set(sheetId, this); return; }
    const types = documentTypes(doc);
    const undo = new Y.UndoManager([
      types.cells, types.images, types.rows, types.columns, types.merges, types.rowHeights, types.columnWidths,
      types.rowHidden, types.columnHidden, doc.getMap('sheetMeta'), doc.getMap('workbookInfo'),
      doc.getMap('worksheets'), doc.getMap('pluginEntities'),
    ], { trackedOrigins: new Set([LOCAL_ORIGIN, LocalEditOrigin]), captureTimeout: 0,
      captureTransaction: () => !this.shared?.replaying });
    this.shared = { undo, options, version: options.getVersion?.() ?? '', epoch: options.getEpoch?.() ?? 0,
      replaying: false, baseline: this.baselineIdentity(), bindings: new Map([[sheetId, this]]) };
    doc.on('beforeTransaction', this.beforeTransaction);
    doc.on('afterTransaction', this.onTransaction);
    undo.on('stack-item-added', this.onHistoryAdded);
  }

  forSheet(id: string) {
    getSheet(readDocument(this.doc), id);
    return this.shared.bindings.get(id) ?? new ModelBinding(this.doc, this.canEdit, this.shared.options, id, this.shared);
  }

  setViewRevision(version: string, epoch: number) { this.shared.version = version; this.shared.epoch = epoch; }

  private localOrigin() { return new LocalEditOrigin(this.epoch, this.version || undefined); }

  private baselineIdentity() { return `${this.types.meta.get('protectedRowId') ?? ''}:${this.types.meta.get('protectedColId') ?? ''}`; }

  private beforeTransaction = (transaction: Y.Transaction) => {
    if (transaction.origin instanceof LocalEditOrigin || transaction.origin === LOCAL_ORIGIN || transaction.origin === this.undo) {
      this.shared.before = readDocument(this.doc);
    }
  };

  private onHistoryAdded = ({ stackItem }: { stackItem: Y.UndoManager['undoStack'][number] }) => {
    if (this.shared.before) {
      const after = readDocument(this.doc);
      stackItem.meta.set('office-model-delta', historyDelta(this.shared.before, after));
      const context = positionHistory(this.shared.before, after);
      if (context) stackItem.meta.set('office-position-context', context);
    }
  };

  private onTransaction = (transaction: Y.Transaction) => {
    const next = this.baselineIdentity();
    if (next !== this.shared.baseline) {
      if (!(transaction.origin instanceof LocalEditOrigin) && !this.shared.replaying) this.undo.clear();
      this.shared.baseline = next;
    }
    this.shared.before = undefined;
  };

  private assertEditable() {
    if (!this.canEdit()) throw new Error('当前文档只读，或登录会话已失效。');
  }

  private assertCell(rowId: string, colId: string) {
    if (!this.types.rows.toArray().includes(rowId) || !this.types.columns.toArray().includes(colId)) {
      throw new Error('此行或列已被删除，编辑未提交。');
    }
  }

  private assertFormulaUnchanged(key: string, next: CellData) {
    if (FORMULA_FIELDS.some(field => !modelValueEqual(this.types.cells.get(key)?.[field], next[field]))) {
      throw new Error('公式变更须通过工作表版本事务提交。');
    }
    if (next.imageId && next.imageId !== this.types.cells.get(key)?.imageId) {
      throw new Error('单元格图片请使用图片工具插入。');
    }
  }

  setCell(rowId: string, colId: string, value: CellData) {
    this.assertEditable();
    this.assertCell(rowId, colId);
    const key = cellKey(rowId, colId);
    this.assertFormulaUnchanged(key, value);
    this.doc.transact(() => {
      this.types.cells.set(key, value);
      const imageId = cellImageId(rowId, colId);
      if (!value.imageId && this.types.images.has(imageId)) this.types.images.delete(imageId);
    }, this.localOrigin());
  }

  setCells(values: { rowId: string; colId: string; value: CellData }[]) {
    this.assertEditable();
    for (const { rowId, colId, value } of values) {
      this.assertCell(rowId, colId);
      this.assertFormulaUnchanged(cellKey(rowId, colId), value);
    }
    this.doc.transact(() => {
      for (const { rowId, colId, value } of values) {
        this.types.cells.set(cellKey(rowId, colId), value);
        if (!value.imageId) this.types.images.delete(cellImageId(rowId, colId));
      }
    }, this.localOrigin());
  }

  setStyle(rowId: string, colId: string, style: NonNullable<CellData['s']>) {
    this.assertEditable();
    this.assertCell(rowId, colId);
    const key = cellKey(rowId, colId);
    this.doc.transact(() => this.types.cells.set(key, { ...this.types.cells.get(key), s: style }), this.localOrigin());
  }

  putImage(image: OfficeImage) {
    this.assertEditable();
    this.assertCell(image.rowId, image.colId);
    if (image.kind === 'cell') this.assertFormulaUnchanged(cellKey(image.rowId, image.colId), {});
    if (this.types.images.size >= LIMITS.images && !this.types.images.has(image.id)) {
      throw new Error(`每个文件最多保存 ${LIMITS.images} 张图片。`);
    }
    this.doc.transact(() => {
      if (image.kind === 'cell') {
        const id = cellImageId(image.rowId, image.colId);
        const previous = this.types.cells.get(cellKey(image.rowId, image.colId));
        this.types.cells.set(cellKey(image.rowId, image.colId), { imageId: id, ...(previous?.s ? { s: previous.s } : {}) });
        this.types.images.set(id, { ...image, id });
      } else {
        this.types.images.set(image.id, image);
      }
    }, this.localOrigin());
  }

  deleteImage(id: string) {
    this.assertEditable();
    const image = this.types.images.get(id);
    if (!image) return;
    this.doc.transact(() => {
      this.types.images.delete(id);
      const key = cellKey(image.rowId, image.colId);
      const cell = this.types.cells.get(key);
      if (cell?.imageId === id) this.types.cells.set(key, cell.s ? { s: cell.s } : {});
    }, this.localOrigin());
  }

  structureDisabledReason(): string | null {
    if (!this.shared.options.committer) return '此操作需要在线工作表版本事务。';
    if (this.dimensionDisabledReason()) return '此文件含特殊定位的 Excel 图片，暂不支持增删行列。';
    return null;
  }

  dimensionDisabledReason(): string | null {
    return visibleImages(getSheet(readDocument(this.doc), this.sheetId)).some((image) => image.kind === 'floating'
      && image.anchorMode && image.anchorMode !== 'oneCell')
      ? '此文件含特殊定位的 Excel 图片，暂不支持修改行高或列宽。' : null;
  }

  setDimensions(axis: 'rowHeights' | 'columnWidths', values: Record<string, number>) {
    this.assertEditable();
    const reason = this.dimensionDisabledReason();
    if (reason) throw new Error(reason);
    const active = new Set((axis === 'rowHeights' ? this.types.rows : this.types.columns).toArray());
    this.doc.transact(() => {
      for (const [id, value] of Object.entries(values)) {
        if (active.has(id) && Number.isFinite(value) && value > 0 && value <= 4096) this.types[axis].set(id, value);
      }
    }, this.localOrigin());
  }

  insert(axis: 'rows' | 'columns', index: number, createId: () => string) {
    return this.insertMany(axis, index, 1, createId);
  }

  insertMany(axis: 'rows' | 'columns', index: number, count: number, createId: () => string) {
    this.assertEditable();
    const reason = this.structureDisabledReason();
    if (reason) throw new Error(reason);
    const sequence = this.types[axis];
    const limit = axis === 'rows' ? LIMITS.rows : LIMITS.columns;
    if (!Number.isInteger(index) || index < 0 || index > sequence.length || !Number.isInteger(count) || count < 1 || sequence.length + count > limit) {
      throw new Error('行列位置无效，或已达到数量上限。');
    }
    const base = readDocument(this.doc), next = structuredClone(base);
    getSheet(next, this.sheetId)[axis].splice(index, 0, ...Array.from({ length: count }, createId));
    return this.applyWorkbook(next, base, { baseVersion: this.version, epoch: this.epoch, reason: 'insert' });
  }

  remove(axis: 'rows' | 'columns', index: number) {
    return this.removeMany(axis, index, 1);
  }

  removeMany(axis: 'rows' | 'columns', index: number, count: number) {
    this.assertEditable();
    const reason = this.structureDisabledReason();
    if (reason) throw new Error(reason);
    const sequence = this.types[axis];
    const protectedId = this.types.meta.get(axis === 'rows' ? 'protectedRowId' : 'protectedColId');
    if (!Number.isInteger(index) || !Number.isInteger(count) || count < 1 || index < 0 || index + count > sequence.length
      || sequence.toArray().slice(index, index + count).includes(protectedId as string)) {
      throw new Error('此选区包含保留的首行或首列，暂不可删除；可删除其他行列。');
    }
    const base = readDocument(this.doc), next = structuredClone(base);
    getSheet(next, this.sheetId)[axis].splice(index, count);
    return this.applyWorkbook(next, base, { baseVersion: this.version, epoch: this.epoch, reason: 'delete' });
  }

  /** A native command's complete canonical snapshot is committed against its original revision. */
  async applyWorkbook(next: NormalizedDoc, base: NormalizedDoc, revision: WorkbookRevision): Promise<void> {
    this.assertEditable();
    if (this.shared.options.getEpoch && revision.epoch !== this.shared.options.getEpoch()) {
      throw new Error('工作表视图已被其他用户修改，本次操作尚未保存，请重试。');
    }
    validateDocument(next);
    if (!Number.isSafeInteger(revision.epoch) || revision.epoch < 0) throw new Error('Invalid worksheet generation');
    if (requiresAtomicChange(base, next) || revision.captureHistory === false) {
      const committer = this.shared.options.committer;
      if (!committer || !revision.baseVersion) throw new Error('此操作需要在线工作表版本事务。');
      const candidate = new Y.Doc();
      try {
        Y.applyUpdate(candidate, Y.encodeStateAsUpdate(this.doc));
        const vector = Y.encodeStateVector(candidate);
        candidate.transact(() => patchDocument(candidate, next, base));
        validateDocument(readDocument(candidate));
        // The server and RoomSync own applying the committed response. No optimistic structural mutation.
        await committer({ operationId: crypto.randomUUID(), baseVersion: revision.baseVersion,
          update: Y.encodeStateAsUpdate(candidate, vector), reason: revision.reason,
          ...(revision.captureHistory === false ? { captureHistory: false } : {}) });
      } finally { candidate.destroy(); }
    } else {
      const origin = new LocalEditOrigin(revision.epoch, revision.baseVersion || undefined);
      this.doc.transact(() => patchDocument(this.doc, next, base), origin);
    }
  }

  /** Selective model deltas are sparse; no whole-workbook rollback can erase a remote map edit. */
  private async replayHistory(operation: 'undo' | 'redo'): Promise<void> {
    this.assertEditable();
    if (this.shared.replaying) throw new Error('正在提交撤销或重做，请稍候。');
    const source = operation === 'undo' ? this.undo.undoStack : this.undo.redoStack;
    const target = operation === 'undo' ? this.undo.redoStack : this.undo.undoStack;
    const stackItem = source.at(-1);
    if (!stackItem) return;
    const delta = stackItem.meta.get('office-model-delta') as FieldChange[] | undefined;
    if (!delta) throw new Error('此撤销记录已过期，请刷新文档。');
    const current = readDocument(this.doc), next = replayDelta(current, delta, operation);
    const context = stackItem.meta.get('office-position-context') as PositionHistory | undefined;
    if (context) assertPositionHistory(current, next, context[operation === 'undo' ? 'after' : 'before']);
    this.shared.replaying = true;
    try {
      await this.applyWorkbook(next, current, { baseVersion: this.shared.options.getVersion?.() ?? this.version,
        epoch: this.epoch, reason: operation, captureHistory: false });
      const currentSource = operation === 'undo' ? this.undo.undoStack : this.undo.redoStack;
      const currentTarget = operation === 'undo' ? this.undo.redoStack : this.undo.undoStack;
      if (currentSource !== source || currentTarget !== target || source.at(-1) !== stackItem) return;
      source.pop(); target.push(stackItem);
      this.undo.emit('stack-item-popped', [{ stackItem, origin: this.undo, type: operation, changedParentTypes: new Map() }, this.undo]);
    } finally { this.shared.replaying = false; }
  }

  undoLast() { return this.replayHistory('undo'); }
  redoLast() { return this.replayHistory('redo'); }

  dispose() {
    if (this.shared.bindings.get(PRIMARY_SHEET_ID) !== this) { this.shared.bindings.delete(this.sheetId); return; }
    this.doc.off('beforeTransaction', this.beforeTransaction);
    this.doc.off('afterTransaction', this.onTransaction);
    this.undo.off('stack-item-added', this.onHistoryAdded);
    this.undo.destroy(); this.shared.bindings.clear();
  }
}

export interface SequenceEdit { kind: 'insert' | 'delete'; index: number; count: number }

/** Preserve surviving identities instead of replacing whole workbooks after every edit. */
export function sequenceEdits(previous: string[], next: string[]): SequenceEdit[] {
  const working = [...previous];
  const nextIds = new Set(next);
  const edits: SequenceEdit[] = [];
  for (let index = working.length - 1; index >= 0; index--) {
    if (!nextIds.has(working[index]!)) {
      edits.push({ kind: 'delete', index, count: 1 });
      working.splice(index, 1);
    }
  }
  for (let index = 0; index < next.length; index++) {
    if (working[index] === next[index]) continue;
    if (working.includes(next[index]!)) throw new Error('暂不支持行列拖移或重新排序。');
    edits.push({ kind: 'insert', index, count: 1 });
    working.splice(index, 0, next[index]!);
  }
  return edits;
}
