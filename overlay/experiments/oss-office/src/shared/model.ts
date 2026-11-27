import type { ICellData, IStyleData, IWorkbookData, IWorksheetData } from '@univerjs/core';
import * as Y from 'yjs';
import { joinPluginResources, RESOURCE_NAMES, splitPluginResources } from './plugin-resources.js';

export const SCHEMA_VERSION = 1;
export const DEFAULT_ROWS = 100;
export const DEFAULT_COLUMNS = 26;
export const LIMITS = { rows: 1000, columns: 100, cells: 50_000, images: 100, sheets: 20 } as const;
export const PRIMARY_SHEET_ID = 'sheet-1';

/** Inline styles avoid references to a client-local Univer style table. */
export type CellData = Pick<ICellData, 'v' | 't' | 'f' | 'si' | 'ft' | 'fd' | 'ref' | 'xf' | 'p'> & { s?: IStyleData; imageId?: string };

export interface OfficeImage {
  id: string;
  kind: 'cell' | 'floating';
  assetId: string;
  url: string;
  rowId: string;
  colId: string;
  width: number;
  height: number;
  offsetX: number;
  offsetY: number;
  altText?: string;
  anchorMode?: 'oneCell' | 'twoCell' | 'absolute';
}

export interface MergeRange {
  startRowId: string;
  endRowId: string;
  startColId: string;
  endColId: string;
}

export interface SheetGrid {
  rows: string[];
  columns: string[];
  cells: Record<string, CellData>;
  images: Record<string, OfficeImage>;
  merges: MergeRange[];
  rowHeights: Record<string, number>;
  columnWidths: Record<string, number>;
  protectedRowId: string;
  protectedColId: string;
  freeze?: IWorksheetData['freeze'];
  hidden?: 0 | 1 | 2;
  rowHidden?: Record<string, boolean>;
  columnHidden?: Record<string, boolean>;
}

export interface NormalizedSheet extends SheetGrid { name: string }

/** The primary grid keeps its original root types so existing documents remain readable. */
export interface NormalizedDoc extends SheetGrid {
  schemaVersion: 1;
  name: string;
  sheetName?: string;
  sheetOrder?: string[];
  extraSheets?: Record<string, NormalizedSheet>;
  resources?: NonNullable<IWorkbookData['resources']>;
  /** Server-controlled topology generation. Client patches must never change it. */
  structureEpoch?: number;
}

export function getSheet(model: NormalizedDoc, id = PRIMARY_SHEET_ID): NormalizedSheet {
  if (id !== PRIMARY_SHEET_ID) {
    const sheet = model.extraSheets?.[id];
    if (!sheet) throw new Error('The worksheet no longer exists.');
    return sheet;
  }
  const { schemaVersion: _schema, name: _name, sheetName, sheetOrder: _order, extraSheets: _extra, resources: _resources, structureEpoch: _epoch, ...grid } = model;
  return { ...grid, name: sheetName ?? '工作表1' };
}

export function listSheets(model: NormalizedDoc): { id: string; sheet: NormalizedSheet }[] {
  const ids = [PRIMARY_SHEET_ID, ...Object.keys(model.extraSheets ?? {})];
  const order = model.sheetOrder ?? ids;
  return order.map(id => ({ id, sheet: getSheet(model, id) }));
}

export function composeDocument(sheets: { id: string; sheet: NormalizedSheet }[], name: string,
  resources: NonNullable<IWorkbookData['resources']> = []): NormalizedDoc {
  const primary = sheets.find(item => item.id === PRIMARY_SHEET_ID);
  if (!primary) throw new Error('The primary worksheet is required.');
  const { name: sheetName, ...grid } = primary.sheet;
  return { schemaVersion: 1, name, ...grid, sheetName, sheetOrder: sheets.map(item => item.id),
    extraSheets: Object.fromEntries(sheets.filter(item => item.id !== PRIMARY_SHEET_ID).map(item => [item.id, item.sheet])), resources };
}

export function cellKey(rowId: string, colId: string): string {
  return `${rowId}:${colId}`;
}

export function cellImageId(rowId: string, colId: string): string {
  return `cell:${rowId}:${colId}`;
}

/** A cell's atomic value chooses between its text/formula and its image. */
export function visibleImages(model: SheetGrid): OfficeImage[] {
  const rows = new Set(model.rows);
  const columns = new Set(model.columns);
  return Object.values(model.images).filter((image) => rows.has(image.rowId) && columns.has(image.colId)
    && (image.kind === 'floating' || model.cells[cellKey(image.rowId, image.colId)]?.imageId === image.id));
}

export function splitCellKey(key: string): [string, string] {
  const separator = key.indexOf(':');
  if (separator < 1 || separator === key.length - 1) throw new Error('Invalid cell key');
  return [key.slice(0, separator), key.slice(separator + 1)];
}

export function documentTypes(doc: Y.Doc, sheetId = PRIMARY_SHEET_ID) {
  const nested = sheetId === PRIMARY_SHEET_ID ? undefined : doc.getMap<Y.Map<unknown>>('worksheets').get(sheetId);
  if (sheetId !== PRIMARY_SHEET_ID && !nested) throw new Error('The worksheet no longer exists.');
  const map = <T>(name: string) => (nested ? nested.get(name) : doc.getMap<T>(name)) as Y.Map<T>;
  const array = <T>(name: string) => (nested ? nested.get(name) : doc.getArray<T>(name)) as Y.Array<T>;
  return {
    meta: map<unknown>('meta'), rows: array<string>('rows'), columns: array<string>('columns'),
    cells: map<CellData>('cells'), images: map<OfficeImage>('images'), merges: array<MergeRange>('merges'),
    rowHeights: map<number>('rowHeights'), columnWidths: map<number>('columnWidths'),
    rowHidden: map<boolean>('rowHidden'), columnHidden: map<boolean>('columnHidden'),
  };
}

/** Editable sheet metadata is separate from immutable document identity and server epochs. */
export function sheetMetadata(doc: Y.Doc, id = PRIMARY_SHEET_ID, create = false): Y.Map<unknown> | undefined {
  const root = doc.getMap<Y.Map<unknown>>('sheetMeta');
  let value = root.get(id);
  if (!value && create) { value = new Y.Map(); root.set(id, value); }
  return value;
}

function createSheetTypes(doc: Y.Doc, id: string) {
  if (id !== PRIMARY_SHEET_ID && !doc.getMap('worksheets').has(id)) {
    const nested = new Y.Map<unknown>();
    for (const key of ['meta', 'cells', 'images', 'rowHeights', 'columnWidths', 'rowHidden', 'columnHidden']) nested.set(key, new Y.Map());
    for (const key of ['rows', 'columns', 'merges']) nested.set(key, new Y.Array());
    doc.getMap<Y.Map<unknown>>('worksheets').set(id, nested);
  }
  return documentTypes(doc, id);
}

function readGrid(doc: Y.Doc, id: string): SheetGrid {
  const types = documentTypes(doc, id);
  const metadata = sheetMetadata(doc, id) ?? types.meta;
  const freeze = metadata.get('freeze') as SheetGrid['freeze'];
  const hidden = metadata.get('hidden') as SheetGrid['hidden'];
  return {
    rows: types.rows.toArray(), columns: types.columns.toArray(),
    cells: structuredClone(Object.fromEntries(types.cells.entries())),
    images: structuredClone(Object.fromEntries(types.images.entries())), merges: structuredClone(types.merges.toArray()),
    rowHeights: Object.fromEntries(types.rowHeights.entries()), columnWidths: Object.fromEntries(types.columnWidths.entries()),
    protectedRowId: String(types.meta.get('protectedRowId') ?? ''), protectedColId: String(types.meta.get('protectedColId') ?? ''),
    ...(freeze ? { freeze: structuredClone(freeze) } : {}), ...(hidden !== undefined ? { hidden } : {}),
    ...(types.rowHidden.size ? { rowHidden: Object.fromEntries(types.rowHidden) } : {}),
    ...(types.columnHidden.size ? { columnHidden: Object.fromEntries(types.columnHidden) } : {}),
  };
}

/** Only the server initializes a new room; clients must wait for its first sync. */
export function initializeDocument(doc: Y.Doc, name: string, createId: () => string): void {
  const types = documentTypes(doc);
  if (types.meta.has('schemaVersion')) return;
  doc.transact(() => {
    const rows = Array.from({ length: DEFAULT_ROWS }, createId);
    const columns = Array.from({ length: DEFAULT_COLUMNS }, createId);
    types.meta.set('schemaVersion', SCHEMA_VERSION);
    types.meta.set('name', name);
    types.meta.set('protectedRowId', rows[0]);
    types.meta.set('protectedColId', columns[0]);
    types.rows.insert(0, rows);
    types.columns.insert(0, columns);
  }, 'server-initialize');
}

export function readDocument(doc: Y.Doc): NormalizedDoc {
  const types = documentTypes(doc);
  const sheetName = (sheetMetadata(doc)?.get('name') ?? types.meta.get('sheetName')) as string | undefined;
  const sheetOrder = (doc.getMap('workbookInfo').get('sheetOrder') ?? types.meta.get('sheetOrder')) as string[] | undefined;
  const structureEpoch = types.meta.get('structureEpoch') as number | undefined;
  const extraSheets = Object.fromEntries([...doc.getMap<Y.Map<unknown>>('worksheets').keys()].map(id =>
    [id, { ...readGrid(doc, id), name: String(sheetMetadata(doc, id)?.get('name') ?? documentTypes(doc, id).meta.get('sheetName') ?? '工作表') }]));
  const resources = joinPluginResources(Object.fromEntries(doc.getMap('pluginEntities')));
  return {
    schemaVersion: types.meta.get('schemaVersion') as 1,
    name: String(types.meta.get('name') ?? 'Untitled'),
    ...readGrid(doc, PRIMARY_SHEET_ID),
    ...(sheetName !== undefined ? { sheetName } : {}), ...(sheetOrder ? { sheetOrder: [...sheetOrder] } : {}),
    ...(Object.keys(extraSheets).length ? { extraSheets } : {}), ...(resources.length ? { resources } : {}),
    ...(structureEpoch ? { structureEpoch } : {}),
  };
}

export function writeDocument(doc: Y.Doc, model: NormalizedDoc, origin: unknown): void {
  validateDocument(model);
  doc.transact(() => patchDocument(doc, model, readDocument(doc)), origin);
}

/** JSON structural equality ignores object insertion order while retaining array order. */
export function modelValueEqual(a: unknown, b: unknown): boolean {
  if (a === b) return true;
  if (!a || !b || typeof a !== 'object' || typeof b !== 'object') return false;
  if (Array.isArray(a) || Array.isArray(b)) return Array.isArray(a) && Array.isArray(b)
    && a.length === b.length && a.every((value, index) => modelValueEqual(value, b[index]));
  const left = Object.keys(a), right = Object.keys(b);
  return left.length === right.length && left.every(key => Object.hasOwn(b, key)
    && modelValueEqual((a as Record<string, unknown>)[key], (b as Record<string, unknown>)[key]));
}

function patchMap<T>(target: Y.Map<T>, next: Record<string, T>, base: Record<string, T>) {
  for (const key of new Set([...Object.keys(base), ...Object.keys(next)])) {
    if (modelValueEqual(base[key], next[key])) continue;
    if (Object.hasOwn(next, key)) target.set(key, structuredClone(next[key]!)); else target.delete(key);
  }
}

function patchArray<T>(target: Y.Array<T>, next: T[], base: T[]) {
  if (modelValueEqual(next, base)) return;
  let prefix = 0, suffix = 0;
  while (prefix < base.length && prefix < next.length && modelValueEqual(base[prefix], next[prefix])) prefix++;
  while (suffix < base.length - prefix && suffix < next.length - prefix
    && modelValueEqual(base[base.length - suffix - 1], next[next.length - suffix - 1])) suffix++;
  const count = base.length - prefix - suffix;
  if (count) target.delete(prefix, count);
  const values = next.slice(prefix, next.length - suffix);
  if (values.length) target.insert(prefix, structuredClone(values));
}

function patchGrid(doc: Y.Doc, id: string, next: NormalizedSheet, base?: NormalizedSheet) {
  const target = createSheetTypes(doc, id);
  for (const key of ['protectedRowId', 'protectedColId'] as const) {
    if (!base || base[key] !== next[key]) target.meta.set(key, next[key]);
  }
  for (const key of ['rows', 'columns', 'merges'] as const) {
    // The array element types differ, but each axis is patched against the same axis.
    if (key === 'merges') patchArray(target.merges, next.merges, base?.merges ?? []);
    else patchArray(target[key], next[key], base?.[key] ?? []);
  }
  patchMap(target.cells, next.cells, base?.cells ?? {});
  patchMap(target.images, next.images, base?.images ?? {});
  for (const key of ['rowHeights', 'columnWidths'] as const) patchMap(target[key], next[key], base?.[key] ?? {});
  for (const key of ['rowHidden', 'columnHidden'] as const) patchMap(target[key], next[key] ?? {}, base?.[key] ?? {});
  const metadata = sheetMetadata(doc, id, true)!;
  patchMap(metadata, { name: next.name, ...(next.freeze ? { freeze: next.freeze } : {}),
    ...(next.hidden === undefined ? {} : { hidden: next.hidden }) }, base ? { name: base.name,
    ...(base.freeze ? { freeze: base.freeze } : {}), ...(base.hidden === undefined ? {} : { hidden: base.hidden }) } : {});
}

/** Apply only the model fields changed by an operation, preserving unrelated concurrent keys.
 * Call inside a transaction. The server-controlled structureEpoch is intentionally ignored.
 */
export function patchDocument(doc: Y.Doc, next: NormalizedDoc, base: NormalizedDoc): void {
  validateDocument(next);
  const meta = doc.getMap('meta');
  if (meta.get('schemaVersion') !== SCHEMA_VERSION) meta.set('schemaVersion', SCHEMA_VERSION);
  if (base.name !== next.name) meta.set('name', next.name);
  if (!meta.has('name')) meta.set('name', next.name);
  patchGrid(doc, PRIMARY_SHEET_ID, getSheet(next), getSheet(base));
  const worksheets = doc.getMap<Y.Map<unknown>>('worksheets');
  for (const id of new Set([...Object.keys(base.extraSheets ?? {}), ...Object.keys(next.extraSheets ?? {})])) {
    const sheet = next.extraSheets?.[id], previous = base.extraSheets?.[id];
    if (sheet) patchGrid(doc, id, sheet, previous);
    else if (previous) { worksheets.delete(id); doc.getMap('sheetMeta').delete(id); }
  }
  const nextOrder = next.sheetOrder ?? [PRIMARY_SHEET_ID, ...Object.keys(next.extraSheets ?? {})];
  const baseOrder = base.sheetOrder ?? [PRIMARY_SHEET_ID, ...Object.keys(base.extraSheets ?? {})];
  if (!modelValueEqual(nextOrder, baseOrder)) doc.getMap('workbookInfo').set('sheetOrder', [...nextOrder]);
  const resourceMap = doc.getMap<ReturnType<typeof splitPluginResources>[string]>('pluginEntities');
  patchMap(resourceMap, splitPluginResources(next.resources ?? []), splitPluginResources(base.resources ?? []));
}

export function hasFormulas(model: Pick<NormalizedDoc, 'cells'>): boolean {
  return Object.values(model.cells).some((cell) => Boolean(cell.f || cell.si));
}

const isRecord = (value: unknown): value is Record<string, unknown> => Boolean(value) && typeof value === 'object'
  && !Array.isArray(value) && [Object.prototype, null].includes(Object.getPrototypeOf(value));
const validId = (value: unknown): value is string => typeof value === 'string' && /^[\w-]{1,100}$/u.test(value);

/** Bound recursive public JSON and reject keys that could pollute reassembled resource objects. */
function checkedJson(value: unknown, maxBytes: number, label: string): void {
  let nodes = 0;
  const walk = (entry: unknown, depth: number): void => {
    if (++nodes > 250_000 || depth > 32) throw new Error(`Oversized ${label}`);
    if (entry === null || entry === undefined || typeof entry === 'boolean' || typeof entry === 'string') return;
    if (typeof entry === 'number' && Number.isFinite(entry)) return;
    if (Array.isArray(entry)) { entry.forEach(item => walk(item, depth + 1)); return; }
    if (!isRecord(entry)) throw new Error(`Invalid ${label} JSON`);
    for (const [key, child] of Object.entries(entry)) {
      if (['__proto__', 'constructor', 'prototype'].includes(key)) throw new Error(`Unsafe ${label} key`);
      walk(child, depth + 1);
    }
  };
  walk(value, 0);
  const encoded = JSON.stringify(value);
  if (encoded === undefined || new TextEncoder().encode(encoded).length > maxBytes) throw new Error(`Oversized ${label}`);
}

function safeHyperlink(value: unknown): boolean {
  if (typeof value !== 'string' || value.length > 4096 || /[\u0000-\u001f\u007f-\u009f\\]/u.test(value)) return false;
  if (value.startsWith('#')) return true;
  try { const url = new URL(value); return ['http:', 'https:', 'mailto:'].includes(url.protocol) && !url.username && !url.password; } catch { return false; }
}

function validateRichText(value: NonNullable<CellData['p']>): void {
  checkedJson(value, 256 * 1024, 'rich text');
  if (!isRecord(value) || typeof value.id !== 'string' || value.id.length > 200
    || Object.keys(value).some(key => !['id', 'rev', 'locale', 'title', 'body', 'documentStyle', 'disabled'].includes(key))
    || !isRecord(value.documentStyle) || !isRecord(value.body) || typeof value.body.dataStream !== 'string'
    || value.body.dataStream.length > 32_769
    || Object.keys(value.body).some(key => !['dataStream', 'textRuns', 'paragraphs', 'sectionBreaks', 'customRanges', 'customDecorations'].includes(key))) {
    throw new Error('Unsupported cell rich text');
  }
  const scan = (entry: unknown): void => {
    if (Array.isArray(entry)) { entry.forEach(scan); return; }
    if (!isRecord(entry)) return;
    for (const [key, child] of Object.entries(entry)) {
      if (/(?:drawing|image|attachment|asset|payload|html|script|tableSource|header|footer)/iu.test(key)) {
        throw new Error('Embedded cell rich-text assets are unsupported; use document images');
      }
      if (/^(?:url|href|src)$/iu.test(key) && !safeHyperlink(child)) throw new Error('Unsafe cell hyperlink');
      scan(child);
    }
  };
  scan(value);
  const ranges: unknown = value.body.customRanges;
  if (ranges !== undefined && !Array.isArray(ranges)) throw new Error('Invalid rich-text ranges');
  for (const range of ranges ?? []) {
    if (!isRecord(range) || typeof range.startIndex !== 'number' || typeof range.endIndex !== 'number'
      || !Number.isInteger(range.startIndex) || !Number.isInteger(range.endIndex)
      || range.startIndex < 0 || range.endIndex < range.startIndex || range.endIndex >= value.body.dataStream.length
      || typeof range.rangeId !== 'string' || range.rangeId.length > 200 || range.rangeType !== 0
      || Object.keys(range).some(key => !['startIndex', 'endIndex', 'rangeId', 'rangeType', 'wholeEntity', 'properties'].includes(key))
      || !isRecord(range.properties) || !safeHyperlink(range.properties.url)) throw new Error('Invalid rich-text range');
  }
}

function cellHasContent(cell: CellData | undefined): boolean {
  return Boolean(cell && (cell.imageId || cell.f || cell.si || cell.p?.body?.dataStream.replace(/[\r\n]/gu, '')
    || cell.v !== undefined && cell.v !== null && cell.v !== ''));
}

function validateGrid(model: SheetGrid): void {
  for (const [ids, limit] of [[model.rows, LIMITS.rows], [model.columns, LIMITS.columns]] as const) {
    if (!Array.isArray(ids) || !ids.length || ids.length > limit || new Set(ids).size !== ids.length
      || ids.some((id) => typeof id !== 'string' || !/^[\w-]{1,100}$/.test(id))) {
      throw new Error('Invalid row or column identities');
    }
  }
  if (!model.rows.includes(model.protectedRowId) || !model.columns.includes(model.protectedColId)) {
    throw new Error('The protected baseline row and column must remain');
  }
  if (!model.cells || typeof model.cells !== 'object' || Array.isArray(model.cells)
    || Object.keys(model.cells).length > LIMITS.cells) throw new Error('Too many cells');
  for (const [key, cell] of Object.entries(model.cells)) {
    splitCellKey(key);
    if (!cell || typeof cell !== 'object' || Array.isArray(cell)
      || Object.keys(cell).some((field) => !['v', 't', 'f', 'si', 'ft', 'fd', 'ref', 'xf', 'p', 's', 'imageId'].includes(field))
      || (cell.v !== undefined && cell.v !== null && !['string', 'number', 'boolean'].includes(typeof cell.v))
      || (typeof cell.v === 'number' && !Number.isFinite(cell.v))
      || (typeof cell.v === 'string' && cell.v.length > 32_767)
      || (cell.f != null && (typeof cell.f !== 'string' || cell.f.length > 8192))
      || (['si', 'ref', 'xf'] as const).some(field => cell[field] != null
        && (typeof cell[field] !== 'string' || cell[field]!.length > 8192))
      || (cell.ft != null && ![0, 1, 2, 3].includes(cell.ft)) || (cell.fd != null && ![0, 1].includes(cell.fd))
      || (cell.imageId !== undefined && (typeof cell.imageId !== 'string' || cell.imageId.length > 220
        || cell.f || cell.si || cell.p || (cell.v !== undefined && cell.v !== null && cell.v !== '')))
      || (cell.t != null && ![1, 2, 3, 4].includes(cell.t))
      || (cell.s !== undefined && (!cell.s || typeof cell.s !== 'object' || Array.isArray(cell.s)
        || JSON.stringify(cell.s).length > 8192))) throw new Error('Unsupported cell data');
    if (cell.p) validateRichText(cell.p);
    if (cell.s) checkedJson(cell.s, 8192, 'cell style');
  }
  if (!model.images || typeof model.images !== 'object' || Array.isArray(model.images)
    || Object.keys(model.images).length > LIMITS.images) throw new Error('Too many images');
  for (const [id, image] of Object.entries(model.images)) {
    if (!image || image.id !== id || !/^(?:[\w-]{1,100}|cell:[\w-]{1,100}:[\w-]{1,100})$/.test(id)
      || !['cell', 'floating'].includes(image.kind)
      || typeof image.assetId !== 'string' || !image.assetId || image.assetId.length > 200
      || typeof image.url !== 'string' || image.url.length > 2048
      || typeof image.rowId !== 'string' || typeof image.colId !== 'string'
      || (image.altText !== undefined && (typeof image.altText !== 'string' || image.altText.length > 4096))
      || (image.anchorMode !== undefined && !['oneCell', 'twoCell', 'absolute'].includes(image.anchorMode))
      || [image.width, image.height].some((size) => !Number.isFinite(size) || size <= 0 || size > 4096)
      || [image.offsetX, image.offsetY].some((offset) => !Number.isFinite(offset) || offset < 0 || offset > 4096)) {
      throw new Error('Invalid image data');
    }
    if (image.kind === 'cell' && image.id !== cellImageId(image.rowId, image.colId)) {
      throw new Error('Invalid cell image identity');
    }
  }
  for (const [key, cell] of Object.entries(model.cells)) {
    if (cell.imageId !== undefined) {
      const image = model.images[cell.imageId];
      if (!image || image.kind !== 'cell' || cellKey(image.rowId, image.colId) !== key) {
        throw new Error('Cell image does not match its atomic cell value');
      }
    }
  }
  if (!Array.isArray(model.merges) || model.merges.length > LIMITS.cells
    || model.merges.some((merge) => !model.rows.includes(merge.startRowId) || !model.rows.includes(merge.endRowId)
      || !model.columns.includes(merge.startColId) || !model.columns.includes(merge.endColId)
      || model.rows.indexOf(merge.startRowId) > model.rows.indexOf(merge.endRowId)
      || model.columns.indexOf(merge.startColId) > model.columns.indexOf(merge.endColId))) {
    throw new Error('Invalid merged cells');
  }
  const occupied = new Set<string>();
  for (const merge of model.merges) {
    const startRow = model.rows.indexOf(merge.startRowId), endRow = model.rows.indexOf(merge.endRowId);
    const startColumn = model.columns.indexOf(merge.startColId), endColumn = model.columns.indexOf(merge.endColId);
    for (let row = startRow; row <= endRow; row++) for (let column = startColumn; column <= endColumn; column++) {
      const key = cellKey(model.rows[row]!, model.columns[column]!);
      if (occupied.has(key)) throw new Error('Overlapping merged cells');
      occupied.add(key);
      if ((row !== startRow || column !== startColumn) && (cellHasContent(model.cells[key])
        || visibleImages(model).some(image => image.rowId === model.rows[row] && image.colId === model.columns[column]))) {
        throw new Error('Merged cells would hide existing cell content');
      }
    }
  }
  for (const values of [model.rowHeights, model.columnWidths]) {
    if (!values || typeof values !== 'object' || Array.isArray(values)
      || Object.keys(values).length > LIMITS.rows + LIMITS.columns
      || Object.entries(values).some(([id, size]) => !/^[\w-]{1,100}$/.test(id)
        || !Number.isFinite(size) || size <= 0 || size > 4096)) throw new Error('Invalid row or column dimensions');
  }
  for (const values of [model.rowHidden, model.columnHidden]) {
    if (values !== undefined && (!isRecord(values) || Object.keys(values).length > LIMITS.rows + LIMITS.columns
      || Object.entries(values).some(([id, hidden]) => !validId(id) || typeof hidden !== 'boolean'))) {
      throw new Error('Invalid row or column visibility');
    }
  }
  if (model.hidden !== undefined && ![0, 1, 2].includes(model.hidden)) throw new Error('Invalid worksheet visibility');
  if (model.freeze !== undefined) {
    const freeze = model.freeze;
    if (!isRecord(freeze) || Object.keys(freeze).some(key => !['xSplit', 'ySplit', 'startRow', 'startColumn'].includes(key))
      || [freeze.xSplit, freeze.ySplit, freeze.startRow, freeze.startColumn].some(value => !Number.isInteger(value) || value < -1)
      || freeze.xSplit > model.columns.length || freeze.ySplit > model.rows.length
      || freeze.startRow >= model.rows.length || freeze.startColumn >= model.columns.length) throw new Error('Invalid frozen rows or columns');
  }
}

/** Validate every sheet and bounded public plugin data before any durable commit. */
export function validateDocument(model: NormalizedDoc): void {
  if (!isRecord(model) || model.schemaVersion !== SCHEMA_VERSION || typeof model.name !== 'string' || model.name.length > 200
    || model.structureEpoch !== undefined && (!Number.isSafeInteger(model.structureEpoch) || model.structureEpoch < 0)) {
    throw new Error('Unsupported document metadata');
  }
  checkedJson(model, 16 * 1024 * 1024, 'document');
  if (model.extraSheets !== undefined && !isRecord(model.extraSheets)) throw new Error('Invalid worksheets');
  const ids = [PRIMARY_SHEET_ID, ...Object.keys(model.extraSheets ?? {})];
  if (ids.length > LIMITS.sheets || new Set(ids).size !== ids.length || ids.some(id => !validId(id))) throw new Error('Too many or invalid worksheets');
  const order = model.sheetOrder ?? ids;
  if (!Array.isArray(order) || order.length !== ids.length || new Set(order).size !== ids.length
    || ids.some(id => !order.includes(id))) throw new Error('Invalid worksheet order');
  const names = new Set<string>();
  let cells = 0, images = 0, visible = 0;
  for (const id of ids) {
    const sheet = getSheet(model, id);
    if (typeof sheet.name !== 'string' || !sheet.name.trim() || sheet.name.length > 31
      || /[\\/*?:\[\]]/u.test(sheet.name) || sheet.name.startsWith("'") || sheet.name.endsWith("'")) throw new Error('Invalid worksheet name');
    const lower = sheet.name.toLocaleLowerCase();
    if (names.has(lower)) throw new Error('Duplicate worksheet name'); names.add(lower);
    validateGrid(sheet); cells += Object.keys(sheet.cells).length; images += Object.keys(sheet.images).length;
    if (!sheet.hidden) visible++;
  }
  if (!visible) throw new Error('At least one worksheet must remain visible');
  if (cells > LIMITS.cells || images > LIMITS.images) throw new Error('Too many workbook cells or images');
  if (model.resources !== undefined) {
    if (!Array.isArray(model.resources) || model.resources.length > 64) throw new Error('Too many plugin resources');
    const names = new Set<string>();
    for (const resource of model.resources) {
      if (!isRecord(resource) || Object.keys(resource).some(key => !['name', 'data'].includes(key))
        || typeof resource.name !== 'string' || !/^[\w.-]{1,200}$/u.test(resource.name) || names.has(resource.name)
        || !Object.values(RESOURCE_NAMES).includes(resource.name as typeof RESOURCE_NAMES[keyof typeof RESOURCE_NAMES])
        || typeof resource.data !== 'string' || resource.data.length > 4 * 1024 * 1024) throw new Error('Invalid plugin resource');
      names.add(resource.name);
      checkedJson(JSON.parse(resource.data || '{}'), 4 * 1024 * 1024, 'plugin resource');
    }
    // Resource coordinates are sheet-relative public indices. They cannot refer to a removed sheet
    // or force a renderer to expand beyond the document's bounded grid.
    const entries = splitPluginResources(model.resources);
    for (const entry of Object.values(entries)) {
      if (!entry.sheetId) continue;
      if (!ids.includes(entry.sheetId)) throw new Error('Plugin resource refers to a missing worksheet');
      const sheet = getSheet(model, entry.sheetId);
      const coordinate = (value: unknown, limit: number) => typeof value === 'number' && Number.isInteger(value) && value >= 0 && value < limit;
      const scan = (value: unknown): void => {
        if (Array.isArray(value)) { value.forEach(scan); return; }
        if (!isRecord(value)) return;
        for (const [key, child] of Object.entries(value)) {
          const limit = ['startRow', 'endRow', 'row'].includes(key) ? sheet.rows.length
            : ['startColumn', 'endColumn', 'col'].includes(key) ? sheet.columns.length : undefined;
          if (limit !== undefined && !coordinate(child, limit)) throw new Error('Plugin resource has an invalid cell coordinate');
          scan(child);
        }
        if (typeof value.startRow === 'number' && typeof value.endRow === 'number' && value.startRow > value.endRow
          || typeof value.startColumn === 'number' && typeof value.endColumn === 'number' && value.startColumn > value.endColumn) {
          throw new Error('Plugin resource has an inverted cell range');
        }
      };
      scan(entry.value);
    }
  }
}
