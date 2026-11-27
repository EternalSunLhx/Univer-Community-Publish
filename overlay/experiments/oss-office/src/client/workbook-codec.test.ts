import assert from 'node:assert/strict';
import test from 'node:test';
import * as Y from 'yjs';
import { CellValueType, CustomRangeType, type IWorkbookData } from '@univerjs/core';
import { cellImageId, cellKey, composeDocument, getSheet, initializeDocument, listSheets, readDocument } from '../shared/model.js';
import { RESOURCE_NAMES } from '../shared/plugin-resources.js';
import { identitiesFromModel, normalizeWorkbookSnapshot, workbookSnapshot } from './workbook-codec.js';
import { requiresAtomicChange } from './model-binding.js';

function baseDocument() { const doc = new Y.Doc(); let id = 0; initializeDocument(doc, 'Workbook', () => `id-${++id}`); return readDocument(doc); }
const ids = (() => { let id = 0; return () => `native-${++id}`; })();

test('default native visibility and empty freeze do not turn one cell edit into a structural commit', () => {
  const base = baseDocument(), snapshot = workbookSnapshot(base, 'unit');
  const native = snapshot.sheets['sheet-1']!;
  native.freeze = { xSplit: 0, ySplit: 0, startRow: -1, startColumn: -1 };
  native.cellData = { 1: { 1: { v: 42, t: CellValueType.NUMBER } } };
  snapshot.resources = Object.values(RESOURCE_NAMES).map(name => ({ name, data: '{}' }));
  const next = normalizeWorkbookSnapshot(snapshot, base, identitiesFromModel(base), ids);
  assert.equal(requiresAtomicChange(base, next), false);
  assert.equal(next.freeze, undefined); assert.equal(next.rowHidden, undefined);
  assert.deepEqual(next.resources, []);
});

test('public canonical snapshots preserve multiple sheet names, order, formulas and metadata', () => {
  const base = baseDocument(); const primary = getSheet(base); const second = structuredClone(primary); second.name = '第二张';
  second.cells = { [cellKey(second.rows[1]!, second.columns[1]!)]: { f: '=1+2', si: 'shared', ft: 1, v: 3, t: CellValueType.NUMBER } };
  second.freeze = { xSplit: 1, ySplit: 2, startRow: 2, startColumn: 1 }; second.hidden = 1;
  second.rowHidden = { [second.rows[2]!]: true }; second.columnHidden = { [second.columns[2]!]: true };
  const model = composeDocument([{ id: 'second', sheet: second }, { id: 'sheet-1', sheet: primary }], base.name);
  const snapshot = workbookSnapshot(model, 'unit');
  const normalized = normalizeWorkbookSnapshot(snapshot, model, identitiesFromModel(model), ids);
  assert.deepEqual(normalized.sheetOrder, ['second', 'sheet-1']);
  assert.equal(getSheet(normalized, 'second').name, second.name);
  assert.deepEqual(getSheet(normalized, 'second').freeze, second.freeze);
  assert.deepEqual(getSheet(normalized, 'second').rowHidden, second.rowHidden);
  assert.equal(getSheet(normalized, 'second').cells[cellKey(second.rows[1]!, second.columns[1]!)]?.si, 'shared');
  assert.equal(getSheet(normalized, 'second').cells[cellKey(second.rows[1]!, second.columns[1]!)]?.ft, 1);
});

test('canonical style capture resolves raw references and excludes rendered conditional styles', () => {
  const base = baseDocument(); const snapshot = workbookSnapshot(base, 'unit'); const native = snapshot.sheets['sheet-1']!;
  snapshot.styles = { value: { n: { pattern: '0.00' } }, column: { it: 1 }, row: { bl: 1 } };
  native.cellData = { 0: { 0: { v: 1234.5, t: CellValueType.NUMBER, s: 'value' } } };
  native.columnData = { 0: { s: 'column' } }; native.rowData = { 0: { s: 'row' } };
  snapshot.resources = [{ name: RESOURCE_NAMES.conditionalFormatting, data: JSON.stringify({ 'sheet-1': [{ cfId: 'cf', ranges: [], stopIfTrue: false, rule: { type: 'highlightCell', style: { bg: { rgb: '#ff0000' } } } }] }) }];
  const model = normalizeWorkbookSnapshot(snapshot, base, identitiesFromModel(base), ids);
  const value = model.cells[cellKey(base.rows[0]!, base.columns[0]!)]!;
  assert.equal(value.v, 1234.5); assert.equal(value.s?.bl, 1); assert.equal(value.s?.it, 1); assert.equal(value.s?.n?.pattern, '0.00');
  assert.equal(value.s?.bg, undefined); assert.equal(model.resources?.[0]?.name, RESOURCE_NAMES.conditionalFormatting);
});

test('cell hyperlinks retain their canonical rich-text payload instead of display text only', () => {
  const base = baseDocument(); const snapshot = workbookSnapshot(base, 'unit');
  snapshot.sheets['sheet-1']!.cellData = { 0: { 0: { t: CellValueType.STRING, p: { id: 'link-doc', documentStyle: {}, body: {
    dataStream: '官网\r\n', customRanges: [{ rangeId: 'link', rangeType: CustomRangeType.HYPERLINK, startIndex: 0, endIndex: 1, properties: { url: 'https://example.test/' } }],
  } } } } };
  const model = normalizeWorkbookSnapshot(snapshot, base, identitiesFromModel(base), ids);
  assert.equal(model.cells[cellKey(base.rows[0]!, base.columns[0]!)]?.p?.body?.customRanges?.[0]?.properties?.url, 'https://example.test/');
  assert.deepEqual(workbookSnapshot(model, 'unit').sheets['sheet-1']!.cellData?.[0]?.[0]?.p, snapshot.sheets['sheet-1']!.cellData?.[0]?.[0]?.p);
});

test('cell images moved by native sorting bind the canonical asset to their new target', () => {
  const base = baseDocument(); const oldId = cellImageId(base.rows[0]!, base.columns[0]!);
  base.cells[cellKey(base.rows[0]!, base.columns[0]!)] = { imageId: oldId };
  base.images[oldId] = { id: oldId, kind: 'cell', assetId: 'asset', url: '/poc/api/documents/doc/assets/asset', rowId: base.rows[0]!, colId: base.columns[0]!, width: 120, height: 80, offsetX: 0, offsetY: 0 };
  const snapshot = workbookSnapshot(base, 'unit');
  snapshot.sheets['sheet-1']!.cellData = { 1: { 0: { p: { id: 'moved', documentStyle: {}, body: { dataStream: '\r\n' }, drawings: {
    drawing: { source: 'https://office.test/poc/api/documents/doc/assets/asset' },
  } } } } } as unknown as IWorkbookData['sheets'][string]['cellData'];
  const normalized = normalizeWorkbookSnapshot(snapshot, base, identitiesFromModel(base), ids);
  const newId = cellImageId(base.rows[1]!, base.columns[0]!);
  assert.equal(normalized.cells[cellKey(base.rows[1]!, base.columns[0]!)]?.imageId, newId);
  assert.equal(normalized.images[newId]?.assetId, 'asset'); assert.equal(normalized.images[oldId], undefined);
});

test('copying a sheet preserves floating canonical assets with new stable coordinates', () => {
  const base = baseDocument(); base.images.float = { id: 'float', kind: 'floating', assetId: 'asset', url: '/poc/api/documents/doc/assets/asset',
    rowId: base.rows[2]!, colId: base.columns[1]!, width: 100, height: 80, offsetX: 2, offsetY: 3 };
  const snapshot = workbookSnapshot(base, 'unit'); snapshot.sheetOrder.push('copy');
  snapshot.sheets.copy = { ...structuredClone(snapshot.sheets['sheet-1']!), id: 'copy', name: '复制' };
  const normalized = normalizeWorkbookSnapshot(snapshot, base, identitiesFromModel(base), ids, { copy: 'sheet-1' });
  const copy = getSheet(normalized, 'copy'); const [image] = Object.values(copy.images);
  assert.ok(image); assert.equal(image.assetId, 'asset'); assert.notEqual(image.id, 'float'); assert.equal(image.rowId, copy.rows[2]);
  assert.equal(listSheets(normalized).length, 2);
});

test('unbound native image sources and untracked structure changes are rejected explicitly', () => {
  const base = baseDocument(); const snapshot = workbookSnapshot(base, 'unit'); snapshot.sheets['sheet-1']!.rowCount = base.rows.length + 1;
  assert.throws(() => normalizeWorkbookSnapshot(snapshot, base, identitiesFromModel(base), ids), /行列位置/u);
});
