import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { readFile } from 'node:fs/promises';
import test from 'node:test';
import ExcelJS from 'exceljs';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { cellImageId, cellKey, composeDocument, listSheets, visibleImages, type NormalizedSheet } from '../src/shared/model.js';
import { RESOURCE_NAMES } from '../src/shared/plugin-resources.js';
import { exportXlsx, importXlsx, XlsxConversionError } from '../src/converter/index.js';

function store() {
  const data = new Map<string, Uint8Array>(); let counter = 0;
  return { data, async writeAsset(bytes: Uint8Array) { const assetId = `asset-${++counter}`; data.set(assetId, bytes); return { assetId, url: `/assets/${assetId}` }; },
    async readAsset(id: string) { const bytes = data.get(id); assert.ok(bytes); return bytes; } };
}
function sheet(id: string, name: string): NormalizedSheet {
  const rows = Array.from({ length: 12 }, (_, n) => `${id}-row-${n}`), columns = Array.from({ length: 8 }, (_, n) => `${id}-col-${n}`);
  return { name, rows, columns, cells: {}, images: {}, merges: [], rowHeights: {}, columnWidths: {}, protectedRowId: rows[0]!, protectedColId: columns[0]! };
}
const range = { startRow: 1, endRow: 3, startColumn: 2, endColumn: 3 };
const hash = (bytes: Uint8Array) => createHash('sha256').update(bytes).digest('hex');

test('export never presents an unverified formula cache as a fresh result', async () => {
  const grid = sheet('data', 'Formula');
  grid.cells[cellKey(grid.rows[0]!, grid.columns[0]!)] = { v: 35, t: 2 };
  grid.cells[cellKey(grid.rows[0]!, grid.columns[1]!)] = { f: '=A1+30', v: 60, t: 2 };
  const parts = unzipSync(await exportXlsx(composeDocument([{ id: 'sheet-1', sheet: grid }], 'Formula'), store()));
  const worksheet = strFromU8(parts['xl/worksheets/sheet1.xml']!);
  assert.match(worksheet, /<f>A1\+30<\/f>/u);
  assert.doesNotMatch(worksheet, /<v>60<\/v>/u);
  assert.match(strFromU8(parts['xl/workbook.xml']!), /fullCalcOnLoad="1"/u);
});

test('two sheets retain independent names, formulas, hidden state, frozen panes and workbook-global native pictures', async () => {
  const first = sheet('one', 'Data'), second = sheet('two', 'Summary');
  first.cells[cellKey(first.rows[0]!, first.columns[0]!)] = { v: 12, t: 2 };
  second.cells[cellKey(second.rows[0]!, second.columns[0]!)] = { f: '=Data!A1*2', v: 24, t: 2 };
  second.hidden = 1; first.freeze = { xSplit: 1, ySplit: 2, startRow: 2, startColumn: 1 };
  first.rowHidden = { [first.rows[4]!]: true }; second.columnHidden = { [second.columns[3]!]: true };
  const storage = store();
  for (const [index, current] of [first, second].entries()) {
    const bytes = new Uint8Array(await readFile(new URL(`./fixtures/${index ? 'blue' : 'red'}.png`, import.meta.url)));
    const asset = await storage.writeAsset(bytes), rowId = current.rows[1]!, colId = current.columns[1]!, id = cellImageId(rowId, colId);
    current.cells[cellKey(rowId, colId)] = { imageId: id };
    current.images[id] = { id, rowId, colId, kind: 'cell', assetId: asset.assetId, url: asset.url, width: 32, height: 32, offsetX: 0, offsetY: 0 };
    const floating = `floating-${index}`;
    current.images[floating] = { id: floating, rowId: current.rows[5]!, colId: current.columns[4]!, kind: 'floating', assetId: asset.assetId, url: asset.url, width: 20, height: 20, offsetX: 1, offsetY: 2 };
  }
  const model = composeDocument([{ id: 'sheet-1', sheet: first }, { id: 'sheet-2', sheet: second }], 'A catalog filename longer than thirty-one characters');
  const bytes = await exportXlsx(model, storage); const parts = unzipSync(bytes);
  assert.match(strFromU8(parts['xl/worksheets/sheet1.xml']!), /vm="1"/u);
  assert.match(strFromU8(parts['xl/worksheets/sheet2.xml']!), /vm="2"/u);
  assert.ok(parts['xl/drawings/drawing1.xml']); assert.ok(parts['xl/drawings/drawing2.xml']);
  const imported = store(), next = await importXlsx(bytes, imported), sheets = listSheets(next);
  assert.deepEqual(sheets.map(entry => entry.sheet.name), ['Data', 'Summary']);
  assert.equal(sheets[1]!.sheet.hidden, 1);
  assert.equal(sheets[1]!.sheet.cells[cellKey(sheets[1]!.sheet.rows[0]!, sheets[1]!.sheet.columns[0]!)]?.f, '=Data!A1*2');
  assert.deepEqual(sheets[0]!.sheet.freeze, first.freeze);
  assert.equal(sheets[0]!.sheet.rowHidden?.[sheets[0]!.sheet.rows[4]!], true);
  assert.equal(sheets[1]!.sheet.columnHidden?.[sheets[1]!.sheet.columns[3]!], true);
  for (let n = 0; n < 2; n++) {
    const image = visibleImages(sheets[n]!.sheet).find(item => item.kind === 'cell')!;
    assert.equal(hash(imported.data.get(image.assetId)!), hash(storage.data.get(`asset-${n + 1}`)!));
    assert.equal(visibleImages(sheets[n]!.sheet).length, 2);
  }
});

test('native Excel validation, conditional formatting, filter criteria, notes, tables and hyperlinks become public plugin resources', async () => {
  const workbook = new ExcelJS.Workbook(), ws = workbook.addWorksheet('Native');
  ws.addTable({ name: 'NativeTable', ref: 'A1', headerRow: true, columns: [{ name: 'Item' }, { name: 'Amount' }], rows: [['One', 1], ['Two', 2]] });
  ws.getCell('C2').dataValidation = { type: 'whole', operator: 'between', formulae: [1, 10], showErrorMessage: true, error: 'Use 1–10' };
  ws.getCell('C3').note = 'Native note';
  ws.getCell('C4').value = { text: 'Documentation', hyperlink: 'https://example.com/docs', tooltip: 'Read docs' };
  ws.addConditionalFormatting({ ref: 'C2:C5', rules: [{ type: 'cellIs', operator: 'greaterThan', formulae: [5], priority: 1, style: { font: { bold: true, color: { argb: 'FFFF0000' } } } }] });
  ws.autoFilter = 'D1:E5';
  const parts = unzipSync(new Uint8Array(await workbook.xlsx.writeBuffer()));
  parts['xl/worksheets/sheet1.xml'] = strToU8(strFromU8(parts['xl/worksheets/sheet1.xml']!).replace(/<autoFilter[^>]*\/>/u, '<autoFilter ref="D1:E5"><filterColumn colId="1"><filters><filter val="Visible"/></filters></filterColumn></autoFilter>'));
  const model = await importXlsx(zipSync(parts), store());
  const resources = new Map(model.resources!.map(item => [item.name, JSON.parse(item.data)['sheet-1']]));
  assert.equal(resources.get(RESOURCE_NAMES.validation)[0].type, 'whole');
  assert.equal(resources.get(RESOURCE_NAMES.validation)[0].formula2, '10');
  assert.equal(resources.get(RESOURCE_NAMES.conditionalFormatting)[0].rule.operator, 'greaterThan');
  assert.equal(resources.get(RESOURCE_NAMES.note)['2']['2'].note, 'Native note');
  assert.equal(resources.get(RESOURCE_NAMES.table).tables[0].name, 'NativeTable');
  assert.equal(resources.get(RESOURCE_NAMES.filter).filterColumns[0].colId, 4);
  assert.equal(model.cells[cellKey(model.rows[3]!, model.columns[2]!)]?.p?.body?.customRanges?.[0]?.properties?.url, 'https://example.com/docs');
  const result = await exportXlsx(model, store());
  const out = unzipSync(result), xml = strFromU8(out['xl/worksheets/sheet1.xml']!);
  assert.match(xml, /<dataValidation[^>]*type="whole"/u);
  assert.match(xml, /<filterColumn colId="1">/u);
  assert.match(xml, /type="cellIs"/u);
  assert.ok(Object.keys(out).some(name => name.startsWith('xl/tables/')));
});

test('public plugin resources and discussion replies survive customXML while Excel receives native legacy notes', async () => {
  const data = sheet('data', 'Discussion');
  const resources = [
    { name: RESOURCE_NAMES.validation, data: JSON.stringify({ 'sheet-1': [{ uid: 'check', type: 'checkbox', ranges: [range], formula1: 'TRUE', formula2: 'FALSE' }] }) },
    { name: RESOURCE_NAMES.filter, data: JSON.stringify({ 'sheet-1': { ref: range, filterColumns: [{ colId: 2, filters: { filters: ['yes'], blank: true } }] } }) },
    { name: RESOURCE_NAMES.conditionalFormatting, data: JSON.stringify({ 'sheet-1': [{ cfId: 'cf', ranges: [range], stopIfTrue: true, rule: { type: 'highlightCell', subType: 'formula', value: '=C2>1', style: { bg: { rgb: '#FFFF00' } } } }] }) },
    { name: RESOURCE_NAMES.note, data: JSON.stringify({ 'sheet-1': { 0: { 0: { id: 'note', row: 0, col: 0, note: 'A note', width: 160, height: 100, show: false } } } }) },
    { name: RESOURCE_NAMES.threadComment, data: JSON.stringify({ 'sheet-1': [{ id: 'root', threadId: 'thread', ref: 'B2', dT: '2026-11-27T00:00:00Z', personId: 'alice', authorName: 'Alice', unitId: 'book', subUnitId: 'sheet-1', text: { dataStream: 'Question\r\n' }, children: [{ id: 'reply', threadId: 'thread', ref: 'B2', parentId: 'root', dT: '2026-11-27T00:01:00Z', personId: 'bob', unitId: 'book', subUnitId: 'sheet-1', text: { dataStream: 'Answer\r\n' } }] }] }) },
  ];
  const model = composeDocument([{ id: 'sheet-1', sheet: data }], 'Catalog', resources);
  const bytes = await exportXlsx(model, store()), parts = unzipSync(bytes);
  assert.ok(parts['customXml/office-community.xml']);
  const comments = Object.entries(parts).filter(([name]) => /comments.*\.xml$/u.test(name)).map(([, value]) => strFromU8(value)).join('');
  assert.match(comments, /Question/u); assert.match(comments, /Answer/u);
  assert.equal(Object.keys(parts).some(name => name.startsWith('xl/threadedComments/')), false);
  const next = await importXlsx(bytes, store());
  const expected = new Map<string, unknown>(resources.map(item => [item.name, JSON.parse(item.data)]));
  for (const resource of next.resources!) assert.deepEqual(JSON.parse(resource.data), expected.get(resource.name));
});

test('edited native data never gets overwritten by stale community plugin metadata and no assets are saved', async () => {
  const data = sheet('data', 'Changes'); data.cells[cellKey(data.rows[0]!, data.columns[0]!)] = { v: 'Before', t: 1 };
  const model = composeDocument([{ id: 'sheet-1', sheet: data }], 'Catalog', [{ name: RESOURCE_NAMES.note, data: JSON.stringify({ 'sheet-1': { 0: { 0: { id: 'n', row: 0, col: 0, note: 'Keep', width: 100, height: 100 } } } }) }]);
  const parts = unzipSync(await exportXlsx(model, store()));
  parts['xl/worksheets/sheet1.xml'] = strToU8(strFromU8(parts['xl/worksheets/sheet1.xml']!) + ' ');
  let writes = 0;
  await assert.rejects(importXlsx(zipSync(parts), { async writeAsset() { writes++; throw new Error('must not write'); } }), error => error instanceof XlsxConversionError && error.code === 'UNSUPPORTED_XLSX');
  assert.equal(writes, 0);
});

test('community primary worksheet identities survive reordered tabs and notes stay on their original sheet', async () => {
  const primary = sheet('budget', '预算'), extra = sheet('detail', '明细');
  const resources = [{ name: RESOURCE_NAMES.note, data: JSON.stringify({ 'sheet-1': { 0: { 0: { id: 'budget-note', row: 0, col: 0, note: '预算备注', width: 100, height: 100 } } } }) }];
  const model = composeDocument([{ id: 'sheet-extra', sheet: extra }, { id: 'sheet-1', sheet: primary }], '财务', resources);
  const next = await importXlsx(await exportXlsx(model, store()), store());
  assert.deepEqual(next.sheetOrder, ['sheet-extra', 'sheet-1']);
  assert.equal(next.sheetName, '预算');
  assert.deepEqual(listSheets(next).map(item => item.sheet.name), ['明细', '预算']);
  assert.equal(JSON.parse(next.resources![0]!.data)['sheet-1'][0][0].note, '预算备注');
});

test('unsafe hyperlink protocols and external image relationships remain rejected before asset writes', async () => {
  const workbook = new ExcelJS.Workbook(), ws = workbook.addWorksheet('Unsafe');
  ws.getCell('A1').value = { text: 'Unsafe', hyperlink: 'javascript:alert(1)' };
  let writes = 0;
  await assert.rejects(importXlsx(new Uint8Array(await workbook.xlsx.writeBuffer()), { async writeAsset() { writes++; throw new Error('must not write'); } }), XlsxConversionError);
  assert.equal(writes, 0);
});

test('public ExcelJS shared formulas expand to independent editable formulas before export', async () => {
  const workbook = new ExcelJS.Workbook(), ws = workbook.addWorksheet('Formulas');
  ws.getCell('A1').value = 1; ws.getCell('A2').value = 2; ws.getCell('A3').value = 3;
  ws.fillFormula('B1:B3', 'A1*2', [2, 4, 6]);
  const model = await importXlsx(new Uint8Array(await workbook.xlsx.writeBuffer()), store());
  for (let row = 0; row < 3; row++) assert.equal(model.cells[cellKey(model.rows[row]!, model.columns[1]!)]?.f, `=A${row + 1}*2`);
  const bytes = await exportXlsx(model, store()), parts = unzipSync(bytes);
  assert.doesNotMatch(strFromU8(parts['xl/worksheets/sheet1.xml']!), /t="shared"/u);
  const next = await importXlsx(bytes, store());
  assert.equal(next.cells[cellKey(next.rows[2]!, next.columns[1]!)]?.f, '=A3*2');
});

test('rich text keeps native font runs and public document data through export and re-import', async () => {
  const workbook = new ExcelJS.Workbook(), ws = workbook.addWorksheet('Rich text');
  ws.getCell('A1').value = { richText: [{ text: 'Red', font: { bold: true, color: { argb: 'FFFF0000' } } }, { text: ' plain' }] };
  const model = await importXlsx(new Uint8Array(await workbook.xlsx.writeBuffer()), store());
  const cell = model.cells[cellKey(model.rows[0]!, model.columns[0]!)]!;
  assert.equal(cell.v, 'Red plain'); assert.equal(cell.p?.body?.textRuns?.[0]?.ts?.bl, 1);
  const bytes = await exportXlsx(model, store());
  const native = new ExcelJS.Workbook(); await native.xlsx.load(new Uint8Array(bytes).buffer);
  const value = native.worksheets[0]!.getCell('A1').value;
  assert.ok(value && typeof value === 'object' && 'richText' in value);
  assert.equal(value.richText[0]!.text, 'Red'); assert.equal(value.richText[0]!.font?.bold, true);
  const next = await importXlsx(bytes, store());
  assert.deepEqual(next.cells[cellKey(next.rows[0]!, next.columns[0]!)]?.p, cell.p);
});
