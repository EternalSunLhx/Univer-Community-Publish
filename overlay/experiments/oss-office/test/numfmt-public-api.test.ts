import assert from 'node:assert/strict';
import test from 'node:test';
import { LocaleType, Univer, type IStyleData } from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import { RemoveNumfmtMutation, SetNumfmtMutation, SetColDataMutation, SetRowDataMutation, SetWorksheetRowIsAutoHeightMutation, SetWorksheetRowAutoHeightMutation, UniverSheetsPlugin } from '@univerjs/sheets';
import '@univerjs/sheets/facade';
import SheetsEnUS from '@univerjs/preset-sheets-core/locales/en-US';

test('community public numfmt mutations expose inline pattern through raw cell + saved style table', async () => {
  const univer = new Univer({ locale: LocaleType.EN_US });
  try {
    univer.registerPlugin(UniverSheetsPlugin);
    const api = FUniver.newAPI(univer);
    const book = api.createWorkbook({ id: 'public-numfmt-test', name: 'Formats', sheetOrder: ['sheet-1'],
      sheets: { 'sheet-1': { id: 'sheet-1', name: 'Sheet1', rowCount: 10, columnCount: 10, cellData: { 0: { 0: { v: 12.5, t: 2, s: { bl: 1 } } } } } } });
    const sheet = book.getSheetBySheetId('sheet-1'); assert.ok(sheet);
    const range = sheet.getRange(0, 0);
    const resolveStyle = (): IStyleData | undefined => {
      const style = range.getCellData()?.s;
      return (typeof style === 'string' ? book.save().styles[style] : style) ?? undefined;
    };
    assert.equal(await api.executeCommand(SetNumfmtMutation.id, { unitId: book.getId(), subUnitId: 'sheet-1',
      values: { format: { ranges: [{ startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 }] } }, refMap: { format: { pattern: '0.00%' } } }), true);
    assert.equal(resolveStyle()?.n?.pattern, '0.00%');
    assert.equal(resolveStyle()?.bl, 1); assert.equal(range.getCellData()?.v, 12.5);
    assert.equal(await api.executeCommand(RemoveNumfmtMutation.id, { unitId: book.getId(), subUnitId: 'sheet-1',
      ranges: [{ startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 }] }), true);
    assert.equal(resolveStyle()?.n, undefined);
    assert.equal(resolveStyle()?.bl, 1); assert.equal(range.getCellData()?.v, 12.5);
  } finally { univer.dispose(); }
});

test('community composed style Facade includes row and column styles that raw cells omit', async () => {
  const univer = new Univer({ locale: LocaleType.EN_US });
  try {
    univer.registerPlugin(UniverSheetsPlugin);
    const api = FUniver.newAPI(univer);
    const book = api.createWorkbook({ id: 'public-row-col-test', name: 'Row styles', sheetOrder: ['sheet-1'],
      sheets: { 'sheet-1': { id: 'sheet-1', name: 'Sheet1', rowCount: 10, columnCount: 10, cellData: { 0: { 0: { v: 12.5, t: 2 } } } } } });
    const sheet = book.getSheetBySheetId('sheet-1'); assert.ok(sheet);
    const range = sheet.getRange(0, 0);
    assert.equal(await api.executeCommand(SetRowDataMutation.id, { unitId: book.getId(), subUnitId: 'sheet-1', rowData: { 0: { s: { bl: 1 } } } }), true);
    assert.equal(await api.executeCommand(SetColDataMutation.id, { unitId: book.getId(), subUnitId: 'sheet-1', columnData: { 0: { s: { it: 1 } } } }), true);
    assert.equal(range.getCellData()?.s, undefined);
    assert.equal(range.getCellStyleData()?.bl, 1); assert.equal(range.getCellStyleData()?.it, 1);
    assert.equal(range.getCellData()?.v, 12.5);
  } finally { univer.dispose(); }
});

test('public effective row height reads AutoFit pixels and forced remote dimensions clear auto mode', async () => {
  const univer = new Univer({ locale: LocaleType.EN_US, locales: { [LocaleType.EN_US]: SheetsEnUS } });
  try {
    univer.registerPlugin(UniverSheetsPlugin);
    const api = FUniver.newAPI(univer);
    const book = api.createWorkbook({ id: 'public-autoheight-test', name: 'Dimensions', sheetOrder: ['sheet-1'],
      sheets: { 'sheet-1': { id: 'sheet-1', name: 'Sheet1', rowCount: 10, columnCount: 10, rowData: { 0: { h: 28, ia: 0 } } } } });
    const sheet = book.getSheetBySheetId('sheet-1'); assert.ok(sheet);
    const params = { unitId: book.getId(), subUnitId: 'sheet-1' };
    assert.equal(await api.executeCommand(SetWorksheetRowIsAutoHeightMutation.id, { ...params, ranges: [{ startRow: 0, endRow: 0, startColumn: 0, endColumn: 9 }], autoHeightInfo: 1 }), true);
    assert.equal(await api.executeCommand(SetWorksheetRowAutoHeightMutation.id, { ...params, rowsAutoHeightInfo: [{ row: 0, autoHeight: 74 }] }), true);
    assert.equal(book.save().sheets['sheet-1']!.rowData?.[0]?.h, 28);
    assert.equal(sheet.getRowHeight(0), 74);
    sheet.setRowHeightsForced(0, 1, 38);
    assert.equal(sheet.getRowHeight(0), 38);
    assert.equal(book.save().sheets['sheet-1']!.rowData?.[0]?.ia, 0);
  } finally { univer.dispose(); }
});
