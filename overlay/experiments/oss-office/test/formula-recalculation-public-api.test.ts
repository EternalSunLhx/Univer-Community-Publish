import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import test from 'node:test';
import type { IWorkbookData } from '@univerjs/core';
import type { CalculationMode as FormulaCalculationMode } from '@univerjs/preset-sheets-core';

// The preset barrel also installs browser Facades. Resolve its published dependencies
// from its public entry so this calculation-only test needs neither UI nor private imports.
const require = createRequire(import.meta.url);
const presetRequire = createRequire(require.resolve('@univerjs/preset-sheets-core'));
const { LocaleType, Univer } = require('@univerjs/core') as typeof import('@univerjs/core');
const { FUniver } = require('@univerjs/core/facade') as typeof import('@univerjs/core/facade');
const { UniverSheetsPlugin } = require('@univerjs/sheets') as typeof import('@univerjs/sheets');
const { UniverFormulaEnginePlugin } = presetRequire('@univerjs/engine-formula') as Pick<typeof import('@univerjs/preset-sheets-core'), 'UniverFormulaEnginePlugin'>;
const { CalculationMode, UniverSheetsFormulaPlugin } = presetRequire('@univerjs/sheets-formula') as Pick<typeof import('@univerjs/preset-sheets-core'), 'CalculationMode' | 'UniverSheetsFormulaPlugin'>;
require('@univerjs/sheets/facade');
presetRequire('@univerjs/engine-formula/facade');
presetRequire('@univerjs/sheets-formula/facade');

function snapshot(id: string): IWorkbookData {
  return {
    id, name: 'Recalculation', appVersion: '1.6.1', locale: LocaleType.EN_US, styles: {}, sheetOrder: ['sheet-1'],
    sheets: { 'sheet-1': {
      id: 'sheet-1', name: 'Sheet1', rowCount: 10, columnCount: 10,
      cellData: {
        1: { 1: { v: 10, t: 2 }, 4: { f: '=SUM(B2:B4)', v: 60, t: 2 } },
        2: { 1: { v: 20, t: 2 } },
        3: { 1: { v: 35, t: 2 } },
      },
    } },
  };
}

function runtime(mode: FormulaCalculationMode) {
  const univer = new Univer({ locale: LocaleType.EN_US });
  univer.registerPlugin(UniverSheetsPlugin);
  univer.registerPlugin(UniverFormulaEnginePlugin);
  univer.registerPlugin(UniverSheetsFormulaPlugin, { initialFormulaComputing: mode });
  return { univer, api: FUniver.newAPI(univer) };
}

test('public explicit recalculation replaces stale cached formula results after same-id workbook recreation', async () => {
  const { univer, api } = runtime(CalculationMode.WHEN_EMPTY);
  try {
    for (let generation = 0; generation < 2; generation++) {
      const book = api.createWorkbook(snapshot('recreated-formula-book'));
      const sheet = book.getSheetBySheetId('sheet-1'); assert.ok(sheet);
      assert.equal(sheet.getRange('E2').getValue(), 60);
      const formula = api.getFormula();
      const applied = formula.onCalculationResultApplied(5000);
      formula.executeCalculation();
      await applied;
      assert.equal(sheet.getRange('E2').getValue(), 65);
      assert.equal(book.save().sheets['sheet-1']!.cellData?.[1]?.[4]?.f, '=SUM(B2:B4)');
      assert.equal(book.save().sheets['sheet-1']!.cellData?.[1]?.[4]?.v, 65);
      api.disposeUnit(book.getId());
    }
  } finally { univer.dispose(); }
});

test('public FORCED initialization ignores stale formula caches on the initial and recreated workbook', async () => {
  const { univer, api } = runtime(CalculationMode.FORCED);
  try {
    for (let generation = 0; generation < 2; generation++) {
      const book = api.createWorkbook(snapshot('forced-initial-formula-book'));
      await api.getFormula().onCalculationResultApplied(5000);
      const sheet = book.getSheetBySheetId('sheet-1'); assert.ok(sheet);
      assert.equal(sheet.getRange('E2').getValue(), 65);
      assert.equal(sheet.getRange('B4').getValue(), 35);
      api.disposeUnit(book.getId());
    }
  } finally { univer.dispose(); }
});
