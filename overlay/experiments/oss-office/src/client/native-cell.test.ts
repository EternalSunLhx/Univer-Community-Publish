import assert from 'node:assert/strict';
import test from 'node:test';
import { CellValueType, type ICellData } from '@univerjs/core';
import { normalizeNativeCell } from './native-cell.js';

const display = (text: string): ICellData['p'] => ({ id: 'display', documentStyle: {}, body: { dataStream: `${text}\r\n` } });
const currency = { n: { pattern: '"¥"#,##0.00_);[Red]("¥"#,##0.00)' } };

test('typed numeric values take precedence over formatted rich text display, including currency', () => {
  assert.deepEqual(normalizeNativeCell({ v: 1234.5, t: CellValueType.NUMBER, p: display('¥1,234.50 ') }, undefined, currency),
    { v: 1234.5, t: CellValueType.NUMBER, s: currency });
  assert.deepEqual(normalizeNativeCell({ v: 0, t: CellValueType.NUMBER, p: display('0.00%') }, undefined, null), { v: 0, t: CellValueType.NUMBER });
});

test('boolean typed values are not replaced by display text', () => {
  assert.deepEqual(normalizeNativeCell({ v: false, t: CellValueType.BOOLEAN, p: display('FALSE') }, undefined, null), { v: false, t: CellValueType.BOOLEAN });
});

test('style-only mutations preserve values and formulas even while the SDK changes its display snapshot', () => {
  const prior = { v: 1234.5, t: CellValueType.NUMBER };
  assert.deepEqual(normalizeNativeCell({ v: NaN, p: display('¥1,234.50 ') }, prior, currency, true), { ...prior, s: currency });
  const formula = { f: '=A1+1', v: 10, t: CellValueType.NUMBER, s: currency };
  assert.deepEqual(normalizeNativeCell(null, formula, { bl: 1 }, true), { ...formula, s: { bl: 1 } });
});

test('unchanged formulas retain authoritative cached values while native recalculation remains local', () => {
  assert.deepEqual(normalizeNativeCell({ f: '=A1+1', v: 999, t: CellValueType.NUMBER }, { f: '=A1+1', v: 5, t: CellValueType.NUMBER }, null),
    { f: '=A1+1', v: 5, t: CellValueType.NUMBER });
});

test('plain rich text input still becomes text when there is no typed number or boolean', () => {
  assert.deepEqual(normalizeNativeCell({ p: display('新的文字') }, undefined, null), { v: '新的文字', t: CellValueType.STRING });
  assert.deepEqual(normalizeNativeCell({ v: '00123', t: CellValueType.STRING }, undefined, null), { v: '00123', t: CellValueType.STRING });
});

test('non-finite numeric content is rejected before it reaches the shared document', () => {
  for (const v of [NaN, Infinity, -Infinity]) assert.throws(() => normalizeNativeCell({ v }, undefined, null), /有效数值/u);
});

test('native hyperlink text excludes the transient full-document shell and infinite page dimensions', () => {
  const body = { dataStream: 'Documentation\r\n', customRanges: [{ startIndex: 0, endIndex: 12, rangeId: 'link', rangeType: 0,
    properties: { url: 'https://example.com/docs' } }] };
  const value = normalizeNativeCell({ p: { id: 'd', body, documentStyle: { pageSize: { width: Infinity, height: Infinity } },
    drawings: {}, headers: {}, footers: {}, tableSource: {}, notes: {} } }, undefined, null);
  assert.deepEqual(value, { p: { id: 'd', body, documentStyle: {} }, t: CellValueType.STRING });
  assert.doesNotMatch(JSON.stringify(value), /pageSize|headers|drawings/u);
});
