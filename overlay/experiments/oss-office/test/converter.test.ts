import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { readFile } from 'node:fs/promises';
import test from 'node:test';
import { unzipSync, zipSync, strFromU8, strToU8 } from 'fflate';
import { XMLParser } from 'fast-xml-parser';
import { exportXlsx, importXlsx, XlsxConversionError } from '../src/converter/index.js';
import { cellImageId, cellKey, visibleImages, type NormalizedDoc } from '../src/shared/model.js';

const fixtures = new URL('./fixtures/', import.meta.url);
const hash = (bytes: Uint8Array) => createHash('sha256').update(bytes).digest('hex');

function assets() {
  const bytes = new Map<string, Uint8Array>();
  let id = 0;
  return {
    bytes,
    async writeAsset(value: Uint8Array, info: { mimeType: string; filename: string }) {
      assert.match(info.mimeType, /^image\/(png|jpeg|gif)$/);
      assert.match(info.filename, /^import-image-\d+\.(png|jpeg|gif)$/);
      const assetId = `asset-${++id}`; bytes.set(assetId, value); return { assetId, url: `/assets/${assetId}` };
    },
    async readAsset(assetId: string) { const value = bytes.get(assetId); assert.ok(value); return value; },
  };
}

async function fixture() {
  const store = assets(); let id = 0;
  const source = new Uint8Array(await readFile(new URL('xlsxwriter-native-images.xlsx', fixtures)));
  const model = await importXlsx(source, { writeAsset: store.writeAsset, createId: () => `id-${++id}` });
  return { store, source, model };
}

function at(model: NormalizedDoc, row: number, col: number) { return model.cells[cellKey(model.rows[row]!, model.columns[col]!)]; }

test('third-party XlsxWriter native images import as atomic cell values, not anchors', async () => {
  const { model, store } = await fixture();
  assert.equal(model.name, 'Image Test');
  const images = visibleImages(model);
  assert.equal(images.filter(image => image.kind === 'cell').length, 2);
  assert.equal(images.filter(image => image.kind === 'floating').length, 1);
  for (const [row, col, filename, alt] of [[1, 1, 'red.png', 'Red & <native> cell'], [3, 3, 'blue.png', 'Blue native cell']] as const) {
    const id = cellImageId(model.rows[row]!, model.columns[col]!);
    assert.equal(at(model, row, col)?.imageId, id);
    assert.equal(at(model, row, col)?.v, undefined);
    const image = model.images[id]!;
    assert.equal(image.altText, alt);
    assert.equal(hash(store.bytes.get(image.assetId)!), hash(await readFile(new URL(filename, fixtures))));
  }
  const floating = images.find(image => image.kind === 'floating')!;
  assert.equal(model.rows.indexOf(floating.rowId), 6); assert.equal(model.columns.indexOf(floating.colId), 5);
  assert.equal(floating.offsetX, 3); assert.equal(floating.offsetY, 5);
  assert.equal(floating.width, 32); assert.equal(floating.height, 48);
  assert.equal(floating.anchorMode, 'oneCell'); assert.equal(floating.altText, 'Ordinary floating picture');
});

test('independent cells, formulas, styles, merges and dimensions survive XLSX roundtrip', async () => {
  const { model, store } = await fixture();
  assert.equal(at(model, 0, 0)?.v, 'Independent writer');
  assert.equal(at(model, 1, 0)?.v, 12.5); assert.equal(at(model, 2, 0)?.v, true);
  assert.equal(at(model, 3, 0)?.f, '=SUM(A2,2)'); assert.equal(at(model, 3, 0)?.v, 14.5);
  assert.equal(at(model, 1, 0)?.s?.bl, 1); assert.equal(at(model, 1, 0)?.s?.it, 1);
  assert.equal(at(model, 1, 0)?.s?.cl?.rgb, '#123456'); assert.equal(at(model, 1, 0)?.s?.bg?.rgb, '#FFEEDD');
  assert.equal(at(model, 1, 0)?.s?.n?.pattern, '0.00');
  assert.equal(model.merges.length, 1); assert.equal(model.rowHeights[model.rows[1]!], 48);
  const xlsx = await exportXlsx(model, { readAsset: store.readAsset });
  const nextStore = assets();
  const next = await importXlsx(xlsx, { writeAsset: nextStore.writeAsset });
  for (const [row, col] of [[0, 0], [1, 0], [2, 0], [5, 0]]) assert.deepEqual(at(next, row!, col!), at(model, row!, col!));
  assert.equal(at(next, 3, 0)?.f, at(model, 3, 0)?.f);
  assert.deepEqual(at(next, 3, 0)?.s, at(model, 3, 0)?.s);
  // Formula results are unverified model caches; the receiving spreadsheet recalculates them.
  assert.equal(at(next, 3, 0)?.v, undefined);
  assert.equal(at(next, 3, 0)?.t, undefined);
  assert.equal(next.merges.length, 1);
  assert.equal(visibleImages(next).length, 3);
  assert.equal(next.rowHeights[next.rows[1]!], 48);
  assert.equal(next.columnWidths[next.columns[1]!], model.columnWidths[model.columns[1]!]);
  const pictures = visibleImages(next).filter(image => image.kind === 'cell');
  assert.deepEqual(pictures.map(image => hash(nextStore.bytes.get(image.assetId)!)), visibleImages(model).filter(image => image.kind === 'cell').map(image => hash(store.bytes.get(image.assetId)!)));
});

test('export native images has one-based vm → valueMetadata → rich values → image rels; only ordinary image has DrawingML', async () => {
  const { model, store } = await fixture();
  const parts = unzipSync(await exportXlsx(model, { readAsset: store.readAsset }));
  // This inspector deliberately does not use the converter rich-value reader.
  const parser = new XMLParser({ ignoreAttributes: false, parseTagValue: false });
  const sheet = parser.parse(strFromU8(parts['xl/worksheets/sheet1.xml']!)).worksheet;
  const rows = Array.isArray(sheet.sheetData.row) ? sheet.sheetData.row : [sheet.sheetData.row];
  const cells = rows.flatMap((row: { c?: unknown }) => row.c === undefined ? [] : Array.isArray(row.c) ? row.c : [row.c]);
  const native = cells.filter((cell: Record<string, unknown>) => cell['@_vm']);
  assert.equal(native.length, 2);
  assert.deepEqual(native.map((cell: Record<string, unknown>) => [cell['@_r'], cell['@_vm'], cell['@_t'], cell.v]), [['B2', '1', 'e', '#VALUE!'], ['D4', '2', 'e', '#VALUE!']]);
  const metadata = parser.parse(strFromU8(parts['xl/metadata.xml']!)).metadata;
  assert.equal(metadata.metadataTypes.metadataType['@_name'], 'XLRICHVALUE');
  assert.deepEqual(metadata.valueMetadata.bk.map((block: { rc: Record<string, string> }) => block.rc['@_v']), ['0', '1']);
  const values = parser.parse(strFromU8(parts['xl/richData/rdrichvalue.xml']!)).rvData.rv;
  assert.deepEqual(values.map((value: { v: string[] }) => value.v.slice(0, 2)), [['0', '5'], ['1', '5']]);
  const structures = strFromU8(parts['xl/richData/rdrichvaluestructure.xml']!);
  assert.match(structures, /t="_localImage"/); assert.match(structures, /_rvRel:LocalImageIdentifier/);
  const drawing = strFromU8(parts['xl/drawings/drawing1.xml']!);
  assert.equal((drawing.match(/<xdr:pic>/g) ?? []).length, 1);
  assert.equal((drawing.match(/<xdr:oneCellAnchor>/g) ?? []).length, 1);
  assert.match(strFromU8(parts['xl/_rels/workbook.xml.rels']!), /richValueRel/);
  assert.match(strFromU8(parts['[Content_Types].xml']!), /application\/vnd.ms-excel.richvaluerel\+xml/);
});

test('cell-only export never masquerades as a floating picture', async () => {
  const { model, store } = await fixture();
  for (const [id, image] of Object.entries(model.images)) if (image.kind === 'floating') delete model.images[id];
  const parts = unzipSync(await exportXlsx(model, { readAsset: store.readAsset }));
  assert.equal(Object.keys(parts).some(name => name.startsWith('xl/drawings/')), false);
  assert.doesNotMatch(strFromU8(parts['xl/worksheets/sheet1.xml']!), /<drawing\b/);
  assert.ok(parts['xl/metadata.xml']);
});

test('stale CRDT cell images do not export after text wins the atomic cell value', async () => {
  const { model, store } = await fixture();
  model.cells[cellKey(model.rows[1]!, model.columns[1]!)] = { v: 'Text won', t: 1 };
  const out = await exportXlsx(model, { readAsset: store.readAsset });
  const nextStore = assets(), next = await importXlsx(out, { writeAsset: nextStore.writeAsset });
  assert.equal(at(next, 1, 1)?.v, 'Text won');
  assert.equal(visibleImages(next).filter(image => image.kind === 'cell').length, 1);
  assert.equal(visibleImages(next).find(image => image.kind === 'cell')?.altText, 'Blue native cell');
});

test('all floating anchor modes retain their kind and geometry', async () => {
  const { model, store } = await fixture();
  const floating = visibleImages(model).find(image => image.kind === 'floating')!;
  for (const mode of ['oneCell', 'twoCell', 'absolute'] as const) {
    floating.anchorMode = mode;
    const nextStore = assets(), next = await importXlsx(await exportXlsx(model, { readAsset: store.readAsset }), { writeAsset: nextStore.writeAsset });
    const image = visibleImages(next).find(image => image.kind === 'floating')!;
    assert.equal(image.anchorMode, mode); assert.equal(image.offsetX, 3); assert.equal(image.offsetY, 5);
    assert.equal(image.width, 32); assert.equal(image.height, 48);
  }
});

test('independent multi-sheet inputs import without unnecessary asset writes', async () => {
  let writes = 0;
  const model = await importXlsx(await readFile(new URL('unsupported-multiple-sheets.xlsx', fixtures)), { async writeAsset() { writes++; throw new Error('must not run'); } });
  assert.equal(model.sheetOrder?.length, 2);
  assert.equal(Object.keys(model.extraSheets ?? {}).length, 1);
  assert.equal(writes, 0);
});

test('unsupported native rich values and malformed one-based vm reject without asset writes', async () => {
  const { source } = await fixture();
  for (const mutate of [
    (p: Record<string, Uint8Array>) => { p['xl/richData/rdrichvaluestructure.xml'] = strToU8(strFromU8(p['xl/richData/rdrichvaluestructure.xml']!).replace('_localImage', '_webImage')); },
    (p: Record<string, Uint8Array>) => { p['xl/worksheets/sheet1.xml'] = strToU8(strFromU8(p['xl/worksheets/sheet1.xml']!).replace('vm="1"', 'vm="0"')); },
    (p: Record<string, Uint8Array>) => { p['xl/richData/_rels/richValueRel.xml.rels'] = strToU8(strFromU8(p['xl/richData/_rels/richValueRel.xml.rels']!).replace('Target="../media/image1.png"', 'Target="https://invalid.example/image.png" TargetMode="External"')); },
  ]) {
    const parts = unzipSync(source); mutate(parts); let writes = 0;
    await assert.rejects(importXlsx(zipSync(parts), { async writeAsset() { writes++; throw new Error('must not run'); } }), XlsxConversionError);
    assert.equal(writes, 0);
  }
});

test('ZIP path traversal, damaged CRC, non-XLSX and XML entities are rejected', async () => {
  const { source } = await fixture();
  const parts = unzipSync(source);
  const cases = [new Uint8Array([1, 2, 3]), zipSync({ ...parts, '../outside.xml': strToU8('bad') }), zipSync({ ...parts, 'xl/workbook.xml': strToU8('<!DOCTYPE workbook [<!ENTITY e "boom">]><workbook>&e;</workbook>') })];
  for (const bytes of cases) await assert.rejects(importXlsx(bytes, { async writeAsset() { throw new Error('must not run'); } }), XlsxConversionError);
  const damaged = new Uint8Array(source);
  const directory = damaged.findIndex((_, i) => damaged[i] === 0x50 && damaged[i + 1] === 0x4b && damaged[i + 2] === 1 && damaged[i + 3] === 2);
  damaged[directory + 16] = damaged[directory + 16]! ^ 1;
  await assert.rejects(importXlsx(damaged, { async writeAsset() { throw new Error('must not run'); } }), XlsxConversionError);
});

test('invalid merged values and unsupported styles cannot silently disappear on export', async () => {
  const { model, store } = await fixture();
  model.cells[cellKey(model.rows[5]!, model.columns[1]!)] = { v: 'Would disappear' };
  await assert.rejects(exportXlsx(model, { readAsset: store.readAsset }), XlsxConversionError);
  delete model.cells[cellKey(model.rows[5]!, model.columns[1]!)];
  model.cells[cellKey(model.rows[0]!, model.columns[0]!)]!.s = { pd: { t: 4 } };
  await assert.rejects(exportXlsx(model, { readAsset: store.readAsset }), XlsxConversionError);
});

test('zero, false, empty string, uncached formula and Excel date serials preserve their values', async () => {
  const { model, store } = await fixture();
  const values = [{ v: 0, t: 2 }, { v: false, t: 3 }, { v: '', t: 1 }, { f: '=1+2' }, { v: 45351, t: 2, s: { n: { pattern: 'yyyy-mm-dd' } } }] as const;
  values.forEach((value, col) => { model.cells[cellKey(model.rows[9]!, model.columns[col]!)] = value; });
  const nextStore = assets(), next = await importXlsx(await exportXlsx(model, { readAsset: store.readAsset }), { writeAsset: nextStore.writeAsset });
  for (let col = 0; col < values.length - 1; col++) assert.deepEqual(at(next, 9, col), values[col]);
  assert.equal(at(next, 9, 4)?.v, 45351); assert.equal(at(next, 9, 4)?.t, 2);
  assert.equal(at(next, 9, 4)?.s?.n?.pattern, 'yyyy-mm-dd');
});
