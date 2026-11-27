import assert from 'node:assert/strict';
import test from 'node:test';
import * as Y from 'yjs';
import { cellImageId, cellKey, initializeDocument, readDocument, validateDocument, visibleImages, writeDocument, type OfficeImage } from '../shared/model.js';
import { LocalEditOrigin, ModelBinding, sequenceEdits } from './model-binding.js';

function documents() {
  const server = new Y.Doc();
  let nextId = 0;
  initializeDocument(server, 'Test', () => `identity-${++nextId}`);
  const first = new Y.Doc();
  const second = new Y.Doc();
  Y.applyUpdate(first, Y.encodeStateAsUpdate(server));
  Y.applyUpdate(second, Y.encodeStateAsUpdate(server));
  let version = 'v0', epoch = 0;
  const bind = (document: Y.Doc) => {
    const binding = new ModelBinding(document, () => true, { getVersion: () => version, getEpoch: () => epoch,
      async committer(operation) {
        assert.equal(operation.baseVersion, version, 'stale version');
        const candidate = new Y.Doc();
        try {
          Y.applyUpdate(candidate, Y.encodeStateAsUpdate(document)); Y.applyUpdate(candidate, operation.update);
          validateDocument(readDocument(candidate));
          candidate.getMap('meta').set('structureEpoch', ++epoch); version = `v${epoch}`;
          Y.applyUpdate(document, Y.encodeStateAsUpdate(candidate), operation.captureHistory === false ? 'server-history' : new LocalEditOrigin(epoch, version, operation.operationId));
          binding.setViewRevision(version, epoch);
        } finally { candidate.destroy(); }
      } });
    return binding;
  };
  return { first, second, a: bind(first), b: bind(second) };
}

function merge(first: Y.Doc, second: Y.Doc) {
  Y.applyUpdate(first, Y.encodeStateAsUpdate(second));
  Y.applyUpdate(second, Y.encodeStateAsUpdate(first));
  assert.deepEqual(readDocument(first), readDocument(second));
  validateDocument(readDocument(first));
}

function image(rowId: string, colId: string, kind: 'cell' | 'floating' = 'cell'): OfficeImage {
  return { id: kind === 'cell' ? cellImageId(rowId, colId) : 'floating-1', kind,
    assetId: 'asset-1', url: '/poc/api/documents/doc/assets/asset-1', rowId, colId,
    width: 160, height: 90, offsetX: 0, offsetY: 0, anchorMode: 'oneCell' };
}

test('native multi-row insert and delete are atomic and keep protected identities', () => {
  const { first, a } = documents(); const before = readDocument(first); let id = 0;
  a.insertMany('rows', 1, 3, () => `native-row-${++id}`);
  assert.deepEqual(readDocument(first).rows.slice(1, 4), ['native-row-1', 'native-row-2', 'native-row-3']);
  const inserted = readDocument(first);
  assert.throws(() => a.removeMany('rows', 0, 3), /首行|首列/u);
  assert.deepEqual(readDocument(first).rows, inserted.rows);
  a.removeMany('rows', 1, 3); assert.deepEqual(readDocument(first).rows, before.rows);
  assert.throws(() => a.insertMany('columns', 1, 100_000, () => 'never'), /上限/u);
  assert.deepEqual(readDocument(first).columns, before.columns);
});

test('independent cells converge without replacing other users edits', () => {
  const { first, second, a, b } = documents();
  const model = readDocument(first);
  a.setCell(model.rows[0]!, model.columns[0]!, { v: 'Alice' });
  b.setCell(model.rows[1]!, model.columns[1]!, { v: 'Bob' });
  merge(first, second);
  assert.equal(a.types.cells.get(cellKey(model.rows[0]!, model.columns[0]!))?.v, 'Alice');
  assert.equal(a.types.cells.get(cellKey(model.rows[1]!, model.columns[1]!))?.v, 'Bob');
});

test('a stale concurrent insertion is refused and a retried insertion keeps stable cell identities', async () => {
  const { first, second, a, b } = documents();
  const model = readDocument(first);
  await a.insert('rows', 1, () => 'row-alice');
  const staleState = Y.encodeStateAsUpdate(second);
  await assert.rejects(b.insert('rows', 1, () => 'row-bob'), /工作表视图已被其他用户修改/u);
  assert.deepEqual(Y.encodeStateAsUpdate(second), staleState);
  Y.applyUpdate(second, Y.encodeStateAsUpdate(first)); b.setViewRevision(a.version, a.epoch);
  await b.insert('rows', 1, () => 'row-bob');
  b.setCell(model.rows[1]!, model.columns[0]!, { v: 42 });
  merge(first, second);
  assert.equal(a.types.rows.length, 102);
  assert.equal(a.types.cells.get(cellKey(model.rows[1]!, model.columns[0]!))?.v, 42);
  assert.notEqual(a.types.rows.toArray().indexOf(model.rows[1]!), 1);
});

test('versioned deletion retains the protected baseline and never resurrects an edited deleted row', async () => {
  const { first, second, a, b } = documents();
  const model = readDocument(first);
  await a.remove('rows', 1);
  b.setCell(model.rows[1]!, model.columns[0]!, { v: 'concurrent value' });
  Y.applyUpdate(second, Y.encodeStateAsUpdate(first)); b.setViewRevision(a.version, a.epoch);
  await b.remove('rows', 1);
  merge(first, second);
  assert.equal(a.types.rows.length, 98);
  assert.ok(a.types.rows.toArray().includes(model.protectedRowId));
  assert.ok(!a.types.rows.toArray().includes(model.rows[1]!));
  assert.throws(() => a.setCell(model.rows[1]!, model.columns[0]!, { v: 'revive' }), /已被删除/);
});

test('protected identities remain undeletable after insertions shift their indices', () => {
  const { a } = documents();
  a.insert('rows', 0, () => 'before-baseline');
  assert.throws(() => a.remove('rows', 1), /保留/);
  a.remove('rows', 0);
  assert.throws(() => a.remove('columns', 0), /保留/);
});

test('the versioned native path preserves formula and merge metadata while protecting merged content', async () => {
  const { a } = documents();
  const model = readDocument(a.doc);
  a.doc.transact(() => a.types.cells.set(cellKey(model.rows[0]!, model.columns[0]!), { f: '=SUM(A2:A3)', v: 3 }), 'server-import');
  const formula = readDocument(a.doc), next = structuredClone(formula);
  next.rows.splice(1, 0, 'inserted-formula-row'); next.cells[cellKey(model.rows[0]!, model.columns[0]!)] = { f: '=SUM(A3:A4)', v: 3 };
  await a.applyWorkbook(next, formula, { baseVersion: a.version, epoch: a.epoch });
  assert.equal(readDocument(a.doc).cells[cellKey(model.rows[0]!, model.columns[0]!)]?.f, '=SUM(A3:A4)');
  a.doc.transact(() => a.types.cells.set(cellKey(model.rows[0]!, model.columns[0]!), { v: 3 }), 'server-import');
  a.types.merges.insert(0, [{ startRowId: model.rows[0]!, endRowId: model.rows[1]!, startColId: model.columns[0]!, endColId: model.columns[1]! }]);
  const merged = readDocument(a.doc); merged.cells[cellKey(model.rows[1]!, model.columns[1]!)] = { v: 'hidden value' };
  assert.throws(() => validateDocument(merged), /hide/);
});

test('formula creation, modification and deletion are refused while dependencies and formula styles remain editable', () => {
  const { a } = documents();
  const model = readDocument(a.doc);
  const rowId = model.rows[0]!;
  const colId = model.columns[0]!;
  assert.throws(() => a.setCell(rowId, colId, { f: '=A2' }), /版本事务/);
  a.doc.transact(() => a.types.cells.set(cellKey(rowId, colId), { f: '=A2', v: 2 }), 'server-import');
  assert.throws(() => a.setCell(rowId, colId, { f: '=A3' }), /版本事务/);
  assert.throws(() => a.setCell(rowId, colId, { v: 'replacement' }), /版本事务/);
  assert.throws(() => a.putImage(image(rowId, colId)), /版本事务/);
  a.setStyle(rowId, colId, { bl: 1 });
  a.setCell(model.rows[1]!, colId, { v: 7 });
  assert.equal(a.types.cells.get(cellKey(rowId, colId))?.f, '=A2');
  assert.equal(a.types.cells.get(cellKey(model.rows[1]!, colId))?.v, 7);
});

test('special imported floating anchors prevent structure and dimension changes', () => {
  const { a } = documents();
  const model = readDocument(a.doc);
  a.putImage({ ...image(model.rows[1]!, model.columns[0]!, 'floating'), anchorMode: 'twoCell' });
  assert.throws(() => a.insert('columns', 1, () => 'bad'), /特殊定位/);
  assert.throws(() => a.setDimensions('rowHeights', { [model.rows[1]!]: 40 }), /特殊定位/);
});

test('selective undo does not undo a remote edit, including a later overwrite of the same cell', () => {
  const { first, second, a, b } = documents();
  const model = readDocument(first);
  const rowId = model.rows[0]!;
  const colId = model.columns[0]!;
  a.setCell(rowId, colId, { v: 'local' });
  Y.applyUpdate(second, Y.encodeStateAsUpdate(first));
  b.setCell(rowId, colId, { v: 'remote later' });
  Y.applyUpdate(first, Y.encodeStateAsUpdate(second));
  a.undo.undo();
  assert.equal(a.types.cells.get(cellKey(rowId, colId))?.v, 'remote later');
  merge(first, second);
});

test('local undo restores text replaced by a cell image and preserves remote cells', () => {
  const { first, second, a, b } = documents();
  const model = readDocument(first);
  const rowId = model.rows[0]!;
  const colId = model.columns[0]!;
  a.setCell(rowId, colId, { v: 'before image' });
  a.putImage(image(rowId, colId));
  b.setCell(model.rows[1]!, colId, { v: 'remote' });
  merge(first, second);
  a.undo.undo();
  merge(first, second);
  assert.equal(a.types.cells.get(cellKey(rowId, colId))?.v, 'before image');
  assert.equal(a.types.cells.get(cellKey(model.rows[1]!, colId))?.v, 'remote');
  assert.equal(visibleImages(readDocument(first)).length, 0);
});

test('clearing the only cell image restores its unique asset on undo and removes it again on redo', async () => {
  const { first, second, a, b } = documents();
  const initial = readDocument(first), rowId = initial.rows[2]!, colId = initial.columns[5]!;
  const picture = { ...image(rowId, colId), assetId: 'newly-pasted-only-asset',
    url: '/poc/api/documents/doc/assets/newly-pasted-only-asset' };
  a.putImage(picture);
  const inserted = readDocument(first), cleared = structuredClone(inserted);
  delete cleared.images[picture.id]; delete cleared.cells[cellKey(rowId, colId)];
  await a.applyWorkbook(cleared, inserted, { baseVersion: a.version, epoch: a.epoch });
  assert.equal(visibleImages(readDocument(first)).length, 0);
  Y.applyUpdate(second, Y.encodeStateAsUpdate(first));
  b.setCell(initial.rows[1]!, colId, { v: 'remote edit' });
  Y.applyUpdate(first, Y.encodeStateAsUpdate(second));
  for (let cycle = 0; cycle < 2; cycle++) {
    await a.undoLast();
    const restored = readDocument(first);
    assert.equal(restored.cells[cellKey(rowId, colId)]?.imageId, picture.id);
    assert.deepEqual(restored.images[picture.id], picture);
    assert.equal(restored.cells[cellKey(initial.rows[1]!, colId)]?.v, 'remote edit');
    await a.redoLast();
    assert.equal(visibleImages(readDocument(first)).length, 0);
    assert.equal(readDocument(first).images[picture.id], undefined);
  }
});

test('concurrent cell-image and text updates converge to one atomic visible cell value', () => {
  const { first, second, a, b } = documents();
  const model = readDocument(first);
  const rowId = model.rows[0]!;
  const colId = model.columns[0]!;
  a.putImage(image(rowId, colId));
  b.setCell(rowId, colId, { v: 'text' });
  merge(first, second);
  const cell = a.types.cells.get(cellKey(rowId, colId));
  assert.equal(visibleImages(readDocument(first)).length, cell?.imageId ? 1 : 0);
  assert.ok(cell?.imageId ? cell.v === undefined : cell?.v === 'text');
});

test('cell image style changes preserve the image and floating images persist independently', () => {
  const { first, second, a } = documents();
  const model = readDocument(first);
  const rowId = model.rows[0]!;
  const colId = model.columns[0]!;
  a.putImage(image(rowId, colId));
  a.setStyle(rowId, colId, { bl: 1, bg: { rgb: '#ff0000' } });
  a.setCells([{ rowId, colId, value: { ...a.types.cells.get(cellKey(rowId, colId)), s: { bl: 1 } } }]);
  a.putImage(image(model.rows[1]!, colId, 'floating'));
  merge(first, second);
  assert.equal(visibleImages(readDocument(second)).length, 2);
  assert.equal(a.types.cells.get(cellKey(rowId, colId))?.s?.bl, 1);
});

test('read-only bindings reject edits before mutating Yjs', () => {
  const { first } = documents();
  const binding = new ModelBinding(first, () => false);
  const model = readDocument(first);
  assert.throws(() => binding.setCell(model.rows[0]!, model.columns[0]!, { v: 'bad' }), /只读/);
  assert.throws(() => binding.putImage(image(model.rows[0]!, model.columns[0]!)), /只读/);
  assert.throws(() => binding.insert('rows', 1, () => 'bad'), /只读/);
  assert.deepEqual(readDocument(first), model);
});

test('sequence projection preserves order for insertions and deletions and refuses moves', () => {
  assert.deepEqual(sequenceEdits(['a', 'b', 'c'], ['a', 'd', 'c']), [
    { kind: 'delete', index: 1, count: 1 }, { kind: 'insert', index: 1, count: 1 },
  ]);
  assert.throws(() => sequenceEdits(['a', 'b'], ['b', 'a']), /拖移/);
});

test('a remote import resets obsolete local undo history in every client', () => {
  const { a } = documents();
  const model = readDocument(a.doc);
  a.setCell(model.rows[0]!, model.columns[0]!, { v: 'old edit' });
  assert.equal(a.undo.canUndo(), true);
  const replacement = { ...model, rows: ['import-row'], columns: ['import-column'], cells: {}, images: {},
    protectedRowId: 'import-row', protectedColId: 'import-column' };
  writeDocument(a.doc, replacement, 'server-import');
  assert.equal(a.undo.canUndo(), false);
  assert.deepEqual(readDocument(a.doc).rows, ['import-row']);
});
