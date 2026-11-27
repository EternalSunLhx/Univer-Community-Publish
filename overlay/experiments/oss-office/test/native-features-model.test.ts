import assert from 'node:assert/strict';
import test from 'node:test';
import * as Y from 'yjs';
import { LocalEditOrigin, ModelBinding, requiresAtomicChange, type AtomicCommit } from '../src/client/model-binding.js';
import {
  cellKey, composeDocument, getSheet, initializeDocument, listSheets, patchDocument, readDocument,
  validateDocument, writeDocument, type CellData, type NormalizedDoc, type NormalizedSheet,
} from '../src/shared/model.js';
import { RESOURCE_NAMES, splitPluginResources } from '../src/shared/plugin-resources.js';

function initial() {
  const document = new Y.Doc(); let id = 0;
  initializeDocument(document, 'Feature workbook', () => `identity-${++id}`);
  return document;
}

function extra(name = 'Second'): NormalizedSheet {
  return { name, rows: ['extra-r0', 'extra-r1'], columns: ['extra-c0', 'extra-c1'], cells: {}, images: {}, merges: [],
    rowHeights: {}, columnWidths: {}, protectedRowId: 'extra-r0', protectedColId: 'extra-c0' };
}

function note(id: string, row: number, col: number, text: string) {
  return { id, row, col, note: text, width: 160, height: 100, show: false };
}

function noteResources(...notes: ReturnType<typeof note>[]) {
  const matrix: Record<string, Record<string, ReturnType<typeof note>>> = {};
  for (const value of notes) (matrix[value.row] ??= {})[value.col] = value;
  return [{ name: RESOURCE_NAMES.note, data: JSON.stringify({ 'sheet-1': matrix }) }];
}

test('legacy primary grids and complete multi-sheet public metadata survive Yjs replacement and readback', () => {
  const document = initial(), legacy = readDocument(document);
  assert.equal(legacy.sheetName, undefined); assert.equal(legacy.extraSheets, undefined);
  const first = { ...getSheet(legacy), name: 'Renamed', freeze: { xSplit: 1, ySplit: 1, startRow: 1, startColumn: 1 },
    rowHidden: { [legacy.rows[3]!]: true }, columnHidden: { [legacy.columns[4]!]: true } };
  const next = composeDocument([{ id: 'sheet-two', sheet: extra() }, { id: 'sheet-1', sheet: first }], legacy.name, noteResources(note('note-1', 2, 1, 'Persist me')));
  next.extraSheets!['sheet-two']!.hidden = 1;
  document.getMap('meta').set('structureEpoch', 7);
  writeDocument(document, next, 'server-import');
  const saved = readDocument(document);
  assert.deepEqual(saved, { ...next, structureEpoch: 7 });
  assert.equal(document.getMap('meta').has('sheetName'), false);
  assert.equal(document.getMap('meta').has('sheetOrder'), false);
  const restored = new Y.Doc(); Y.applyUpdate(restored, Y.encodeStateAsUpdate(document));
  assert.deepEqual(readDocument(restored), saved); validateDocument(saved);
  restored.destroy(); document.destroy();
});

test('a model patch changes only intended cell and plugin entity keys and never resets server epochs', () => {
  const document = initial(), base = readDocument(document), next = structuredClone(base);
  const first = cellKey(base.rows[0]!, base.columns[0]!), second = cellKey(base.rows[1]!, base.columns[0]!);
  next.cells[first] = { v: 'local' }; next.resources = noteResources(note('local-note', 0, 0, 'Local'));
  const remote = structuredClone(base); remote.cells[second] = { v: 'remote' };
  remote.resources = noteResources(note('remote-note', 1, 0, 'Remote'));
  writeDocument(document, remote, 'remote'); document.getMap('meta').set('structureEpoch', 9);
  next.structureEpoch = 0;
  document.transact(() => patchDocument(document, next, base), new LocalEditOrigin(9, 'version'));
  const output = readDocument(document);
  assert.equal(output.cells[first]?.v, 'local'); assert.equal(output.cells[second]?.v, 'remote');
  const entries = Object.values(splitPluginResources(output.resources));
  assert.deepEqual(entries.filter(value => value.kind === 'note').map(value => value.id).sort(), ['local-note', 'remote-note']);
  assert.equal(output.structureEpoch, 9); document.destroy();
});

test('all range resources, formula metadata and cross-cell edits require atomic transactions', () => {
  const document = initial(), base = readDocument(document), one = structuredClone(base);
  const key = cellKey(base.rows[0]!, base.columns[0]!); one.cells[key] = { v: 4 };
  assert.equal(requiresAtomicChange(base, one), false);
  const formula = structuredClone(one); formula.cells[key] = { f: '=A2', ft: 1, si: 'shared-1', fd: 1, ref: 'A1:A2', xf: '_xlfn.' };
  assert.equal(requiresAtomicChange(one, formula), true); validateDocument(formula);
  const resource = structuredClone(base); resource.resources = noteResources(note('note', 0, 0, 'New'));
  assert.equal(requiresAtomicChange(base, resource), true);
  one.cells[cellKey(base.rows[1]!, base.columns[0]!)] = { v: 8 };
  assert.equal(requiresAtomicChange(base, one), true); document.destroy();
});

test('plugin resources cannot retain removed worksheets or create unbounded native range coordinates', () => {
  const document = initial(), base = readDocument(document);
  const orphan = { ...base, resources: [{ name: RESOURCE_NAMES.note, data: JSON.stringify({ removed: { 0: { 0: note('orphan', 0, 0, 'Orphan') } } }) }] };
  assert.throws(() => validateDocument(orphan), /missing worksheet/);
  const oversized = { ...base, resources: [{ name: RESOURCE_NAMES.conditionalFormatting,
    data: JSON.stringify({ 'sheet-1': [{ cfId: 'outside-grid', ranges: [{ startRow: 0, endRow: 1e12, startColumn: 0, endColumn: 0 }], rule: {} }] }) }] };
  assert.throws(() => validateDocument(oversized), /invalid cell coordinate/);
  document.destroy();
});

test('validation rejects overlapping or destructive merges, unknown resources and rich-text asset bypasses', () => {
  const document = initial(), base = readDocument(document), merged = structuredClone(base);
  merged.merges = [{ startRowId: base.rows[0]!, endRowId: base.rows[1]!, startColId: base.columns[0]!, endColId: base.columns[1]! }];
  merged.cells[cellKey(base.rows[0]!, base.columns[0]!)] = { v: 'Top left' }; validateDocument(merged);
  merged.cells[cellKey(base.rows[1]!, base.columns[0]!)] = { v: 0 };
  assert.throws(() => validateDocument(merged), /hide/);
  delete merged.cells[cellKey(base.rows[1]!, base.columns[0]!)]; merged.merges.push({ ...merged.merges[0]! });
  assert.throws(() => validateDocument(merged), /Overlapping/);
  assert.throws(() => validateDocument({ ...base, resources: [{ name: 'SHEET_DRAWING_PLUGIN', data: '{}' }] }), /Invalid plugin/);
  const rich = { id: 'rich-1', documentStyle: {}, body: { dataStream: 'Link\r\n', customRanges: [{ startIndex: 0, endIndex: 3, rangeId: 'link-1', rangeType: 0, properties: { url: 'https://example.com' } }] } };
  const withRich = structuredClone(base); const key = cellKey(base.rows[0]!, base.columns[0]!);
  withRich.cells[key] = { p: rich }; validateDocument(withRich);
  rich.body.customRanges[0]!.properties.url = 'javascript:alert(1)';
  assert.throws(() => validateDocument(withRich), /Unsafe cell hyperlink/);
  withRich.cells[key] = { p: { ...rich, drawings: { external: { src: 'https://external.invalid/private.png' } } } as unknown as CellData['p'] };
  assert.throws(() => validateDocument(withRich), /Unsupported cell rich text/); document.destroy();
});

function acknowledgedBinding(document: Y.Doc) {
  let version = 'version-0', epoch = 0;
  const requests: AtomicCommit[] = [];
  const binding = new ModelBinding(document, () => true, { getVersion: () => version, getEpoch: () => epoch,
    async committer(operation) {
      requests.push(operation); assert.equal(operation.baseVersion, version);
      const candidate = new Y.Doc();
      try {
        Y.applyUpdate(candidate, Y.encodeStateAsUpdate(document)); Y.applyUpdate(candidate, operation.update);
        validateDocument(readDocument(candidate)); candidate.getMap('meta').set('structureEpoch', ++epoch);
        version = `version-${epoch}`;
        Y.applyUpdate(document, Y.encodeStateAsUpdate(candidate), operation.captureHistory === false ? 'server-history' : new LocalEditOrigin(epoch, version, operation.operationId));
        binding.setViewRevision(version, epoch);
      } finally { candidate.destroy(); }
    } });
  return { binding, requests };
}

test('atomic operations remain unapplied until ACK and a rejected CAS leaves the live document untouched', async () => {
  const document = initial(), base = readDocument(document), next = structuredClone(base);
  next.sheetName = 'Native rename'; next.rows.splice(1, 0, 'native-row');
  let submitted: AtomicCommit | undefined, accept: (() => void) | undefined;
  const binding = new ModelBinding(document, () => true, { getVersion: () => 'v1', committer: async operation => {
    submitted = operation; await new Promise<void>(resolve => { accept = resolve; });
    Y.applyUpdate(document, operation.update, new LocalEditOrigin(1, 'v2', operation.operationId));
  } });
  const pending = binding.applyWorkbook(next, base, { baseVersion: 'v1', epoch: 0 });
  assert.ok(submitted); assert.deepEqual(readDocument(document), base); accept!(); await pending;
  assert.equal(readDocument(document).sheetName, 'Native rename');
  const denied = new ModelBinding(document, () => true, { committer: async () => { throw new Error('VERSION_CONFLICT'); } });
  const after = readDocument(document), attempted = structuredClone(after); attempted.sheetName = 'Rejected';
  await assert.rejects(denied.applyWorkbook(attempted, after, { baseVersion: 'obsolete', epoch: 1 }), /VERSION_CONFLICT/);
  assert.deepEqual(readDocument(document), after); denied.dispose(); binding.dispose(); document.destroy();
});

test('shared multi-sheet undo and redo use sparse CAS deltas twice and never roll back epochs or remote cells', async () => {
  const document = initial(), { binding, requests } = acknowledgedBinding(document), base = readDocument(document);
  const next = composeDocument([{ id: 'sheet-1', sheet: { ...getSheet(base), name: 'Primary' } }, { id: 'second', sheet: extra() }], base.name);
  await binding.applyWorkbook(next, base, { baseVersion: binding.version, epoch: binding.epoch });
  const second = binding.forSheet('second'); assert.equal(second.undo, binding.undo);
  const after = readDocument(document), formatted = structuredClone(after);
  formatted.extraSheets!.second!.cells['extra-r0:extra-c0'] = { f: '=1+2', v: 3, t: 2 };
  formatted.resources = noteResources(note('note-undo', 1, 0, 'History'));
  await second.applyWorkbook(formatted, after, { baseVersion: second.version, epoch: second.epoch });
  const remoteKey = cellKey(base.rows[5]!, base.columns[0]!);
  document.getMap('cells').set(remoteKey, { v: 'Remote survives' });
  await second.undoLast(); assert.equal(readDocument(document).extraSheets!.second!.cells['extra-r0:extra-c0'], undefined);
  await binding.undoLast(); assert.equal(readDocument(document).extraSheets, undefined);
  await binding.redoLast(); assert.equal(listSheets(readDocument(document)).length, 2);
  await binding.redoLast();
  const output = readDocument(document);
  assert.equal(output.extraSheets!.second!.cells['extra-r0:extra-c0']?.f, '=1+2');
  assert.equal(output.cells[remoteKey]?.v, 'Remote survives'); assert.equal(output.structureEpoch, 6);
  assert.equal(requests.length, 6); assert.equal(requests.slice(2).every(operation => operation.captureHistory === false), true);
  binding.dispose(); document.destroy();
});

test('deleting the first row retains its own history and undo/redo only advance the server epoch', async () => {
  const document = initial(), original = readDocument(document), key = cellKey(original.rows[0]!, original.columns[0]!);
  document.getMap('cells').set(key, { v: 'First row content' });
  const { binding, requests } = acknowledgedBinding(document), before = readDocument(document), next = structuredClone(before);
  next.rows.shift(); next.protectedRowId = next.rows[0]!; delete next.cells[key];
  await binding.applyWorkbook(next, before, { baseVersion: binding.version, epoch: binding.epoch });
  assert.equal(binding.undo.canUndo(), true); assert.equal(readDocument(document).rows.length, before.rows.length - 1);
  await binding.undoLast();
  let saved = readDocument(document);
  assert.deepEqual(saved.rows, before.rows); assert.equal(saved.protectedRowId, before.protectedRowId);
  assert.equal(saved.cells[key]?.v, 'First row content'); assert.equal(saved.structureEpoch, 2);
  assert.equal(binding.undo.canRedo(), true);
  await binding.redoLast(); saved = readDocument(document);
  assert.deepEqual(saved.rows, next.rows); assert.equal(saved.protectedRowId, next.protectedRowId);
  assert.equal(saved.cells[key], undefined); assert.equal(saved.structureEpoch, 3);
  assert.equal(requests.length, 3); binding.dispose(); document.destroy();
});

test('structural history never hides remote cells, styles or images in rows and columns it would remove', async () => {
  for (const kind of ['row-cell', 'row-image', 'column-style'] as const) {
    const document = initial(), { binding, requests } = acknowledgedBinding(document), base = readDocument(document), next = structuredClone(base);
    if (kind === 'column-style') next.columns.splice(1, 0, 'local-column'); else next.rows.splice(1, 0, 'local-row');
    await binding.applyWorkbook(next, base, { baseVersion: binding.version, epoch: binding.epoch });
    const row = kind === 'column-style' ? base.rows[0]! : 'local-row';
    const column = kind === 'column-style' ? 'local-column' : base.columns[0]!;
    document.transact(() => {
      if (kind === 'row-image') document.getMap('images').set('remote-image', { id: 'remote-image', kind: 'floating',
        assetId: 'asset-one', url: '/poc/api/documents/test/assets/asset-one', rowId: row, colId: column,
        width: 24, height: 16, offsetX: 0, offsetY: 0 });
      else document.getMap('cells').set(cellKey(row, column), kind === 'row-cell' ? { v: 'Remote content' } : { s: { bl: 1 } });
    }, 'remote');
    const expected = readDocument(document);
    await assert.rejects(binding.undoLast(), /其他用户/);
    assert.deepEqual(readDocument(document), expected); assert.equal(requests.length, 1);
    binding.dispose(); document.destroy();
  }
});

test('structural history checks formula and resource context but retains unrelated remote cell edits', async () => {
  for (const kind of ['formula', 'resource', 'unrelated-cell'] as const) {
    const document = initial(), { binding, requests } = acknowledgedBinding(document), before = readDocument(document), next = structuredClone(before);
    next.rows.splice(1, 0, 'local-row');
    await binding.applyWorkbook(next, before, { baseVersion: binding.version, epoch: binding.epoch });
    const current = readDocument(document), changed = structuredClone(current), key = cellKey(before.rows[5]!, before.columns[0]!);
    if (kind === 'resource') changed.resources = noteResources(note('foreign-note', 5, 0, 'Remote rule context'));
    else changed.cells[key] = kind === 'formula' ? { f: '=A1', v: 1, t: 2 } : { v: 'Remote elsewhere' };
    writeDocument(document, changed, 'remote');
    if (kind === 'unrelated-cell') {
      await binding.undoLast();
      assert.deepEqual(readDocument(document).rows, before.rows);
      assert.equal(readDocument(document).cells[key]?.v, 'Remote elsewhere'); assert.equal(requests.length, 2);
    } else {
      const expected = readDocument(document);
      await assert.rejects(binding.undoLast(), /其他用户/);
      assert.deepEqual(readDocument(document), expected); assert.equal(requests.length, 1);
    }
    binding.dispose(); document.destroy();
  }
});

test('a newer network epoch rejects both ordinary and atomic proposals before any local mutation', async () => {
  const document = initial(), before = readDocument(document), requests: AtomicCommit[] = [];
  const binding = new ModelBinding(document, () => true, { getEpoch: () => 2, committer: async operation => { requests.push(operation); } });
  for (const atomic of [false, true]) {
    const next = structuredClone(before);
    if (atomic) next.sheetName = 'Stale rename'; else next.cells[cellKey(before.rows[0]!, before.columns[0]!)] = { v: 'Stale view edit' };
    await assert.rejects(binding.applyWorkbook(next, before, { baseVersion: 'v1', epoch: 1 }), /视图/);
    assert.deepEqual(readDocument(document), before);
  }
  assert.equal(requests.length, 0); binding.dispose(); document.destroy();
});

test('an in-flight history response cannot restore a stack that reconnect has already cleared', async () => {
  const document = initial(); let version = 'v0', epoch = 0, finish: (() => void) | undefined;
  const binding = new ModelBinding(document, () => true, { getVersion: () => version, getEpoch: () => epoch,
    async committer(operation) {
      assert.equal(operation.captureHistory, false);
      await new Promise<void>(resolve => { finish = resolve; });
      const candidate = new Y.Doc();
      try {
        Y.applyUpdate(candidate, Y.encodeStateAsUpdate(document)); Y.applyUpdate(candidate, operation.update);
        candidate.getMap('meta').set('structureEpoch', ++epoch); version = `v${epoch}`;
        Y.applyUpdate(document, Y.encodeStateAsUpdate(candidate), 'server-history');
        binding.setViewRevision(version, epoch);
      } finally { candidate.destroy(); }
    } });
  const model = readDocument(document), key = cellKey(model.rows[0]!, model.columns[0]!);
  binding.setCell(model.rows[0]!, model.columns[0]!, { v: 'Local edit' });
  assert.equal(binding.undo.canUndo(), true);
  const pending = binding.undoLast(); assert.ok(finish);
  binding.undo.clear(); assert.equal(binding.undo.canUndo(), false); assert.equal(binding.undo.canRedo(), false);
  finish(); await pending;
  assert.equal(readDocument(document).cells[key], undefined);
  assert.equal(binding.undo.canUndo(), false); assert.equal(binding.undo.canRedo(), false);
  binding.dispose(); document.destroy();
});

test('selective async undo preserves a later remote overwrite and refuses topology that changed remotely', async () => {
  const document = initial(), { binding } = acknowledgedBinding(document), base = readDocument(document);
  const key = cellKey(base.rows[0]!, base.columns[0]!);
  binding.setCell(base.rows[0]!, base.columns[0]!, { v: 'Local' });
  document.getMap('cells').set(key, { v: 'Remote newer' });
  await binding.undoLast(); assert.equal(readDocument(document).cells[key]?.v, 'Remote newer');
  const current = readDocument(document), inserted = structuredClone(current); inserted.rows.splice(1, 0, 'local-row');
  await binding.applyWorkbook(inserted, current, { baseVersion: binding.version, epoch: binding.epoch });
  document.getArray('rows').insert(1, ['remote-row']);
  const protectedState = readDocument(document);
  await assert.rejects(binding.undoLast(), /其他用户/); assert.deepEqual(readDocument(document), protectedState);
  binding.dispose(); document.destroy();
});

test('local edits retain the projected epoch after the network has advanced and all sheets enforce read-only', () => {
  const document = initial(); let networkEpoch = 2;
  const binding = new ModelBinding(document, () => true, { getVersion: () => 'network-version', getEpoch: () => networkEpoch });
  binding.setViewRevision('native-version', 1); networkEpoch = 3;
  let origin: unknown;
  document.on('update', (_update, value) => { origin = value; });
  const model = readDocument(document); binding.setCell(model.rows[0]!, model.columns[0]!, { v: 8 });
  assert.ok(origin instanceof LocalEditOrigin); assert.equal(origin.epoch, 1); assert.equal(origin.baseVersion, 'native-version');
  const readonly = new ModelBinding(document, () => false);
  assert.throws(() => readonly.setCell(model.rows[0]!, model.columns[0]!, { v: 'denied' }), /只读/);
  binding.dispose(); readonly.dispose(); document.destroy();
});
