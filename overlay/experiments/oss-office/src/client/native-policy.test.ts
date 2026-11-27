import assert from 'node:assert/strict';
import test from 'node:test';
import { RemoveNumfmtMutation, SetBoldCommand, SetNumfmtMutation, SetRangeValuesMutation, InsertRowBeforeCommand, RemoveColCommand, SetColDataMutation, SetRowDataMutation, SetWorksheetRowIsAutoHeightMutation } from '@univerjs/sheets';
import { MoveSelectionCommand, MoveSelectionEnterAndTabCommand, RemoveColConfirmCommand, RemoveRowConfirmCommand } from '@univerjs/sheets-ui';
import { classifyNativeCommand, NATIVE_MENU_CONFIG, NATIVE_WRITING_COMMAND_IDS, numfmtRanges } from './native-policy.js';

test('native style/value and numfmt IDs match actual public Community exports', () => {
  for (const command of [SetBoldCommand, SetRangeValuesMutation, SetColDataMutation, SetRowDataMutation, SetWorksheetRowIsAutoHeightMutation]) assert.equal(classifyNativeCommand(command.id).kind, 'content');
  for (const command of [SetNumfmtMutation, RemoveNumfmtMutation]) assert.equal(classifyNativeCommand(command.id).kind, 'numfmt');
  for (const id of ['sheet.command.numfmt.set.numfmt', 'sheet.command.numfmt.add.decimal.command', 'sheet.command.numfmt.subtract.decimal.command']) assert.equal(classifyNativeCommand(id).kind, 'content');
  assert.ok(NATIVE_WRITING_COMMAND_IDS.includes(SetBoldCommand.id));
  assert.ok(NATIVE_WRITING_COMMAND_IDS.includes(InsertRowBeforeCommand.id));
  assert.equal(NATIVE_WRITING_COMMAND_IDS.some(id => !['content', 'numfmt', 'structure'].includes(classifyNativeCommand(id).kind)), false);
});

test('native row/column structural commands classify for stable-ID interception, not native mutations', () => {
  assert.deepEqual(classifyNativeCommand(InsertRowBeforeCommand.id), { kind: 'structure', axis: 'rows', operation: 'insert', placement: 'before' });
  assert.deepEqual(classifyNativeCommand(RemoveColCommand.id), { kind: 'structure', axis: 'columns', operation: 'delete' });
  assert.deepEqual(classifyNativeCommand(RemoveColConfirmCommand.id), { kind: 'structure', axis: 'columns', operation: 'delete' });
  assert.deepEqual(classifyNativeCommand(RemoveRowConfirmCommand.id), { kind: 'structure', axis: 'rows', operation: 'delete' });
  assert.deepEqual(classifyNativeCommand('sheet.command.insert-multi-cols-right'), { kind: 'structure', axis: 'columns', operation: 'insert', placement: 'after' });
  assert.deepEqual(classifyNativeCommand('sheet.command.insert-multi-rows-after'), { kind: 'structure', axis: 'rows', operation: 'insert', placement: 'after' });
  for (const id of ['sheet.mutation.insert-row', 'sheet.mutation.remove-rows', 'sheet.mutation.insert-col', 'sheet.mutation.remove-col']) assert.equal(classifyNativeCommand(id).kind, 'content');
});

test('unsupported and unknown content commands fail closed while selection/editing remains available', () => {
  for (const id of ['sheet.command.set-protection', 'sheet.command.future-unbridged-feature', 'sheet.mutation.future-data-write',
    'sheet.command.group-sheet-image', 'sheet.command.set-drawing-arrange', 'drawing.command.set-rotation']) assert.equal(classifyNativeCommand(id).kind, 'blocked');
  for (const id of ['sheet.command.add-worksheet-merge', 'sheet.command.insert-sheet', 'sheet.command.set-frozen']) assert.equal(classifyNativeCommand(id).kind, 'content');
  for (const id of ['sheet.operation.set-selections', 'sheet.operation.set-cell-edit-visible', 'sheet.command.scroll-view', 'sheet.operation.set-zoom-ratio',
    'drawing.operation.set-drawing-selected', 'doc.command.insert-text', 'formula.mutation.set-formula-calculation-result']) assert.equal(classifyNativeCommand(id).kind, 'pass');
  for (const command of [MoveSelectionCommand, MoveSelectionEnterAndTabCommand]) assert.equal(classifyNativeCommand(command.id).kind, 'pass');
});

test('only the built-in cell editor dynamic keyboard operations bypass the generic sheet operation guard', () => {
  for (const suffix of ['j9xz', 'A9_escaped-instance', 'new-123']) assert.equal(classifyNativeCommand(`sheet.operation.editor-__INTERNAL_EDITOR__DOCS_NORMAL-keyboard-${suffix}`).kind, 'pass');
  for (const id of ['sheet.operation.unknown-new-feature', 'sheet.operation.editor-other-keyboard-j9xz',
    'sheet.operation.editor-__INTERNAL_EDITOR__DOCS_NORMAL-keyboard-',
    'sheet.operation.editor-__INTERNAL_EDITOR__DOCS_NORMAL-keyboard-j9xz.extra',
    'sheet.operation.editor-__INTERNAL_EDITOR__DOCS_NORMAL-keyboard-j9xz\n']) assert.equal(classifyNativeCommand(id).kind, 'blocked');
});

test('registered OSS UI editors open while their final mutations stay guarded', () => {
  for (const id of ['sheet.operation.insert-hyper-link-toolbar', 'sheet.operation.add-note-popup',
    'sheet.operation.hide-data-validation-dropdown', 'sheet.operation.show-data-validation-dropdown',
    'sheet.operation.open-table-filter-panel', 'sheet.operation.open-table-selector',
    'sheet.operation.open-comment-panel']) assert.equal(classifyNativeCommand(id).kind, 'pass');
  assert.equal(classifyNativeCommand('sheet.mutation.future-ui-write').kind, 'blocked');
});

test('only normalized drawing geometry operations are permitted for view-level persistence', () => {
  for (const id of ['sheet.command.move-drawing', 'sheet.command.set-sheet-image', 'sheet.command.set-drawing-placement', 'sheet.mutation.set-drawing-apply']) assert.equal(classifyNativeCommand(id).kind, 'content');
  for (const id of ['sheet.command.insert-float-image', 'sheet.command.delete-drawing', 'sheet.command.insert-sheet-image', 'sheet.command.remove-sheet-image']) assert.equal(classifyNativeCommand(id).kind, 'blocked');
  assert.equal(NATIVE_MENU_CONFIG['sheet.command.set-drawing-arrange']?.hidden, true);
});

test('numfmt range extraction validates payloads and preserves sparse multi-format selections', () => {
  const first = { startRow: 0, endRow: 2, startColumn: 1, endColumn: 3 };
  const second = { startRow: 5, endRow: 5, startColumn: 0, endColumn: 0 };
  const result = numfmtRanges(SetNumfmtMutation.id, { values: { a: { ranges: [first] }, b: { ranges: [second] } } });
  assert.deepEqual(result, [first, second]); assert.notEqual(result[0], first);
  assert.deepEqual(numfmtRanges(RemoveNumfmtMutation.id, { ranges: [first, null, { ...first, endRow: -1 }, { ...first, startRow: 1.2 }, { ...first, endColumn: NaN }] }), [first]);
  assert.deepEqual(numfmtRanges('sheet.command.numfmt.set.numfmt', { ranges: [first] }), []);
  assert.deepEqual(numfmtRanges(SetNumfmtMutation.id, null), []);
});
