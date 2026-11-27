import type { IRange } from '@univerjs/core';
import * as CorePreset from '@univerjs/preset-sheets-core';
import * as ConditionalPreset from '@univerjs/preset-sheets-conditional-formatting';
import * as FilterPreset from '@univerjs/preset-sheets-filter';
import * as LinkPreset from '@univerjs/preset-sheets-hyper-link';
import * as ValidationPreset from '@univerjs/preset-sheets-data-validation';
import * as FindPreset from '@univerjs/preset-sheets-find-replace';
import * as NotePreset from '@univerjs/preset-sheets-note';
import * as SortPreset from '@univerjs/preset-sheets-sort';
import * as TablePreset from '@univerjs/preset-sheets-table';
import * as CommentPreset from '@univerjs/preset-sheets-thread-comment';
import * as ValidationCommands from '@univerjs/data-validation';
import * as CommentCommands from '@univerjs/thread-comment';

const publishedCommands = new Set<string>();
for (const exports of [CorePreset, ConditionalPreset, FilterPreset, LinkPreset, ValidationPreset, FindPreset, NotePreset, SortPreset, TablePreset, CommentPreset, ValidationCommands, CommentCommands]) {
  for (const value of Object.values(exports)) if (value && typeof value === 'object' && 'id' in value && typeof value.id === 'string'
    && 'type' in value && typeof value.type === 'number' && 'handler' in value) publishedCommands.add(value.id);
}
const unsupported = new Set(['sheet.command.set-drawing-arrange', 'sheet.command.group-sheet-image', 'sheet.command.ungroup-sheet-image',
  'sheet.command.toggle-flip-drawings', 'sheet.command.set-worksheet-background-image', 'sheet.command.add-worksheet-background-image',
  'sheet.command.delete-worksheet-background-image']);

export type NativeCommand = { kind: 'pass' | 'content' | 'numfmt' }
  | { kind: 'blocked'; reason: string }
  | { kind: 'structure'; axis: 'rows' | 'columns'; operation: 'insert' | 'delete'; placement?: 'before' | 'after' };

const structures = new Map<string, NativeCommand>();
for (const [axis, token] of [['rows', 'row'], ['columns', 'col']] as const) {
  for (const placement of ['before', 'after'] as const) structures.set(`sheet.command.insert-${token}-${placement}`, { kind: 'structure', axis, operation: 'insert', placement });
  for (const id of [`sheet.command.insert-${token}`, `sheet.command.insert-${token}-by-range`]) structures.set(id, { kind: 'structure', axis, operation: 'insert', placement: 'before' });
  for (const id of [`sheet.command.remove-${token}`, `sheet.command.remove-${token}-by-range`, `sheet.command.remove-${token}-confirm`]) structures.set(id, { kind: 'structure', axis, operation: 'delete' });
}
for (const [id, axis, placement] of [
  ['sheet.command.insert-multi-rows-above', 'rows', 'before'], ['sheet.command.insert-multi-rows-after', 'rows', 'after'],
  ['sheet.command.insert-multi-cols-before', 'columns', 'before'], ['sheet.command.insert-multi-cols-right', 'columns', 'after'],
] as const) structures.set(id, { kind: 'structure', axis, operation: 'insert', placement });

const content = new Set([
  'sheet.command.set-range-values', 'sheet.mutation.set-range-values', 'sheet.command.set-style',
  'sheet.command.set-bold', 'sheet.command.set-italic', 'sheet.command.set-underline', 'sheet.command.set-stroke',
  'sheet.command.set-font-family', 'sheet.command.set-font-size', 'sheet.command.set-text-color', 'sheet.command.reset-text-color',
  'sheet.command.set-background-color', 'sheet.command.reset-background-color', 'sheet.command.set-border',
  'sheet.command.set-border-basic', 'sheet.command.set-border-color', 'sheet.command.set-border-position', 'sheet.command.set-border-style',
  'sheet.command.set-horizontal-text-align', 'sheet.command.set-vertical-text-align', 'sheet.command.set-text-wrap',
  'sheet.command.set-text-rotation', 'sheet.command.set-shrink-to-fit',
  'sheet.command.set-range-bold', 'sheet.command.set-range-italic', 'sheet.command.set-range-underline', 'sheet.command.set-range-stroke',
  'sheet.command.set-range-font-family', 'sheet.command.set-range-fontsize', 'sheet.command.set-range-font-increase', 'sheet.command.set-range-font-decrease',
  'sheet.command.set-range-text-color', 'sheet.command.set-range-subscript', 'sheet.command.set-range-superscript',
  'sheet.command.clear-selection-all', 'sheet.command.clear-selection-content', 'sheet.command.clear-selection-format', 'sheet.command.auto-clear-content',
  'sheet.command.auto-fill', 'sheet.command.refill', 'sheet.command.copy-down', 'sheet.command.copy-right',
  'sheet.command.paste-by-short-key', 'sheet.command.paste-value', 'sheet.command.paste-format', 'sheet.command.paste-besides-border',
  'sheet.command.paste-col-width', 'sheet.command.set-once-format-painter', 'sheet.command.set-infinite-format-painter',
  'sheet.command.set-row-height', 'sheet.command.delta-row-height', 'sheet.command.delta-column-width',
  'sheet.command.set-worksheet-col-width', 'sheet.command.set-col-auto-width',
  'sheet.mutation.set-worksheet-row-height', 'sheet.mutation.set-worksheet-col-width', 'sheet.mutation.set-worksheet-row-auto-height',
  'sheet.command.set-row-data', 'sheet.command.set-col-data', 'sheet.mutation.set-row-data', 'sheet.mutation.set-col-data',
  'sheet.command.set-row-is-auto-height', 'sheet.mutation.set-worksheet-row-is-auto-height',
  'sheet.command.numfmt.set.numfmt', 'sheet.command.numfmt.set.percent', 'sheet.command.numfmt.set.currency',
  'sheet.command.numfmt.add.decimal.command', 'sheet.command.numfmt.subtract.decimal.command',
  // View code must validate and persist the normalized geometry after these public commands.
  'sheet.command.move-drawing', 'sheet.command.set-sheet-image', 'sheet.command.set-drawing-placement', 'sheet.mutation.set-drawing-apply',
]);

const pass = new Set([
  'sheet.command.select-range', 'sheet.operation.set-selections', 'sheet.command.set-worksheet-activate', 'sheet.operation.set-worksheet-active',
  'sheet.command.move-selection', 'sheet.command.move-selection-enter-tab',
  'sheet.command.scroll-view', 'sheet.command.scroll-view-reset', 'sheet.command.set-scroll-relative', 'sheet.command.scroll-to-cell',
  'sheet.operation.scroll-to-cell', 'sheet.operation.scroll-to-range', 'sheet.operation.set-scroll',
  'sheet.command.set-zoom-ratio', 'sheet.command.change-zoom-ratio', 'sheet.operation.set-zoom-ratio',
  'sheet.operation.set-activate-cell-edit', 'sheet.operation.set-cell-edit-visible', 'sheet.operation.set-cell-edit-visible-arrow', 'sheet.operation.set-cell-edit-visible-f2',
  'sheet.command.toggle-gridlines', 'sheet.mutation.toggle-gridlines', 'sheet.command.set-gridlines-color', 'sheet.mutation.set-gridlines-color',
  'sheet.command.set-row-header-width', 'sheet.operation.clear-drawing-transformer', 'sheet.operation.edit-sheet-image',
  'drawing.operation.set-drawing-selected', 'sidebar.operation.sheet-image', 'ui-sheet.command.show-menu-list',
  // Public preset UI entrypoints register these operations without exporting a
  // command object. They only open editors; final writes use the guards above.
  'sheet.operation.insert-hyper-link-toolbar', 'sheet.operation.add-note-popup',
  'sheet.operation.hide-data-validation-dropdown', 'sheet.operation.show-data-validation-dropdown',
  'sheet.operation.open-table-filter-panel', 'sheet.operation.open-table-selector',
  'sheet.operation.open-comment-panel',
]);

/** Menu controls use the same exact write IDs as the execution guard. */

/** IDs come from the public exports of the pinned Community 1.6.1 packages. */
export function classifyNativeCommand(id: string): NativeCommand {
  if (unsupported.has(id) || /permission|protection|defined-name/u.test(id)) return { kind: 'blocked', reason: '此功能尚未接入当前文件权限和导出。' };
  if (pass.has(id)) return { kind: 'pass' };
  // Internal document editing and formula calculation publish their final cell write separately.
  if (id.startsWith('doc.') || id.startsWith('formula.')) return { kind: 'pass' };
  if (structures.has(id)) return structures.get(id)!;
  if (id === 'sheet.mutation.set.numfmt' || id === 'sheet.mutation.remove.numfmt') return { kind: 'numfmt' };
  if (content.has(id)) return { kind: 'content' };
  if (publishedCommands.has(id)) return { kind: 'content' };
  // The public cell editor emits an instance-specific keyboard operation for Enter/Escape.
  // It does not bypass the final sheet mutation policy or persist document content itself.
  if (!/[\r\n]/u.test(id) && /^sheet\.operation\.editor-__INTERNAL_EDITOR__DOCS_NORMAL-keyboard-[\w-]+$/u.test(id)) return { kind: 'pass' };
  if (/^(?:sheet\.|sheet-permission\.|drawing\.|.*drawing.*(?:command|mutation))/.test(id)) return { kind: 'blocked', reason: '此原生操作尚未接入持久化协同。' };
  // Document-editor and formula-engine commands are internal to normal cell editing/calculation.
  // Their resulting sheet mutations still pass through the explicit policy above.
  return { kind: 'pass' };
}

function record(value: unknown): Record<string, unknown> { return value && typeof value === 'object' && !Array.isArray(value) ? value as Record<string, unknown> : {}; }
function validRange(value: unknown): value is IRange {
  const range = record(value);
  return ['startRow', 'endRow', 'startColumn', 'endColumn'].every(key => Number.isSafeInteger(range[key]) && Number(range[key]) >= 0)
    && Number(range.endRow) >= Number(range.startRow) && Number(range.endColumn) >= Number(range.startColumn);
}

/** Ranges identify affected cells; read their final style through public Facade APIs. */
export function numfmtRanges(id: string, params: unknown): IRange[] {
  const value = record(params);
  const candidates = id === 'sheet.mutation.remove.numfmt' ? value.ranges
    : id === 'sheet.mutation.set.numfmt' ? Object.values(record(value.values)).flatMap(item => {
      const ranges = record(item).ranges; return Array.isArray(ranges) ? ranges : [];
    }) : [];
  return Array.isArray(candidates) ? candidates.filter(validRange).map(range => ({ ...range })) : [];
}

const hidden = [
  'sheet.command.add-worksheet-merge', 'sheet.command.add-worksheet-merge-all', 'sheet.command.add-worksheet-merge-horizontal',
  'sheet.command.add-worksheet-merge-vertical', 'sheet.command.remove-worksheet-merge',
  'sheet.command.insert-sheet', 'sheet.command.remove-sheet', 'sheet.command.remove-sheet-confirm', 'sheet.command.copy-sheet',
  'sheet.command.set-worksheet-name', 'sheet.command.set-worksheet-hidden', 'sheet.command.set-worksheet-show', 'sheet.command.set-worksheet-order',
  'sheet.command.move-rows', 'sheet.command.move-cols', 'sheet.command.move-range', 'sheet.command.reorder-range',
  'sheet.command.insert-range-move-down', 'sheet.command.insert-range-move-right', 'sheet.command.delete-range-move-left', 'sheet.command.delete-range-move-up',
  'sheet.command.set-frozen', 'sheet.command.cancel-frozen', 'sheet.command.set-row-frozen', 'sheet.command.set-col-frozen', 'sheet.command.set-selection-frozen',
  'sheet.command.set-rows-hidden', 'sheet.command.set-col-hidden', 'sheet.command.set-selected-cols-visible', 'sheet.command.set-selected-rows-visible',
  'sheet.command.set-specific-rows-visible', 'sheet.command.set-col-visible-on-cols',
  'sheet.command.add-range-protection', 'sheet.command.add-worksheet-protection', 'sheet.command.set-worksheet-protection',
  'sheet.command.set-protection', 'sheet.command.set-worksheet-permission-points', 'sheet.command.set-range-protection-from-context-menu',
  'sheet.command.view-sheet-permission-from-context-menu', 'sheet.command.view-sheet-permission-from-sheet-bar',
  'sheet.command.insert-defined-name', 'sheet.command.set-defined-name', 'sheet.command.remove-defined-name', 'sidebar.operation.defined-name',
  'sheet.command.set-overline', 'sheet.command.split-text-to-columns', 'sheet.command.toggle-cell-checkbox',
  'sheet.command.set-drawing-arrange', 'sheet.command.group-sheet-image', 'sheet.command.ungroup-sheet-image',
  'sheet.command.set-worksheet-background-image', 'sheet.command.add-worksheet-background-image', 'sheet.command.delete-worksheet-background-image',
];
export const NATIVE_MENU_CONFIG: Record<string, { hidden: boolean }> = Object.fromEntries(hidden
  .filter(id => unsupported.has(id) || /permission|protection|defined-name/u.test(id))
  .map(id => [id, { hidden: true }]));
export const NATIVE_WRITING_COMMAND_IDS = [...new Set([...content, ...structures.keys(), ...publishedCommands])]
  .filter(id => ['content', 'numfmt', 'structure'].includes(classifyNativeCommand(id).kind));
