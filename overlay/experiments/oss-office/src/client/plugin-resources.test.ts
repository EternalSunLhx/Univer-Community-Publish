import assert from 'node:assert/strict';
import test from 'node:test';
import { decodeResourceEntries, encodeResourceEntries, RESOURCE_NAMES as names, type PluginResource } from '../shared/plugin-resources.js';

const resource = (name: string, value: unknown): PluginResource => ({ name, data: JSON.stringify(value) });
const parsed = (resources: PluginResource[]) => Object.fromEntries(resources.map(item => [item.name, JSON.parse(item.data) as unknown]));
const range = { startRow: 0, endRow: 4, startColumn: 0, endColumn: 2 };
const comment = (id: string) => ({ id, threadId: 'thread', personId: 'alice', dT: '2026-11-27', ref: 'A1', text: { dataStream: '评论\r\n' } });

test('official plugin resources round-trip independently by stable entity IDs', () => {
  const resources = [
    resource(names.conditionalFormatting, { 'sheet-1': [{ cfId: 'cf-1', ranges: [range], stopIfTrue: false, rule: { type: 'highlightCell' } }] }),
    resource(names.validation, { 'sheet-1': [{ uid: 'dv-1', type: 'list', ranges: [range], formula1: 'A,B' }] }),
    resource(names.filter, { 'sheet-1': { ref: range, filterColumns: [{ colId: 0, filters: { filters: ['A'] } }], cachedFilteredOut: [2] } }),
    resource(names.note, { 'sheet-1': { 1: { 2: { id: 'note-1', row: 1, col: 2, width: 200, height: 100, note: '备注' } } } }),
    resource(names.table, { 'sheet-1': { tables: [{ id: 'table-1', name: 'Sales', range, columns: [] }], tableFilteredOutRows: [2] } }),
    resource(names.threadComment, { 'sheet-1': [{ ...comment('root'), children: [{ ...comment('reply'), parentId: 'root' }] }] }),
  ];
  const entries = decodeResourceEntries(resources);
  assert.equal(Object.values(entries).filter(entry => entry.kind === 'threadComment').length, 2);
  assert.equal(Object.values(entries).filter(entry => entry.kind === 'filterColumn').length, 1);
  assert.deepEqual(parsed(encodeResourceEntries(entries)), parsed(resources));
});

test('disjoint rule and reply entities are merged without replacing another user resource', () => {
  const original = decodeResourceEntries([resource(names.threadComment, { 'sheet-1': [comment('root')] })]);
  const first = decodeResourceEntries([resource(names.threadComment, { 'sheet-1': [{ ...comment('root'), children: [{ ...comment('alice-reply'), parentId: 'root' }] }] })]);
  const second = decodeResourceEntries([resource(names.threadComment, { 'sheet-1': [{ ...comment('root'), children: [{ ...comment('bob-reply'), personId: 'bob', parentId: 'root' }] }] })]);
  const merged = { ...original, ...first, ...second };
  const output = parsed(encodeResourceEntries(merged))[names.threadComment] as Record<string, { children: { id: string }[] }[]>;
  assert.deepEqual(output['sheet-1']![0]!.children.map(item => item.id).sort(), ['alice-reply', 'bob-reply']);
});

test('unknown resource strings and empty known resource presence are preserved', () => {
  const opaque = { name: 'UPSTREAM_CUSTOM_PLUGIN', data: 'opaque: preserved byte-for-byte' };
  const output = encodeResourceEntries(decodeResourceEntries([opaque, resource(names.filter, {})]));
  assert.deepEqual(output.find(item => item.name === opaque.name), opaque);
  assert.deepEqual(parsed(output.filter(item => item.name === names.filter)), { [names.filter]: {} });
});

test('invalid or duplicate public entities fail explicitly instead of silently disappearing', () => {
  assert.throws(() => decodeResourceEntries([resource(names.validation, { 'sheet-1': [{ uid: 'same' }, { uid: 'same' }] })]), /Duplicate/u);
  assert.throws(() => decodeResourceEntries([resource(names.note, { 'sheet-1': { 0: { 0: { note: 'missing id' } } } })]), /identifier/u);
  assert.throws(() => decodeResourceEntries([{ name: names.table, data: '{broken' }]), SyntaxError);
});
