import assert from 'node:assert/strict';
import test from 'node:test';
import { MAX_BATCH_ITEMS, parseBatchResult } from '../shared/batch-operation.js';

const mixed = () => ({ results: [{ id: 'folder', status: 'deleted' }, { id: 'child', status: 'covered' },
  { id: 'revoked', status: 'failed', code: 'FORBIDDEN', message: '权限已改变。' }], deleted: 1, covered: 1, failed: 1 });
const ids = ['folder', 'child', 'revoked'];

test('a complete mixed result preserves failures and counts ancestor-covered selections separately', () => {
  assert.deepEqual(parseBatchResult(mixed(), ids), mixed());
  assert.deepEqual(parseBatchResult(mixed(), [...ids, 'folder']), mixed());
});

test('partial, unrelated and duplicate item results cannot be used to clear a batch selection', () => {
  for (const results of [mixed().results.slice(0, 2), [...mixed().results, { id: 'other', status: 'deleted' }],
    [mixed().results[0], mixed().results[0], mixed().results[2]], mixed().results.map((row, index) => index === 1 ? { ...row, id: 'other' } : row)]) {
    assert.throws(() => parseBatchResult({ ...mixed(), results }, ids), /批量操作结果无效/u);
  }
});

test('incorrect aggregate counts and malformed item statuses are rejected instead of announcing success', () => {
  for (const value of [null, [], {}, { ...mixed(), failed: 0 }, { ...mixed(), deleted: 2 }, { ...mixed(), covered: 1.5 },
    { ...mixed(), results: mixed().results.map(row => ({ ...row, status: 'success' })) },
    { ...mixed(), results: mixed().results.map(row => ({ ...row, message: { raw: 'private error' } })) }]) {
    assert.throws(() => parseBatchResult(value, ids), /批量操作结果无效/u);
  }
});

test('invalid empty and oversized request sets cannot be accepted as a successful operation', () => {
  assert.throws(() => parseBatchResult({ results: [], deleted: 0, covered: 0, failed: 0 }, []));
  const oversized = Array.from({ length: MAX_BATCH_ITEMS + 1 }, (_, index) => String(index));
  assert.throws(() => parseBatchResult({ results: oversized.map(id => ({ id, status: 'deleted' })),
    deleted: oversized.length, covered: 0, failed: 0 }, oversized));
});
