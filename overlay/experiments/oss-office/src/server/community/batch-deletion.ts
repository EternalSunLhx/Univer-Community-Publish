import type { DatabaseSync } from 'node:sqlite';
import { ApplicationError } from '../../../../../apps/workspace/server/src/middleware/errors.js';
import { MAX_BATCH_ITEMS, type BatchItemResult, type BatchMutationResult } from '../../shared/batch-operation.js';
import { HttpError, identifier, invalid } from '../errors.js';
import type { CommunityCatalog } from './catalog.js';

export function batchIds(body: unknown, key: 'nodeIds' | 'batchIds'): string[] {
  if (!body || typeof body !== 'object' || Array.isArray(body) || Object.keys(body).length !== 1 || !Object.hasOwn(body, key)) throw invalid();
  const values = (body as Record<string, unknown>)[key];
  if (!Array.isArray(values) || values.length < 1 || values.length > MAX_BATCH_ITEMS) {
    throw invalid(`请选择 1 到 ${MAX_BATCH_ITEMS} 个项目。`);
  }
  // Validate every member before acquiring the gate or changing any item.
  return [...new Set(values.map(identifier))];
}

export function batchResult(results: BatchItemResult[]): BatchMutationResult {
  return { results, deleted: results.filter(item => item.status === 'deleted').length,
    covered: results.filter(item => item.status === 'covered').length, failed: results.filter(item => item.status === 'failed').length };
}

export function batchFailure(id: string, error?: unknown): BatchItemResult {
  const known = error instanceof HttpError || error instanceof ApplicationError;
  if (!error || known && [401, 403, 404].includes(error.status)) {
    return { id, status: 'failed', code: 'NOT_FOUND', message: '项目不存在或无权执行此操作。' };
  }
  const blockers: Record<string, string> = {
    NESTED_TRASH_BATCH: '请先永久删除或恢复目录内尚未处理的回收站项目。',
    ACTIVE_WORKTREE_RESOURCE_REFERENCE: '内容仍被其他工作区引用，暂时无法永久删除。',
    ACTIVE_UPLOAD_REFERENCE: '目录中仍有未完成的上传，请稍后重试。',
  };
  if (known && Object.hasOwn(blockers, error.code)) return { id, status: 'failed', code: error.code, message: blockers[error.code]! };
  return { id, status: 'failed', code: 'DELETE_FAILED', message: '此项目未能删除，请刷新列表后重试。' };
}

export function nodeAncestors(database: DatabaseSync, id: string): string[] {
  return (database.prepare(`WITH RECURSIVE ancestry(id, parent_id, depth) AS (
    SELECT id, parent_id, 0 FROM nodes WHERE id = ?
    UNION ALL SELECT parent.id, parent.parent_id, ancestry.depth + 1 FROM nodes AS parent JOIN ancestry ON parent.id = ancestry.parent_id
  ) SELECT id FROM ancestry WHERE depth > 0 ORDER BY depth`).all(id) as { id: string }[]).map(row => row.id);
}

export async function trashSelectedNodes(catalog: CommunityCatalog, userId: string, ids: readonly string[]): Promise<BatchMutationResult> {
  return catalog.mutations.run(async () => {
    const selected = ids.map(id => ({ id, ancestors: nodeAncestors(catalog.database.connection, id),
      active: catalog.database.connection.prepare('SELECT 1 FROM nodes WHERE id = ? AND trash_batch_id IS NULL').get(id) !== undefined }));
    const results = new Map<string, BatchItemResult>(), deleted = new Set<string>();
    for (const item of [...selected].sort((left, right) => left.ancestors.length - right.ancestors.length)) {
      if (item.active && item.ancestors.some(id => deleted.has(id))) {
        results.set(item.id, { id: item.id, status: 'covered' }); continue;
      }
      try {
        await catalog.trash.trashNode(userId, item.id);
        deleted.add(item.id); results.set(item.id, { id: item.id, status: 'deleted' });
      } catch (error) { results.set(item.id, batchFailure(item.id, error)); }
    }
    return batchResult(ids.map(id => results.get(id)!));
  });
}
