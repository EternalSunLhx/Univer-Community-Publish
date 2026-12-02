import type { DatabaseSync } from 'node:sqlite';
import type { AccessResolver } from '../../../../../apps/workspace/server/src/modules/access/index.js';
import type { TrashModule } from '../../../../../apps/workspace/server/src/modules/trash/trash.types.js';
import type { BlobStore } from '../../../../../apps/workspace/server/src/integrations/blob/blob-store.js';
import { ApplicationError } from '../../../../../apps/workspace/server/src/middleware/errors.js';
import { HttpError, invalid } from '../errors.js';
import type { MutationGate } from './mutation-gate.js';
import type { BatchItemResult, BatchMutationResult } from '../../shared/batch-operation.js';
import { batchFailure, batchResult, nodeAncestors } from './batch-deletion.js';
import { assertActiveAccount } from './account-status.js';

const DAY = 24 * 60 * 60 * 1000;
export const DEFAULT_TRASH_RETENTION_DAYS = 30;
export interface TrashPolicy { retentionDays: number; canManage: boolean; defaultRetentionDays: number }
export interface TrashSweepResult { removed: number; blocked: number }
type Batch = { id: string; space_id: string; root_node_id: string };

/** Product-private policy and recoverable disk cleanup; never alter the upstream schema version. */
export class CommunityTrashManagement {
  private timer?: ReturnType<typeof setInterval>;
  private running?: Promise<TrashSweepResult>;
  private closed = false;
  private collectDocuments?: (ids: readonly string[]) => Promise<void>;

  constructor(private readonly options: { database: DatabaseSync; access: AccessResolver; trash: TrashModule;
    mutations: MutationGate; blobs: BlobStore; now: () => number; expireUploads: (at: number, limit: number) => Promise<number> }) {
    options.database.exec(`CREATE TABLE IF NOT EXISTS community_trash_policies (
      space_id TEXT PRIMARY KEY REFERENCES spaces(id) ON DELETE CASCADE,
      retention_days INTEGER NOT NULL CHECK (retention_days BETWEEN 0 AND 3650),
      updated_at INTEGER NOT NULL
    );
    CREATE TABLE IF NOT EXISTS community_document_cleanup_jobs (
      document_id TEXT PRIMARY KEY, created_at INTEGER NOT NULL
    );`);
  }

  private async space(userId: string, spaceId: string, manage = false) {
    assertActiveAccount(this.options.database, userId);
    const space = await this.options.access.resolveSpace(userId, spaceId);
    if (!space || !space.capabilities.viewTrash) throw new HttpError(404, 'NOT_FOUND', '回收站不存在或无权访问。');
    if (manage && space.ownerUserId !== userId) throw new HttpError(403, 'FORBIDDEN', '只有空间所有者可以永久删除文件和设置回收站策略。');
    return space;
  }

  async policy(userId: string, spaceId: string): Promise<TrashPolicy> {
    const space = await this.space(userId, spaceId);
    const row = this.options.database.prepare('SELECT retention_days FROM community_trash_policies WHERE space_id = ?').get(spaceId) as { retention_days: number } | undefined;
    return { retentionDays: row?.retention_days ?? 0, canManage: space.ownerUserId === userId, defaultRetentionDays: DEFAULT_TRASH_RETENTION_DAYS };
  }

  async setPolicy(userId: string, spaceId: string, retentionDays: unknown): Promise<TrashPolicy> {
    if (typeof retentionDays !== 'number' || !Number.isInteger(retentionDays) || retentionDays < 0 || retentionDays > 3650) {
      throw invalid('保留天数必须是 0 到 3650 的整数；0 表示关闭自动清理。');
    }
    return this.options.mutations.run(async () => {
      await this.space(userId, spaceId, true);
      this.options.database.prepare(`INSERT INTO community_trash_policies (space_id, retention_days, updated_at) VALUES (?, ?, ?)
        ON CONFLICT(space_id) DO UPDATE SET retention_days = excluded.retention_days, updated_at = excluded.updated_at`).run(spaceId, retentionDays, this.options.now());
      // Enabling is explicit. Saving never synchronously deletes existing trash.
      return this.policy(userId, spaceId);
    });
  }

  async list(userId: string, spaceId: string, page: { cursor: unknown; limit: unknown }) {
    const result = await this.options.trash.list(userId, spaceId, page);
    const space = await this.space(userId, spaceId);
    return { ...result, items: result.items.map(item => ({ ...item, capabilities: { ...item.capabilities,
      removePermanently: space.ownerUserId === userId && item.capabilities.removePermanently } })) };
  }

  private batch(id: string): Batch {
    const row = this.options.database.prepare(`SELECT batch.id, batch.space_id, batch.root_node_id FROM trash_batches AS batch
      JOIN nodes AS root ON root.id = batch.root_node_id
      WHERE batch.id = ? AND batch.restored_at IS NULL AND root.trash_batch_id = batch.id`).get(id) as Batch | undefined;
    if (!row) throw new HttpError(404, 'NOT_FOUND', '回收站项目不存在。');
    return row;
  }

  private async remove(userId: string, batch: Batch): Promise<void> {
    await this.space(userId, batch.space_id, true);
    const descendants = `WITH RECURSIVE descendants(id) AS (
      SELECT id FROM nodes WHERE id = ? UNION ALL SELECT child.id FROM nodes AS child JOIN descendants ON child.parent_id = descendants.id
    )`;
    if (this.options.database.prepare(`${descendants} SELECT 1 FROM blob_upload_sessions WHERE target_parent_node_id IN (SELECT id FROM descendants)
      AND state IN ('waiting_for_upload', 'uploaded', 'verifying') LIMIT 1`).get(batch.root_node_id)) {
      throw new HttpError(409, 'ACTIVE_UPLOAD_REFERENCE', '目录中仍有未完成的上传，请稍后再永久删除。');
    }
    const documents = this.options.database.prepare(`WITH RECURSIVE descendants(id) AS (
      SELECT id FROM nodes WHERE id = ? UNION ALL SELECT child.id FROM nodes AS child JOIN descendants ON child.parent_id = descendants.id
    ) SELECT resource.id FROM resources AS resource WHERE resource.node_id IN (SELECT id FROM descendants)`).all(batch.root_node_id) as { id: string }[];
    // Queue before the upstream transaction: a crash after metadata deletion must not lose cleanup.
    // A failed/blocked deletion is harmless because every queued ID is checked for live references.
    const enqueue = this.options.database.prepare('INSERT OR IGNORE INTO community_document_cleanup_jobs (document_id, created_at) VALUES (?, ?)');
    for (const document of documents) enqueue.run(document.id, this.options.now());
    // Completed upload receipts outlive their folder. Detach only terminal sessions from
    // deleted parents; active sessions above remain protected instead of violating their FK.
    this.options.database.prepare(`${descendants} UPDATE blob_upload_sessions SET target_parent_node_id = NULL
      WHERE target_parent_node_id IN (SELECT id FROM descendants) AND state IN ('completed', 'failed', 'expired', 'aborted')`).run(batch.root_node_id);
    await this.options.trash.removePermanently(userId, batch.id);
  }

  async removePermanently(userId: string, batchId: string): Promise<void> {
    return this.options.mutations.run(async () => {
      const batch = this.batch(batchId);
      await this.space(userId, batch.space_id, true);
      await this.expireUploads();
      await this.remove(userId, batch);
      await this.cleanup().catch(() => this.reportCleanupFailure());
    });
  }

  async removeSelected(userId: string, spaceId: string, ids: readonly string[]): Promise<BatchMutationResult> {
    return this.options.mutations.run(async () => {
      await this.space(userId, spaceId, true);
      await this.expireUploads();
      const results = new Map<string, BatchItemResult>();
      const selected: { batch: Batch; depth: number }[] = [];
      for (const id of ids) {
        try {
          const batch = this.batch(id);
          if (batch.space_id !== spaceId) { results.set(id, batchFailure(id)); continue; }
          selected.push({ batch, depth: nodeAncestors(this.options.database, batch.root_node_id).length });
        } catch (error) { results.set(id, batchFailure(id, error)); }
      }
      // Resolve selected nested batches before selected parents. Unselected nested batches
      // retain the upstream blocker, so selecting a parent never expands the chosen set.
      for (const item of selected.sort((left, right) => right.depth - left.depth)) {
        try { await this.remove(userId, item.batch); results.set(item.batch.id, { id: item.batch.id, status: 'deleted' }); }
        catch (error) { results.set(item.batch.id, batchFailure(item.batch.id, error)); }
      }
      await this.cleanup().catch(() => this.reportCleanupFailure());
      return batchResult(ids.map(id => results.get(id)!));
    });
  }

  private async removeBatches(userId: string, spaceId: string, cutoff?: number): Promise<TrashSweepResult> {
    await this.space(userId, spaceId, true);
    let pending = this.options.database.prepare(`SELECT batch.id FROM trash_batches AS batch JOIN nodes AS root ON root.id = batch.root_node_id
      WHERE batch.space_id = ? AND batch.restored_at IS NULL AND root.trash_batch_id = batch.id
      ${cutoff === undefined ? '' : 'AND batch.created_at <= ?'} ORDER BY batch.created_at DESC, batch.id`).all(...(cutoff === undefined ? [spaceId] : [spaceId, cutoff])) as { id: string }[];
    let removed = 0;
    // A parent can become removable after its nested batch is processed later in this pass.
    while (pending.length) {
      const next: typeof pending = [];
      let progress = false;
      for (const row of pending) {
        try { await this.remove(userId, this.batch(row.id)); removed++; progress = true; }
        catch (error) {
          if ((error instanceof ApplicationError || error instanceof HttpError)
            && ['NESTED_TRASH_BATCH', 'ACTIVE_WORKTREE_RESOURCE_REFERENCE', 'ACTIVE_UPLOAD_REFERENCE'].includes(error.code)) next.push(row);
          else throw error;
        }
      }
      pending = next;
      if (!progress) break;
    }
    return { removed, blocked: pending.length };
  }

  async empty(userId: string, spaceId: string): Promise<TrashSweepResult> {
    return this.options.mutations.run(async () => {
      await this.space(userId, spaceId, true);
      await this.expireUploads();
      const result = await this.removeBatches(userId, spaceId);
      await this.cleanup().catch(() => this.reportCleanupFailure());
      return result;
    });
  }

  private async cleanup(): Promise<void> {
    const db = this.options.database;
    let failed = false;
    if (this.collectDocuments) {
      for (const row of db.prepare('SELECT document_id FROM community_document_cleanup_jobs ORDER BY created_at, document_id').all() as { document_id: string }[]) {
        try {
          if (!db.prepare('SELECT 1 FROM resources WHERE id = ?').get(row.document_id)) await this.collectDocuments([row.document_id]);
          db.prepare('DELETE FROM community_document_cleanup_jobs WHERE document_id = ?').run(row.document_id);
        } catch { failed = true; }
      }
    }
    // Community blob objects are manifests. Native/sheet images live in DocumentStore and are
    // removed by collectDocuments. Do not consume unrelated upstream Univer asset-store jobs.
    const jobs = db.prepare(`SELECT id, object_key FROM object_deletion_jobs WHERE next_attempt_at <= ?
      AND (lease_expires_at IS NULL OR lease_expires_at <= ?)
      AND reason IN ('blob_resource_deleted', 'blob_content_replaced', 'blob_upload_abandoned') ORDER BY created_at, id`).all(this.options.now(), this.options.now()) as { id: string; object_key: string }[];
    for (const job of jobs) {
      const referenced = db.prepare(`SELECT 1 FROM blob_resources WHERE object_key = ?
        UNION ALL SELECT 1 FROM univer_assets WHERE object_key = ?
        UNION ALL SELECT 1 FROM blob_upload_sessions WHERE object_key = ? AND state IN ('waiting_for_upload', 'uploaded', 'verifying')
        UNION ALL SELECT 1 FROM univer_asset_uploads WHERE object_key = ? LIMIT 1`).get(job.object_key, job.object_key, job.object_key, job.object_key);
      if (referenced) continue;
      try {
        await this.options.blobs.delete(job.object_key);
        db.prepare('DELETE FROM object_deletion_jobs WHERE id = ?').run(job.id);
      } catch {
        failed = true;
        db.prepare(`UPDATE object_deletion_jobs SET attempt_count = attempt_count + 1, next_attempt_at = ?, updated_at = ?,
          last_error_code = 'DELETE_FAILED', last_error_message = 'Object cleanup will be retried.' WHERE id = ?`).run(this.options.now() + 60_000, this.options.now(), job.id);
      }
    }
    if (failed) throw new HttpError(503, 'CLEANUP_PENDING', '部分磁盘清理尚未完成，将在后续任务中重试。');
  }

  private reportCleanupFailure() { console.warn('Trash cleanup did not finish; pending cleanup will be retried.'); }

  private async expireUploads(): Promise<void> {
    // Reuse the product's atomic session/operation expiry and abandonment journal. Do not
    // run its full maintenance: this manager must retain its own reference-checked deletion.
    const at = this.options.now(), limit = 200;
    while (await this.options.expireUploads(at, limit) >= limit) { /* Drain beyond one page. */ }
  }

  runMaintenance(): Promise<TrashSweepResult> {
    if (this.closed) return Promise.resolve({ removed: 0, blocked: 0 });
    if (this.running) return this.running;
    this.running = this.options.mutations.run(async () => {
      const result = { removed: 0, blocked: 0 };
      let failed = false;
      try { await this.expireUploads(); } catch { failed = true; }
      const policies = this.options.database.prepare(`SELECT policy.space_id, policy.retention_days, space.owner_user_id
        FROM community_trash_policies AS policy JOIN spaces AS space ON space.id = policy.space_id WHERE policy.retention_days > 0`).all() as { space_id: string; retention_days: number; owner_user_id: string }[];
      for (const policy of policies) {
        try {
          const sweep = await this.removeBatches(policy.owner_user_id, policy.space_id, this.options.now() - policy.retention_days * DAY);
          result.removed += sweep.removed; result.blocked += sweep.blocked;
        } catch { failed = true; }
      }
      try { await this.cleanup(); } catch { failed = true; }
      if (failed) throw new HttpError(503, 'TRASH_MAINTENANCE_FAILED', '部分回收站任务未完成，将在后续任务中重试。');
      return result;
    }).finally(() => { this.running = undefined; });
    return this.running;
  }

  async start(collectDocuments: (ids: readonly string[]) => Promise<void>, intervalMs = 60 * 60 * 1000) {
    this.collectDocuments = collectDocuments;
    await this.runMaintenance().catch(() => this.reportCleanupFailure());
    if (intervalMs > 0 && !this.closed) {
      this.timer = setInterval(() => { void this.runMaintenance().catch(() => this.reportCleanupFailure()); }, intervalMs);
      this.timer.unref();
    }
  }

  async close(): Promise<void> {
    this.closed = true;
    if (this.timer) clearInterval(this.timer);
    await this.running?.catch(() => {});
  }
}
