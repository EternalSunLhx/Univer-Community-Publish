import type { DatabaseSync } from 'node:sqlite';
import { HttpError } from '../errors.js';

export function isRetiredAccount(database: DatabaseSync, userId: string): boolean {
  if (!database.prepare("SELECT 1 FROM sqlite_master WHERE type = 'table' AND name = 'community_account_migrations'").get()) return false;
  return Boolean(database.prepare('SELECT 1 FROM community_account_migrations WHERE source_user_id = ?').get(userId));
}

/** Check again at mutation admission, after any queued account transfer. */
export function assertActiveAccount(database: DatabaseSync, userId: string, recipient = false): void {
  if (isRetiredAccount(database, userId)) throw new HttpError(recipient ? 409 : 403, 'ACCOUNT_MIGRATED',
    recipient ? '该账号已迁移，请重新搜索并选择现有账号。' : '该账号已关联到原账号，请重新登录后继续。');
}

export function assertOperationActor(database: DatabaseSync, value: unknown): void {
  const userId = typeof value === 'string' ? value : value && typeof value === 'object' && 'user' in value
    ? (value as { user?: { id?: unknown } }).user?.id : undefined;
  if (typeof userId === 'string') assertActiveAccount(database, userId);
}
