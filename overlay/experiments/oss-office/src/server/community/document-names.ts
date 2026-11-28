import type { DatabaseSync } from 'node:sqlite';
import { HttpError, invalid } from '../errors.js';

export function validNodeName(value: unknown, maximum = 180): string {
  if (typeof value !== 'string' || !value.trim() || value.length > maximum) throw invalid(`名称不能为空，且不能超过 ${maximum} 个字符。`);
  return value.trim();
}

const key = (name: string) => name.trim().normalize('NFC').toLowerCase();
function shortened(name: string, maximum: number) {
  let value = name.slice(0, maximum);
  if (/[\uD800-\uDBFF]$/u.test(value)) value = value.slice(0, -1);
  return value.trimEnd();
}

/** The data directory already permits one server process. Serialize its namespace writes,
 * including the asynchronous blob publication; never keep a SQLite transaction over await. */
export class CatalogNames {
  private tail: Promise<void> = Promise.resolve();
  private closing = false;
  constructor(private readonly database: DatabaseSync) {}

  async run<T>(operation: () => Promise<T>): Promise<T> {
    if (this.closing) throw new HttpError(503, 'STOPPING', '文件服务正在停止，请稍后重试。');
    const previous = this.tail;
    let release!: () => void;
    this.tail = new Promise<void>(resolve => { release = resolve; });
    await previous;
    try { return await operation(); } finally { release(); }
  }

  private occupied(spaceId: string, parentId: string | null, excludeId = ''): Set<string> {
    const rows = this.database.prepare(`SELECT name FROM nodes
      WHERE space_id = ? AND parent_id IS ? AND trash_batch_id IS NULL AND id <> ?`).all(spaceId, parentId, excludeId) as { name: string }[];
    return new Set(rows.map(row => key(row.name)));
  }

  uniqueName(spaceId: string, parentId: string | null, requested: string, maximum = 180): string {
    const name = validNodeName(requested, maximum), occupied = this.occupied(spaceId, parentId);
    if (!occupied.has(key(name))) return name;
    let base = name, start = 2;
    const numbered = /^(.*) \(([1-9]\d*)\)$/u.exec(name), sequence = Number(numbered?.[2]);
    // Two dialogs may suggest the same numbered name; continue that sequence on collision.
    if (numbered && Number.isSafeInteger(sequence) && sequence <= Number.MAX_SAFE_INTEGER - occupied.size - 2) {
      base = numbered[1]!; start = sequence + 1;
    }
    for (let offset = 0; offset <= occupied.size + 1; offset++) {
      const suffix = ` (${start + offset})`, candidate = shortened(base, maximum - suffix.length) + suffix;
      if (!occupied.has(key(candidate))) return candidate;
    }
    throw new HttpError(409, 'NAME_CONFLICT', '当前目录的名称无法分配，请换一个名称。');
  }

  assertAvailable(spaceId: string, parentId: string | null, name: string, excludeId: string): void {
    if (this.occupied(spaceId, parentId, excludeId).has(key(name))) {
      throw new HttpError(409, 'NAME_CONFLICT', '当前目录已存在同名文件或文件夹，请换一个名称。');
    }
  }

  async close(): Promise<void> { this.closing = true; await this.tail; }
}
