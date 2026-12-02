import { AsyncLocalStorage } from 'node:async_hooks';
import { HttpError } from '../errors.js';

/** Order catalog/ACL changes against asynchronous content commits in this single process.
 * Always acquire this gate before a document room or the name allocator. */
export class MutationGate {
  private readonly context = new AsyncLocalStorage<{ active: boolean }>();
  private tail: Promise<void> = Promise.resolve();
  private closing = false;

  async run<T>(operation: () => Promise<T>): Promise<T> {
    if (this.context.getStore()?.active) return operation();
    if (this.closing) throw new HttpError(503, 'STOPPING', '文件服务正在停止，请稍后重试。');
    const previous = this.tail;
    let release!: () => void;
    this.tail = new Promise<void>(resolve => { release = resolve; });
    await previous;
    const scope = { active: true };
    try { return await this.context.run(scope, operation); }
    finally { scope.active = false; release(); }
  }

  /** Upstream routers call these module methods directly, so protect them at composition. */
  methods<T extends object>(module: T, keys: readonly (keyof T)[], admit?: (key: keyof T, args: readonly unknown[]) => void): T {
    const result = { ...module };
    for (const key of keys) {
      const method = module[key];
      if (typeof method !== 'function') throw new Error(`Missing lifecycle method: ${String(key)}`);
      Reflect.set(result, key, (...args: unknown[]) => this.run(() => { admit?.(key, args); return Reflect.apply(method, module, args); }));
    }
    return result;
  }

  async close() { this.closing = true; await this.tail; this.context.disable(); }
}
