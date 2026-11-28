import * as Y from 'yjs';
import { LocalEditOrigin } from './model-binding.js';
import { readDocument } from '../shared/model.js';

export const SERVER_ORIGIN = Symbol('server-update');
const CACHE_ORIGIN = Symbol('browser-cache');

export interface SyncStatus {
  connected: boolean;
  ready: boolean;
  pending: number;
  terminal: boolean;
  message: string;
  recovery?: string;
  historyGeneration?: number;
}

export interface AtomicCommitInput {
  operationId: string;
  baseVersion: string;
  update: Uint8Array;
  reason?: string;
  captureHistory?: boolean;
}

export function toBase64(bytes: Uint8Array): string {
  let text = '';
  for (let index = 0; index < bytes.length; index += 16_384) text += String.fromCharCode(...bytes.subarray(index, index + 16_384));
  return btoa(text);
}

export function fromBase64(text: string): Uint8Array {
  return Uint8Array.from(atob(text), (character) => character.charCodeAt(0));
}

export function newId(): string {
  return crypto.randomUUID?.() ?? Array.from(crypto.getRandomValues(new Uint8Array(16)), (value) => value.toString(16).padStart(2, '0')).join('');
}

export class RoomSync {
  private socket: WebSocket | null = null;
  private timer: ReturnType<typeof setTimeout> | null = null;
  private disposed = false;
  private synced = false;
  private ready = false;
  private terminal = false;
  private terminalReason = '';
  private retryDelay = 500;
  private pending = new Map<string, { data: Uint8Array; epoch: number }>();
  private cacheAvailable = true;
  private version = '';
  private cacheEpoch = 0;
  private recovery: string | undefined;
  private protectedRecovery: string | undefined;
  private hadCache = false;
  private hasSynced = false;
  private historyGeneration = 0;
  private atomicPending = 0;
  private readonly ownOperations = new Map<string, { origin: unknown; applied: boolean }>();

  constructor(
    readonly doc: Y.Doc,
    private readonly url: string,
    private role: 'viewer' | 'editor',
    private readonly cacheKey: string,
    private readonly onStatus: (status: SyncStatus) => void,
  ) {
    if (role === 'editor') {
      try {
        const cache = localStorage.getItem(cacheKey);
        if (cache) {
          this.hadCache = true;
          const saved = cache.startsWith('{') ? JSON.parse(cache) as { data: string; epoch: number } : { data: cache, epoch: 0 };
          Y.applyUpdate(doc, fromBase64(saved.data), CACHE_ORIGIN);
          this.cacheEpoch = Number.isSafeInteger(saved.epoch) && saved.epoch >= 0 ? saved.epoch : 0;
        }
        this.recovery = localStorage.getItem(`${cacheKey}:recovery`) ?? undefined;
        this.protectedRecovery = localStorage.getItem(`${cacheKey}:pending-recovery`) ?? undefined;
      } catch { this.cacheAvailable = false; }
    }
    doc.on('update', this.onUpdate);
    window.addEventListener('beforeunload', this.onBeforeUnload);
  }

  get isReady() { return this.ready; }
  get isTerminal() { return this.terminal; }
  get isSaved() { return this.synced && this.pending.size === 0 && !this.atomicPending && !this.terminal; }
  get currentVersion() { return this.version; }
  get currentEpoch() { return Number(this.doc.getMap('meta').get('structureEpoch') ?? 0); }

  start() { this.connect(); }

  setRole(role: 'viewer' | 'editor') {
    if (this.disposed || this.terminal || role === this.role) return;
    if (this.pending.size || this.atomicPending) throw new Error('尚有未确认编辑，请先保留草稿并重新打开文件。');
    this.role = role; this.ready = false; this.synced = false;
    if (this.timer) { clearTimeout(this.timer); this.timer = null; }
    const socket = this.socket; this.socket = null; socket?.close(); this.connect();
  }

  block(message: string, draft?: string) {
    if (this.disposed || this.terminal) return;
    this.terminal = true; this.synced = false; this.terminalReason = message;
    if (this.timer) { clearTimeout(this.timer); this.timer = null; }
    this.preserveRejectedDraft(draft);
    const socket = this.socket; this.socket = null; this.report(message); socket?.close();
  }

  private persistCache() {
    if (this.role !== 'editor') return;
    try {
      this.cacheEpoch = this.pending.size ? Math.min(...[...this.pending.values()].map(value => value.epoch)) : this.currentEpoch;
      localStorage.setItem(this.cacheKey, JSON.stringify({ data: toBase64(Y.encodeStateAsUpdate(this.doc)), epoch: this.cacheEpoch }));
    }
    catch { this.cacheAvailable = false; }
  }

  private onUpdate = (update: Uint8Array, origin: unknown) => {
    if (this.disposed || this.terminal) return;
    if (origin === SERVER_ORIGIN || origin === CACHE_ORIGIN || this.role !== 'editor'
      || origin instanceof LocalEditOrigin && origin.operationId) { this.persistCache(); return; }
    const id = newId();
    const baseEpoch = origin instanceof LocalEditOrigin ? origin.epoch : this.currentEpoch;
    this.pending.set(id, { data: update, epoch: baseEpoch });
    this.persistCache();
    if (this.synced && this.socket?.readyState === WebSocket.OPEN) this.send({ type: 'update', id, data: toBase64(update), baseEpoch });
    this.report();
  };

  private onBeforeUnload = (event: BeforeUnloadEvent) => {
    if (!this.pending.size) return;
    event.preventDefault();
    event.returnValue = '';
  };

  private send(message: object) { this.socket?.send(JSON.stringify(message)); }

  async commitAtomic(input: AtomicCommitInput): Promise<void> {
    if (!this.isSaved || !this.ready || !input.baseVersion) throw new Error('请等待已有更改保存并连接服务器后重试。');
    const own = { origin: input.captureHistory === false ? SERVER_ORIGIN : new LocalEditOrigin(this.currentEpoch, input.baseVersion, input.operationId), applied: false };
    this.ownOperations.set(input.operationId, own);
    this.atomicPending++;
    this.report();
    try {
      const path = this.url.replace(/^\/poc\/ws\//u, '/poc/api/documents/') + '/commit';
      const response = await fetch(path, { method: 'POST', credentials: 'same-origin', headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ operationId: input.operationId, baseVersion: input.baseVersion, update: toBase64(input.update), reason: input.reason }),
        signal: AbortSignal.timeout(30_000) });
      const result = await response.json() as { data?: string; version?: string; epoch?: number; error?: { message?: string } };
      if (!response.ok || !result.data || !result.version) throw new Error(result.error?.message ?? '此操作未能保存，请重试。');
      if (this.disposed || this.terminal) return;
      if (!own.applied) {
        // A reconnect may already have installed this commit and later server edits.
        if (this.version === input.baseVersion) this.version = result.version;
        Y.applyUpdate(this.doc, fromBase64(result.data), own.origin);
        own.applied = true;
      }
      this.persistCache();
    } catch (error) {
      if (!own.applied) throw error;
      // The durable WS echo is sufficient even if the HTTP response was lost.
    } finally {
      this.ownOperations.delete(input.operationId);
      this.atomicPending--;
      this.report();
    }
  }

  private protectDraftBeforeMerge(incomingEpoch: number | undefined, hasCachedMissing = false) {
    if (this.role !== 'editor' || typeof incomingEpoch !== 'number' || !Number.isSafeInteger(incomingEpoch) || incomingEpoch < 0 || this.protectedRecovery) return;
    const stalePending = [...this.pending.values()].some(value => value.epoch !== incomingEpoch);
    const staleCache = (hasCachedMissing || this.hadCache && !this.hasSynced) && this.cacheEpoch !== incomingEpoch;
    if (!stalePending && !staleCache) return;
    try {
      this.protectedRecovery = JSON.stringify(readDocument(this.doc), null, 2);
      localStorage.setItem(`${this.cacheKey}:pending-recovery`, this.protectedRecovery);
    } catch { this.cacheAvailable = false; }
  }

  private clearProtectedDraft() {
    this.protectedRecovery = undefined;
    this.hadCache = false;
    try { localStorage.removeItem(`${this.cacheKey}:pending-recovery`); }
    catch { this.cacheAvailable = false; }
  }

  private preserveRejectedDraft(draft?: string) {
    try {
      this.recovery = draft ?? this.protectedRecovery ?? JSON.stringify(readDocument(this.doc), null, 2);
      // Free the stale cache before persisting the larger readable recovery document.
      localStorage.removeItem(this.cacheKey);
      localStorage.removeItem(`${this.cacheKey}:pending-recovery`);
      localStorage.setItem(`${this.cacheKey}:recovery`, this.recovery);
    } catch { this.cacheAvailable = false; }
  }

  private connect() {
    if (this.disposed || this.terminal) return;
    this.report('正在连接服务器…');
    const url = new URL(this.url, window.location.href);
    if (url.origin.replace(/^http/, 'ws') !== window.location.origin.replace(/^http/, 'ws')) {
      this.terminal = true;
      this.report('服务器返回了非同源的协同地址，已停止连接。');
      return;
    }
    url.protocol = url.protocol === 'http:' ? 'ws:' : url.protocol === 'https:' ? 'wss:' : url.protocol;
    const socket = this.socket = new WebSocket(url);
    socket.addEventListener('open', () => {
      if (socket !== this.socket) return;
      this.retryDelay = 500;
      this.send({ type: 'sync', stateVector: toBase64(Y.encodeStateVector(this.doc)) });
    });
    socket.addEventListener('message', (event) => {
      if (socket !== this.socket || this.disposed) return;
      try {
        const message = JSON.parse(String(event.data)) as { type: string; data?: string; stateVector?: string; id?: string; message?: string; code?: string; version?: string; operationId?: string; epoch?: number };
        if (message.type === 'sync' && message.data && message.stateVector) {
          const cachedEpoch = this.cacheEpoch;
          const stateVector = fromBase64(message.stateVector);
          this.protectDraftBeforeMerge(message.epoch, Y.encodeStateAsUpdate(this.doc, stateVector).length > 2);
          if (this.hasSynced && this.ownOperations.size) {
            this.historyGeneration++;
            for (const own of this.ownOperations.values()) own.origin = SERVER_ORIGIN;
          }
          this.version = message.version ?? this.version;
          Y.applyUpdate(this.doc, fromBase64(message.data), SERVER_ORIGIN);
          this.synced = true;
          this.ready = true;
          this.hasSynced = true;
          this.pending.clear();
          const missing = Y.encodeStateAsUpdate(this.doc, stateVector);
          if (missing.length > 2 && this.role === 'editor') {
            const id = newId();
            this.pending.set(id, { data: missing, epoch: cachedEpoch });
            this.send({ type: 'update', id, data: toBase64(missing), baseEpoch: cachedEpoch });
          } else this.clearProtectedDraft();
          this.persistCache();
        } else if (message.type === 'update' && message.data) {
          this.protectDraftBeforeMerge(message.epoch);
          this.version = message.version ?? this.version;
          const own = message.operationId ? this.ownOperations.get(message.operationId) : undefined;
          Y.applyUpdate(this.doc, fromBase64(message.data), own?.origin ?? SERVER_ORIGIN);
          if (own) own.applied = true;
        } else if (message.type === 'ack' && message.id) {
          this.version = message.version ?? this.version;
          this.pending.delete(message.id);
          if (!this.pending.size) this.clearProtectedDraft();
          this.persistCache();
        } else if (message.type === 'error') {
          if (message.code === 'VIEW_REVISION_CHANGED' || message.code === 'ATOMIC_COMMIT_REQUIRED') this.preserveRejectedDraft();
          this.terminal = true;
          this.synced = false;
          this.terminalReason = message.message ?? '服务器拒绝了同步；本地更改未保存到服务器。';
          this.report(this.terminalReason);
          socket.close();
          return;
        }
        this.report();
      } catch {
        this.terminal = true;
        this.synced = false;
        this.terminalReason = '同步数据无效，已停止写入。请保留本页并联系管理员。';
        this.report(this.terminalReason);
        socket.close();
      }
    });
    socket.addEventListener('close', (event) => {
      if (socket !== this.socket || this.disposed) return;
      this.synced = false;
      if (event.code === 1008) this.terminal = true;
      this.report(this.terminal ? this.terminalReason || '登录或文档权限已失效；未同步的更改仍未保存到服务器。' : undefined);
      if (!this.terminal) {
        this.timer = setTimeout(() => this.connect(), this.retryDelay);
        this.retryDelay = Math.min(10_000, this.retryDelay * 2);
      }
    });
    socket.addEventListener('error', () => this.report('连接失败，等待重连；本地更改未确认保存。'));
  }

  private report(message?: string) {
    const connected = this.socket?.readyState === WebSocket.OPEN && this.synced;
    const status = message ?? (this.terminal ? '同步已停止。'
      : !connected ? `连接已断开；${this.pending.size ? `${this.pending.size} 项更改未同步。` : '等待服务器确认。'}`
        : this.pending.size ? `${this.pending.size} 项更改正在同步，尚未保存到服务器。` : '已同步，服务器已确认保存。');
    this.onStatus({ connected, ready: this.ready, pending: this.pending.size + this.atomicPending, terminal: this.terminal,
      historyGeneration: this.historyGeneration,
      ...(this.recovery ? { recovery: this.recovery } : {}),
      message: `${this.atomicPending ? '正在保存此操作，等待服务器确认。' : status}${this.cacheAvailable ? '' : ' 浏览器本地缓存不可用，请勿关闭有未同步更改的页面。'}` });
  }

  dispose() {
    this.disposed = true;
    if (this.timer) clearTimeout(this.timer);
    this.doc.off('update', this.onUpdate);
    window.removeEventListener('beforeunload', this.onBeforeUnload);
    this.socket?.close();
  }
}
