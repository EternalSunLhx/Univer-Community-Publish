import assert from 'node:assert/strict';
import { randomUUID } from 'node:crypto';
import WebSocket from 'ws';
import * as Y from 'yjs';

export interface Message { type: string; data?: string; id?: string; version?: string; code?: string; [key: string]: unknown }
const encode = (bytes: Uint8Array) => Buffer.from(bytes).toString('base64');

/** A real network client: no room, catalog or identity internals are called. */
export class StandalonePeer {
  readonly document = new Y.Doc();
  readonly socket: WebSocket;
  readonly received: Message[] = [];
  private readonly inbox: Message[] = [];
  private readonly waiting: { type: string; resolve(message: Message): void; reject(error: Error): void; timer: ReturnType<typeof setTimeout> }[] = [];
  private readonly opened: Promise<void>;
  private readonly failed: (error: Error) => void;

  constructor(base: string, documentId: string, cookie: string, origin: string) {
    const url = new URL(`/poc/ws/${documentId}`, base); url.protocol = url.protocol === 'https:' ? 'wss:' : 'ws:';
    this.socket = new WebSocket(url, { origin, headers: { cookie } });
    this.opened = new Promise((done, reject) => { this.socket.once('open', done); this.socket.once('error', reject); });
    this.failed = (error: Error) => {
      for (const item of this.waiting.splice(0)) { clearTimeout(item.timer); item.reject(error); }
    };
    this.socket.on('error', this.failed);
    this.socket.on('message', bytes => {
      const message = JSON.parse(bytes.toString()) as Message;
      this.received.push(message);
      if (message.type === 'sync' || message.type === 'update') {
        assert.equal(typeof message.data, 'string');
        Y.applyUpdate(this.document, Buffer.from(message.data!, 'base64'));
      }
      const index = this.waiting.findIndex(item => item.type === message.type);
      if (index < 0) this.inbox.push(message);
      else { const [item] = this.waiting.splice(index, 1); clearTimeout(item!.timer); item!.resolve(message); }
    });
    this.socket.on('close', code => this.failed(new Error(`Socket closed (${code}) before the expected message`)));
  }

  next(type: string): Promise<Message> {
    const index = this.inbox.findIndex(message => message.type === type);
    if (index >= 0) return Promise.resolve(this.inbox.splice(index, 1)[0]!);
    return new Promise((done, reject) => {
      const item = { type, resolve: done, reject, timer: setTimeout(() => {
        const index = this.waiting.indexOf(item); if (index >= 0) this.waiting.splice(index, 1);
        reject(new Error(`Timed out waiting for ${type}`));
      }, 8_000) };
      this.waiting.push(item);
    });
  }

  async sync(): Promise<void> {
    await this.opened; await this.next('ready');
    this.socket.send(JSON.stringify({ type: 'sync', stateVector: encode(Y.encodeStateVector(this.document)) }));
    await this.next('sync');
  }

  update(change: () => void): string {
    const before = Y.encodeStateVector(this.document);
    const baseEpoch = Number(this.document.getMap('meta').get('structureEpoch') ?? 0);
    this.document.transact(change, 'network-test');
    const id = randomUUID();
    this.socket.send(JSON.stringify({ type: 'update', id, data: encode(Y.encodeStateAsUpdate(this.document, before)),
      baseEpoch }));
    return id;
  }

  async close(): Promise<void> {
    this.failed(new Error('Test client closed'));
    this.document.destroy();
    if (this.socket.readyState === WebSocket.CLOSED) return;
    await new Promise<void>(done => { this.socket.once('close', () => done()); this.socket.terminate(); });
  }
}
