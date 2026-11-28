import { createHash, randomUUID } from 'node:crypto';
import * as Y from 'yjs';
import type { WebSocket } from 'ws';
import { documentTypes, initializeDocument, listSheets, readDocument, validateDocument, visibleImages, writeDocument, type NormalizedDoc } from '../shared/model.js';
import { MAX_DOCUMENT_BYTES, MAX_UPDATE_BYTES } from './config.js';
import { HttpError, identifier, invalid } from './errors.js';
import { assetUrl, DocumentStore } from './store.js';
import { authorizeDocument, type OfficeAuthority, type DocumentAccess } from './authority.js';
import { assertClientChange } from './client-policy.js';

export interface Peer { socket: WebSocket; documentId: string; cookie: string }
interface Room { document: Y.Doc; peers: Set<Peer> }
const ROOT_TYPES = new Set(['meta', 'rows', 'columns', 'cells', 'images', 'merges', 'rowHeights', 'columnWidths',
  'rowHidden', 'columnHidden', 'worksheets', 'pluginEntities', 'sheetMeta', 'workbookInfo']);
function epoch(document: Y.Doc): number { return Number(documentTypes(document).meta.get('structureEpoch') ?? 0); }

export function fromBase64(value: unknown, limit: number): Uint8Array {
  if (typeof value !== 'string' || value.length > Math.ceil(limit / 3) * 4 + 4 || !/^(?:[A-Za-z0-9+/]{4})*(?:[A-Za-z0-9+/]{2}==|[A-Za-z0-9+/]{3}=)?$/.test(value)) throw invalid('Invalid binary document data.');
  const bytes = Buffer.from(value, 'base64');
  if (bytes.length > limit) throw new HttpError(413, 'MESSAGE_TOO_LARGE', 'The POC update limit was exceeded.');
  return bytes;
}

export function base64(bytes: Uint8Array): string { return Buffer.from(bytes).toString('base64'); }
export function documentVersion(document: Y.Doc): string { return createHash('sha256').update(Y.encodeStateAsUpdate(document)).digest('hex'); }

function send(peer: Peer, value: unknown): void {
  if (peer.socket.bufferedAmount > 8 * 1024 * 1024) { peer.socket.close(1013, 'The connection cannot keep up.'); return; }
  if (peer.socket.readyState === 1) peer.socket.send(JSON.stringify(value));
}

/** One process owns each data directory. Every room has a serialized commit queue. */
export class Rooms {
  private readonly rooms = new Map<string, Room>();
  private readonly queues = new Map<string, Promise<void>>();
  constructor(readonly store: DocumentStore, readonly workspace: OfficeAuthority) {}

  private mutate<T>(operation: () => Promise<T>): Promise<T> {
    return this.workspace.withMutation ? this.workspace.withMutation(operation) : operation();
  }

  private async run<T>(id: string, operation: (room: Room) => Promise<T>): Promise<T> {
    return this.enqueue(id, async () => operation(await this.load(id)));
  }

  private async enqueue<T>(id: string, operation: () => Promise<T>): Promise<T> {
    identifier(id);
    const previous = this.queues.get(id) ?? Promise.resolve();
    const result = previous.then(operation);
    const tail = result.then(() => {}, () => {});
    this.queues.set(id, tail);
    try { return await result; }
    finally { if (this.queues.get(id) === tail) this.queues.delete(id); }
  }

  private async load(id: string): Promise<Room> {
    if (this.workspace.documentExists && !await this.workspace.documentExists(id)) {
      throw new HttpError(404, 'NOT_FOUND', 'The document has been permanently deleted.');
    }
    if ((await this.store.record(id)).kind !== 'sheet') throw new HttpError(415, 'DOCUMENT_KIND_MISMATCH', 'Word documents and presentations use the snapshot API.');
    const cached = this.rooms.get(id);
    if (cached) return cached;
    const document = new Y.Doc();
    try {
      Y.applyUpdate(document, await this.store.state(id));
      await this.validate(id, document);
    } catch (error) { document.destroy(); throw error; }
    const room = { document, peers: new Set<Peer>() };
    this.rooms.set(id, room);
    return room;
  }

  async authorize(id: string, cookie: string, write = false): Promise<DocumentAccess> {
    return (await authorizeDocument(this.store, this.workspace, id, cookie, write)).access;
  }

  async create(cookie: string, input: unknown) {
    return this.mutate(async () => {
      if (input && typeof input === 'object' && !Array.isArray(input) && 'kind' in input && input.kind !== 'sheet') throw new HttpError(415, 'DOCUMENT_KIND_MISMATCH', 'Use the native Office creation API for this document kind.');
      const record = await this.workspace.create(cookie, input);
      const document = new Y.Doc();
      try {
        initializeDocument(document, record.title, randomUUID);
        await this.store.create({ ...record, schemaVersion: 1 }, Y.encodeStateAsUpdate(document));
      } finally { document.destroy(); }
      return record;
    });
  }

  async bootstrap(id: string, cookie: string) {
    const access = await this.authorize(id, cookie);
    return this.run(id, async (room) => ({
      id, title: access.title, role: access.role, user: access.user, schemaVersion: 1,
      kind: 'sheet' as const, transport: 'yjs' as const,
      nodeId: access.nodeId, spaceId: access.spaceId, parentId: access.parentId,
      canManage: access.canManage, canRename: access.canRename,
      websocketUrl: `/poc/ws/${id}`, version: documentVersion(room.document), epoch: epoch(room.document),
    }));
  }

  async snapshot(id: string, cookie: string): Promise<{ model: NormalizedDoc; version: string }> {
    return this.run(id, async (room) => {
      await this.authorize(id, cookie);
      return { model: readDocument(room.document), version: documentVersion(room.document) };
    });
  }

  async connect(peer: Peer): Promise<void> {
    await this.run(peer.documentId, async (room) => {
      const access = await this.authorize(peer.documentId, peer.cookie);
      if (peer.socket.readyState !== 1) return;
      if (room.peers.size >= 64) throw new HttpError(429, 'POC_CAPACITY', 'The POC room connection limit was reached.');
      room.peers.add(peer);
      send(peer, { type: 'ready', role: access.role, user: access.user, schemaVersion: 1, clientVersion: 3 });
    });
  }

  disconnect(peer: Peer): void { this.rooms.get(peer.documentId)?.peers.delete(peer); }

  /** Drain readers and evict cached content while the caller holds the catalog mutation gate. */
  async evictDocument(id: string): Promise<void> {
    await this.enqueue(id, async () => {
      const room = this.rooms.get(id);
      if (!room) return;
      for (const peer of room.peers) {
        try {
          send(peer, { type: 'error', code: 'NOT_FOUND', message: '文件已被永久删除，当前更改不能保存。' });
          peer.socket.close(1008, 'The document has been permanently deleted.');
        } catch { /* One broken peer must not prevent removal of a deleted room. */ }
      }
      room.peers.clear();
      room.document.destroy();
      this.rooms.delete(id);
    });
  }

  async message(peer: Peer, value: unknown): Promise<void> {
    if (!value || typeof value !== 'object' || Array.isArray(value)) throw invalid();
    const message = value as Record<string, unknown>;
    if (message.type === 'sync') {
      const vector = fromBase64(message.stateVector, 64 * 1024);
      await this.run(peer.documentId, async (room) => {
        await this.authorize(peer.documentId, peer.cookie);
        send(peer, {
          type: 'sync', data: base64(Y.encodeStateAsUpdate(room.document, vector)),
          stateVector: base64(Y.encodeStateVector(room.document)), version: documentVersion(room.document), epoch: epoch(room.document),
        });
      });
      return;
    }
    if (message.type !== 'update' || typeof message.id !== 'string' || !/^[A-Za-z0-9_-]{1,100}$/.test(message.id)) throw invalid('Invalid update envelope.');
    const bytes = fromBase64(message.data, MAX_UPDATE_BYTES);
    await this.mutate(() => this.run(peer.documentId, async (room) => {
      const access = await this.authorize(peer.documentId, peer.cookie, true);
      const current = readDocument(room.document);
      const currentEpoch = epoch(room.document);
      const candidate = new Y.Doc();
      try {
        Y.applyUpdate(candidate, Y.encodeStateAsUpdate(room.document));
        Y.applyUpdate(candidate, bytes);
        const model = await this.validate(peer.documentId, candidate);
        if (documentVersion(candidate) === documentVersion(room.document)) {
          // State-vector diffs repeat known DeleteSets, including after an epoch change.
          send(peer, { type: 'ack', id: message.id, version: documentVersion(room.document), epoch: currentEpoch });
          return;
        }
        if (message.baseEpoch !== currentEpoch && !(currentEpoch === 0 && message.baseEpoch === undefined)) {
          throw new HttpError(409, 'VIEW_REVISION_CHANGED', '文档的行列、排序或规则已被其他成员修改，本次更改未保存。请复制下方草稿，刷新后重试。');
        }
        assertClientChange(current, model, { actorId: access.user.id });
        await this.store.save(peer.documentId, Y.encodeStateAsUpdate(candidate));
        Y.applyUpdate(room.document, bytes);
        send(peer, { type: 'ack', id: message.id, version: documentVersion(room.document), epoch: currentEpoch });
        await this.broadcast(room, peer, { type: 'update', id: message.id, data: base64(bytes), origin: access.user.id,
          version: documentVersion(room.document), epoch: currentEpoch });
      } finally { candidate.destroy(); }
    }));
  }

  /** Stage range-addressed edits against a durable revision before exposing them locally. */
  async commit(id: string, cookie: string, input: unknown) {
    if (!input || typeof input !== 'object' || Array.isArray(input)) throw invalid('A checked worksheet operation is required.');
    const value = input as Record<string, unknown>;
    if (typeof value.operationId !== 'string' || !/^[A-Za-z0-9_-]{1,100}$/u.test(value.operationId)
      || typeof value.baseVersion !== 'string' || !/^[a-f0-9]{64}$/u.test(value.baseVersion)) throw invalid('Invalid worksheet revision.');
    const operationId = value.operationId;
    const bytes = fromBase64(value.update, MAX_UPDATE_BYTES);
    return this.mutate(() => this.run(id, async room => {
      const access = await this.authorize(id, cookie, true);
      if (documentVersion(room.document) !== value.baseVersion) {
        throw new HttpError(409, 'DOCUMENT_CHANGED', '其他成员刚刚修改了此文档，本次操作尚未保存。编辑器会恢复最新状态，请重试。');
      }
      const candidate = new Y.Doc();
      try {
        const before = Y.encodeStateVector(room.document);
        Y.applyUpdate(candidate, Y.encodeStateAsUpdate(room.document));
        Y.applyUpdate(candidate, bytes);
        const model = await this.validate(id, candidate);
        assertClientChange(readDocument(room.document), model, { atomic: true, actorId: access.user.id });
        const nextEpoch = epoch(room.document) + 1;
        documentTypes(candidate).meta.set('structureEpoch', nextEpoch);
        await this.validate(id, candidate);
        await this.store.save(id, Y.encodeStateAsUpdate(candidate));
        const update = Y.encodeStateAsUpdate(candidate, before);
        Y.applyUpdate(room.document, update);
        const result = { operationId, data: base64(update), version: documentVersion(room.document), epoch: nextEpoch };
        await this.broadcast(room, null, { type: 'update', ...result, origin: access.user.id });
        return result;
      } finally { candidate.destroy(); }
    }));
  }

  async replace(id: string, cookie: string, model: NormalizedDoc, expectedVersion: string): Promise<string> {
    return this.mutate(() => this.run(id, async (room) => {
      const access = await this.authorize(id, cookie, true);
      if (documentVersion(room.document) !== expectedVersion) throw new HttpError(409, 'DOCUMENT_CHANGED', 'The document changed during import. Retry from its latest saved state.');
      const candidate = new Y.Doc();
      try {
        const before = Y.encodeStateVector(room.document);
        Y.applyUpdate(candidate, Y.encodeStateAsUpdate(room.document));
        writeDocument(candidate, { ...model, name: readDocument(room.document).name }, 'server-import');
        documentTypes(candidate).meta.set('structureEpoch', epoch(room.document) + 1);
        await this.validate(id, candidate);
        await this.store.save(id, Y.encodeStateAsUpdate(candidate));
        const update = Y.encodeStateAsUpdate(candidate, before);
        Y.applyUpdate(room.document, update);
        await this.broadcast(room, null, { type: 'update', data: base64(update), origin: access.user.id,
          version: documentVersion(room.document), epoch: epoch(room.document) });
        return documentVersion(room.document);
      } finally { candidate.destroy(); }
    }));
  }

  async rename(id: string, cookie: string, name: string): Promise<void> {
    await this.mutate(() => this.run(id, async (room) => {
      const access = await this.authorize(id, cookie, true);
      const candidate = new Y.Doc();
      try {
        const before = Y.encodeStateVector(room.document);
        Y.applyUpdate(candidate, Y.encodeStateAsUpdate(room.document));
        documentTypes(candidate).meta.set('name', name);
        await this.validate(id, candidate);
        await this.store.save(id, Y.encodeStateAsUpdate(candidate));
        const update = Y.encodeStateAsUpdate(candidate, before);
        Y.applyUpdate(room.document, update);
        await this.broadcast(room, null, { type: 'update', data: base64(update), origin: access.user.id,
          version: documentVersion(room.document), epoch: epoch(room.document) });
      } finally { candidate.destroy(); }
    }));
  }

  private async validate(id: string, document: Y.Doc): Promise<NormalizedDoc> {
    if ([...document.share.keys()].some((key) => !ROOT_TYPES.has(key))) throw invalid('Unknown shared document data.');
    let model: NormalizedDoc;
    try { model = readDocument(document); validateDocument(model); }
    catch { throw invalid('The POC document model is unsupported.'); }
    if (Y.encodeStateAsUpdate(document).byteLength > MAX_DOCUMENT_BYTES) throw new HttpError(413, 'DOCUMENT_TOO_LARGE', 'The POC document limit was exceeded.');
    for (const { sheet } of listSheets(model)) for (const image of visibleImages(sheet)) {
      if (image.url !== assetUrl(id, image.assetId)) throw invalid('Images must use this document\'s stored assets.');
      await this.store.asset(id, image.assetId);
    }
    return model;
  }

  private async broadcast(room: Room, sender: Peer | null, value: unknown): Promise<void> {
    await Promise.all([...room.peers].filter((peer) => peer !== sender).map(async (peer) => {
      try { await this.authorize(peer.documentId, peer.cookie); send(peer, value); }
      catch { peer.socket.close(1008, 'Workspace access is no longer available.'); room.peers.delete(peer); }
    }));
  }

  async close(): Promise<void> {
    await Promise.all([...this.queues.values()]);
    for (const room of this.rooms.values()) {
      for (const peer of room.peers) peer.socket.close(1001, 'Server is stopping.');
      room.document.destroy();
    }
    this.rooms.clear();
  }
}
