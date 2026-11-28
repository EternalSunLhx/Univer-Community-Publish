import { createHash, randomUUID } from 'node:crypto';
import sanitizeHtml from 'sanitize-html';
import { assertNativeOfficeModel, createNativeOfficeModel, MAX_NATIVE_IMAGE_BYTES, nativeImageSources,
  type JsonValue, type NativeOfficeKind, type NativeOfficeModel, type NativeSnapshotReply } from '../shared/office-model.js';
import { authorizeDocument, type DocumentAccess, type OfficeAuthority } from './authority.js';
import { assetUrl, DocumentStore, imageMime } from './store.js';
import { HttpError, identifier, invalid } from './errors.js';

interface NativeState {
  schemaVersion: 1;
  revision: number;
  model: NativeOfficeModel;
  lastOperation?: { id: string; actorId: string; baseVersion: string; requestHash: string };
}
const operationPattern = /^[A-Za-z0-9_-]{1,100}$/u;
const versionPattern = /^[a-f0-9]{64}$/u;
function canonical(value: unknown): string {
  if (Array.isArray(value)) return '[' + value.map(canonical).join(',') + ']';
  if (value && typeof value === 'object') return '{' + Object.keys(value).sort().map(key => JSON.stringify(key) + ':' + canonical((value as Record<string, unknown>)[key])).join(',') + '}';
  return JSON.stringify(value);
}
function hash(value: unknown): string { return createHash('sha256').update(canonical(value)).digest('hex'); }
function record(value: unknown): value is Record<string, JsonValue> { return value !== null && typeof value === 'object' && !Array.isArray(value); }
const color = /^(?:#[a-f0-9]{3,8}|rgba?\([0-9.,%\s]+\)|[a-z]+)$/iu;
function cleanText(value: string): string {
  if (!/<\/?[a-z!]/iu.test(value)) return value;
  return sanitizeHtml(value, {
    allowedTags: ['p', 'div', 'span', 'strong', 'b', 'em', 'i', 'u', 's', 'strike', 'sub', 'sup', 'br', 'ul', 'ol', 'li', 'a', 'h1', 'h2', 'h3', 'blockquote'],
    allowedAttributes: { '*': ['style'], a: ['href', 'target', 'rel'] },
    allowedSchemes: ['http', 'https', 'mailto', 'tel'], allowProtocolRelative: false,
    allowedStyles: { '*': {
      color: [color], 'background-color': [color], 'font-family': [/^[\p{L}\p{N}\s,'"-]{1,200}$/u],
      'font-size': [/^[0-9]+(?:\.[0-9]+)?(?:px|pt|em|%)$/u], 'font-weight': [/^(?:normal|bold|[1-9]00)$/u],
      'font-style': [/^(?:normal|italic)$/u], 'text-decoration': [/^(?:none|underline|line-through|underline line-through)$/u],
      'text-align': [/^(?:left|right|center|justify)$/u], 'line-height': [/^[0-9]+(?:\.[0-9]+)?(?:px|pt|em|%)?$/u],
    } },
  });
}

/** Full native snapshots use CAS; sheet CRDT roots and their wire protocol are untouched. */
export class NativeOfficeRooms {
  private readonly queues = new Map<string, Promise<void>>();
  private closing = false;
  constructor(readonly store: DocumentStore, readonly workspace: OfficeAuthority, private readonly publicOrigin?: string) {}

  private mutate<T>(operation: () => Promise<T>): Promise<T> {
    return this.workspace.withMutation ? this.workspace.withMutation(operation) : operation();
  }

  private async run<T>(id: string, operation: () => Promise<T>): Promise<T> {
    identifier(id);
    if (this.closing) throw new HttpError(503, 'STOPPING', 'The Office service is stopping.');
    const prior = this.queues.get(id) ?? Promise.resolve();
    const result = prior.then(operation);
    const tail = result.then(() => {}, () => {});
    this.queues.set(id, tail);
    try { return await result; } finally { if (this.queues.get(id) === tail) this.queues.delete(id); }
  }

  /** Native documents have no snapshot cache; finish any queued reads before deleting their files. */
  async evictDocument(id: string): Promise<void> { await this.run(id, async () => {}); }

  async authorize(id: string, cookie: string, write = false): Promise<DocumentAccess & { kind: NativeOfficeKind }> {
    const { access, record: saved } = await authorizeDocument(this.store, this.workspace, id, cookie, write);
    if (saved.kind !== 'doc' && saved.kind !== 'slide') throw new HttpError(415, 'DOCUMENT_KIND_MISMATCH', 'Spreadsheets use their existing editor and transport.');
    return { ...access, kind: saved.kind };
  }

  private imageSource(value: string, id: string): string {
    const data = /^data:(image\/(?:png|jpeg|gif|webp));base64,((?:[A-Za-z0-9+/]{4})*(?:[A-Za-z0-9+/]{2}==|[A-Za-z0-9+/]{3}=)?)$/u.exec(value);
    if (data) {
      if (data[2]!.length > Math.ceil(MAX_NATIVE_IMAGE_BYTES / 3) * 4) throw invalid('An embedded image exceeds 10 MiB.');
      const bytes = Buffer.from(data[2]!, 'base64');
      if (!bytes.length || bytes.length > MAX_NATIVE_IMAGE_BYTES || imageMime(bytes) !== data[1]) throw invalid('An embedded image has invalid image data.');
      return value;
    }
    let path = value;
    if (/^https?:/iu.test(value)) {
      const url = new URL(value);
      if (!this.publicOrigin || url.origin !== this.publicOrigin || url.search || url.hash || url.username || url.password) throw invalid('Images must belong to this document.');
      path = url.pathname;
    }
    const match = /^\/poc\/api\/documents\/([a-f0-9-]{36})\/assets\/([a-f0-9-]{36})$/iu.exec(path);
    if (!match || identifier(match[1]) !== id) throw invalid('Images must use this document’s stored assets or bounded PNG/JPEG/GIF/WebP data.');
    return assetUrl(id, identifier(match[2]));
  }

  private async normalize(id: string, cookie: string, access: DocumentAccess & { kind: NativeOfficeKind }, value: unknown): Promise<NativeOfficeModel> {
    try { assertNativeOfficeModel(value); } catch (error) { throw invalid((error as Error).message); }
    if (value.kind !== access.kind) throw new HttpError(415, 'DOCUMENT_KIND_MISMATCH', 'A file’s document kind cannot be changed.');
    const model = structuredClone(value);
    model.snapshot.title = access.title;
    if (model.kind === 'doc') model.snapshot.id = id;
    const pending: JsonValue[] = [model.snapshot];
    while (pending.length) {
      const node = pending.pop();
      if (Array.isArray(node)) { for (const child of node) pending.push(child); continue; }
      if (!record(node)) continue;
      for (const [key, child] of Object.entries(node)) {
        if (typeof child === 'string' && ['src', 'source', 'poster'].includes(key)) node[key] = this.imageSource(child, id);
        else if (typeof child === 'string' && model.kind === 'slide' && ['content', 'text', 'remark'].includes(key)) node[key] = cleanText(child);
        else if (typeof child === 'string' && ['href', 'url', 'target'].includes(key)
          && (/^(?:javascript|data|file|blob|vbscript):/iu.test(child) || child.startsWith('//'))) throw invalid('Unsupported Office hyperlink target.');
        else if (child && typeof child === 'object') pending.push(child);
      }
    }
    for (const source of nativeImageSources(model)) {
      if (source.startsWith('data:')) continue;
      await this.authorize(id, cookie);
      await this.store.asset(id, identifier(source.slice(source.lastIndexOf('/') + 1)));
    }
    return model;
  }

  private async read(id: string, cookie: string, access: DocumentAccess & { kind: NativeOfficeKind }): Promise<NativeState> {
    let value: unknown;
    try { value = JSON.parse(Buffer.from(await this.store.nativeState(id)).toString('utf8')); }
    catch { throw new HttpError(500, 'INVALID_OFFICE_STATE', 'Saved Office content is invalid; it has not been reset.'); }
    if (!record(value) || value.schemaVersion !== 1 || !Number.isSafeInteger(value.revision) || Number(value.revision) < 0
      || Object.keys(value).some(key => !['schemaVersion', 'revision', 'model', 'lastOperation'].includes(key))) throw new HttpError(500, 'INVALID_OFFICE_STATE', 'Saved Office content has an unsupported envelope.');
    const state = value as unknown as NativeState;
    await this.normalize(id, cookie, access, state.model);
    if (state.lastOperation && (!operationPattern.test(state.lastOperation.id) || typeof state.lastOperation.actorId !== 'string'
      || !versionPattern.test(state.lastOperation.baseVersion) || !versionPattern.test(state.lastOperation.requestHash))) throw new HttpError(500, 'INVALID_OFFICE_STATE', 'Saved Office revision metadata is invalid.');
    return state;
  }

  private async reply(id: string, cookie: string, state: NativeState): Promise<NativeSnapshotReply> {
    const access = await this.authorize(id, cookie);
    const model = await this.normalize(id, cookie, access, state.model);
    await this.authorize(id, cookie);
    return { kind: access.kind, model, version: hash(state), revision: state.revision };
  }

  async create(cookie: string, input: unknown) {
    return this.mutate(async () => {
      if (!record(input) || (input.kind !== 'doc' && input.kind !== 'slide')) throw invalid('Choose a document or presentation kind.');
      const kind = input.kind;
      const created = await this.workspace.create(cookie, input);
      const access = await this.workspace.access(created.id, cookie, true);
      if (access.nodeId !== created.nodeId) throw new HttpError(403, 'FORBIDDEN', 'The new document binding is invalid.');
      const state: NativeState = { schemaVersion: 1, revision: 0, model: createNativeOfficeModel(kind, created.id, access.title) };
      await this.store.create({ ...created, kind, schemaVersion: 1 }, Buffer.from(canonical(state)));
      await this.authorize(created.id, cookie);
      return { ...created, kind };
    });
  }

  async bootstrap(id: string, cookie: string) {
    const access = await this.authorize(id, cookie);
    const saved = await this.snapshot(id, cookie);
    return { id, title: access.title, user: access.user, role: access.role, kind: access.kind, transport: 'snapshot' as const,
      schemaVersion: 1 as const, nodeId: access.nodeId, spaceId: access.spaceId, parentId: access.parentId,
      canManage: access.canManage, canRename: access.canRename, version: saved.version, revision: saved.revision };
  }

  async snapshot(id: string, cookie: string): Promise<NativeSnapshotReply> {
    return this.run(id, async () => {
      const access = await this.authorize(id, cookie);
      return this.reply(id, cookie, await this.read(id, cookie, access));
    });
  }
  get(id: string, cookie: string) { return this.snapshot(id, cookie); }

  async save(id: string, cookie: string, input: unknown): Promise<NativeSnapshotReply> {
    if (!record(input) || Object.keys(input).some(key => !['baseVersion', 'operationId', 'model'].includes(key))
      || typeof input.baseVersion !== 'string' || !versionPattern.test(input.baseVersion)
      || typeof input.operationId !== 'string' || !operationPattern.test(input.operationId)) throw invalid('A checked Office snapshot revision is required.');
    const { baseVersion, operationId } = input;
    return this.mutate(() => this.run(id, async () => {
      const access = await this.authorize(id, cookie, true);
      const current = await this.read(id, cookie, access);
      const model = await this.normalize(id, cookie, access, input.model);
      const requestHash = hash({ baseVersion, model });
      if (current.lastOperation?.id === operationId) {
        if (current.lastOperation.actorId !== access.user.id || current.lastOperation.requestHash !== requestHash) throw new HttpError(409, 'OPERATION_CONFLICT', 'This operation identity already belongs to another saved edit.');
        return this.reply(id, cookie, current);
      }
      if (hash(current) !== baseVersion) throw new HttpError(409, 'DOCUMENT_CHANGED', '其他成员已修改此文件，本次内容尚未保存。请保留草稿并读取最新版本后重试。');
      if (current.revision >= Number.MAX_SAFE_INTEGER) throw new HttpError(409, 'REVISION_LIMIT', 'The Office revision limit was reached.');
      const next: NativeState = { schemaVersion: 1, revision: current.revision + 1, model,
        lastOperation: { id: operationId, actorId: access.user.id, baseVersion, requestHash } };
      await this.authorize(id, cookie, true);
      await this.store.saveNative(id, Buffer.from(canonical(next)));
      return this.reply(id, cookie, next);
    }));
  }

  replace(id: string, cookie: string, model: NativeOfficeModel, baseVersion: string) {
    return this.save(id, cookie, { baseVersion, operationId: randomUUID(), model });
  }

  async rename(id: string, cookie: string, name: string): Promise<void> {
    await this.mutate(() => this.run(id, async () => {
      const access = await this.authorize(id, cookie, true);
      if (access.title !== name) throw invalid('File names are controlled by the catalog.');
      const current = await this.read(id, cookie, access);
      const model = await this.normalize(id, cookie, access, current.model);
      if (current.revision >= Number.MAX_SAFE_INTEGER) throw new HttpError(409, 'REVISION_LIMIT', 'The Office revision limit was reached.');
      await this.authorize(id, cookie, true);
      await this.store.saveNative(id, Buffer.from(canonical({ schemaVersion: 1, revision: current.revision + 1, model })));
      await this.authorize(id, cookie, true);
    }));
  }

  async close(): Promise<void> { this.closing = true; await Promise.all([...this.queues.values()]); }
}
