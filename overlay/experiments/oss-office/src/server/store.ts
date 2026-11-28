import { randomUUID } from 'node:crypto';
import { hostname } from 'node:os';
import { dirname, join, resolve } from 'node:path';
import * as fs from 'node:fs/promises';
import type { FileHandle } from 'node:fs/promises';
import { HttpError, identifier, invalid } from './errors.js';
import { MAX_ASSET_BYTES, MAX_DOCUMENT_BYTES } from './config.js';
import { MAX_NATIVE_DOCUMENT_BYTES, officeKind, type OfficeKind } from '../shared/office-model.js';

export interface DocumentRecord { id: string; nodeId: string; title: string; schemaVersion: 1; kind?: OfficeKind }
export interface AssetRecord { id: string; url: string; mimeType: string; byteSize: number }

function missing(): HttpError { return new HttpError(404, 'NOT_FOUND', 'The standalone POC document or asset was not found.'); }

async function syncDirectory(path: string): Promise<void> {
  const handle = await fs.open(path, 'r');
  try { await handle.sync(); } finally { await handle.close(); }
}

/** Atomic replacement plus fsync is the POC's durable-ack boundary. */
async function atomicWrite(path: string, bytes: Uint8Array | string): Promise<void> {
  const temporary = `${path}.${randomUUID()}.tmp`;
  const handle = await fs.open(temporary, 'wx', 0o600);
  try {
    try { await handle.writeFile(bytes); await handle.sync(); }
    finally { await handle.close(); }
    await fs.rename(temporary, path);
    await syncDirectory(dirname(path));
  }
  catch (error) { await fs.rm(temporary, { force: true }); throw error; }
}

export function assetUrl(documentId: string, assetId: string): string {
  return `/poc/api/documents/${identifier(documentId)}/assets/${identifier(assetId)}`;
}

export function imageMime(bytes: Uint8Array): string {
  const buffer = Buffer.from(bytes);
  if (buffer.subarray(0, 8).equals(Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]))) return 'image/png';
  if (buffer[0] === 255 && buffer[1] === 216 && buffer[2] === 255) return 'image/jpeg';
  if (['GIF87a', 'GIF89a'].includes(buffer.subarray(0, 6).toString('ascii'))) return 'image/gif';
  if (buffer.subarray(0, 4).toString('ascii') === 'RIFF' && buffer.subarray(8, 12).toString('ascii') === 'WEBP') return 'image/webp';
  throw invalid('Only PNG, JPEG, GIF and WebP image files are supported.');
}

export class DocumentStore {
  readonly directory: string;
  private lock: FileHandle | undefined;
  private readonly lockNonce = randomUUID();
  constructor(directory: string) { this.directory = resolve(directory); }

  async initialize(): Promise<void> {
    await fs.mkdir(join(this.directory, 'documents'), { recursive: true });
    const lockPath = join(this.directory, 'instance.lock');
    try { this.lock = await fs.open(lockPath, 'wx', 0o600); }
    catch (error) {
      if ((error as NodeJS.ErrnoException).code !== 'EEXIST') throw error;
      // Only recover a verifiably dead owner on this host. Unknown owners fail closed.
      let recovery: FileHandle | undefined;
      try {
        recovery = await fs.open(`${lockPath}.recovery`, 'wx', 0o600);
        const owner = JSON.parse(await fs.readFile(lockPath, 'utf8')) as { pid: number; host: string };
        let dead = false;
        if (owner.host === hostname() && Number.isSafeInteger(owner.pid) && owner.pid > 0) {
          try { process.kill(owner.pid, 0); }
          catch (probe) { dead = (probe as NodeJS.ErrnoException).code === 'ESRCH'; }
        }
        if (!dead) throw new Error('active or unknown owner');
        await fs.unlink(lockPath);
        this.lock = await fs.open(lockPath, 'wx', 0o600);
      } catch {
        throw new Error('The POC data directory is locked. Stop its other instance; do not share it across replicas.');
      } finally {
        if (recovery) { await recovery.close(); await fs.rm(`${lockPath}.recovery`, { force: true }); }
      }
    }
    await this.lock.writeFile(JSON.stringify({ pid: process.pid, host: hostname(), nonce: this.lockNonce }));
    await this.lock.sync();
    await syncDirectory(this.directory);
  }

  private documentPath(id: string): string { return join(this.directory, 'documents', identifier(id)); }

  async record(id: string): Promise<DocumentRecord> {
    try {
      const record = JSON.parse(await fs.readFile(join(this.documentPath(id), 'meta.json'), 'utf8')) as DocumentRecord;
      if (record.id !== id || record.schemaVersion !== 1 || typeof record.title !== 'string') throw new Error();
      identifier(record.nodeId);
      return { ...record, kind: officeKind(record.kind ?? 'sheet') };
    } catch { throw missing(); }
  }

  async create(record: DocumentRecord, state: Uint8Array): Promise<void> {
    const destination = this.documentPath(record.id);
    const temporary = `${destination}.${randomUUID()}.tmp`;
    await fs.mkdir(temporary);
    try {
      await fs.mkdir(join(temporary, 'assets'));
      await atomicWrite(join(temporary, 'meta.json'), JSON.stringify(record));
      const kind = officeKind(record.kind ?? 'sheet');
      if (state.byteLength > (kind === 'sheet' ? MAX_DOCUMENT_BYTES : MAX_NATIVE_DOCUMENT_BYTES + 16_384)) throw new HttpError(413, 'DOCUMENT_TOO_LARGE', 'The document limit was exceeded.');
      await atomicWrite(join(temporary, kind === 'sheet' ? 'state.bin' : 'content.json'), state);
      await fs.rename(temporary, destination);
      await syncDirectory(dirname(destination));
    } catch (error) { await fs.rm(temporary, { recursive: true, force: true }); throw error; }
  }

  async state(id: string): Promise<Uint8Array> {
    if ((await this.record(id)).kind !== 'sheet') throw new HttpError(415, 'DOCUMENT_KIND_MISMATCH', 'This file does not use the spreadsheet transport.');
    const state = await fs.readFile(join(this.documentPath(id), 'state.bin'));
    if (!state.length || state.length > MAX_DOCUMENT_BYTES) throw new Error('Persisted POC state is invalid; it was not reset.');
    return state;
  }

  async save(id: string, state: Uint8Array): Promise<void> {
    if ((await this.record(id)).kind !== 'sheet') throw new HttpError(415, 'DOCUMENT_KIND_MISMATCH', 'This file does not use the spreadsheet transport.');
    if (state.byteLength > MAX_DOCUMENT_BYTES) throw new HttpError(413, 'DOCUMENT_TOO_LARGE', 'The POC document limit was exceeded.');
    await atomicWrite(join(this.documentPath(id), 'state.bin'), state);
  }

  async nativeState(id: string): Promise<Uint8Array> {
    if ((await this.record(id)).kind === 'sheet') throw new HttpError(415, 'DOCUMENT_KIND_MISMATCH', 'This file uses the spreadsheet transport.');
    const state = await fs.readFile(join(this.documentPath(id), 'content.json'));
    if (!state.length || state.length > MAX_NATIVE_DOCUMENT_BYTES + 16_384) throw new Error('Persisted Office content is invalid; it was not reset.');
    return state;
  }

  async saveNative(id: string, state: Uint8Array): Promise<void> {
    if ((await this.record(id)).kind === 'sheet') throw new HttpError(415, 'DOCUMENT_KIND_MISMATCH', 'This file uses the spreadsheet transport.');
    if (!state.length || state.byteLength > MAX_NATIVE_DOCUMENT_BYTES + 16_384) throw new HttpError(413, 'DOCUMENT_TOO_LARGE', 'The Office document limit was exceeded.');
    await atomicWrite(join(this.documentPath(id), 'content.json'), state);
  }

  async writeAsset(id: string, bytes: Uint8Array, declaredType: string): Promise<AssetRecord> {
    await this.record(id);
    if (!bytes.length || bytes.length > MAX_ASSET_BYTES) throw new HttpError(413, 'ASSET_TOO_LARGE', 'The image exceeds the POC file limit.');
    const mimeType = imageMime(bytes);
    if (declaredType.split(';')[0]?.trim().toLowerCase() !== mimeType) throw invalid('The image file does not match its Content-Type.');
    const assetId = randomUUID();
    const record = { id: assetId, url: assetUrl(id, assetId), mimeType, byteSize: bytes.length };
    const base = join(this.documentPath(id), 'assets', assetId);
    await atomicWrite(`${base}.bin`, bytes);
    await atomicWrite(`${base}.json`, JSON.stringify(record));
    return record;
  }

  async asset(id: string, assetId: string): Promise<{ record: AssetRecord; bytes: Uint8Array }> {
    await this.record(id);
    const base = join(this.documentPath(id), 'assets', identifier(assetId));
    try {
      const record = JSON.parse(await fs.readFile(`${base}.json`, 'utf8')) as AssetRecord;
      const bytes = await fs.readFile(`${base}.bin`);
      if (record.id !== assetId || record.byteSize !== bytes.length || record.url !== assetUrl(id, assetId)) throw new Error();
      return { record, bytes };
    } catch { throw missing(); }
  }

  /** Caller must hold the catalog mutation gate and verify that no resource references this ID. */
  async removeDocument(id: string): Promise<void> {
    identifier(id);
    if (!this.lock) throw new HttpError(503, 'STOPPING', 'The document store is not open.');
    const root = join(await fs.realpath(this.directory), 'documents');
    if (await fs.realpath(join(this.directory, 'documents')) !== root) throw new Error('Refusing a redirected document directory.');
    const target = join(root, id);
    let entry;
    try { entry = await fs.lstat(target); }
    catch (error) { if ((error as NodeJS.ErrnoException).code === 'ENOENT') return; throw error; }
    if (!entry.isDirectory() || entry.isSymbolicLink() || await fs.realpath(target) !== target) {
      throw new Error('Refusing an unexpected document cleanup target.');
    }
    await fs.rm(target, { recursive: true, force: true });
    await syncDirectory(root);
  }

  async close(): Promise<void> {
    if (!this.lock) return;
    const lock = this.lock;
    this.lock = undefined;
    await lock.close();
    const path = join(this.directory, 'instance.lock');
    const owner = JSON.parse(await fs.readFile(path, 'utf8')) as { nonce: string };
    if (owner.nonce !== this.lockNonce) throw new Error('POC data directory ownership changed.');
    await fs.unlink(path);
    await syncDirectory(this.directory);
  }
}
