/** Opt-in fixture-only integration. Never point this program at a user's Workspace. */
import assert from 'node:assert/strict';
import { randomBytes, randomUUID } from 'node:crypto';
import { mkdir, readFile, writeFile } from 'node:fs/promises';
import { resolve } from 'node:path';
import { deflateSync } from 'node:zlib';
import WebSocket from 'ws';
import * as Y from 'yjs';
import { cellImageId, cellKey, documentTypes, readDocument } from '../src/shared/model.js';
import { createPocServer } from '../src/server/app.js';
import { base64 } from '../src/server/rooms.js';
import { LegacyWorkspaceAuthority } from './support/legacy-workspace.js';

const WORKSPACE = 'http://127.0.0.1:18086';
const PUBLIC = 'http://localhost:18083';
const DIRECTORY = resolve(process.env.POC_VERIFICATION_DIR ?? '.verification');
const DATA = resolve(DIRECTORY, 'integration-data');
interface Account { username: string; password: string; id: string; cookie: string }
type Accounts = Record<'owner' | 'editor' | 'viewer', Account>;

async function workspaceRequest(path: string, account?: Account, init: RequestInit = {}) {
  const response = await fetch(`${WORKSPACE}${path}`, {
    ...init, headers: { 'content-type': 'application/json', ...(account ? { cookie: account.cookie } : {}), ...init.headers },
    redirect: 'error', signal: AbortSignal.timeout(10_000),
  });
  if (!response.ok) throw new Error(`Fixture Workspace API ${init.method ?? 'GET'} ${path.split('?')[0]} returned ${response.status}`);
  return response;
}

async function accounts(): Promise<Accounts> {
  await mkdir(DIRECTORY, { recursive: true, mode: 0o700 });
  try {
    const existing = JSON.parse(await readFile(resolve(DIRECTORY, 'accounts.json'), 'utf8')) as Accounts;
    for (const account of Object.values(existing)) {
      const response = await workspaceRequest('/api/auth/password/login', undefined, {
        method: 'POST', body: JSON.stringify({ username: account.username, password: account.password }),
      });
      account.cookie = sessionCookie(response);
      account.id = ((await response.json()) as any).user.id;
    }
    await savePrivate('accounts.json', existing);
    return existing;
  } catch {
    const prefix = `oss-${Date.now().toString(36)}-${randomBytes(3).toString('hex')}`;
    const result = {} as Accounts;
    for (const role of ['owner', 'editor', 'viewer'] as const) {
      const username = `${prefix}-${role}`;
      const password = `Poc-${randomBytes(18).toString('base64url')}`;
      const response = await workspaceRequest('/api/auth/password/register', undefined, {
        method: 'POST', body: JSON.stringify({ username, password, displayName: `OSS test ${role}` }),
      });
      result[role] = { username, password, cookie: sessionCookie(response), id: ((await response.json()) as any).user.id };
    }
    await savePrivate('accounts.json', result);
    return result;
  }
}

function sessionCookie(response: Response): string {
  const cookie = response.headers.getSetCookie().find((value) => value.startsWith('workspace_session='))?.split(';')[0];
  assert.ok(cookie, 'The fixture did not issue a Workspace session');
  return cookie;
}
async function savePrivate(name: string, value: unknown) { await writeFile(resolve(DIRECTORY, name), JSON.stringify(value, null, 2), { mode: 0o600 }); }

class Client {
  readonly document = new Y.Doc();
  readonly socket: WebSocket;
  readonly opened: Promise<void>;
  readonly received: any[] = [];
  private inbox: any[] = [];
  private waiting: { type: string; resolve(value: any): void; timer: ReturnType<typeof setTimeout> }[] = [];
  constructor(base: string, id: string, account: Account) {
    this.socket = new WebSocket(`${base.replace('http', 'ws')}/poc/ws/${id}`, { origin: PUBLIC, headers: { cookie: account.cookie } });
    this.opened = new Promise((done, reject) => { this.socket.once('open', done); this.socket.once('error', reject); });
    this.socket.on('message', (bytes) => {
      const value = JSON.parse(bytes.toString());
      this.received.push(value);
      if (value.type === 'sync' || value.type === 'update') Y.applyUpdate(this.document, Buffer.from(value.data, 'base64'));
      const index = this.waiting.findIndex((waiter) => waiter.type === value.type);
      if (index < 0) this.inbox.push(value);
      else { const [waiter] = this.waiting.splice(index, 1); clearTimeout(waiter!.timer); waiter!.resolve(value); }
    });
  }
  next(type: string): Promise<any> {
    const index = this.inbox.findIndex((message) => message.type === type);
    if (index >= 0) return Promise.resolve(this.inbox.splice(index, 1)[0]);
    return new Promise((done, reject) => this.waiting.push({ type, resolve: done, timer: setTimeout(() => reject(new Error(`Fixture room did not send ${type}`)), 10_000) }));
  }
  async sync() {
    await this.opened;
    await this.next('ready');
    this.socket.send(JSON.stringify({ type: 'sync', stateVector: base64(Y.encodeStateVector(this.document)) }));
    await this.next('sync');
  }
  update(change: () => void, extra: Record<string, unknown> = {}) {
    const before = Y.encodeStateVector(this.document);
    this.document.transact(change);
    const id = randomUUID();
    this.socket.send(JSON.stringify({ type: 'update', id, data: base64(Y.encodeStateAsUpdate(this.document, before)), ...extra }));
    return id;
  }
  close() { for (const waiter of this.waiting) clearTimeout(waiter.timer); this.socket.terminate(); this.document.destroy(); }
}

function testImage(): Buffer {
  const width = 96; const height = 64;
  const rows = Buffer.alloc((width * 4 + 1) * height);
  for (let row = 0; row < height; row++) for (let col = 0; col < width; col++) {
    const offset = row * (width * 4 + 1) + 1 + col * 4;
    rows.set(col < width / 2 ? [48, 130, 220, 255] : [235, 110, 55, 255], offset);
  }
  function chunk(type: string, bytes: Buffer) {
    const name = Buffer.from(type);
    let crc = 0xffffffff;
    for (const byte of Buffer.concat([name, bytes])) {
      crc ^= byte;
      for (let bit = 0; bit < 8; bit++) crc = crc & 1 ? (crc >>> 1) ^ 0xedb88320 : crc >>> 1;
    }
    const length = Buffer.alloc(4); length.writeUInt32BE(bytes.length);
    const checksum = Buffer.alloc(4); checksum.writeUInt32BE((crc ^ 0xffffffff) >>> 0);
    return Buffer.concat([length, name, bytes, checksum]);
  }
  const ihdr = Buffer.alloc(13); ihdr.writeUInt32BE(width); ihdr.writeUInt32BE(height, 4); ihdr[8] = 8; ihdr[9] = 6;
  return Buffer.concat([Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]), chunk('IHDR', ihdr), chunk('IDAT', deflateSync(rows)), chunk('IEND', Buffer.alloc(0))]);
}

const checks: string[] = [];
const peers: Client[] = [];
const users = await accounts();
const legacyAuthority = new LegacyWorkspaceAuthority(WORKSPACE);
let application = await createPocServer({ host: '127.0.0.1', port: 0, dataDirectory: DATA, publicOrigin: PUBLIC }, { authority: legacyAuthority });
let base = await listen();
function poc(path: string, account = users.owner, init: RequestInit = {}) {
  return fetch(`${base}${path}`, { ...init, headers: { cookie: account.cookie, origin: PUBLIC, 'content-type': 'application/json', ...init.headers }, signal: AbortSignal.timeout(15_000) });
}
async function grant(nodeId: string, account: Account, role: 'editor' | 'viewer') {
  await workspaceRequest(`/api/nodes/${nodeId}/grants/${account.id}`, users.owner, { method: 'PUT', body: JSON.stringify({ role }) });
}
async function listen() {
  await new Promise<void>((done, reject) => { application.server.once('error', reject); application.server.listen(0, '127.0.0.1', done); });
  const address = application.server.address();
  assert.ok(address && typeof address !== 'string');
  return `http://127.0.0.1:${address.port}`;
}

try {
  const session = await poc('/poc/api/session');
  assert.equal(session.status, 200);
  assert.equal(((await session.json()) as any).user.id, users.owner.id);
  checks.push('real Workspace session cookie authenticated');
  const spaces = (await (await workspaceRequest('/api/spaces', users.owner)).json()) as any;
  const space = spaces.spaces.find((value: any) => value.type === 'personal' && value.capabilities.createAtRoot);
  assert.ok(space);
  const created = await poc('/poc/api/documents', users.owner, { method: 'POST', body: JSON.stringify({ spaceId: space.id, parentNodeId: null, name: 'OSS collaboration verification' }) });
  assert.equal(created.status, 201);
  const document = await created.json() as { id: string; nodeId: string };
  await grant(document.nodeId, users.editor, 'editor');
  await grant(document.nodeId, users.viewer, 'viewer');
  for (const [account, canEdit] of [[users.owner, true], [users.editor, true], [users.viewer, false]] as const) {
    const metadata = await (await workspaceRequest(`/api/resources/${document.id}`, account)).json() as any;
    assert.equal(metadata.resource.kind, 'blob');
    assert.equal(metadata.resource.capabilities.openContent, true);
    assert.equal(metadata.resource.capabilities.editContent, canEdit);
    const bootstrap = await poc(`/poc/api/documents/${document.id}`, account);
    assert.equal(bootstrap.status, 200);
    assert.equal(((await bootstrap.json()) as any).role, canEdit ? 'editor' : 'viewer');
  }
  checks.push('real owner/editor/viewer blob file capabilities enforced');
  const owner = new Client(base, document.id, users.owner); peers.push(owner);
  const editor = new Client(base, document.id, users.editor); peers.push(editor);
  const viewer = new Client(base, document.id, users.viewer); peers.push(viewer);
  await Promise.all([owner.sync(), editor.sync(), viewer.sync()]);
  const initial = readDocument(owner.document);
  const first = cellKey(initial.rows[0]!, initial.columns[0]!);
  const second = cellKey(initial.rows[0]!, initial.columns[1]!);
  const ownerId = owner.update(() => documentTypes(owner.document).cells.set(first, { v: 'Owner update', t: 1 }));
  const editorId = editor.update(() => documentTypes(editor.document).cells.set(second, { v: 'Editor update', t: 1 }));
  assert.equal((await owner.next('ack')).id, ownerId);
  assert.equal((await editor.next('ack')).id, editorId);
  await Promise.all([owner.next('update'), editor.next('update'), viewer.next('update')]);
  await viewer.next('update');
  assert.equal(readDocument(owner.document).cells[second]?.v, 'Editor update');
  assert.equal(readDocument(editor.document).cells[first]?.v, 'Owner update');
  checks.push('two real users exchanged independently authored Yjs changes with durable acknowledgements');
  viewer.update(() => documentTypes(viewer.document).cells.set(first, { v: 'Denied viewer update' }), { role: 'editor' });
  assert.equal((await viewer.next('error')).code, 'FORBIDDEN');
  assert.equal((await application.services.rooms.snapshot(document.id, users.owner.cookie)).model.cells[first]?.v, 'Owner update');
  checks.push('viewer forged-role WebSocket update denied');
  const imageBytes = testImage();
  const upload = await poc(`/poc/api/documents/${document.id}/assets`, users.editor, { method: 'POST', headers: { 'content-type': 'image/png' }, body: new Uint8Array(imageBytes) });
  assert.equal(upload.status, 201);
  const image = await upload.json() as { id: string; url: string };
  const imageRow = initial.rows[2]!; const imageCol = initial.columns[2]!;
  const imageId = cellImageId(imageRow, imageCol);
  owner.update(() => {
    const types = documentTypes(owner.document);
    types.images.set(imageId, { id: imageId, kind: 'cell', assetId: image.id, url: image.url, rowId: imageRow, colId: imageCol, width: 96, height: 64, offsetX: 0, offsetY: 0 });
    types.cells.set(cellKey(imageRow, imageCol), { imageId });
    types.rowHeights.set(imageRow, 80);
    types.columnWidths.set(imageCol, 150);
  });
  await owner.next('ack');
  await editor.next('update');
  const imageRead = await poc(image.url, users.viewer);
  assert.equal(imageRead.status, 200);
  assert.deepEqual(Buffer.from(await imageRead.arrayBuffer()), imageBytes);
  checks.push('document-bound image bytes stored and viewer authorization confirmed');
  const revokedReader = new Client(base, document.id, users.viewer); peers.push(revokedReader);
  await revokedReader.sync();
  const readerClosed = new Promise<number>((done) => revokedReader.socket.once('close', done));
  await workspaceRequest(`/api/nodes/${document.nodeId}/grants/${users.viewer.id}`, users.owner, { method: 'DELETE' });
  owner.update(() => documentTypes(owner.document).cells.set(first, { v: 'After viewer revocation', t: 1 }));
  await owner.next('ack');
  assert.equal(await readerClosed, 1008);
  assert.equal((await poc(image.url, users.viewer)).status, 403);
  checks.push('revoked viewer received no subsequent room data or image access');
  await grant(document.nodeId, users.editor, 'viewer');
  editor.update(() => documentTypes(editor.document).cells.set(second, { v: 'Denied revoked editor' }));
  assert.equal((await editor.next('error')).code, 'FORBIDDEN');
  checks.push('editor downgrade enforced on an already connected socket');
  await grant(document.nodeId, users.editor, 'editor');
  await grant(document.nodeId, users.viewer, 'viewer');
  for (const peer of peers.splice(0)) peer.close();
  await application.close();
  application = await createPocServer({ host: '127.0.0.1', port: 0, dataDirectory: DATA, publicOrigin: PUBLIC }, { authority: legacyAuthority });
  base = await listen();
  const restored = new Client(base, document.id, users.owner); peers.push(restored);
  await restored.sync();
  const model = readDocument(restored.document);
  assert.equal(model.cells[first]?.v, 'After viewer revocation');
  assert.equal(model.cells[second]?.v, 'Editor update');
  assert.equal(model.images[imageId]?.assetId, image.id);
  assert.deepEqual(Buffer.from(await (await poc(image.url)).arrayBuffer()), imageBytes);
  checks.push('process-level close/restart restored acknowledged cells, image reference and image bytes');
  await savePrivate('real-workspace.json', { workspace: WORKSPACE, workspacePublicOrigin: 'http://localhost:18086', publicOrigin: PUBLIC, dataDirectory: DATA, document, image, accountsFile: resolve(DIRECTORY, 'accounts.json'), checks });
  await writeFile(resolve(DIRECTORY, 'real-workspace-result.json'), JSON.stringify({ status: 'PASS', checks }, null, 2), { mode: 0o600 });
  process.stdout.write(JSON.stringify({ status: 'PASS', checks }) + '\n');
} finally {
  for (const peer of peers) peer.close();
  await application.close();
}
