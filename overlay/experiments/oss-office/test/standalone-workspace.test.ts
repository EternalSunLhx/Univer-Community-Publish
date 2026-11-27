import assert from 'node:assert/strict';
import { createHash, randomBytes } from 'node:crypto';
import { mkdtemp, readFile, rm, writeFile, mkdir } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import test, { type TestContext } from 'node:test';
import * as Y from 'yjs';
import { createCommunityServer } from '../src/server/community/runtime.js';
import type { AuthTestDependencies } from '../src/server/community/auth.js';
import type { ServerConfig } from '../src/server/config.js';
import { cellImageId, cellKey, documentTypes, getSheet, initializeDocument, listSheets, patchDocument, readDocument, visibleImages, type NormalizedDoc } from '../src/shared/model.js';
import { RESOURCE_NAMES } from '../src/shared/plugin-resources.js';
import { importXlsx } from '../src/converter/index.js';
import { StandalonePeer } from './support/standalone-client.js';

const ORIGIN = 'http://127.0.0.1:18084';
const COOKIE = 'office_workspace_session';
const XLSX = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
const hash = (bytes: Uint8Array) => createHash('sha256').update(bytes).digest('hex');
interface Account { cookie: string; id: string; username: string; password: string }
interface NodeItem { id: string; name: string; kind: string; documentId?: string; parentId: string | null; role: string; canManage: boolean }
interface DocumentInfo { id: string; documentId: string; nodeId: string; title: string }

async function fixture(t: TestContext, config: Partial<ServerConfig> = {}, dependencies: AuthTestDependencies = {}) {
  const directory = await mkdtemp(join(tmpdir(), 'office-community-http-'));
  const options: ServerConfig = { host: '127.0.0.1', port: 0, dataDirectory: directory, publicOrigin: ORIGIN, passwordAuthEnabled: true, registrationEnabled: true, ...config };
  const cookieName = options.sessionCookieName ?? COOKIE;
  let application: Awaited<ReturnType<typeof createCommunityServer>> | undefined;
  let base = '';
  const peers: StandalonePeer[] = [];
  t.after(async () => { await Promise.all(peers.map(peer => peer.close())); await application?.close(); await rm(directory, { recursive: true, force: true }); });
  async function start() {
    application = await createCommunityServer(options, dependencies);
    await new Promise<void>(done => application!.server.listen(0, '127.0.0.1', done));
    const address = application.server.address(); assert.ok(address && typeof address !== 'string');
    base = `http://127.0.0.1:${address.port}`;
  }
  await start();
  function request(path: string, account?: Account | string, init: RequestInit = {}) {
    return fetch(`${base}${path}`, { ...init, redirect: 'manual', headers: { origin: ORIGIN, ...(account ? { cookie: typeof account === 'string' ? account : account.cookie } : {}), ...init.headers } });
  }
  async function json<T>(path: string, account?: Account, method = 'GET', body?: unknown, status = 200): Promise<T> {
    const response = await request(path, account, { method, ...(body === undefined ? {} : { body: JSON.stringify(body), headers: { 'content-type': 'application/json' } }) });
    assert.equal(response.status, status, `${method} ${path}: ${await response.clone().text()}`);
    return response.json() as Promise<T>;
  }
  async function register(label: string): Promise<Account> {
    const username = `${label}-${randomBytes(4).toString('hex')}`, password = `Fixture-${randomBytes(24).toString('base64url')}!`;
    const response = await request('/api/auth/password/register', undefined, { method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify({ username, password, displayName: `Test ${label}` }) });
    assert.equal(response.status, 201);
    const header = response.headers.getSetCookie().find(value => value.startsWith(`${cookieName}=`)); assert.ok(header);
    assert.match(header, /HttpOnly/i); assert.match(header, /SameSite=Lax/i);
    assert.equal(response.headers.getSetCookie().some(value => value.startsWith('workspace_session=')), false);
    const body = await response.json() as { authenticated: boolean; user: { id: string } }; assert.equal(body.authenticated, true);
    return { cookie: header.split(';')[0]!, id: body.user.id, username, password };
  }
  async function personal(account: Account): Promise<string> {
    const { spaces } = await json<{ spaces: { id: string; type: string; canCreate: boolean }[] }>('/api/spaces', account);
    const space = spaces.find(space => space.type === 'personal' && space.canCreate); assert.ok(space); return space.id;
  }
  async function document(account: Account, parentId: string | null = null, name = 'Network sheet'): Promise<DocumentInfo> {
    return json<DocumentInfo>('/api/documents', account, 'POST', { spaceId: await personal(account), parentId, name }, 201);
  }
  async function grant(owner: Account, nodeId: string, target: Account, role: 'editor' | 'viewer' | null) {
    return json(`/api/nodes/${nodeId}/sharing`, owner, 'PUT', { userId: target.id, role });
  }
  async function peer(documentId: string, account: Account) { const value = new StandalonePeer(base, documentId, account.cookie, ORIGIN); peers.push(value); await value.sync(); return value; }
  return { directory, options, request, json, register, personal, document, grant, peer,
    get base() { return base; },
    async restart() { await Promise.all(peers.splice(0).map(peer => peer.close())); await application!.close(); application = undefined; await start(); },
  };
}

function proposal(peer: StandalonePeer, change: (next: NormalizedDoc) => void): string {
  const candidate = new Y.Doc();
  try {
    Y.applyUpdate(candidate, Y.encodeStateAsUpdate(peer.document));
    const before = readDocument(candidate), next = structuredClone(before); change(next);
    patchDocument(candidate, next, before);
    return Buffer.from(Y.encodeStateAsUpdate(candidate, Y.encodeStateVector(peer.document))).toString('base64');
  } finally { candidate.destroy(); }
}

test('parallel local previews have independent cookie namespaces across HTTP and WebSocket access', async t => {
  const f = await fixture(t, { sessionCookieName: 'office_features_session' }), owner = await f.register('owner');
  assert.ok(owner.cookie.startsWith('office_features_session='));
  const document = await f.document(owner), peer = await f.peer(document.id, owner);
  const model = readDocument(peer.document), key = cellKey(model.rows[1]!, model.columns[1]!);
  peer.update(() => documentTypes(peer.document).cells.set(key, { v: 'Separate preview session' })); await peer.next('ack');
  const wrong = owner.cookie.replace(/^office_features_session=/u, 'office_workspace_session=');
  assert.equal((await f.request(`/poc/api/documents/${document.id}`, wrong)).status, 401);
  const logout = await f.request('/api/auth/logout', owner, { method: 'POST' }); assert.equal(logout.status, 204);
  assert.ok(logout.headers.getSetCookie().some(value => value.startsWith('office_features_session=')));
  assert.equal(logout.headers.getSetCookie().some(value => value.startsWith('office_workspace_session=')), false);
});

test('known DeleteSets from a saved old cache are acknowledged without bypassing viewer permissions', async t => {
  const f = await fixture(t), owner = await f.register('owner'), viewer = await f.register('viewer');
  const document = await f.document(owner); await f.grant(owner, document.nodeId, viewer, 'viewer');
  const a = await f.peer(document.id, owner), model = readDocument(a.document), key = cellKey(model.rows[1]!, model.columns[1]!);
  a.update(() => documentTypes(a.document).cells.set(key, { v: 'Temporary' })); await a.next('ack');
  a.update(() => documentTypes(a.document).cells.delete(key)); await a.next('ack');
  const initial = await f.json<{ version: string }>(`/poc/api/documents/${document.id}`, owner);
  await f.json(`/poc/api/documents/${document.id}/commit`, owner, 'POST', { operationId: 'new-epoch', baseVersion: initial.version,
    update: proposal(a, next => { next.sheetName = 'New generation'; }) }); await a.next('update');
  const before = await f.json<{ version: string }>(`/poc/api/documents/${document.id}`, owner);
  const repeated = Y.encodeStateAsUpdate(a.document, Y.encodeStateVector(a.document)); assert.ok(repeated.length > 2);
  const data = Buffer.from(repeated).toString('base64');
  a.socket.send(JSON.stringify({ type: 'update', id: 'saved-cache-noop', data, baseEpoch: 0 }));
  const ack = await a.next('ack'); assert.equal(ack.id, 'saved-cache-noop'); assert.equal(ack.epoch, 1);
  assert.equal((await f.json<{ version: string }>(`/poc/api/documents/${document.id}`, owner)).version, before.version);
  const readOnly = await f.peer(document.id, viewer);
  readOnly.socket.send(JSON.stringify({ type: 'update', id: 'viewer-noop', data, baseEpoch: 0 }));
  assert.equal((await readOnly.next('error')).code, 'FORBIDDEN');
});

test('checked workbook operations persist multi-sheet formulas, merges and plugin data without weakening viewer access', async t => {
  const f = await fixture(t), owner = await f.register('owner'), viewer = await f.register('viewer');
  const document = await f.document(owner); await f.grant(owner, document.nodeId, viewer, 'viewer');
  const a = await f.peer(document.id, owner), reader = await f.peer(document.id, viewer);
  const initial = readDocument(a.document);
  const other = new Y.Doc(); let index = 0; initializeDocument(other, 'Extra', () => `extra-${++index}`);
  const extra = getSheet(readDocument(other)); other.destroy(); extra.name = '明细';
  const update = proposal(a, next => {
    next.sheetName = '预算'; next.extraSheets = { 'sheet-extra': extra }; next.sheetOrder = ['sheet-extra', 'sheet-1'];
    next.cells[cellKey(next.rows[1]!, next.columns[1]!)] = { f: '=1+2', v: 3, t: 2 };
    next.merges = [{ startRowId: next.rows[3]!, endRowId: next.rows[3]!, startColId: next.columns[1]!, endColId: next.columns[2]! }];
    next.freeze = { xSplit: 1, ySplit: 1, startRow: 1, startColumn: 1 }; next.rowHidden = { [next.rows[5]!]: true };
    next.resources = [{ name: RESOURCE_NAMES.note, data: JSON.stringify({ 'sheet-1': { 1: { 1: { id: 'note-one', row: 1, col: 1, note: 'Persistent note', width: 160, height: 120 } } } }) }];
  });
  const base = await f.json<{ version: string }>(`/poc/api/documents/${document.id}`, owner);
  const result = await f.json<{ epoch: number; version: string }>(`/poc/api/documents/${document.id}/commit`, owner, 'POST', { operationId: 'features-1', baseVersion: base.version, update });
  assert.equal(result.epoch, 1); await a.next('update'); await reader.next('update');
  const saved = readDocument(reader.document);
  assert.deepEqual(listSheets(saved).map(item => item.sheet.name), ['明细', '预算']);
  assert.equal(saved.cells[cellKey(initial.rows[1]!, initial.columns[1]!)]?.f, '=1+2');
  assert.equal(saved.merges.length, 1); assert.equal(saved.rowHidden?.[initial.rows[5]!], true);
  assert.equal(JSON.parse(saved.resources![0]!.data)['sheet-1'][1][1].note, 'Persistent note');
  await f.json(`/poc/api/documents/${document.id}/commit`, viewer, 'POST', { operationId: 'denied', baseVersion: result.version, update }, 403);
  await f.restart();
  const restored = await f.peer(document.id, owner), durable = readDocument(restored.document);
  assert.deepEqual(durable, saved);
  const exported = await f.request(`/poc/api/documents/${document.id}/export`, owner); assert.equal(exported.status, 200);
  const imported = await importXlsx(new Uint8Array(await exported.arrayBuffer()), { async writeAsset() { throw new Error('No image assets expected'); } });
  assert.deepEqual(listSheets(imported).map(item => item.sheet.name), ['明细', '预算']);
});

test('a stale CAS proposal and a late old-layout cell update cannot overwrite a newer document', async t => {
  const f = await fixture(t), owner = await f.register('owner'); const document = await f.document(owner);
  const a = await f.peer(document.id, owner), b = await f.peer(document.id, owner);
  const base = await f.json<{ version: string }>(`/poc/api/documents/${document.id}`, owner);
  const update = proposal(a, next => { next.sheetName = 'Committed'; });
  const stale = proposal(b, next => { next.sheetName = 'Stale'; });
  await f.json(`/poc/api/documents/${document.id}/commit`, owner, 'POST', { operationId: 'checked-1', baseVersion: base.version, update });
  await a.next('update'); await b.next('update');
  const response = await f.json<{ error: { code: string } }>(`/poc/api/documents/${document.id}/commit`, owner, 'POST', { operationId: 'stale-2', baseVersion: base.version, update: stale }, 409);
  assert.equal(response.error.code, 'DOCUMENT_CHANGED');
  const old = new Y.Doc(); Y.applyUpdate(old, Y.encodeStateAsUpdate(a.document));
  const vector = Y.encodeStateVector(old), model = readDocument(old), key = cellKey(model.rows[2]!, model.columns[2]!);
  documentTypes(old).cells.set(key, { v: 'Wrong old location' });
  a.socket.send(JSON.stringify({ type: 'update', id: 'late-old-view', baseEpoch: 0, data: Buffer.from(Y.encodeStateAsUpdate(old, vector)).toString('base64') })); old.destroy();
  assert.equal((await a.next('error')).code, 'VIEW_REVISION_CHANGED');
  b.update(() => documentTypes(b.document).cells.set(key, { v: 'Current layout' })); await b.next('ack');
  await f.restart(); const fresh = await f.peer(document.id, owner);
  assert.equal(readDocument(fresh.document).sheetName, 'Committed'); assert.equal(readDocument(fresh.document).cells[key]?.v, 'Current layout');
});

test('the session determines new comment authors and raw updates cannot change server epochs', async t => {
  const f = await fixture(t), owner = await f.register('owner'); const document = await f.document(owner), a = await f.peer(document.id, owner);
  const current = await f.json<{ version: string }>(`/poc/api/documents/${document.id}`, owner);
  const commentUpdate = (personId: string) => proposal(a, next => {
    next.resources = [{ name: RESOURCE_NAMES.threadComment, data: JSON.stringify({ 'sheet-1': [{ id: 'comment-one', threadId: 'thread-one', ref: 'B2',
      personId, unitId: document.id, subUnitId: 'sheet-1', dT: '2026-11-27T00:00:00Z', text: { dataStream: 'A comment\r\n' }, children: [] }] }) }];
  });
  const rejected = await f.json<{ error: { code: string } }>(`/poc/api/documents/${document.id}/commit`, owner, 'POST', { operationId: 'fake-author', baseVersion: current.version, update: commentUpdate('other-user') }, 403);
  assert.equal(rejected.error.code, 'COMMENT_AUTHOR_REJECTED');
  await f.json(`/poc/api/documents/${document.id}/commit`, owner, 'POST', { operationId: 'real-author', baseVersion: current.version, update: commentUpdate(owner.id) }); await a.next('update');
  const reader = await f.peer(document.id, owner); assert.equal(JSON.parse(readDocument(reader.document).resources![0]!.data)['sheet-1'][0].personId, owner.id);
  reader.update(() => documentTypes(reader.document).meta.set('structureEpoch', 99));
  assert.equal((await reader.next('error')).code, 'SERVER_EPOCH_REQUIRED');
});

test('standalone identity, folders, rename, sharing and restart work without any upstream service', async t => {
  const f = await fixture(t), owner = await f.register('owner'), editor = await f.register('editor'), viewer = await f.register('viewer'), outsider = await f.register('outside');
  const oldSession = await f.request('/api/session', 'workspace_session=untrusted-old-session');
  assert.equal((await oldSession.json() as { authenticated: boolean }).authenticated, false);
  const id = await f.personal(owner);
  const folder = await f.json<NodeItem>('/api/folders', owner, 'POST', { spaceId: id, parentId: null, name: 'Project' }, 201);
  const document = await f.document(owner, folder.id);
  let page = await f.json<{ items: NodeItem[] }>(`/api/nodes?spaceId=${id}&parentId=${folder.id}`, owner);
  assert.equal(page.items[0]?.documentId, document.id);
  await f.json(`/api/nodes/${document.nodeId}`, owner, 'PATCH', { name: 'Renamed sheet' });
  page = await f.json(`/api/nodes?spaceId=${id}&parentId=${folder.id}`, owner);
  assert.equal(page.items[0]?.name, 'Renamed sheet');
  await f.grant(owner, document.nodeId, editor, 'editor'); await f.grant(owner, document.nodeId, viewer, 'viewer');
  const shared = await f.json<{ items: NodeItem[] }>('/api/shared', viewer);
  assert.equal(shared.items.find(item => item.id === document.nodeId)?.documentId, document.id);
  const view = await f.json<{ role: string; canManage: boolean }>(`/api/nodes/${document.nodeId}/sharing`, viewer);
  assert.equal(view.role, 'viewer'); assert.equal(view.canManage, false);
  assert.equal((await f.request(`/poc/api/documents/${document.id}`, outsider)).status, 403);
  assert.equal((await f.request(`/api/nodes/${document.nodeId}/sharing`, viewer, { method: 'PUT', headers: { 'content-type': 'application/json' }, body: JSON.stringify({ userId: outsider.id, role: 'editor' }) })).status, 403);
  assert.equal((await f.request('/api/folders', owner, { method: 'POST', headers: { origin: 'https://external.invalid', 'content-type': 'application/json' }, body: JSON.stringify({ spaceId: id, parentId: null, name: 'CSRF' }) })).status, 403);
  assert.equal((await f.request(`/api/nodes/${document.nodeId}`, owner, { method: 'PATCH', headers: { 'content-type': 'application/json' }, body: JSON.stringify({ ownerUserId: outsider.id, role: 'owner' }) })).status, 400);
  await f.restart();
  assert.equal((await f.json<{ authenticated: boolean }>('/api/session', owner)).authenticated, true);
  assert.equal((await f.json<{ title: string }>(`/poc/api/documents/${document.id}`, owner)).title, 'Renamed sheet');
  assert.equal((await f.json<{ role: string }>(`/poc/api/documents/${document.id}`, viewer)).role, 'viewer');
  assert.equal((await f.request('/api/auth/logout', owner, { method: 'POST' })).status, 204);
  assert.equal((await f.json<{ authenticated: boolean }>('/api/session', owner)).authenticated, false);
  const login = await f.request('/api/auth/password/login', undefined, { method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify({ username: owner.username, password: owner.password }) });
  assert.equal(login.status, 200); assert.ok(login.headers.getSetCookie().some(value => value.startsWith(`${COOKIE}=`)));
});

test('two real WS clients persist values, inline styles and image bytes; revocation blocks connected peers', async t => {
  const f = await fixture(t), owner = await f.register('owner'), editor = await f.register('editor'), viewer = await f.register('viewer');
  const document = await f.document(owner); await f.grant(owner, document.nodeId, editor, 'editor'); await f.grant(owner, document.nodeId, viewer, 'viewer');
  const a = await f.peer(document.id, owner), b = await f.peer(document.id, editor), reader = await f.peer(document.id, viewer);
  const model = readDocument(a.document), key = cellKey(model.rows[1]!, model.columns[1]!);
  const style = { bl: 1 as const, it: 1 as const, bg: { rgb: '#FFEEDD' }, n: { pattern: '0.00%' }, bd: { b: { s: 1 as const, cl: { rgb: '#123456' } } } };
  a.update(() => documentTypes(a.document).cells.set(key, { v: 0.125, t: 2, s: style }));
  await a.next('ack'); await b.next('update'); await reader.next('update');
  assert.deepEqual(readDocument(b.document).cells[key], { v: 0.125, t: 2, s: style });
  const second = cellKey(model.rows[2]!, model.columns[1]!);
  b.update(() => documentTypes(b.document).cells.set(second, { v: 'Editor durable', t: 1 }));
  await b.next('ack'); await a.next('update'); await reader.next('update');
  const png = new Uint8Array(await readFile(new URL('./fixtures/red.png', import.meta.url)));
  const upload = await f.request(`/poc/api/documents/${document.id}/assets`, owner, { method: 'POST', headers: { 'content-type': 'image/png' }, body: png.buffer });
  assert.equal(upload.status, 201); const asset = await upload.json() as { id: string; url: string };
  const rowId = model.rows[3]!, colId = model.columns[3]!, imageId = cellImageId(rowId, colId);
  a.update(() => {
    const types = documentTypes(a.document); types.images.set(imageId, { id: imageId, kind: 'cell', rowId, colId, assetId: asset.id, url: asset.url, width: 24, height: 16, offsetX: 0, offsetY: 0 });
    types.cells.set(cellKey(rowId, colId), { imageId }); types.rowHeights.set(rowId, 64); types.columnWidths.set(colId, 140);
  });
  await a.next('ack'); await b.next('update'); await reader.next('update');
  assert.equal(hash(new Uint8Array(await (await f.request(asset.url, viewer)).arrayBuffer())), hash(png));
  assert.equal((await f.request(`/poc/api/documents/${document.id}/assets`, viewer, { method: 'POST', headers: { 'content-type': 'image/png' }, body: png.buffer })).status, 403);
  await f.restart();
  const restored = await f.peer(document.id, editor), saved = readDocument(restored.document);
  assert.deepEqual(saved.cells[key]?.s, style); assert.equal(saved.cells[second]?.v, 'Editor durable'); assert.equal(saved.images[imageId]?.assetId, asset.id);
  assert.equal(saved.rowHeights[rowId], 64); assert.equal(saved.columnWidths[colId], 140);
  const reader2 = await f.peer(document.id, viewer), owner2 = await f.peer(document.id, owner);
  const closed = new Promise<number>(done => reader2.socket.once('close', code => done(code)));
  await f.grant(owner, document.nodeId, viewer, null);
  const received = reader2.received.length;
  owner2.update(() => documentTypes(owner2.document).cells.set(second, { v: 'After revocation', t: 1 })); await owner2.next('ack');
  assert.equal(await closed, 1008);
  assert.equal(reader2.received.slice(received).some(message => message.type === 'update'), false);
  assert.equal((await f.request(asset.url, viewer)).status, 403);
  await f.grant(owner, document.nodeId, editor, 'viewer');
  restored.update(() => documentTypes(restored.document).cells.set(key, { v: 'Denied' }));
  assert.equal((await restored.next('error')).code, 'FORBIDDEN');
});

test('real HTTP XLSX import/export preserves native cell images and enforces viewer access', async t => {
  const f = await fixture(t), owner = await f.register('owner'), viewer = await f.register('viewer');
  const document = await f.document(owner); await f.grant(owner, document.nodeId, viewer, 'viewer');
  const source = new Uint8Array(await readFile(new URL('./fixtures/xlsxwriter-native-images.xlsx', import.meta.url)));
  const imports = await f.request(`/poc/api/documents/${document.id}/import`, owner, { method: 'POST', headers: { 'content-type': XLSX }, body: source.buffer });
  assert.equal(imports.status, 200);
  assert.equal((await f.request(`/poc/api/documents/${document.id}/import`, viewer, { method: 'POST', headers: { 'content-type': XLSX }, body: source.buffer })).status, 403);
  const peer = await f.peer(document.id, viewer), model = readDocument(peer.document);
  assert.equal(visibleImages(model).filter(image => image.kind === 'cell').length, 2); assert.equal(visibleImages(model).filter(image => image.kind === 'floating').length, 1);
  const exported = await f.request(`/poc/api/documents/${document.id}/export`, viewer); assert.equal(exported.status, 200); assert.equal(exported.headers.get('content-type')?.split(';')[0], XLSX);
  const imageBytes: Uint8Array[] = [];
  const output = await importXlsx(new Uint8Array(await exported.arrayBuffer()), { async writeAsset(bytes) { imageBytes.push(bytes); return { assetId: `asset-${imageBytes.length}`, url: `/assets/${imageBytes.length}` }; } });
  assert.equal(visibleImages(output).filter(image => image.kind === 'cell').length, 2);
  assert.equal(imageBytes.map(hash).includes(hash(await readFile(new URL('./fixtures/red.png', import.meta.url)))), true);
  assert.equal(output.cells[cellKey(output.rows[3]!, output.columns[0]!)]?.f, '=SUM(A2,2)');
});

test('standalone GitLab protocol fixture consumes persisted state once even across restart (mock provider)', async t => {
  let exchanges = 0;
  const provider: NonNullable<AuthTestDependencies['gitlabOAuthProvider']> = {
    authorizationUrl({ state, codeChallenge }) { const url = new URL('https://fixture.gitlab.invalid/oauth/authorize'); url.searchParams.set('state', state); url.searchParams.set('code_challenge', codeChallenge); return url.toString(); },
    async exchangeCode(code, verifier) { assert.equal(code, 'fixture-code'); assert.ok(verifier.length >= 43); exchanges++; return { subject: 'https://fixture.gitlab.invalid#42', username: 'fixture-gitlab', displayName: 'Fixture GitLab', avatarUrl: null }; },
  };
  const f = await fixture(t, { passwordAuthEnabled: false, registrationEnabled: false }, { gitlabOAuthProvider: provider, oauthStateSecret: randomBytes(32).toString('hex') });
  const session = await f.json<{ passwordAuthEnabled: boolean; gitlabOAuthEnabled: boolean }>('/api/session'); assert.equal(session.passwordAuthEnabled, false); assert.equal(session.gitlabOAuthEnabled, true);
  const start = await f.request('/api/auth/gitlab/login?returnTo=%2Fhome'); assert.equal(start.status, 302);
  const location = new URL(start.headers.get('location')!); assert.ok(location.searchParams.get('code_challenge'));
  const state = location.searchParams.get('state')!; assert.ok(state);
  const oauthCookie = start.headers.getSetCookie().find(value => value.startsWith(`${COOKIE}_gitlab_oauth=`))?.split(';')[0]; assert.ok(oauthCookie);
  const callback = `/api/auth/gitlab/callback?state=${encodeURIComponent(state)}&code=fixture-code`;
  const first = await f.request(callback, oauthCookie); assert.equal(first.status, 302); assert.equal(first.headers.get('location'), '/home');
  const loginCookie = first.headers.getSetCookie().find(value => value.startsWith(`${COOKIE}=`))?.split(';')[0]; assert.ok(loginCookie);
  assert.equal(exchanges, 1);
  await f.restart();
  const replay = await f.request(callback, oauthCookie); assert.equal(replay.status, 302); assert.equal(replay.headers.get('location'), '/login?oauthError=GITLAB_OAUTH_FAILED'); assert.equal(exchanges, 1);
  assert.equal((await f.request('/api/session', loginCookie).then(response => response.json()) as { authenticated: boolean }).authenticated, true);
  assert.equal((await f.request('/api/auth/password/register', undefined, { method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify({ username: 'forbidden', password: 'FixturePassword-123!', displayName: 'Forbidden' }) })).status, 403);
});

test('a data directory containing an unowned SQLite file is rejected before any old database upgrade', async t => {
  const directory = await mkdtemp(join(tmpdir(), 'office-community-unowned-'));
  t.after(() => rm(directory, { recursive: true, force: true }));
  await mkdir(join(directory, 'catalog')); await writeFile(join(directory, 'catalog/community-product.sqlite'), 'This is not a new community database');
  await assert.rejects(createCommunityServer({ host: '127.0.0.1', port: 0, publicOrigin: ORIGIN, dataDirectory: directory }), /existing database without community installation ownership/);
  assert.equal(await readFile(join(directory, 'catalog/community-product.sqlite'), 'utf8'), 'This is not a new community database');
});

test('50 protocol connections concurrently edit distinct cells with durable ACK and fresh readback', async t => {
  const f = await fixture(t), owner = await f.register('protocol-owner');
  const document = await f.document(owner);
  const started = performance.now();
  const clients = await Promise.all(Array.from({ length: 50 }, () => f.peer(document.id, owner)));
  const connected = performance.now();
  const initial = readDocument(clients[0]!.document);
  clients.forEach((peer, index) => peer.update(() => documentTypes(peer.document).cells.set(cellKey(initial.rows[index + 1]!, initial.columns[0]!), { v: `Protocol connection ${index + 1}`, t: 1 })));
  await Promise.all(clients.map(peer => peer.next('ack')));
  const acknowledged = performance.now();
  const observer = await f.peer(document.id, owner), saved = readDocument(observer.document);
  for (let index = 0; index < 50; index++) assert.equal(saved.cells[cellKey(initial.rows[index + 1]!, initial.columns[0]!)]?.v, `Protocol connection ${index + 1}`);
  t.diagnostic(JSON.stringify({ protocolConnections: 50, accounts: 1, browserClients: 0, sameProcessLocalhost: true,
    connectSyncMs: Math.round(connected - started), concurrentUpdateAckMs: Math.round(acknowledged - connected),
    note: 'Correctness smoke only; not a 50-person browser or Synology performance benchmark' }));
});

test('offline pending Yjs changes merge with another editor after reconnect and receive a durable ACK', async t => {
  const f = await fixture(t), owner = await f.register('offline-owner'), editor = await f.register('online-editor');
  const document = await f.document(owner); await f.grant(owner, document.nodeId, editor, 'editor');
  const offline = await f.peer(document.id, owner), online = await f.peer(document.id, editor);
  const initial = readDocument(offline.document);
  const offlineKey = cellKey(initial.rows[1]!, initial.columns[0]!), onlineKey = cellKey(initial.rows[2]!, initial.columns[0]!);
  const disconnected = new Promise<void>(done => offline.socket.once('close', () => done())); offline.socket.terminate(); await disconnected;
  // Local changes are explicitly pending until sent after a new authenticated sync.
  documentTypes(offline.document).cells.set(offlineKey, { v: 'Pending offline text', t: 1, s: { bl: 1 } });
  online.update(() => documentTypes(online.document).cells.set(onlineKey, { v: 'Other online editor', t: 1 })); await online.next('ack');
  const reconnected = await f.peer(document.id, owner);
  reconnected.update(() => Y.applyUpdate(reconnected.document, Y.encodeStateAsUpdate(offline.document)));
  await reconnected.next('ack'); await online.next('update');
  const observer = await f.peer(document.id, owner), saved = readDocument(observer.document);
  assert.deepEqual(saved.cells[offlineKey], { v: 'Pending offline text', t: 1, s: { bl: 1 } });
  assert.equal(saved.cells[onlineKey]?.v, 'Other online editor');
  await f.restart();
  const restored = readDocument((await f.peer(document.id, owner)).document);
  assert.equal(restored.cells[offlineKey]?.v, 'Pending offline text'); assert.equal(restored.cells[onlineKey]?.v, 'Other online editor');
});
