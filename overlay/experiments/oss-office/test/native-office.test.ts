import assert from 'node:assert/strict';
import { randomBytes } from 'node:crypto';
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import test, { type TestContext } from 'node:test';
import WebSocket from 'ws';
import { unzipSync, strFromU8 } from 'fflate';
import { XMLParser } from 'fast-xml-parser';
import { createCommunityServer } from '../src/server/community/runtime.js';
import type { ServerConfig } from '../src/server/config.js';
import type { JsonValue, NativeOfficeModel, NativeSnapshotReply, OfficeKind } from '../src/shared/office-model.js';

const ORIGIN = 'http://native-office.test';
const DOCX = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
const PPTX = 'application/vnd.openxmlformats-officedocument.presentationml.presentation';
const PNG = new Uint8Array(Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+aT1sAAAAASUVORK5CYII=', 'base64'));
interface Account { id: string; cookie: string }
interface File { id: string; nodeId: string; title: string; kind?: OfficeKind }

async function fixture(t: TestContext) {
  const directory = await mkdtemp(join(tmpdir(), 'native-office-http-'));
  const config: ServerConfig = { host: '127.0.0.1', port: 0, dataDirectory: directory,
    publicOrigin: ORIGIN, passwordAuthEnabled: true, registrationEnabled: true };
  let app: Awaited<ReturnType<typeof createCommunityServer>>;
  let base = '';
  async function start() {
    app = await createCommunityServer(config);
    await new Promise<void>(done => app.server.listen(0, '127.0.0.1', done));
    const address = app.server.address(); assert.ok(address && typeof address !== 'string');
    base = `http://127.0.0.1:${address.port}`;
  }
  await start();
  t.after(async () => { await app.close(); await rm(directory, { recursive: true, force: true }); });
  function request(path: string, account?: Account, init: RequestInit = {}) {
    return fetch(base + path, { ...init, redirect: 'manual', headers: { origin: ORIGIN,
      ...(account ? { cookie: account.cookie } : {}), ...init.headers } });
  }
  async function json<T>(path: string, account?: Account, method = 'GET', body?: unknown, expected = 200): Promise<T> {
    const response = await request(path, account, { method, ...(body === undefined ? {} : {
      headers: { 'content-type': 'application/json' }, body: JSON.stringify(body) }) });
    assert.equal(response.status, expected, `${method} ${path}: ${await response.clone().text()}`);
    return response.json() as Promise<T>;
  }
  async function register(label: string): Promise<Account> {
    const response = await request('/api/auth/password/register', undefined, { method: 'POST', headers: { 'content-type': 'application/json' },
      body: JSON.stringify({ username: `${label}-${randomBytes(6).toString('hex')}`, password: `Native-${randomBytes(24).toString('base64url')}!`, displayName: label }) });
    assert.equal(response.status, 201);
    const cookie = response.headers.getSetCookie().find(value => value.startsWith('office_workspace_session=')); assert.ok(cookie);
    const result = await response.json() as { user: { id: string } };
    return { id: result.user.id, cookie: cookie.split(';')[0]! };
  }
  async function space(account: Account) {
    const response = await json<{ spaces: { id: string; type: string; canCreate: boolean }[] }>('/api/spaces', account);
    const personal = response.spaces.find(value => value.type === 'personal' && value.canCreate); assert.ok(personal);
    return personal.id;
  }
  async function create(account: Account, kind: OfficeKind = 'sheet', name = `Native ${kind}`) {
    return json<File>('/api/documents', account, 'POST', { spaceId: await space(account), parentId: null, name, kind }, 201);
  }
  const content = (file: File, account: Account) => json<NativeSnapshotReply>(`/poc/api/documents/${file.id}/content`, account);
  async function save(file: File, account: Account, snapshot: NativeSnapshotReply, model: NativeOfficeModel, operationId: string, status = 200) {
    return json<NativeSnapshotReply>(`/poc/api/documents/${file.id}/content`, account, 'PUT', { baseVersion: snapshot.version, operationId, model }, status);
  }
  async function grant(file: File, owner: Account, account: Account, role: 'viewer' | 'editor' | null) {
    return json(`/api/nodes/${file.nodeId}/sharing`, owner, 'PUT', { userId: account.id, role });
  }
  return { directory, request, json, register, create, content, save, grant, space,
    get app() { return app; }, get base() { return base; },
    async restart() { await app.close(); await start(); } };
}

function text(model: NativeOfficeModel, value: string): NativeOfficeModel {
  const next = structuredClone(model);
  const body = next.snapshot.body as Record<string, JsonValue>;
  body.dataStream = value + '\r\n'; body.paragraphs = [{ startIndex: value.length }]; body.sectionBreaks = [{ startIndex: value.length + 1 }];
  return next;
}

test('documents and presentations coexist with legacy sheet bytes, accounts and V37 permissions after restart', async t => {
  const f = await fixture(t), owner = await f.register('owner'), viewer = await f.register('viewer');
  const sheet = await f.create(owner), document = await f.create(owner, 'doc'), slide = await f.create(owner, 'slide');
  const sheetPath = join(f.directory, 'documents', sheet.id), original = await readFile(join(sheetPath, 'state.bin'));
  const legacy = JSON.parse(await readFile(join(sheetPath, 'meta.json'), 'utf8')); delete legacy.kind;
  await writeFile(join(sheetPath, 'meta.json'), JSON.stringify(legacy));
  await f.grant(document, owner, viewer, 'viewer');
  const initial = await f.content(document, owner);
  assert.equal(initial.kind, 'doc'); assert.equal(initial.revision, 0); assert.match(initial.version, /^[a-f0-9]{64}$/u);
  assert.equal((initial.model.snapshot.body as Record<string, JsonValue>).dataStream, '\r\n');
  const saved = await f.save(document, owner, initial, text(initial.model, 'Persistent Word text'), 'save-before-restart');
  assert.equal(saved.revision, 1);
  const presentation = await f.content(slide, owner);
  assert.equal(presentation.kind, 'slide'); assert.equal(presentation.model.snapshot.viewportSize, 1000);
  assert.equal(presentation.model.snapshot.viewportRatio, 0.5625);
  const listing = await f.json<{ items: { documentId?: string; kind: string }[] }>(`/api/nodes?spaceId=${await f.space(owner)}`, owner);
  assert.deepEqual(listing.items.map(value => value.kind).sort(), ['doc', 'sheet', 'slide']);
  await f.restart();
  assert.equal((await f.content(document, viewer)).version, saved.version);
  assert.equal((await f.json<{ kind: string }>(`/poc/api/documents/${sheet.id}`, owner)).kind, 'sheet');
  assert.deepEqual(await readFile(join(sheetPath, 'state.bin')), original);
  assert.equal(f.app.services.catalog.database.connection.prepare('PRAGMA user_version').get()?.user_version, 37);
  const bootstrap = await f.json<{ kind: string; transport: string; websocketUrl?: string }>(`/poc/api/documents/${document.id}`, viewer);
  assert.equal(bootstrap.kind, 'doc'); assert.equal(bootstrap.transport, 'snapshot'); assert.equal(bootstrap.websocketUrl, undefined);
});

test('native snapshot CAS is durable, idempotent after restart and rejects concurrent overwrite or reused operations', async t => {
  const f = await fixture(t), owner = await f.register('owner'), editor = await f.register('editor');
  const file = await f.create(owner, 'doc'); await f.grant(file, owner, editor, 'editor');
  const initial = await f.content(file, owner), next = text(initial.model, 'First saved revision');
  const saved = await f.save(file, owner, initial, next, 'stable-operation');
  const retried = await f.save(file, owner, initial, next, 'stable-operation');
  assert.equal(retried.version, saved.version); assert.equal(retried.revision, 1);
  await f.restart();
  assert.equal((await f.save(file, owner, initial, next, 'stable-operation')).version, saved.version);
  await f.save(file, editor, initial, next, 'stable-operation', 409);
  const attempts = await Promise.all([
    f.request(`/poc/api/documents/${file.id}/content`, owner, { method: 'PUT', headers: { 'content-type': 'application/json' }, body: JSON.stringify({ baseVersion: saved.version, operationId: 'owner-edit', model: text(next, 'Owner wins or conflicts') }) }),
    f.request(`/poc/api/documents/${file.id}/content`, editor, { method: 'PUT', headers: { 'content-type': 'application/json' }, body: JSON.stringify({ baseVersion: saved.version, operationId: 'editor-edit', model: text(next, 'Editor wins or conflicts') }) }),
  ]);
  assert.deepEqual(attempts.map(response => response.status).sort(), [200, 409]);
  assert.equal((await f.content(file, owner)).revision, 2);
});

test('native content and generic image APIs enforce anonymous, viewer, revoked and cross-document boundaries', async t => {
  const f = await fixture(t), owner = await f.register('owner'), viewer = await f.register('viewer'), outsider = await f.register('outsider');
  const file = await f.create(owner, 'doc'), other = await f.create(owner, 'doc');
  const initial = await f.content(file, owner);
  assert.equal((await f.request(`/poc/api/documents/${file.id}/content`)).status, 401);
  assert.equal((await f.request(`/poc/api/documents/${file.id}/content`, outsider)).status, 403);
  await f.grant(file, owner, viewer, 'viewer');
  assert.equal((await f.content(file, viewer)).kind, 'doc');
  await f.save(file, viewer, initial, text(initial.model, 'Forbidden'), 'viewer-save', 403);
  await f.save(file, outsider, initial, text(initial.model, 'Forbidden'), 'outsider-save', 403);
  const imageResponse = await f.request(`/poc/api/documents/${file.id}/assets`, owner, { method: 'POST', headers: { 'content-type': 'image/png' }, body: PNG.buffer });
  assert.equal(imageResponse.status, 201);
  const image = await imageResponse.json() as { id: string; url: string };
  assert.equal((await f.request(image.url, viewer)).status, 200);
  assert.equal((await f.request(image.url, outsider)).status, 403);
  const cross = structuredClone((await f.content(other, owner)).model);
  cross.snapshot.drawings = { image: { source: image.url } };
  await f.save(other, owner, await f.content(other, owner), cross, 'cross-document-asset', 400);
  await f.grant(file, owner, viewer, null);
  assert.equal((await f.request(image.url, viewer)).status, 403);
  assert.equal((await f.request(`/poc/api/documents/${file.id}/export`, viewer)).status, 403);
  const bindingPath = join(f.directory, 'documents', file.id, 'meta.json');
  const metadata = JSON.parse(await readFile(bindingPath, 'utf8'));
  await writeFile(bindingPath, JSON.stringify({ ...metadata, nodeId: other.nodeId }));
  assert.equal((await f.request(`/poc/api/documents/${file.id}/content`, owner)).status, 403);
  await writeFile(bindingPath, JSON.stringify(metadata));
});

test('native snapshot validation sanitizes slide HTML, preserves plain text and rejects unsafe sources and prototype keys', async t => {
  const f = await fixture(t), owner = await f.register('owner'), file = await f.create(owner, 'slide', 'Catalog title');
  const initial = await f.content(file, owner), model = structuredClone(initial.model);
  const slides = model.snapshot.slides as Record<string, JsonValue>[];
  slides[0]!.elements = [
    { id: 'text-one', type: 'text', left: 10, top: 10, width: 300, height: 100,
      content: '<p style="color:#123456;position:fixed" onclick="alert(1)"><strong>Safe</strong><script>alert(1)</script><img src="https://example.invalid/a.png"><a href="javascript:alert(1)">link</a></p>' },
    { id: 'text-two', type: 'text', left: 10, top: 120, width: 300, height: 100, content: '2 < 3 & plain text' },
  ];
  slides[0]!.remark = '<p onclick="alert(1)">Presenter <script>alert(1)</script>notes</p>';
  slides[0]!.extraTableCell = { text: '<p><em>Cell</em><img src="https://example.invalid/a.png" onerror="alert(1)"></p>' };
  model.snapshot.title = 'Forged file name';
  const saved = await f.save(file, owner, initial, model, 'sanitize-slide');
  const elements = (saved.model.snapshot.slides as Record<string, JsonValue>[])[0]!.elements as Record<string, JsonValue>[];
  assert.match(String(elements[0]!.content), /<strong>Safe<\/strong>/u);
  assert.doesNotMatch(String(elements[0]!.content), /script|onclick|javascript:|position:|<img/iu);
  assert.equal(elements[1]!.content, '2 < 3 & plain text'); assert.equal(saved.model.snapshot.title, 'Catalog title');
  assert.doesNotMatch(String((saved.model.snapshot.slides as Record<string, JsonValue>[])[0]!.remark), /script|onclick/iu);
  assert.doesNotMatch(String(((saved.model.snapshot.slides as Record<string, JsonValue>[])[0]!.extraTableCell as Record<string, JsonValue>).text), /<img|onerror/iu);
  for (const source of ['https://example.invalid/private.png', 'file:///etc/passwd', 'data:image/svg+xml;base64,PHN2Zz48L3N2Zz4=']) {
    const bad = structuredClone(saved.model);
    (bad.snapshot.slides as Record<string, JsonValue>[])[0]!.elements = [{ id: 'bad-image', type: 'image', left: 0, top: 0, width: 10, height: 10, src: source }];
    await f.save(file, owner, saved, bad, 'bad-source-' + randomBytes(4).toString('hex'), 400);
  }
  const poisoned = structuredClone(saved.model);
  poisoned.snapshot.extra = JSON.parse('{"__proto__":{"polluted":true}}') as JsonValue;
  await f.save(file, owner, saved, poisoned, 'unsafe-object-key', 400);
  assert.equal(({} as { polluted?: boolean }).polluted, undefined);
  const inline = structuredClone(saved.model);
  (inline.snapshot.slides as Record<string, JsonValue>[])[0]!.elements = [{ id: 'inline-image', type: 'image', left: 0, top: 0, width: 10, height: 10, src: 'data:image/png;base64,' + Buffer.from(PNG).toString('base64') }];
  await f.save(file, owner, saved, inline, 'valid-inline-image');
});

test('sheet and native endpoints reject cross-kind writes and native files never enter sheet WebSockets', async t => {
  const f = await fixture(t), owner = await f.register('owner'), sheet = await f.create(owner), file = await f.create(owner, 'doc'), slide = await f.create(owner, 'slide');
  const initial = await f.content(file, owner), sheetBootstrap = await f.json<{ version: string }>(`/poc/api/documents/${sheet.id}`, owner);
  await f.json(`/poc/api/documents/${sheet.id}/content`, owner, 'PUT', { baseVersion: sheetBootstrap.version, operationId: 'wrong-transport', model: initial.model }, 415);
  await f.json(`/poc/api/documents/${file.id}/commit`, owner, 'POST', { baseVersion: initial.version, operationId: 'wrong-yjs', update: 'AA==' }, 415);
  await f.save(file, owner, initial, (await f.content(slide, owner)).model, 'change-file-kind', 415);
  const rejected = await new Promise<number>((resolve, reject) => {
    const peer = new WebSocket(f.base.replace(/^http/u, 'ws') + `/poc/ws/${file.id}`, { headers: { Origin: ORIGIN, Cookie: owner.cookie } });
    const timeout = setTimeout(() => { peer.terminate(); reject(new Error('Native WebSocket rejection timed out')); }, 5000);
    peer.on('error', () => {});
    peer.once('open', () => { clearTimeout(timeout); peer.close(); reject(new Error('Native file entered a spreadsheet room')); });
    peer.once('unexpected-response', (_request, response) => { clearTimeout(timeout); response.resume(); resolve(response.statusCode ?? 0); });
  });
  assert.equal(rejected, 415);
});

test('DOCX import requires the viewed base version, preserves stale content and uses current permissions; PPTX uses client conversion', async t => {
  const f = await fixture(t), owner = await f.register('owner'), viewer = await f.register('viewer'), file = await f.create(owner, 'doc'), slide = await f.create(owner, 'slide');
  await f.grant(file, owner, viewer, 'viewer');
  const initial = await f.content(file, owner), saved = await f.save(file, owner, initial, text(initial.model, 'Keep this newer text'), 'before-import');
  const bytes = new Uint8Array([0x50, 0x4b, 3, 4]).buffer;
  const importRequest = (account: Account, version?: string) => f.request(`/poc/api/documents/${file.id}/import`, account,
    { method: 'POST', headers: { 'content-type': DOCX, ...(version ? { 'x-office-base-version': version } : {}) }, body: bytes });
  assert.equal((await importRequest(owner)).status, 400);
  assert.equal((await importRequest(owner, initial.version)).status, 409);
  assert.equal((await importRequest(viewer, saved.version)).status, 403);
  assert.equal((await f.content(file, owner)).version, saved.version);
  assert.equal((await f.request(`/poc/api/documents/${slide.id}/import`, owner, { method: 'POST', headers: { 'content-type': PPTX }, body: bytes })).status, 422);
  assert.equal((await f.request(`/poc/api/documents/${slide.id}/export`, owner)).status, 422);
  assert.equal((await f.request(`/poc/api/documents/${file.id}/validate-pptx`, owner, { method: 'POST', headers: { 'content-type': PPTX }, body: bytes })).status, 415);
  assert.equal((await f.request(`/poc/api/documents/${slide.id}/validate-pptx`, owner, { method: 'POST', headers: { 'content-type': PPTX }, body: bytes })).status, 400);
});

test('DOCX HTTP import and export preserve editable text, table and document-scoped image assets across restart', async t => {
  const f = await fixture(t), owner = await f.register('owner'), viewer = await f.register('viewer');
  const file = await f.create(owner, 'doc', 'Authoritative Word name'), copy = await f.create(owner, 'doc', 'Roundtrip copy');
  await f.grant(file, owner, viewer, 'viewer');
  const original = await readFile(new URL('./fixtures/word-basic.docx', import.meta.url));
  const initial = await f.content(file, owner);
  const importedResponse = await f.request(`/poc/api/documents/${file.id}/import`, owner, { method: 'POST',
    headers: { 'content-type': DOCX, 'x-office-base-version': initial.version }, body: Uint8Array.from(original).buffer });
  assert.equal(importedResponse.status, 200, await importedResponse.clone().text());
  const imported = await importedResponse.json() as NativeSnapshotReply;
  assert.equal(imported.revision, 1); assert.equal(imported.model.snapshot.title, 'Authoritative Word name');
  assert.equal(imported.model.snapshot.id, file.id);
  const body = imported.model.snapshot.body as Record<string, JsonValue>;
  assert.match(String(body.dataStream), /中文 Word 导入验证/u); assert.ok((body.tables as JsonValue[]).length);
  const drawings = imported.model.snapshot.drawings as Record<string, Record<string, JsonValue>>;
  const source = Object.values(drawings)[0]!.source;
  assert.equal(typeof source, 'string'); assert.ok(String(source).startsWith(`/poc/api/documents/${file.id}/assets/`));
  assert.equal((await f.request(String(source), viewer)).status, 200);
  await f.restart();
  assert.equal((await f.content(file, viewer)).version, imported.version);
  const exported = await f.request(`/poc/api/documents/${file.id}/export`, viewer);
  assert.equal(exported.status, 200); assert.equal(exported.headers.get('content-type'), DOCX);
  assert.equal(exported.headers.get('etag'), `"${imported.version}"`);
  assert.match(exported.headers.get('content-disposition') ?? '', /Authoritative Word name\.docx/u);
  const bytes = await exported.arrayBuffer(); assert.ok(bytes.byteLength > 1000);
  const copyInitial = await f.content(copy, owner);
  const reimported = await f.request(`/poc/api/documents/${copy.id}/import`, owner, { method: 'POST',
    headers: { 'content-type': DOCX, 'x-office-base-version': copyInitial.version }, body: bytes });
  assert.equal(reimported.status, 200, await reimported.clone().text());
  const saved = await f.content(copy, owner);
  assert.match(String((saved.model.snapshot.body as Record<string, JsonValue>).dataStream), /中文 Word 导入验证/u);
  const copiedDrawings = saved.model.snapshot.drawings as Record<string, Record<string, JsonValue>>;
  assert.ok(String(Object.values(copiedDrawings)[0]!.source).startsWith(`/poc/api/documents/${copy.id}/assets/`));
  assert.equal(saved.model.snapshot.title, 'Roundtrip copy');
});

test('a new empty Word document exports as physical A4 with one-inch margins', async t => {
  const f = await fixture(t), owner = await f.register('owner'), file = await f.create(owner, 'doc');
  const response = await f.request(`/poc/api/documents/${file.id}/export`, owner);
  assert.equal(response.status, 200, await response.clone().text());
  const parts = unzipSync(new Uint8Array(await response.arrayBuffer()));
  assert.ok(parts['word/document.xml']);
  // Inspect the independent OOXML contract, rather than reimporting with our own converter.
  const xml = new XMLParser({ ignoreAttributes: false }).parse(strFromU8(parts['word/document.xml']!));
  const section = xml['w:document']['w:body']['w:sectPr'];
  const size = section['w:pgSz'], margins = section['w:pgMar'];
  assert.equal(Number(size['@_w:w']), 11906); // 210 mm, rounded to the nearest twip.
  assert.equal(Number(size['@_w:h']), 16838); // 297 mm.
  for (const edge of ['top', 'bottom', 'left', 'right']) assert.equal(Number(margins[`@_w:${edge}`]), 1440);
});
