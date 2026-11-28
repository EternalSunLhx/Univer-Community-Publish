import assert from 'node:assert/strict';
import { randomBytes, randomUUID } from 'node:crypto';
import { mkdtemp, readFile, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import test, { type TestContext } from 'node:test';
import { createCommunityServer } from '../src/server/community/runtime.js';
import type { ServerConfig } from '../src/server/config.js';
import type { NativeSnapshotReply, OfficeKind } from '../src/shared/office-model.js';

const ORIGIN = 'http://document-names.test';
interface Account { id: string; cookie: string }
interface OfficeFile { id: string; nodeId: string; title: string; kind: OfficeKind }
interface Location { spaceId: string; parentId?: string | null }
interface Node { id: string; name: string; parentId: string | null; kind: string; documentId?: string }
interface ApiError { error: { code: string; message: string } }

async function fixture(t: TestContext) {
  const directory = await mkdtemp(join(tmpdir(), 'document-names-'));
  const config: ServerConfig = { host: '127.0.0.1', port: 0, dataDirectory: directory,
    publicOrigin: ORIGIN, passwordAuthEnabled: true, registrationEnabled: true };
  let app: Awaited<ReturnType<typeof createCommunityServer>>, base = '';
  async function start() {
    app = await createCommunityServer(config);
    await new Promise<void>(done => app.server.listen(0, '127.0.0.1', done));
    const address = app.server.address(); assert.ok(address && typeof address !== 'string');
    base = `http://127.0.0.1:${address.port}`;
  }
  await start();
  t.after(async () => { await app.close(); await rm(directory, { recursive: true, force: true }); });
  function request(path: string, account?: Account, init: RequestInit = {}) {
    return fetch(base + path, { ...init, redirect: 'manual', signal: AbortSignal.timeout(10_000), headers: {
      origin: ORIGIN, ...(account ? { cookie: account.cookie } : {}), ...init.headers,
    } });
  }
  async function json<T>(path: string, account?: Account, method = 'GET', body?: unknown, expected = 200): Promise<T> {
    const response = await request(path, account, { method, ...(body === undefined ? {} : {
      headers: { 'content-type': 'application/json' }, body: JSON.stringify(body),
    }) });
    assert.equal(response.status, expected, `${method} ${path}: ${await response.clone().text()}`);
    return response.json() as Promise<T>;
  }
  async function register(label = 'owner'): Promise<Account> {
    const response = await request('/api/auth/password/register', undefined, { method: 'POST', headers: { 'content-type': 'application/json' },
      body: JSON.stringify({ username: `${label}-${randomBytes(5).toString('hex')}`, password: `Names-${randomBytes(24).toString('base64url')}!`, displayName: label }) });
    assert.equal(response.status, 201);
    const cookie = response.headers.getSetCookie().find(value => value.startsWith('office_workspace_session=')); assert.ok(cookie);
    const body = await response.json() as { user: { id: string } };
    return { id: body.user.id, cookie: cookie.split(';')[0]! };
  }
  const personal = new Map<string, string>();
  async function space(account: Account): Promise<string> {
    if (personal.has(account.id)) return personal.get(account.id)!;
    const response = await json<{ spaces: { id: string; type: string }[] }>('/api/spaces', account);
    const value = response.spaces.find(item => item.type === 'personal'); assert.ok(value);
    personal.set(account.id, value.id); return value.id;
  }
  async function create(account: Account, name: string, kind: OfficeKind = 'doc', location?: Location) {
    return json<OfficeFile>('/api/documents', account, 'POST', {
      spaceId: location?.spaceId ?? await space(account), parentId: location?.parentId ?? null, name, kind,
    }, 201);
  }
  async function folder(account: Account, name: string, location?: Location) {
    return json<Node>('/api/folders', account, 'POST', {
      spaceId: location?.spaceId ?? await space(account), parentId: location?.parentId ?? null, name,
    }, 201);
  }
  const content = (file: OfficeFile, account: Account) => json<NativeSnapshotReply>(`/poc/api/documents/${file.id}/content`, account);
  const rename = (file: OfficeFile, account: Account, name: string, expected = 200, parentId?: string | null) => json<Node | ApiError>(
    `/api/nodes/${file.nodeId}`, account, 'PATCH', { name, ...(parentId === undefined ? {} : { parentId }) }, expected);
  async function list(account: Account, location?: Location) {
    const params = new URLSearchParams({ spaceId: location?.spaceId ?? await space(account) });
    if (location?.parentId) params.set('parentId', location.parentId);
    return (await json<{ items: Node[] }>(`/api/nodes?${params}`, account)).items;
  }
  return { directory, request, json, register, space, create, folder, content, rename, list,
    get app() { return app; }, async restart() { await app.close(); await start(); } };
}

for (const kind of ['sheet', 'doc', 'slide'] as const) {
  test(`${kind} creation allocates readable sibling names and initializes the actual stored title`, async t => {
    const f = await fixture(t), owner = await f.register(), title = `同名-${kind}`;
    const files = [];
    for (let i = 0; i < 3; i++) files.push(await f.create(owner, title, kind));
    assert.deepEqual(files.map(file => file.title), [title, `${title} (2)`, `${title} (3)`]);
    assert.equal(new Set(files.map(file => file.id)).size, 3);
    assert.equal(new Set(files.map(file => file.nodeId)).size, 3);
    for (const file of files) {
      const bootstrap = await f.json<{ title: string; kind: string }>(`/poc/api/documents/${file.id}`, owner);
      assert.equal(bootstrap.title, file.title); assert.equal(bootstrap.kind, kind);
      if (kind !== 'sheet') assert.equal((await f.content(file, owner)).model.snapshot.title, file.title);
    }
    assert.deepEqual((await f.list(owner)).map(node => node.name).sort(), files.map(file => file.title).sort());
  });
}

test('all Office types and a sibling folder occupy the same displayed name namespace', async t => {
  const f = await fixture(t), owner = await f.register();
  const files = [];
  for (const kind of ['sheet', 'doc', 'slide'] as const) files.push(await f.create(owner, '共同名称', kind));
  assert.deepEqual(files.map(file => file.title), ['共同名称', '共同名称 (2)', '共同名称 (3)']);
  await f.folder(owner, '资料');
  assert.equal((await f.create(owner, '资料', 'doc')).title, '资料 (2)');
});

test('identical names remain available in different folders and different spaces', async t => {
  const f = await fixture(t), owner = await f.register(), root = { spaceId: await f.space(owner) };
  const left = await f.folder(owner, 'Left'), right = await f.folder(owner, 'Right');
  const team = await f.json<{ id: string }>('/api/team-spaces', owner, 'POST', { name: '名称测试团队', publicRead: false }, 201);
  const places = [root, { ...root, parentId: left.id }, { ...root, parentId: right.id }, { spaceId: team.id }];
  for (const location of places) assert.equal((await f.create(owner, '报告', 'doc', location)).title, '报告');
  for (const location of places) assert.equal((await f.list(owner, location)).filter(node => node.name === '报告').length, 1);
});

test('the file import creation path receives a numbered title without changing an existing document', async t => {
  const f = await fixture(t), owner = await f.register(), original = await f.create(owner, '导入文件', 'doc');
  const before = await f.content(original, owner);
  const imported = await f.create(owner, '导入文件', 'doc');
  assert.equal(imported.title, '导入文件 (2)');
  const initial = await f.content(imported, owner);
  const file = await readFile(new URL('./fixtures/word-basic.docx', import.meta.url));
  const response = await f.request(`/poc/api/documents/${imported.id}/import`, owner, { method: 'POST', headers: {
    'content-type': 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', 'x-office-base-version': initial.version,
  }, body: file });
  assert.equal(response.status, 200, await response.clone().text());
  assert.equal((await f.content(imported, owner)).model.snapshot.title, '导入文件 (2)');
  assert.deepEqual(await f.content(original, owner), before);
});

test('parallel creation allocates a unique sequential name for every completed request', async t => {
  const f = await fixture(t), owner = await f.register(), location = { spaceId: await f.space(owner) };
  const files = await Promise.all(Array.from({ length: 12 }, (_, i) => f.create(owner, '并发文档', ['sheet', 'doc', 'slide'][i % 3] as OfficeKind, location)));
  const expected = ['并发文档', ...Array.from({ length: 11 }, (_, i) => `并发文档 (${i + 2})`)];
  assert.deepEqual(files.map(file => file.title).sort(), expected.sort());
  assert.equal(new Set(files.map(file => file.id)).size, 12);
  assert.equal((await f.list(owner)).length, 12);
});

test('parallel renames to one free name permit exactly one winner and retain the loser', async t => {
  const f = await fixture(t), owner = await f.register(), one = await f.create(owner, '原一'), two = await f.create(owner, '原二');
  const responses = await Promise.all([one, two].map(file => f.request(`/api/nodes/${file.nodeId}`, owner, {
    method: 'PATCH', headers: { 'content-type': 'application/json' }, body: JSON.stringify({ name: '共同目标' }),
  })));
  assert.deepEqual(responses.map(response => response.status).sort(), [200, 409]);
  for (const [i, response] of responses.entries()) {
    const bootstrap = await f.json<{ title: string }>(`/poc/api/documents/${[one, two][i]!.id}`, owner);
    assert.equal(bootstrap.title, response.status === 200 ? '共同目标' : [one, two][i]!.title);
  }
  const conflict = await responses.find(response => response.status === 409)!.json() as ApiError;
  assert.equal(conflict.error.code, 'NAME_CONFLICT'); assert.match(conflict.error.message, /同名|重名|已存在|冲突/u);
});

test('a rename racing a new document never creates two live siblings with the same name', async t => {
  const f = await fixture(t), owner = await f.register(), file = await f.create(owner, '待改名'), location = { spaceId: await f.space(owner) };
  const [renamed, created] = await Promise.all([
    f.request(`/api/nodes/${file.nodeId}`, owner, { method: 'PATCH', headers: { 'content-type': 'application/json' }, body: JSON.stringify({ name: '竞争名称' }) }),
    f.create(owner, '竞争名称', 'slide', location),
  ]);
  assert.ok([200, 409].includes(renamed.status));
  assert.ok(['竞争名称', '竞争名称 (2)'].includes(created.title));
  const names = (await f.list(owner)).map(node => node.name);
  assert.equal(names.filter(name => name === '竞争名称').length, 1);
  assert.equal(names.filter(name => name === '竞争名称 (2)').length, renamed.status === 200 ? 1 : 0);
});

test('a conflicting rename or combined move is rejected before changing title, content, revision or parent', async t => {
  const f = await fixture(t), owner = await f.register(), spaceId = await f.space(owner);
  const targetFolder = await f.folder(owner, '目标文件夹');
  await f.create(owner, '占用名称'); await f.create(owner, '占用名称', 'doc', { spaceId, parentId: targetFolder.id });
  const original = await f.create(owner, '原始名称'), initial = await f.content(original, owner), model = structuredClone(initial.model);
  model.snapshot.body = { dataStream: '重要内容\r\n', paragraphs: [{ startIndex: 4 }], sectionBreaks: [{ startIndex: 5 }] };
  const saved = await f.json<NativeSnapshotReply>(`/poc/api/documents/${original.id}/content`, owner, 'PUT', {
    baseVersion: initial.version, operationId: randomUUID(), model,
  });
  for (const parent of [undefined, targetFolder.id]) {
    const error = await f.rename(original, owner, '占用名称', 409, parent) as ApiError;
    assert.equal(error.error.code, 'NAME_CONFLICT'); assert.match(error.error.message, /同名|重名|已存在|冲突/u);
    assert.deepEqual(await f.content(original, owner), saved);
    const bootstrap = await f.json<{ title: string; parentId: string | null }>(`/poc/api/documents/${original.id}`, owner);
    assert.equal(bootstrap.title, '原始名称'); assert.equal(bootstrap.parentId, null);
  }
  await f.rename(original, owner, '可用名称');
  assert.equal((await f.json<{ title: string }>(`/poc/api/documents/${original.id}`, owner)).title, '可用名称');
});

test('rename permission is checked before disclosing sibling conflicts and a rejection does not poison the queue', async t => {
  const f = await fixture(t), owner = await f.register(), viewer = await f.register('viewer');
  const file = await f.create(owner, '只读来源'); await f.create(owner, '已占用');
  await f.json(`/api/nodes/${file.nodeId}/sharing`, owner, 'PUT', { userId: viewer.id, role: 'viewer' });
  for (const name of ['已占用', '本来可用']) {
    const response = await f.request(`/api/nodes/${file.nodeId}`, viewer, { method: 'PATCH', headers: { 'content-type': 'application/json' }, body: JSON.stringify({ name }) });
    assert.equal(response.status, 403); const result = await response.json() as ApiError;
    assert.notEqual(result.error.code, 'NAME_CONFLICT');
  }
  await f.rename(file, owner, '修改成功');
  assert.equal((await f.create(owner, '队列仍可用')).title, '队列仍可用');
});

test('trimmed, case-folded and canonically equivalent names collide without truncating a Unicode surrogate', async t => {
  const f = await fixture(t), owner = await f.register();
  assert.equal((await f.create(owner, '  Report  ')).title, 'Report');
  assert.equal((await f.create(owner, 'report')).title, 'report (2)');
  assert.equal((await f.create(owner, 'REPORT')).title, 'REPORT (3)');
  await f.create(owner, 'Café');
  assert.equal((await f.create(owner, 'Cafe\u0301')).title.normalize('NFC'), 'Café (2)');
  const renameCandidate = await f.create(owner, '需要手动改名');
  for (const name of ['  rEpOrT  ', 'Cafe\u0301']) {
    assert.equal((await f.rename(renameCandidate, owner, name, 409) as ApiError).error.code, 'NAME_CONFLICT');
  }
  const source = 'x'.repeat(175) + '😀abc'; assert.equal(source.length, 180);
  await f.create(owner, source); const numbered = await f.create(owner, source);
  assert.ok(numbered.title.length <= 180); assert.match(numbered.title, / \(2\)$/u);
  assert.equal(Buffer.from(numbered.title, 'utf8').toString('utf8'), numbered.title, 'Suffix truncation must not split a UTF-16 surrogate pair.');
});

test('name availability is based on all stored siblings rather than the first file-list page', async t => {
  const f = await fixture(t), owner = await f.register(), spaceId = await f.space(owner), db = f.app.services.catalog.database.connection;
  const insert = db.prepare('INSERT INTO nodes (id,space_id,parent_id,name,created_by,created_at,updated_at) VALUES (?,?,NULL,?,?,?,?)');
  for (let i = 0; i < 105; i++) insert.run(randomUUID(), spaceId, `AAA-${i.toString().padStart(3, '0')}`, owner.id, Date.now(), Date.now());
  insert.run(randomUUID(), spaceId, 'ZZZ 名称', owner.id, Date.now(), Date.now());
  assert.equal((await f.list(owner)).length, 100);
  assert.equal((await f.create(owner, 'ZZZ 名称')).title, 'ZZZ 名称 (2)');
  const file = await f.create(owner, '要改名的文件');
  assert.equal((await f.rename(file, owner, 'ZZZ 名称', 409) as ApiError).error.code, 'NAME_CONFLICT');
});

test('trashed files release their displayed name and allocation reuses the first free suffix', async t => {
  const f = await fixture(t), owner = await f.register(), original = await f.create(owner, '可回收');
  const second = await f.create(owner, '可回收'); assert.equal(second.title, '可回收 (2)');
  await f.json(`/api/nodes/${second.nodeId}`, owner, 'DELETE');
  assert.equal((await f.create(owner, '可回收')).title, '可回收 (2)');
  await f.json(`/api/nodes/${original.nodeId}`, owner, 'DELETE');
  assert.equal((await f.create(owner, '可回收')).title, '可回收');
});

test('existing duplicate titles remain readable across restart and an exact self rename is allowed', async t => {
  const f = await fixture(t), owner = await f.register(), first = await f.create(owner, '历史同名'), second = await f.create(owner, '历史第二份');
  const before = await Promise.all([first, second].map(file => readFile(join(f.directory, 'documents', file.id, 'content.json'))));
  f.app.services.catalog.database.connection.prepare('UPDATE nodes SET name = ? WHERE id = ?').run('历史同名', second.nodeId);
  await f.restart();
  for (const [i, file] of [first, second].entries()) {
    assert.equal((await f.json<{ title: string }>(`/poc/api/documents/${file.id}`, owner)).title, '历史同名');
    assert.deepEqual(await readFile(join(f.directory, 'documents', file.id, 'content.json')), before[i]);
  }
  const versions = await Promise.all([first, second].map(file => f.content(file, owner)));
  await f.rename(first, owner, '历史同名'); await f.rename(second, owner, '历史同名');
  assert.deepEqual(await Promise.all([first, second].map(file => f.content(file, owner))), versions, 'An exact self rename must not write content or change its version.');
  assert.equal((await f.create(owner, '历史同名')).title, '历史同名 (2)');
  assert.equal((await f.list(owner)).filter(node => node.name === '历史同名').length, 2);
});
