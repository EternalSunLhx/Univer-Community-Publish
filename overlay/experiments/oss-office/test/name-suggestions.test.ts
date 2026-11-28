import assert from 'node:assert/strict';
import { randomBytes, randomUUID } from 'node:crypto';
import { mkdtemp, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import test, { type TestContext } from 'node:test';
import { createCommunityServer } from '../src/server/community/runtime.js';
import type { ServerConfig } from '../src/server/config.js';

const ORIGIN = 'http://name-suggestions.test';
type Kind = 'sheet' | 'doc' | 'slide' | 'folder';
interface Account { id: string; cookie: string }
interface Location { spaceId: string; parentId?: string | null }
interface Node { id: string; nodeId?: string; name?: string; title?: string }

async function fixture(t: TestContext) {
  const directory = await mkdtemp(join(tmpdir(), 'name-suggestions-'));
  const config: ServerConfig = { host: '127.0.0.1', port: 0, dataDirectory: directory,
    publicOrigin: ORIGIN, passwordAuthEnabled: true, registrationEnabled: true };
  const app = await createCommunityServer(config);
  await new Promise<void>(done => app.server.listen(0, '127.0.0.1', done));
  const address = app.server.address(); assert.ok(address && typeof address !== 'string');
  const base = `http://127.0.0.1:${address.port}`;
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
  async function register(label: string): Promise<Account> {
    const response = await request('/api/auth/password/register', undefined, { method: 'POST', headers: { 'content-type': 'application/json' },
      body: JSON.stringify({ username: `${label}-${randomBytes(5).toString('hex')}`, password: `Suggestion-${randomBytes(24).toString('base64url')}!`, displayName: label }) });
    assert.equal(response.status, 201);
    const cookie = response.headers.getSetCookie().find(value => value.startsWith('office_workspace_session=')); assert.ok(cookie);
    const body = await response.json() as { user: { id: string } };
    return { id: body.user.id, cookie: cookie.split(';')[0]! };
  }
  const owner = await register('owner');
  async function personal(account: Account) {
    const spaces = await json<{ spaces: { id: string; type: string }[] }>('/api/spaces', account);
    return spaces.spaces.find(space => space.type === 'personal')!.id;
  }
  const root = { spaceId: await personal(owner) };
  const create = (name: string, kind: Kind, location: Location = root, account = owner, expected = 201) => json<Node>(
    kind === 'folder' ? '/api/folders' : '/api/documents', account, 'POST', { ...location, parentId: location.parentId ?? null, name,
      ...(kind === 'folder' ? {} : { kind }) }, expected);
  const suggest = (name: string, kind: Kind, location: Location = root, account: Account | undefined = owner, expected = 200) =>
    json<{ name: string }>('/api/nodes/suggest-name', account, 'POST', { ...location, parentId: location.parentId ?? null, name, kind }, expected);
  return { app, request, json, owner, register, root, personal, create, suggest };
}

test('new Word, Excel, PPT and folder names are suggested before creation and advance as existing names are taken', async t => {
  const f = await fixture(t);
  for (const [kind, baseName] of [['doc', '未命名文档'], ['sheet', '未命名表格'], ['slide', '未命名演示文稿'], ['folder', '新建文件夹']] as const) {
    assert.equal((await f.suggest(baseName, kind)).name, baseName);
    await f.create(baseName, kind);
    assert.equal((await f.suggest(baseName, kind)).name, `${baseName} (2)`);
    await f.create(`${baseName} (2)`, kind);
    assert.equal((await f.suggest(baseName, kind)).name, `${baseName} (3)`);
  }
});

test('all document kinds and folders share one suggestion namespace and a free numbered gap is reused', async t => {
  const f = await fixture(t);
  for (const kind of ['folder', 'sheet', 'doc', 'slide'] as const) await f.create('业务规划', kind);
  for (const kind of ['folder', 'sheet', 'doc', 'slide'] as const) assert.equal((await f.suggest('业务规划', kind)).name, '业务规划 (5)');
  const gap = await f.create('业务规划 (5)', 'doc');
  await f.create('业务规划 (6)', 'slide');
  await f.json(`/api/nodes/${gap.nodeId}`, f.owner, 'DELETE');
  assert.equal((await f.suggest('业务规划', 'folder')).name, '业务规划 (5)');
});

test('suggestions are scoped to the chosen folder and space rather than the entire account', async t => {
  const f = await fixture(t), left = await f.create('Left', 'folder'), right = await f.create('Right', 'folder');
  const team = await f.json<{ id: string }>('/api/team-spaces', f.owner, 'POST', { name: '建议名称测试', publicRead: false }, 201);
  await f.create('独立名称', 'doc');
  await f.create('独立名称', 'sheet', { ...f.root, parentId: left.id });
  assert.equal((await f.suggest('独立名称', 'doc')).name, '独立名称 (2)');
  assert.equal((await f.suggest('独立名称', 'folder', { ...f.root, parentId: left.id })).name, '独立名称 (2)');
  assert.equal((await f.suggest('独立名称', 'slide', { ...f.root, parentId: right.id })).name, '独立名称');
  assert.equal((await f.suggest('独立名称', 'doc', { spaceId: team.id })).name, '独立名称');
});

test('suggesting a name is a non-reserving read and never writes nodes, uploads or operations', async t => {
  const f = await fixture(t); await f.create('方案', 'doc');
  const db = f.app.services.catalog.database.connection;
  const before = db.prepare('SELECT total_changes() AS changes').get();
  const nodes = db.prepare('SELECT * FROM nodes ORDER BY id').all();
  assert.deepEqual(await Promise.all(Array.from({ length: 8 }, () => f.suggest('方案', 'doc'))), Array.from({ length: 8 }, () => ({ name: '方案 (2)' })));
  assert.deepEqual(db.prepare('SELECT total_changes() AS changes').get(), before);
  assert.deepEqual(db.prepare('SELECT * FROM nodes ORDER BY id').all(), nodes);
  const file = await f.create('方案 (2)', 'doc'); assert.equal(file.title, '方案 (2)');
  assert.equal((await f.suggest('方案', 'doc')).name, '方案 (3)');
});

test('suggestions inspect siblings beyond the first one hundred file-list entries', async t => {
  const f = await fixture(t), db = f.app.services.catalog.database.connection;
  const insert = db.prepare('INSERT INTO nodes (id,space_id,parent_id,name,created_by,created_at,updated_at) VALUES (?,?,NULL,?,?,?,?)');
  for (let i = 0; i < 105; i++) insert.run(randomUUID(), f.root.spaceId, `AAA-${i.toString().padStart(3, '0')}`, f.owner.id, Date.now(), Date.now());
  insert.run(randomUUID(), f.root.spaceId, 'ZZZ 建议名称', f.owner.id, Date.now(), Date.now());
  const page = await f.json<{ items: unknown[] }>(`/api/nodes?spaceId=${f.root.spaceId}`, f.owner); assert.equal(page.items.length, 100);
  assert.equal((await f.suggest('ZZZ 建议名称', 'doc')).name, 'ZZZ 建议名称 (2)');
});

test('parallel clients can receive the same suggestion while final creates remain unique and never overwrite a file', async t => {
  const f = await fixture(t); await f.create('并发方案', 'doc');
  const names = await Promise.all(Array.from({ length: 12 }, () => f.suggest('并发方案', 'doc')));
  assert.ok(names.every(value => value.name === '并发方案 (2)'));
  const files = await Promise.all(names.map((value, index) => f.create(value.name, ['sheet', 'doc', 'slide'][index % 3] as Kind)));
  assert.equal(new Set(files.map(file => file.title)).size, 12);
  assert.deepEqual(files.map(file => file.title).sort(), Array.from({ length: 12 }, (_, i) => `并发方案 (${i + 2})`).sort());
  assert.equal(new Set(files.map(file => file.id)).size, 12);
  const listing = await f.json<{ items: { name: string }[] }>(`/api/nodes?spaceId=${f.root.spaceId}`, f.owner);
  assert.equal(listing.items.length, 13); assert.equal(new Set(listing.items.map(item => item.name)).size, 13);
});

test('an occupied manually numbered name advances its existing sequence while a free explicitly numbered name is preserved', async t => {
  const f = await fixture(t), original = await f.create('报告 (2)', 'doc');
  assert.equal(original.title, '报告 (2)');
  assert.equal((await f.suggest('报告 (2)', 'sheet')).name, '报告 (3)');
  assert.equal((await f.create('报告 (2)', 'sheet')).title, '报告 (3)');
  assert.equal((await f.suggest('报告 (2)', 'folder')).name, '报告 (4)');
  const explicit = await f.create('手动报告 (12)', 'slide'); assert.equal(explicit.title, '手动报告 (12)');
  const freeSuggestion = await f.suggest('手动报告 (13)', 'doc'); assert.equal(freeSuggestion.name, '手动报告 (13)');
  const bootstrap = await f.json<{ title: string }>(`/poc/api/documents/${original.id}`, f.owner); assert.equal(bootstrap.title, '报告 (2)');
});

test('target create permissions are checked before disclosing a name and unauthorized callers do not receive an allocation', async t => {
  const f = await fixture(t), visitor = await f.register('visitor'), folder = await f.create('共享只读目录', 'folder');
  await f.create('隐藏的占用名称', 'doc', { ...f.root, parentId: folder.id });
  await f.json(`/api/nodes/${folder.id}/sharing`, f.owner, 'PUT', { userId: visitor.id, role: 'viewer' });
  const denied = await f.suggest('隐藏的占用名称', 'doc', { ...f.root, parentId: folder.id }, visitor, 403) as unknown as { error: { code: string } };
  assert.notEqual(denied.error.code, 'NAME_CONFLICT');
  await f.json(`/api/nodes/${folder.id}/sharing`, f.owner, 'PUT', { userId: visitor.id, role: 'editor' });
  assert.equal((await f.suggest('隐藏的占用名称', 'doc', { ...f.root, parentId: folder.id }, visitor)).name, '隐藏的占用名称 (2)');
  await f.json(`/api/nodes/${folder.id}/sharing`, f.owner, 'PUT', { userId: visitor.id, role: null });
  const response = await f.request('/api/nodes/suggest-name', visitor, { method: 'POST', headers: { 'content-type': 'application/json' },
    body: JSON.stringify({ ...f.root, parentId: folder.id, name: '隐藏的占用名称', kind: 'doc' }) });
  assert.equal(response.status, 404); assert.equal(Object.hasOwn(await response.json() as object, 'name'), false);
});

test('the final create rechecks permissions after a previously allowed suggestion', async t => {
  const f = await fixture(t), visitor = await f.register('visitor'), folder = await f.create('可撤权目录', 'folder');
  const location = { ...f.root, parentId: folder.id };
  await f.json(`/api/nodes/${folder.id}/sharing`, f.owner, 'PUT', { userId: visitor.id, role: 'editor' });
  const suggested = await f.suggest('待创建文档', 'doc', location, visitor);
  await f.json(`/api/nodes/${folder.id}/sharing`, f.owner, 'PUT', { userId: visitor.id, role: 'viewer' });
  await f.create(suggested.name, 'doc', location, visitor, 403);
  assert.equal((await f.suggest('待创建文档', 'doc', location)).name, '待创建文档');
});

test('invisible, missing, trashed and cross-space parent folders cannot be used for a suggestion', async t => {
  const f = await fixture(t), visitor = await f.register('visitor'), folder = await f.create('Target', 'folder');
  const team = await f.json<{ id: string }>('/api/team-spaces', f.owner, 'POST', { name: 'Other space', publicRead: false }, 201);
  await f.suggest('Name', 'doc', { spaceId: randomUUID() }, f.owner, 404);
  await f.suggest('Name', 'doc', f.root, visitor, 404);
  await f.suggest('Name', 'doc', { ...f.root, parentId: randomUUID() }, f.owner, 404);
  await f.suggest('Name', 'doc', { spaceId: team.id, parentId: folder.id }, f.owner, 404);
  await f.json(`/api/nodes/${folder.id}`, f.owner, 'DELETE');
  await f.suggest('Name', 'doc', { ...f.root, parentId: folder.id }, f.owner, 404);
});

test('suggestions validate authentication, origin, fields, identifiers, kind and each kind name limit', async t => {
  const f = await fixture(t), valid = { ...f.root, parentId: null, name: 'Document', kind: 'doc' };
  assert.equal((await f.request('/api/nodes/suggest-name', undefined, { method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify(valid) })).status, 401);
  assert.equal((await f.request('/api/nodes/suggest-name', f.owner, { method: 'POST', headers: { origin: 'http://untrusted.test', 'content-type': 'application/json' }, body: JSON.stringify(valid) })).status, 403);
  for (const body of [[], null, {}, { ...valid, extra: true }, { ...valid, kind: undefined }, { ...valid, kind: 'pdf' }, { ...valid, kind: null },
    { ...valid, spaceId: 'not-uuid' }, { ...valid, parentId: 1 }, { ...valid, name: '' }, { ...valid, name: '  ' },
    { ...valid, name: 1 }, { ...valid, name: 'x'.repeat(181) }, { ...valid, kind: 'folder', name: 'x'.repeat(256) }]) {
    await f.json('/api/nodes/suggest-name', f.owner, 'POST', body, 400);
  }
  assert.equal((await f.suggest('x'.repeat(181), 'folder')).name.length, 181);
  const maximum = 'x'.repeat(175) + '😀abc'; await f.create(maximum, 'doc');
  const suggested = (await f.suggest(maximum, 'doc')).name;
  assert.ok(suggested.length <= 180); assert.match(suggested, / \(2\)$/u);
  assert.equal(Buffer.from(suggested, 'utf8').toString('utf8'), suggested);
  await f.create('Café', 'doc'); assert.equal((await f.suggest('  CAFE\u0301  ', 'sheet')).name.normalize('NFC'), 'CAFÉ (2)');
});
