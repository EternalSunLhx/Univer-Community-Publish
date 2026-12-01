import assert from 'node:assert/strict';
import { randomBytes, randomUUID } from 'node:crypto';
import { mkdtemp, readFile, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import test, { type TestContext } from 'node:test';
import { createCommunityServer } from '../src/server/community/runtime.js';
import { HttpError } from '../src/server/errors.js';
import type { ServerConfig } from '../src/server/config.js';
import type { DocumentSharePolicy, ShareGroup } from '../src/server/community/sharing.js';
import type { NativeSnapshotReply, OfficeKind } from '../src/shared/office-model.js';
import { cellKey, documentTypes, readDocument } from '../src/shared/model.js';
import { StandalonePeer } from './support/standalone-client.js';

const ORIGIN = 'http://document-sharing.test';
interface Account { id: string; cookie: string }
interface File { id: string; nodeId: string; title: string }
interface Location { spaceId: string; parentId?: string | null }
interface Sharing { policy: DocumentSharePolicy; canManage: boolean; baseRole: string | null; effectiveRole: string; groups: ShareGroup[]; users: { id: string }[];
  groupsEnabled: boolean; groupProvider: 'gitlab' | 'wecom' | null; gitlabGroupsEnabled: boolean }

async function fixture(t: TestContext) {
  const directory = await mkdtemp(join(tmpdir(), 'document-sharing-'));
  const config: ServerConfig = { host: '127.0.0.1', port: 0, dataDirectory: directory, publicOrigin: ORIGIN, passwordAuthEnabled: true, registrationEnabled: true };
  let app = await createCommunityServer(config, { trashSweepIntervalMs: 0 }), base = '';
  const peers: StandalonePeer[] = [];
  async function listen() {
    await new Promise<void>(resolve => app.server.listen(0, '127.0.0.1', resolve));
    const address = app.server.address(); assert.ok(address && typeof address !== 'string'); base = `http://127.0.0.1:${address.port}`;
  }
  await listen();
  t.after(async () => { await Promise.all(peers.map(peer => peer.close())); await app.close(); await rm(directory, { recursive: true, force: true }); });
  function request(path: string, account?: Account, init: RequestInit = {}) {
    return fetch(base + path, { ...init, redirect: 'manual', signal: AbortSignal.timeout(10_000), headers: {
      origin: ORIGIN, ...(account ? { cookie: account.cookie } : {}), ...init.headers,
    } });
  }
  async function json<T>(path: string, account?: Account, method = 'GET', body?: unknown, status = 200): Promise<T> {
    const response = await request(path, account, { method, ...(body === undefined ? {} : { headers: { 'content-type': 'application/json' }, body: JSON.stringify(body) }) });
    assert.equal(response.status, status, `${method} ${path}: ${await response.clone().text()}`); return response.json() as Promise<T>;
  }
  async function register(label: string): Promise<Account> {
    const response = await request('/api/auth/password/register', undefined, { method: 'POST', headers: { 'content-type': 'application/json' },
      body: JSON.stringify({ username: `${label}-${randomBytes(5).toString('hex')}`, displayName: label, password: `Share-${randomBytes(24).toString('base64url')}!` }) });
    assert.equal(response.status, 201); const user = await response.json() as { user: { id: string } };
    const cookie = response.headers.getSetCookie().find(value => value.startsWith('office_workspace_session=')); assert.ok(cookie);
    return { id: user.user.id, cookie: cookie.split(';')[0]! };
  }
  async function personal(account: Account) {
    const result = await json<{ spaces: { id: string; type: string }[] }>('/api/spaces', account);
    return result.spaces.find(space => space.type === 'personal')!.id;
  }
  async function team(account: Account) { return json<{ id: string }>('/api/team-spaces', account, 'POST', { name: 'Private team', publicRead: false }, 201); }
  async function folder(account: Account, location: Location) {
    return json<{ id: string }>('/api/folders', account, 'POST', { ...location, parentId: location.parentId ?? null, name: 'Private folder' }, 201);
  }
  async function create(account: Account, kind: OfficeKind = 'sheet', location?: Location) {
    return json<File>('/api/documents', account, 'POST', { spaceId: location?.spaceId ?? await personal(account), parentId: location?.parentId ?? null, name: `Shared ${kind}`, kind }, 201);
  }
  const policy = (owner: Account, file: File, value: DocumentSharePolicy | Record<string, unknown>, status = 200) => json<Sharing>(`/api/nodes/${file.nodeId}/sharing`, owner, 'PUT', value, status);
  const inspect = (account: Account, file: File) => json<Sharing>(`/api/nodes/${file.nodeId}/sharing`, account);
  const shared = (account: Account) => json<{ items: { id: string; documentId: string; spaceId: string; parentId: string | null; canManage: boolean; canRename: boolean; canDelete: boolean }[] }>('/api/shared', account);
  async function peer(account: Account, file: File) { const value = new StandalonePeer(base, file.id, account.cookie, ORIGIN); peers.push(value); await value.sync(); return value; }
  return { directory, request, json, register, personal, team, folder, create, policy, inspect, shared, peer,
    get app() { return app; },
    async restart() { await Promise.all(peers.splice(0).map(peer => peer.close())); await app.close(); app = await createCommunityServer(config, { trashSweepIntervalMs: 0 }); await listen(); } };
}

const restricted = { mode: 'restricted', role: 'viewer' } as const;

test('sharing one team document grants no Space, directory, sibling, rename, trash or member administration access', async t => {
  const f = await fixture(t), owner = await f.register('owner'), guest = await f.register('guest'), team = await f.team(owner);
  const folder = await f.folder(owner, { spaceId: team.id });
  const file = await f.create(owner, 'sheet', { spaceId: team.id, parentId: folder.id }), sibling = await f.create(owner, 'sheet', { spaceId: team.id });
  await f.policy(owner, file, { mode: 'users', role: 'editor', userIds: [guest.id] });
  const bootstrap = await f.json<{ role: string; canManage: boolean; canRename: boolean; spaceId?: string; parentId: string | null }>(`/poc/api/documents/${file.id}`, guest);
  assert.equal(bootstrap.role, 'editor'); assert.equal(bootstrap.canManage, false); assert.equal(bootstrap.canRename, false);
  assert.equal(bootstrap.spaceId, undefined); assert.equal(bootstrap.parentId, null);
  const spaces = await f.json<{ spaces: { id: string }[] }>('/api/spaces', guest); assert.equal(spaces.spaces.some(space => space.id === team.id), false);
  await f.json(`/api/nodes?spaceId=${team.id}`, guest, 'GET', undefined, 404);
  await f.json(`/api/nodes?spaceId=${team.id}&parentId=${folder.id}`, guest, 'GET', undefined, 404);
  assert.equal((await f.request(`/poc/api/documents/${sibling.id}`, guest)).status, 403);
  assert.equal((await f.request(`/api/team-spaces/${team.id}/members`, guest)).status, 404);
  await f.json(`/api/nodes/${file.nodeId}`, guest, 'PATCH', { name: 'Cannot rename' }, 404);
  assert.equal((await f.request(`/api/nodes/${file.nodeId}`, guest, { method: 'DELETE' })).status, 404);
  await f.policy(guest, file, { mode: 'link', role: 'editor' }, 403);
  const details = await f.inspect(guest, file); assert.equal(details.canManage, false); assert.deepEqual(details.users, []); assert.equal(details.baseRole, null);
  const listing = await f.shared(guest); assert.deepEqual(listing.items.map(value => value.id), [file.nodeId]);
  assert.equal(listing.items[0]!.spaceId, ''); assert.equal(listing.items[0]!.parentId, null); assert.equal(listing.items[0]!.canDelete, false);
});

test('link sharing requires login and only previously opened links appear in the shared list', async t => {
  const f = await fixture(t), owner = await f.register('owner'), guest = await f.register('guest');
  const file = await f.create(owner), unseen = await f.create(owner);
  await f.policy(owner, file, { mode: 'link', role: 'viewer' }); await f.policy(owner, unseen, { mode: 'link', role: 'viewer' });
  assert.deepEqual((await f.shared(guest)).items, []);
  assert.equal((await f.request(`/poc/api/documents/${file.id}`)).status, 401);
  assert.equal((await f.json<{ role: string }>(`/poc/api/documents/${file.id}`, guest)).role, 'viewer');
  assert.deepEqual((await f.shared(guest)).items.map(item => item.id), [file.nodeId]);
  await f.policy(owner, file, restricted);
  assert.equal((await f.request(`/poc/api/documents/${file.id}`, guest)).status, 403); assert.deepEqual((await f.shared(guest)).items, []);
  await f.restart(); assert.equal((await f.request(`/poc/api/documents/${file.id}`, guest)).status, 403);
});

test('an external sheet editor can save through a real socket, and mode changes revoke old sockets, assets and export', async t => {
  const f = await fixture(t), owner = await f.register('owner'), guest = await f.register('guest'), team = await f.team(owner);
  const file = await f.create(owner, 'sheet', { spaceId: team.id }); await f.policy(owner, file, { mode: 'users', role: 'editor', userIds: [guest.id] });
  const writer = await f.peer(guest, file), observer = await f.peer(owner, file);
  const model = readDocument(writer.document), key = cellKey(model.rows[1]!, model.columns[1]!);
  writer.update(() => documentTypes(writer.document).cells.set(key, { v: 'Shared editor wrote this', t: 1 })); await writer.next('ack'); await observer.next('update');
  const png = await readFile(new URL('./fixtures/red.png', import.meta.url));
  const upload = await f.request(`/poc/api/documents/${file.id}/assets`, guest, { method: 'POST', headers: { 'content-type': 'image/png' }, body: png });
  assert.equal(upload.status, 201); const asset = await upload.json() as { url: string };
  assert.equal((await f.request(`/poc/api/documents/${file.id}/export`, guest)).status, 200);
  await f.policy(owner, file, { mode: 'users', role: 'viewer', userIds: [guest.id] });
  writer.update(() => documentTypes(writer.document).cells.set(key, { v: 'Viewer cannot write', t: 1 })); assert.equal((await writer.next('error')).code, 'FORBIDDEN');
  const viewer = await f.peer(guest, file); await f.policy(owner, file, restricted);
  viewer.socket.send(JSON.stringify({ type: 'sync', stateVector: '' })); assert.equal((await viewer.next('error')).code, 'FORBIDDEN');
  assert.equal((await f.request(asset.url, guest)).status, 403); assert.equal((await f.request(`/poc/api/documents/${file.id}/export`, guest)).status, 403);
  const last = await f.peer(owner, file); assert.equal(readDocument(last.document).cells[key]?.v, 'Shared editor wrote this');
});

for (const kind of ['doc', 'slide'] as const) {
  test(`${kind}: external sharing controls existing content/save/image endpoints and survives restart without creating membership`, async t => {
    const f = await fixture(t), owner = await f.register('owner'), guest = await f.register('guest'), team = await f.team(owner);
    const file = await f.create(owner, kind, { spaceId: team.id }); await f.policy(owner, file, { mode: 'users', role: 'viewer', userIds: [guest.id] });
    const before = await f.json<NativeSnapshotReply>(`/poc/api/documents/${file.id}/content`, guest);
    const change = structuredClone(before.model); change.snapshot.customShareTest = 'saved by external editor';
    const save = (status: number) => f.json<NativeSnapshotReply>(`/poc/api/documents/${file.id}/content`, guest, 'PUT', { baseVersion: before.version, operationId: randomUUID(), model: change }, status);
    await save(403); await f.policy(owner, file, { mode: 'users', role: 'editor', userIds: [guest.id] });
    const saved = await save(200); assert.equal(saved.model.snapshot.customShareTest, 'saved by external editor');
    await f.restart(); assert.equal((await f.json<NativeSnapshotReply>(`/poc/api/documents/${file.id}/content`, guest)).model.snapshot.customShareTest, 'saved by external editor');
    await f.policy(owner, file, restricted);
    assert.equal((await f.request(`/poc/api/documents/${file.id}/content`, guest)).status, 403);
    await save(403); assert.equal((await f.request(`/poc/api/documents/${file.id}/export`, guest)).status, 403);
  });
}

test('existing team rights stay additive, only owners/admins manage policy, and old exact-node grants/links are replaced', async t => {
  const f = await fixture(t), owner = await f.register('owner'), admin = await f.register('admin'), editor = await f.register('editor'), guest = await f.register('guest');
  const team = await f.team(owner), file = await f.create(owner, 'sheet', { spaceId: team.id });
  await f.json(`/api/team-spaces/${team.id}/members/${admin.id}`, owner, 'PUT', { role: 'admin' });
  await f.json(`/api/team-spaces/${team.id}/members/${editor.id}`, owner, 'PUT', { role: 'editor' });
  await f.policy(admin, file, { mode: 'link', role: 'viewer' }); assert.equal((await f.inspect(admin, file)).canManage, true);
  await f.policy(editor, file, { mode: 'link', role: 'editor' }, 403);
  assert.equal((await f.json<{ role: string }>(`/poc/api/documents/${file.id}`, editor)).role, 'editor');
  assert.equal((await f.json<{ role: string }>(`/poc/api/documents/${file.id}`, guest)).role, 'viewer');
  const personal = await f.create(owner), folder = await f.folder(owner, { spaceId: await f.personal(owner) });
  const child = await f.create(owner, 'sheet', { spaceId: await f.personal(owner), parentId: folder.id });
  await f.json(`/api/nodes/${personal.nodeId}/sharing`, owner, 'PUT', { userId: guest.id, role: 'editor' });
  await f.json(`/api/nodes/${folder.id}/sharing`, owner, 'PUT', { userId: editor.id, role: 'viewer' });
  await f.json(`/api/nodes/${personal.nodeId}/link-sharing`, owner, 'PUT', { enabled: true, role: 'viewer' });
  assert.equal((await f.json<{ hasLegacySharing: boolean }>(`/api/nodes/${personal.nodeId}/sharing`, owner)).hasLegacySharing, true);
  await f.policy(owner, personal, restricted);
  assert.equal((await f.json<{ hasLegacySharing: boolean }>(`/api/nodes/${personal.nodeId}/sharing`, owner)).hasLegacySharing, false);
  assert.equal((await f.request(`/poc/api/documents/${personal.id}`, guest)).status, 403);
  await f.json(`/api/nodes/${personal.nodeId}/sharing`, owner, 'PUT', { userId: guest.id, role: 'editor' }, 409);
  await f.json(`/api/nodes/${personal.nodeId}/link-sharing`, owner, 'PUT', { enabled: true, role: 'viewer' }, 409);
  await f.policy(owner, child, restricted);
  assert.equal((await f.json<{ role: string }>(`/poc/api/documents/${child.id}`, editor)).role, 'viewer');
});

test('GitLab numeric groups are verified on save and access, bound to issuer and never expanded into Space membership', async t => {
  const f = await fixture(t), owner = await f.register('owner'), guest = await f.register('guest'), outsider = await f.register('outsider');
  const file = await f.create(owner), memberships = new Map<string, ShareGroup[]>([[owner.id, [{ id: '7', fullPath: 'company/group' }]], [guest.id, [{ id: '7', fullPath: 'renamed/group' }]]]);
  f.app.services.catalog.sharing.setGroups({ issuer: 'https://gitlab.example.test', groupsForUser: async id => memberships.get(id) ?? [] });
  await f.policy(owner, file, { mode: 'groups', role: 'editor', groupIds: ['8'] }, 400);
  const result = await f.policy(owner, file, { mode: 'groups', role: 'editor', groupIds: ['7'] }); assert.deepEqual(result.groups, [{ id: '7', fullPath: 'company/group' }]);
  assert.equal((await f.json<{ role: string }>(`/poc/api/documents/${file.id}`, guest)).role, 'editor');
  assert.equal((await f.request(`/poc/api/documents/${file.id}`, outsider)).status, 403);
  assert.deepEqual((await f.shared(guest)).items.map(item => item.id), [file.nodeId]);
  memberships.set(guest.id, []); assert.equal((await f.request(`/poc/api/documents/${file.id}`, guest)).status, 403); assert.deepEqual((await f.shared(guest)).items, []);
  f.app.services.catalog.sharing.setGroups({ issuer: 'https://different-gitlab.example.test', groupsForUser: async () => [{ id: '7', fullPath: 'company/group' }] });
  assert.equal((await f.request(`/poc/api/documents/${file.id}`, guest)).status, 403);
  f.app.services.catalog.sharing.setGroups(null); assert.equal((await f.request(`/poc/api/documents/${file.id}`, guest)).status, 403);
});

test('group service failures fail closed without removing an existing team member baseline', async t => {
  const f = await fixture(t), owner = await f.register('owner'), viewer = await f.register('viewer'), guest = await f.register('guest');
  const team = await f.team(owner), file = await f.create(owner, 'sheet', { spaceId: team.id });
  await f.json(`/api/team-spaces/${team.id}/members/${viewer.id}`, owner, 'PUT', { role: 'viewer' });
  let down = false;
  f.app.services.catalog.sharing.setGroups({ issuer: 'https://gitlab.example.test', groupsForUser: async () => {
    if (down) throw new HttpError(503, 'GITLAB_GROUPS_UNAVAILABLE', 'Sign in to GitLab again.'); return [{ id: '7', fullPath: 'company/group' }];
  } });
  await f.policy(owner, file, { mode: 'groups', role: 'editor', groupIds: ['7'] }); down = true;
  assert.equal((await f.request(`/poc/api/documents/${file.id}`, guest)).status, 503);
  assert.equal((await f.json<{ role: string }>(`/poc/api/documents/${file.id}`, viewer)).role, 'viewer');
});

test('WeCom department and tag IDs use verified candidates and never reuse a different corporate issuer', async t => {
  const f = await fixture(t), owner = await f.register('owner'), guest = await f.register('guest'), file = await f.create(owner);
  const groups = [{ id: 'department:12', fullPath: '部门/设计' }, { id: 'tag:5', fullPath: '标签/项目' }];
  f.app.services.catalog.sharing.setGroups({ issuer: 'wecom:corp-example:100001', groupsForUser: async () => groups }, 'wecom');
  const result = await f.policy(owner, file, { mode: 'groups', role: 'viewer', groupIds: groups.map(group => group.id) });
  assert.equal(result.groupProvider, 'wecom'); assert.equal(result.groupsEnabled, true); assert.equal(result.gitlabGroupsEnabled, false);
  assert.deepEqual(new Set(result.policy.groupIds), new Set(groups.map(group => group.id)));
  assert.equal((await f.json<{ role: string }>(`/poc/api/documents/${file.id}`, guest)).role, 'viewer');
  await f.policy(owner, file, { mode: 'groups', role: 'viewer', groupIds: ['department:99'] }, 400);
  f.app.services.catalog.sharing.setGroups({ issuer: 'wecom:other-corp:100001', groupsForUser: async () => groups }, 'wecom');
  assert.equal((await f.request(`/poc/api/documents/${file.id}`, guest)).status, 403);
});

test('group search requires an OfficeLab session, filters verified candidates and bounds its results and query', async t => {
  const f = await fixture(t), a = await f.register('a'), b = await f.register('b');
  assert.equal((await f.request('/api/integrations/groups')).status, 401);
  await f.json('/api/integrations/groups', a, 'GET', undefined, 503);
  const candidates = Array.from({ length: 105 }, (_, index) => ({ id: String(index + 1), fullPath: `Company/Team-${index}` }));
  const seen: string[] = [];
  f.app.services.catalog.sharing.setGroups({ issuer: 'https://gitlab.example.test', groupsForUser: async userId => { seen.push(userId); return userId === a.id ? candidates : [{ id: '900', fullPath: 'Private/B' }]; } });
  const all = await f.json<{ groups: ShareGroup[]; provider: string; enabled: boolean }>('/api/integrations/groups', a);
  assert.equal(all.groups.length, 100); assert.equal(all.provider, 'gitlab'); assert.equal(all.enabled, true);
  assert.deepEqual((await f.json<{ groups: ShareGroup[] }>('/api/integrations/groups?query=TEAM-104', a)).groups, [candidates[104]]);
  assert.deepEqual((await f.json<{ groups: ShareGroup[] }>('/api/integrations/groups?query=company', b)).groups, []);
  assert.deepEqual((await f.json<{ groups: ShareGroup[] }>('/api/integrations/groups?query=900', b)).groups, [{ id: '900', fullPath: 'Private/B' }]);
  const before = seen.length;
  await f.json(`/api/integrations/groups?query=${'x'.repeat(101)}`, a, 'GET', undefined, 400);
  await f.json('/api/integrations/groups?query=a&query=b', a, 'GET', undefined, 400); assert.equal(seen.length, before);
  assert.deepEqual(seen, [a.id, a.id, b.id, b.id]);
});

test('missing group credentials request provider re-login without invalidating the OfficeLab session', async t => {
  const f = await fixture(t), account = await f.register('account');
  f.app.services.catalog.sharing.setGroups({ issuer: 'wecom:corp:100001', groupsForUser: async () => { throw new HttpError(401, 'GROUP_REAUTH_REQUIRED', '请重新通过企业微信登录。'); } }, 'wecom');
  const response = await f.json<{ error: { code: string; message: string } }>('/api/integrations/groups', account, 'GET', undefined, 409);
  assert.equal(response.error.code, 'GROUP_REAUTH_REQUIRED'); assert.match(response.error.message, /企业微信/u);
  assert.equal((await f.json<{ authenticated: boolean }>('/api/session', account)).authenticated, true);
});

test('remote candidate lookup holds no global mutation lock and rechecks revoked admin rights before committing', async t => {
  const f = await fixture(t), owner = await f.register('owner'), admin = await f.register('admin'), guest = await f.register('guest');
  const team = await f.team(owner), file = await f.create(owner, 'doc', { spaceId: team.id });
  await f.json(`/api/team-spaces/${team.id}/members/${admin.id}`, owner, 'PUT', { role: 'admin' });
  let entered!: () => void, release!: (groups: ShareGroup[]) => void;
  const waiting = new Promise<void>(resolve => { entered = resolve; });
  f.app.services.catalog.sharing.setGroups({ issuer: 'https://gitlab.example.test', groupsForUser: async userId => {
    if (userId === admin.id) return new Promise<ShareGroup[]>(resolve => { release = resolve; entered(); }); return [];
  } });
  const setting = f.policy(admin, file, { mode: 'groups', role: 'editor', groupIds: ['7'] }, 403); await waiting;
  const removing = f.request(`/api/team-spaces/${team.id}/members/${admin.id}`, owner, { method: 'DELETE' });
  const madeProgress = await Promise.race([removing.then(response => response.status === 204), new Promise<boolean>(resolve => setTimeout(() => resolve(false), 1500))]);
  release([{ id: '7', fullPath: 'company/group' }]); await removing; await setting;
  assert.equal(madeProgress, true, 'group network lookup must not delay unrelated catalog changes');
  assert.equal((await f.inspect(owner, file)).policy.mode, 'restricted'); assert.equal((await f.request(`/poc/api/documents/${file.id}`, guest)).status, 403);
});

test('changing the group provider during candidate lookup rejects the stale save instead of rebinding its numeric IDs', async t => {
  const f = await fixture(t), owner = await f.register('owner'), file = await f.create(owner);
  let entered!: () => void, release!: (groups: ShareGroup[]) => void;
  const waiting = new Promise<void>(resolve => { entered = resolve; });
  f.app.services.catalog.sharing.setGroups({ issuer: 'https://first-gitlab.example.test', groupsForUser: async () => new Promise<ShareGroup[]>(resolve => { release = resolve; entered(); }) });
  const setting = f.policy(owner, file, { mode: 'groups', role: 'editor', groupIds: ['7'] }, 409); await waiting;
  f.app.services.catalog.sharing.setGroups({ issuer: 'https://second-gitlab.example.test', groupsForUser: async () => [{ id: '7', fullPath: 'other/group' }] });
  release([{ id: '7', fullPath: 'original/group' }]); await setting; assert.equal((await f.inspect(owner, file)).policy.mode, 'restricted');
});

test('an admitted native save finishes before policy revocation, and no subsequent save can reuse the old share', async t => {
  const f = await fixture(t), owner = await f.register('owner'), guest = await f.register('guest'), file = await f.create(owner, 'doc');
  await f.policy(owner, file, { mode: 'users', role: 'editor', userIds: [guest.id] });
  const before = await f.json<NativeSnapshotReply>(`/poc/api/documents/${file.id}/content`, guest), model = structuredClone(before.model);
  model.snapshot.customShareTest = 'durable before revoke';
  let entered!: () => void, release!: () => void;
  const waiting = new Promise<void>(resolve => { entered = resolve; }), barrier = new Promise<void>(resolve => { release = resolve; });
  const store = f.app.services.store, save = store.saveNative.bind(store);
  store.saveNative = async (...args: Parameters<typeof store.saveNative>) => { if (args[0] === file.id) { entered(); await barrier; } return save(...args); };
  const body = { baseVersion: before.version, operationId: randomUUID(), model };
  const writing = f.json(`/poc/api/documents/${file.id}/content`, guest, 'PUT', body);
  try {
    await Promise.race([waiting, new Promise<never>((_resolve, reject) => setTimeout(() => reject(new Error('Save did not reach storage')), 3000))]);
    let revoked = false;
    const revoking = f.policy(owner, file, restricted).then(result => { revoked = true; return result; });
    await new Promise<void>(resolve => setTimeout(resolve, 35)); assert.equal(revoked, false);
    release(); await writing; await revoking;
    await f.json(`/poc/api/documents/${file.id}/content`, guest, 'PUT', { ...body, operationId: randomUUID() }, 403);
    assert.equal((await f.json<NativeSnapshotReply>(`/poc/api/documents/${file.id}/content`, owner)).model.snapshot.customShareTest, 'durable before revoke');
  } finally { release(); store.saveNative = save; await writing.catch(() => {}); }
});

test('baseline editors never depend on a remote group service when the share cannot elevate their existing role', async t => {
  const f = await fixture(t), owner = await f.register('owner'), editor = await f.register('editor'), team = await f.team(owner);
  const file = await f.create(owner, 'sheet', { spaceId: team.id }); await f.json(`/api/team-spaces/${team.id}/members/${editor.id}`, owner, 'PUT', { role: 'editor' });
  let calls = 0;
  f.app.services.catalog.sharing.setGroups({ issuer: 'https://gitlab.example.test', groupsForUser: async () => { calls++; return [{ id: '7', fullPath: 'company/group' }]; } });
  await f.policy(owner, file, { mode: 'groups', role: 'editor', groupIds: ['7'] }); assert.equal(calls, 1);
  f.app.services.catalog.sharing.setGroups({ issuer: 'https://gitlab.example.test', groupsForUser: async () => { calls++; throw new Error('Must not be consulted for existing rights'); } });
  assert.equal((await f.json<{ role: string }>(`/poc/api/documents/${file.id}`, owner)).role, 'editor');
  assert.equal((await f.json<{ role: string }>(`/poc/api/documents/${file.id}`, editor)).role, 'editor'); assert.equal(calls, 1);
});

test('an outstanding group lookup cannot return an old grant after a local sharing policy revoke', async t => {
  const f = await fixture(t), owner = await f.register('owner'), guest = await f.register('guest'), file = await f.create(owner);
  let defer = false, release!: (groups: ShareGroup[]) => void, entered!: () => void;
  const waiting = new Promise<void>(resolve => { entered = resolve; });
  f.app.services.catalog.sharing.setGroups({ issuer: 'https://gitlab.example.test', groupsForUser: async userId => {
    if (userId === guest.id && defer) return new Promise<ShareGroup[]>(resolve => { release = resolve; entered(); }); return [{ id: '7', fullPath: 'company/group' }];
  } });
  await f.policy(owner, file, { mode: 'groups', role: 'editor', groupIds: ['7'] }); defer = true;
  const read = f.request(`/poc/api/documents/${file.id}`, guest); await waiting;
  await f.policy(owner, file, restricted); release([{ id: '7', fullPath: 'company/group' }]);
  assert.equal((await read).status, 403);
});

for (const replacement of ['disabled', 'same-issuer replacement', 'changed-issuer replacement', 'changed-kind'] as const) {
  test(`an outstanding membership response is discarded after the group provider is ${replacement}`, async t => {
    const f = await fixture(t), owner = await f.register('owner'), guest = await f.register('guest'), file = await f.create(owner);
    let entered!: () => void, release!: (groups: ShareGroup[]) => void;
    const waiting = new Promise<void>(resolve => { entered = resolve; });
    const provider = { issuer: 'https://gitlab.example.test', groupsForUser: async (userId: string) => userId === owner.id
      ? [{ id: '7', fullPath: 'company/group' }] : new Promise<ShareGroup[]>(resolve => { release = resolve; entered(); }) };
    f.app.services.catalog.sharing.setGroups(provider);
    await f.policy(owner, file, { mode: 'groups', role: 'editor', groupIds: ['7'] });
    const reading = f.request(`/poc/api/documents/${file.id}`, guest); await waiting;
    if (replacement === 'disabled') f.app.services.catalog.sharing.setGroups(null);
    else if (replacement === 'changed-kind') f.app.services.catalog.sharing.setGroups(provider, 'wecom');
    else f.app.services.catalog.sharing.setGroups({ issuer: replacement === 'same-issuer replacement' ? provider.issuer : 'https://other-gitlab.example.test', groupsForUser: async () => [] });
    release([{ id: '7', fullPath: 'company/group' }]); assert.equal((await reading).status, 403);
  });
}

test('only managed Office documents accept policies, invalid updates are atomic, and mode changes remove previous target access', async t => {
  const f = await fixture(t), owner = await f.register('owner'), a = await f.register('a'), b = await f.register('b'), file = await f.create(owner);
  const folder = await f.folder(owner, { spaceId: await f.personal(owner) });
  await f.json(`/api/nodes/${folder.id}/sharing`, owner, 'PUT', { mode: 'link', role: 'editor' }, 404);
  for (const body of [{ mode: 'invalid', role: 'viewer' }, { mode: 'users', role: 'viewer', userIds: [] }, { mode: 'users', role: 'viewer', userIds: [randomUUID()] },
    { mode: 'groups', role: 'viewer', groupIds: ['company/group'] }, { mode: 'link', role: 'owner' }, { mode: ['link'], role: 'viewer' },
    { mode: 'link', role: ['viewer'] }, { mode: 'restricted', role: 'viewer', userIds: [a.id] }]) await f.policy(owner, file, body, 400);
  const normalized = await f.policy(owner, file, { mode: 'users', role: 'editor', userIds: [a.id, a.id.toUpperCase()] });
  assert.deepEqual(normalized.policy.userIds, [a.id]);
  await f.policy(owner, file, { mode: 'users', role: 'viewer', userIds: [b.id] });
  assert.equal((await f.request(`/poc/api/documents/${file.id}`, a)).status, 403);
  assert.equal((await f.json<{ role: string }>(`/poc/api/documents/${file.id}`, b)).role, 'viewer');
});

test('exact-document shares follow same-space folder moves, while trash and permanent deletion revoke every old identity', async t => {
  const f = await fixture(t), owner = await f.register('owner'), guest = await f.register('guest'), spaceId = await f.personal(owner);
  const first = await f.folder(owner, { spaceId }), second = await f.folder(owner, { spaceId });
  const file = await f.create(owner, 'sheet', { spaceId, parentId: first.id });
  await f.policy(owner, file, { mode: 'users', role: 'editor', userIds: [guest.id] });
  await f.json(`/api/nodes/${file.nodeId}`, owner, 'PATCH', { parentId: second.id });
  assert.equal((await f.json<{ role: string }>(`/poc/api/documents/${file.id}`, guest)).role, 'editor');
  const batch = await f.json<{ id: string }>(`/api/nodes/${second.id}`, owner, 'DELETE');
  assert.equal((await f.request(`/poc/api/documents/${file.id}`, guest)).status, 403); assert.deepEqual((await f.shared(guest)).items, []);
  assert.equal((await f.request(`/api/trash-batches/${batch.id}`, owner, { method: 'DELETE' })).status, 204);
  assert.equal((await f.request(`/poc/api/documents/${file.id}`, guest)).status, 403);
  await f.restart(); assert.deepEqual((await f.shared(guest)).items, []);
});
