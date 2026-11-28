import assert from 'node:assert/strict';
import { createHash, randomBytes } from 'node:crypto';
import { mkdtemp, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import test, { type TestContext } from 'node:test';
import { createCommunityServer } from '../src/server/community/runtime.js';
import { loadServerConfig, type ServerConfig } from '../src/server/config.js';

const ORIGIN = 'https://univer.gzblsm.cn:16666';
const CORP = 'ww-test-corp', SECRET = 'synthetic-app-secret-never-return', TOKEN = 'synthetic-access-token-private', TICKET = 'synthetic-jsapi-ticket-private';
const reply = (body: unknown, status = 200) => new Response(JSON.stringify(body), { status, headers: { 'content-type': 'application/json' } });
interface Signature { timestamp: number; nonceStr: string; signature: string }
interface Account { id: string; cookie: string }

class Upstream {
  calls: URL[] = [];
  tokenExpires = 7200; ticketExpires = 7200;
  invalidTokenReplies = 0;
  failure?: 'network' | 'http' | 'auth' | 'json' | 'ticket';
  readonly fetch = (async (input, init) => {
    const url = new URL(String(input)); this.calls.push(url);
    assert.equal(url.origin, 'https://qyapi.weixin.qq.com'); assert.equal(init?.redirect, 'error'); assert.ok(init?.signal);
    if (this.failure === 'network') throw new Error(`Failed URL ${url.href} ${SECRET} ${TOKEN} ${TICKET}`);
    if (this.failure === 'http') return reply({ errmsg: `${SECRET} ${TOKEN} ${TICKET}` }, 503);
    if (this.failure === 'json') return new Response(`${SECRET} ${TOKEN} ${TICKET}`, { status: 200 });
    if (url.pathname === '/cgi-bin/gettoken') {
      assert.equal(url.searchParams.get('corpid'), CORP); assert.equal(url.searchParams.get('corpsecret'), SECRET);
      if (this.failure === 'auth') return reply({ errcode: 40001, errmsg: `${SECRET} ${TOKEN} ${TICKET}` });
      return reply({ errcode: 0, access_token: TOKEN, expires_in: this.tokenExpires });
    }
    assert.equal(url.pathname, '/cgi-bin/get_jsapi_ticket'); assert.equal(url.searchParams.get('access_token'), TOKEN);
    if (this.invalidTokenReplies > 0) { this.invalidTokenReplies--; return reply({ errcode: 40014, errmsg: TOKEN }); }
    if (this.failure === 'ticket') return reply({ errcode: 40097, errmsg: `${SECRET} ${TOKEN} ${TICKET}` });
    return reply({ errcode: 0, ticket: TICKET, expires_in: this.ticketExpires });
  }) as typeof fetch;
  count(path: string) { return this.calls.filter(url => url.pathname === path).length; }
}

async function fixture(t: TestContext, enabled = true, upstream = new Upstream()) {
  const directory = await mkdtemp(join(tmpdir(), 'wecom-sharing-'));
  let clock = Date.now();
  const config: ServerConfig = { host: '127.0.0.1', port: 0, dataDirectory: directory, publicOrigin: ORIGIN,
    passwordAuthEnabled: true, registrationEnabled: true, wecomShare: enabled ? { corpId: CORP, appSecret: SECRET } : null };
  const app = await createCommunityServer(config, { wecomFetch: upstream.fetch, now: () => clock });
  await new Promise<void>(done => app.server.listen(0, '127.0.0.1', done));
  const address = app.server.address(); assert.ok(address && typeof address !== 'string');
  const base = `http://127.0.0.1:${address.port}`;
  t.after(async () => { await app.close(); await rm(directory, { recursive: true, force: true }); });
  const request = (path: string, account?: Account, init: RequestInit = {}) => fetch(base + path, { ...init, redirect: 'manual',
    signal: AbortSignal.timeout(10_000), headers: { origin: ORIGIN, ...(account ? { cookie: account.cookie } : {}), ...init.headers } });
  async function json<T>(path: string, account?: Account, method = 'GET', body?: unknown, expected = 200): Promise<T> {
    const response = await request(path, account, { method, ...(body === undefined ? {} : { headers: { 'content-type': 'application/json' }, body: JSON.stringify(body) }) });
    assert.equal(response.status, expected, `${method} ${path}: ${await response.clone().text()}`); return response.json() as Promise<T>;
  }
  async function register(label: string): Promise<Account> {
    const response = await request('/api/auth/password/register', undefined, { method: 'POST', headers: { 'content-type': 'application/json' },
      body: JSON.stringify({ username: `${label}-${randomBytes(5).toString('hex')}`, password: `Wecom-${randomBytes(24).toString('base64url')}!`, displayName: label }) });
    assert.equal(response.status, 201);
    const cookie = response.headers.getSetCookie().find(value => value.startsWith('office_workspace_session=')); assert.ok(cookie);
    const result = await response.json() as { user: { id: string } }; return { id: result.user.id, cookie: cookie.split(';')[0]! };
  }
  const owner = await register('owner');
  const sign = (url = `${ORIGIN}/?document=example`, account = owner, expected = 200) => json<Signature>('/api/integrations/wecom/signature', account, 'POST', { url }, expected);
  return { app, upstream, owner, request, json, register, sign, get now() { return clock; }, advance(seconds: number) { clock += seconds * 1000; } };
}

test('WeCom sharing defaults to disabled and enabling it requires a valid paired CorpID and application Secret', () => {
  assert.equal(loadServerConfig({}).wecomShare, null);
  assert.equal(loadServerConfig({ WECOM_CORP_ID: CORP, WECOM_APP_SECRET: SECRET }).wecomShare, null);
  assert.equal(loadServerConfig({ WECOM_SHARE_ENABLED: 'false', WECOM_CORP_ID: CORP, WECOM_APP_SECRET: SECRET }).wecomShare, null);
  assert.deepEqual(loadServerConfig({ WECOM_SHARE_ENABLED: 'true', WECOM_CORP_ID: ` ${CORP} `, WECOM_APP_SECRET: ` ${SECRET} ` }).wecomShare,
    { corpId: CORP, appSecret: SECRET });
  for (const input of [{ WECOM_SHARE_ENABLED: 'yes' }, { WECOM_SHARE_ENABLED: 'true' },
    { WECOM_SHARE_ENABLED: 'true', WECOM_CORP_ID: CORP }, { WECOM_SHARE_ENABLED: 'true', WECOM_APP_SECRET: SECRET },
    { WECOM_SHARE_ENABLED: 'true', WECOM_CORP_ID: 'bad corp id', WECOM_APP_SECRET: SECRET },
    { WECOM_SHARE_ENABLED: 'true', WECOM_CORP_ID: CORP, WECOM_APP_SECRET: 'x'.repeat(513) }]) {
    assert.throws(() => loadServerConfig(input), /WECOM|Boolean/u);
  }
});

test('disabled and enabled UI configuration never expose credentials and disabled signing performs no upstream request', async t => {
  const disabled = await fixture(t, false);
  assert.deepEqual(await disabled.json('/api/integrations/wecom', disabled.owner), { enabled: false });
  await disabled.sign(undefined, undefined, 503); assert.equal(disabled.upstream.calls.length, 0);
  const enabled = await fixture(t);
  const configuration = await enabled.json('/api/integrations/wecom', enabled.owner);
  assert.deepEqual(configuration, { enabled: true, corpId: CORP });
  for (const secret of [SECRET, TOKEN, TICKET]) assert.equal(JSON.stringify(configuration).includes(secret), false);
  assert.equal(enabled.upstream.calls.length, 0);
});

test('authentication, CSRF and exact-origin restrictions reject before fetching enterprise credentials', async t => {
  const f = await fixture(t), path = '/api/integrations/wecom/signature', body = JSON.stringify({ url: `${ORIGIN}/` });
  assert.equal((await f.request('/api/integrations/wecom')).status, 401);
  assert.equal((await f.request(path, undefined, { method: 'POST', headers: { 'content-type': 'application/json' }, body })).status, 401);
  for (const origin of ['', 'https://untrusted.test', 'http://univer.gzblsm.cn:16666']) {
    assert.equal((await f.request(path, f.owner, { method: 'POST', headers: { origin, 'content-type': 'application/json' }, body })).status, 403);
  }
  for (const url of ['https://untrusted.test/', 'https://univer.gzblsm.cn/', 'http://univer.gzblsm.cn:16666/',
    'https://univer.gzblsm.cn:16667/', `${ORIGIN}/api/session`, `${ORIGIN}/presentation/index.html`,
    `${ORIGIN}/vendor/wecom.js`, `https://alice:password@univer.gzblsm.cn:16666/`]) await f.sign(url, f.owner, 403);
  for (const value of [null, {}, [], { url: 123 }, { url: '' }, { url: 'not a url' }, { url: 'x'.repeat(8193) }, { url: `${ORIGIN}/`, extra: true }]) {
    await f.json(path, f.owner, 'POST', value, 400);
  }
  assert.equal(f.upstream.calls.length, 0);
});

test('signatures use the official SHA-1 string with current query and nonstandard port, removing only the hash', async t => {
  const f = await fixture(t);
  for (const path of ['/?document=abc&from=share%20card#local-anchor', '/home?space=team', '/poc', '/poc/']) {
    const url = `${ORIGIN}${path}`, result = await f.sign(url);
    assert.deepEqual(Object.keys(result).sort(), ['nonceStr', 'signature', 'timestamp']);
    assert.equal(result.timestamp, Math.floor(f.now / 1000)); assert.match(result.nonceStr, /^[a-f0-9]{36}$/u); assert.match(result.signature, /^[a-f0-9]{40}$/u);
    assert.equal(result.signature, createHash('sha1').update(`jsapi_ticket=${TICKET}&noncestr=${result.nonceStr}&timestamp=${result.timestamp}&url=${url.split('#')[0]}`).digest('hex'));
    for (const secret of [SECRET, TOKEN, TICKET]) assert.equal(JSON.stringify(result).includes(secret), false);
  }
  assert.equal(f.upstream.count('/cgi-bin/gettoken'), 1); assert.equal(f.upstream.count('/cgi-bin/get_jsapi_ticket'), 1);
});

test('ten parallel signature requests share one token/ticket fetch while obtaining fresh signature nonces', async t => {
  const f = await fixture(t), results = await Promise.all(Array.from({ length: 10 }, (_, i) => f.sign(`${ORIGIN}/?document=doc-${i}`)));
  assert.equal(new Set(results.map(value => value.nonceStr)).size, 10);
  assert.equal(f.upstream.count('/cgi-bin/gettoken'), 1); assert.equal(f.upstream.count('/cgi-bin/get_jsapi_ticket'), 1);
});

test('cached tickets refresh by expires_in while a longer-lived token is reused, then both refresh on token expiry', async t => {
  const upstream = new Upstream(); upstream.ticketExpires = 300; upstream.tokenExpires = 7200;
  const f = await fixture(t, true, upstream); await f.sign(); f.advance(100); await f.sign();
  assert.equal(upstream.count('/cgi-bin/gettoken'), 1); assert.equal(upstream.count('/cgi-bin/get_jsapi_ticket'), 1);
  f.advance(201); await f.sign();
  assert.equal(upstream.count('/cgi-bin/gettoken'), 1); assert.equal(upstream.count('/cgi-bin/get_jsapi_ticket'), 2);
  f.advance(7200); await f.sign();
  assert.equal(upstream.count('/cgi-bin/gettoken'), 2); assert.equal(upstream.count('/cgi-bin/get_jsapi_ticket'), 3);
});

test('an invalid token response retries token acquisition once and a repeated invalid token fails without an endless retry', async t => {
  const upstream = new Upstream(); upstream.invalidTokenReplies = 1;
  const f = await fixture(t, true, upstream); await f.sign();
  assert.equal(upstream.count('/cgi-bin/gettoken'), 2); assert.equal(upstream.count('/cgi-bin/get_jsapi_ticket'), 2);
  f.advance(7200); upstream.invalidTokenReplies = 2;
  await f.sign(undefined, undefined, 502);
  assert.equal(upstream.count('/cgi-bin/gettoken'), 4); assert.equal(upstream.count('/cgi-bin/get_jsapi_ticket'), 4);
  await f.sign(); assert.equal(upstream.count('/cgi-bin/get_jsapi_ticket'), 5);
});

for (const failure of ['network', 'http', 'auth', 'json', 'ticket'] as const) test(`upstream ${failure} failures redact credentials, clear failed single-flight state and permit a safe retry`, async t => {
  const upstream = new Upstream(); upstream.failure = failure; const f = await fixture(t, true, upstream);
  const response = await f.request('/api/integrations/wecom/signature', f.owner, { method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify({ url: `${ORIGIN}/` }) });
  assert.equal(response.status, 502); const text = await response.text();
  for (const secret of [SECRET, TOKEN, TICKET, 'corpsecret=', 'access_token=']) assert.equal(text.includes(secret), false);
  upstream.failure = undefined; const recovered = await f.sign(); assert.match(recovered.signature, /^[a-f0-9]{40}$/u);
});

test('signature generation writes no database state and does not grant access to a private document', async t => {
  const f = await fixture(t), outsider = await f.register('outsider');
  const spaces = await f.json<{ spaces: { id: string; type: string }[] }>('/api/spaces', f.owner);
  const spaceId = spaces.spaces.find(space => space.type === 'personal')!.id;
  const file = await f.json<{ id: string; nodeId: string }>('/api/documents', f.owner, 'POST', { spaceId, parentId: null, name: 'Private document', kind: 'doc' }, 201);
  const content = `/poc/api/documents/${file.id}/content`;
  assert.equal((await f.request(content, outsider)).status, 403);
  const db = f.app.services.catalog.database.connection, before = db.prepare('SELECT total_changes() AS changes').get();
  const nodes = db.prepare('SELECT * FROM nodes ORDER BY id').all(), grants = db.prepare('SELECT * FROM node_grants ORDER BY node_id,user_id').all();
  await f.sign(`${ORIGIN}/?document=${file.id}`, outsider);
  assert.deepEqual(db.prepare('SELECT total_changes() AS changes').get(), before);
  assert.deepEqual(db.prepare('SELECT * FROM nodes ORDER BY id').all(), nodes); assert.deepEqual(db.prepare('SELECT * FROM node_grants ORDER BY node_id,user_id').all(), grants);
  assert.equal((await f.request(content, outsider)).status, 403);
  const own = await f.json<{ model: { snapshot: { title: string } } }>(content, f.owner); assert.equal(own.model.snapshot.title, 'Private document');
});
