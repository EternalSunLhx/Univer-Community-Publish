import { createHash, randomBytes, randomUUID } from 'node:crypto';
import { Router } from 'express';
import type { IdentityModule } from '../../../../../apps/workspace/server/src/modules/identity/identity.service.js';
import type { SessionView, User } from '../../../../../apps/workspace/server/src/modules/identity/identity.types.js';
import { personInBrowser } from '../../../../../apps/workspace/server/src/modules/identity/principal-category.js';
import type { ServerConfig } from '../config.js';
import { HttpError } from '../errors.js';
import type { CommunityCatalog } from './catalog.js';

type WecomOAuth = { corpId: string; agentId: string; appSecret: string; callbackUrl: string };
type Configuration = ServerConfig & { wecomOAuth?: WecomOAuth | null };
type Binding = { providerissuer: string; userid: string; user_id: string; displayname: string; version: string };
type Profile = { userid: string; name: string; departments: number[] };
type Department = { id: number; parent: number };
type Directory = { departments: Map<number, Department>; tags: Array<{ id: number; name: string }>; expiresAt: number };
type Options = { catalog: CommunityCatalog; identity: IdentityModule; config: Configuration; now?: () => number; fetcher?: typeof fetch };
const CACHE_TTL = 5 * 60_000, STATE_TTL = 10 * 60_000, API = 'https://qyapi.weixin.qq.com';
function denied(code = 'WECOM_DIRECTORY_FORBIDDEN') { return new HttpError(403, code, code === 'WECOM_LINK_REQUIRED' ? '请先在当前 OfficeLab 账号中关联企业微信，再使用企业微信群组权限。' : '无法验证企业微信成员或通讯录权限，请检查应用可见范围、可信 IP 与通讯录授权。'); }
function unavailable() { return new HttpError(502, 'WECOM_UNAVAILABLE', '暂时无法验证企业微信身份或通讯录，请稍后重试；当前请求未获得企业微信群组授权。'); }
function failed() { return new HttpError(400, 'WECOM_OAUTH_FAILED', '企业微信登录未完成，请重新开始。'); }
function object(value: unknown): Record<string, unknown> { if (!value || typeof value !== 'object' || Array.isArray(value)) throw unavailable(); return value as Record<string, unknown>; }
function hash(value: string) { return createHash('sha256').update(`office-wecom-state-v1\0${value}`).digest('hex'); }
function id(value: unknown): value is number { return typeof value === 'number' && Number.isSafeInteger(value) && value > 0; }
function userId(value: unknown): value is string { return typeof value === 'string' && /^[A-Za-z0-9_.@-]{1,128}$/u.test(value); }
function list(value: unknown, max = 5000): unknown[] { if (!Array.isArray(value) || value.length > max) throw unavailable(); return value; }
function returnPath(value: unknown, origin: string): string {
  if (value === undefined) return '/home';
  if (typeof value !== 'string' || value.length > 2048 || !value.startsWith('/') || value.startsWith('//') || /[\\\u0000-\u001f\u007f]/u.test(value) || new URL(value, origin).origin !== origin) throw failed();
  return value;
}
function cookie(header: string | undefined, name: string): string | null {
  if (!header || header.length > 16_384) return null;
  const values = header.split(';').map(value => value.trim()).filter(value => value.startsWith(`${name}=`));
  return values.length === 1 && /^[A-Za-z0-9_-]{43}$/u.test(values[0].slice(name.length + 1)) ? values[0].slice(name.length + 1) : null;
}

class WecomDirectory {
  private token?: { value: string; expiresAt: number };
  private tokenPending?: Promise<string>;
  private directory?: { value: Directory; expiresAt: number };
  private directoryPending?: Promise<Directory>;
  constructor(private readonly config: WecomOAuth, private readonly fetcher: typeof fetch, private readonly now: () => number) {}
  private async raw(path: string, parameters: Record<string, string>, signal?: AbortSignal) {
    try {
      const url = new URL(path, API); for (const [key, value] of Object.entries(parameters)) url.searchParams.set(key, value);
      const response = await this.fetcher(url, { redirect: 'error', cache: 'no-store', signal: signal ? AbortSignal.any([signal, AbortSignal.timeout(8000)]) : AbortSignal.timeout(8000) });
      if (!response.ok || !response.body || Number(response.headers.get('content-length')) > 2 * 1024 * 1024 || response.headers.get('content-type')?.split(';')[0].trim().toLowerCase() !== 'application/json') { await response.body?.cancel(); throw unavailable(); }
      const reader = response.body.getReader(), chunks: Uint8Array[] = []; let size = 0;
      try { while (true) { const next = await reader.read(); if (next.done) break; size += next.value.byteLength; if (size > 2 * 1024 * 1024) throw unavailable(); chunks.push(next.value); } }
      finally { await reader.cancel().catch(() => {}); reader.releaseLock(); }
      return object(JSON.parse(Buffer.concat(chunks).toString('utf8')));
    } catch { throw unavailable(); }
  }
  private accessToken(): Promise<string> {
    if (this.token && this.token.expiresAt > this.now()) return Promise.resolve(this.token.value);
    return this.tokenPending ??= (async () => {
      const result = await this.raw('/cgi-bin/gettoken', { corpid: this.config.corpId, corpsecret: this.config.appSecret });
      if (result.errcode !== undefined && result.errcode !== 0 || typeof result.access_token !== 'string' || !result.access_token || result.access_token.length > 8192 || /[\s\u0000-\u001f]/u.test(result.access_token) || typeof result.expires_in !== 'number' || !Number.isSafeInteger(result.expires_in) || result.expires_in < 60 || result.expires_in > 86400) throw denied();
      this.token = { value: result.access_token, expiresAt: this.now() + (result.expires_in - 30) * 1000 }; return result.access_token;
    })().finally(() => { this.tokenPending = undefined; });
  }
  async request(path: string, parameters: Record<string, string> = {}, signal?: AbortSignal) {
    for (let attempt = 0; attempt < 2; attempt++) {
      const token = await this.accessToken(), result = await this.raw(path, { access_token: token, ...parameters }, signal);
      if (attempt === 0 && [40001, 40014, 42001].includes(Number(result.errcode))) { if (this.token?.value === token) this.token = undefined; continue; }
      if (result.errcode !== 0) throw denied(); return result;
    }
    throw denied();
  }
  async profile(userid: string, signal?: AbortSignal): Promise<Profile> {
    const result = await this.request('/cgi-bin/user/get', { userid }, signal);
    if (result.userid !== userid || result.status !== 1 || result.enable === 0 || result.enable === false) throw denied();
    const departments = list(result.department, 1000); if (departments.some(value => !id(value))) throw unavailable();
    return { userid, name: typeof result.name === 'string' && result.name.trim() ? result.name.trim().slice(0, 100) : userid, departments: [...new Set(departments as number[])] };
  }
  async exchange(code: string) {
    const result = await this.request('/cgi-bin/auth/getuserinfo', { code });
    const userid = result.userid ?? result.UserId;
    if (!userId(userid) || result.userid !== undefined && result.UserId !== undefined && result.userid !== result.UserId || result.corpid !== undefined && result.corpid !== this.config.corpId || result.CorpId !== undefined && result.CorpId !== this.config.corpId) throw failed();
    return this.profile(userid);
  }
  private getDirectory(signal: AbortSignal): Promise<Directory> {
    if (this.directory && this.directory.expiresAt > this.now()) return Promise.resolve(this.directory.value);
    return this.directoryPending ??= (async () => {
      const [departments, tags] = await Promise.all([this.request('/cgi-bin/department/simplelist', {}, signal), this.request('/cgi-bin/tag/list', {}, signal)]);
      const nodes = new Map<number, Department>();
      for (const value of list(departments.department_id)) {
        const item = object(value); if (!id(item.id) || typeof item.parentid !== 'number' || !Number.isSafeInteger(item.parentid) || item.parentid < 0 || nodes.has(item.id)) throw unavailable();
        nodes.set(item.id, { id: item.id, parent: item.parentid });
      }
      const labels: Directory['tags'] = [], seen = new Set<number>();
      for (const value of list(tags.taglist, 200)) { const item = object(value); if (!id(item.tagid) || typeof item.tagname !== 'string' || !item.tagname.trim() || item.tagname.length > 256 || seen.has(item.tagid)) throw unavailable(); seen.add(item.tagid); labels.push({ id: item.tagid, name: item.tagname }); }
      const directory = { departments: nodes, tags: labels, expiresAt: this.now() + CACHE_TTL }; this.directory = { value: directory, expiresAt: directory.expiresAt }; return directory;
    })().finally(() => { this.directoryPending = undefined; });
  }
  async groups(profile: Profile, signal: AbortSignal): Promise<{ groups: Array<{ id: string; fullPath: string }>; expiresAt: number }> {
    const directory = await this.getDirectory(signal), ancestors = new Set<number>(), directDepartments = new Set(profile.departments), chains: number[][] = [];
    for (const department of profile.departments) {
      const chain: number[] = [], seen = new Set<number>(); let current = department;
      while (current !== 0) {
        if (seen.has(current) || seen.size >= 64) throw unavailable(); seen.add(current);
        const node = directory.departments.get(current); if (!node) throw denied(); chain.unshift(current); ancestors.add(current); current = node.parent;
      }
      chains.push(chain);
    }
    const names = new Map<number, string>();
    for (const department of ancestors) {
      const result = object((await this.request('/cgi-bin/department/get', { id: String(department) }, signal)).department);
      if (result.id !== department || typeof result.name !== 'string' || !result.name.trim() || result.name.length > 256 || result.parentid !== directory.departments.get(department)!.parent) throw unavailable();
      names.set(department, result.name.trim());
    }
    const groups = new Map<string, { id: string; fullPath: string }>();
    for (const chain of chains) for (let index = 0; index < chain.length; index++) { const key = `department:${chain[index]}`; groups.set(key, { id: key, fullPath: `部门/${chain.slice(0, index + 1).map(value => names.get(value)).join('/')}` }); }
    for (let offset = 0; offset < directory.tags.length; offset += 4) {
      await Promise.all(directory.tags.slice(offset, offset + 4).map(async tag => {
        const result = await this.request('/cgi-bin/tag/get', { tagid: String(tag.id) }, signal), users = list(result.userlist, 30_000), parties = list(result.partylist, 5000);
        if (parties.some(value => !id(value))) throw unavailable();
        // Department grants deliberately include descendants. Tag membership is
        // narrower: do not infer undocumented descendant expansion for partylist.
        let member = (parties as number[]).some(value => directDepartments.has(value));
        for (const value of users) { const item = object(value); if (!userId(item.userid)) throw unavailable(); if (item.userid === profile.userid) member = true; }
        if (member) groups.set(`tag:${tag.id}`, { id: `tag:${tag.id}`, fullPath: `标签/${tag.name}` });
      }));
    }
    return { groups: [...groups.values()].sort((a, b) => a.id.localeCompare(b.id)), expiresAt: Math.min(directory.expiresAt, this.now() + CACHE_TTL) };
  }
}

export function createWecomIdentity(options: Options) {
  const { catalog, identity, config } = options, configured = config.wecomOAuth;
  if (!configured) throw failed();
  const now = options.now ?? Date.now, application = new WecomDirectory(configured, options.fetcher ?? fetch, now), database = catalog.database.connection;
  const origin = new URL(config.publicOrigin).origin, callback = new URL(configured.callbackUrl);
  if (callback.origin !== origin || callback.pathname !== '/api/auth/wecom/callback' || callback.search || callback.hash || callback.username || callback.password || callback.protocol !== 'https:' && !(callback.protocol === 'http:' && ['localhost', '127.0.0.1', '[::1]'].includes(callback.hostname))) throw failed();
  const issuer = `wecom:${configured.corpId}:${configured.agentId}`, provider = `wecom:${configured.corpId}`, cookieName = `${identity.cookieName}_wecom_oauth`;
  const cookieOptions = { httpOnly: true, sameSite: 'lax' as const, secure: callback.protocol === 'https:', path: '/api/auth/wecom' };
  database.exec(`CREATE TABLE IF NOT EXISTS community_wecom_identities (
    providerissuer TEXT NOT NULL, userid TEXT NOT NULL, user_id TEXT NOT NULL REFERENCES users(id) ON DELETE CASCADE,
    displayname TEXT NOT NULL, version TEXT NOT NULL, updated_at INTEGER NOT NULL,
    PRIMARY KEY(providerissuer, userid), UNIQUE(providerissuer, user_id));
    CREATE TABLE IF NOT EXISTS community_wecom_oauth_states (
    state_hash TEXT PRIMARY KEY, cookie_hash TEXT NOT NULL, providerissuer TEXT NOT NULL, intent TEXT NOT NULL CHECK(intent IN ('login','link')),
    linked_user_id TEXT, linked_session_id TEXT, return_to TEXT NOT NULL, created_at INTEGER NOT NULL, expires_at INTEGER NOT NULL)`);
  const cache = new Map<string, { version: string; expiresAt: number; groups: Array<{ id: string; fullPath: string }> }>(), pending = new Map<string, { version: string; promise: Promise<Array<{ id: string; fullPath: string }>> }>(), failures = new Map<string, { version: string; expiresAt: number; denied: boolean }>();
  function binding(localUserId: string) { return database.prepare('SELECT providerissuer, userid, user_id, displayname, version FROM community_wecom_identities WHERE providerissuer = ? AND user_id = ?').get(provider, localUserId) as unknown as Binding | undefined; }
  function assertBinding(row: Binding) { if (binding(row.user_id)?.version !== row.version) throw denied('WECOM_LINK_REQUIRED'); }
  async function human(header: string | undefined) { const principal = await identity.requireInteractiveSession(header); if (!personInBrowser(principal)) throw denied('WECOM_LINK_REQUIRED'); return principal; }
  function decorateSession(view: SessionView) {
    const row = view.authenticated ? binding(view.user.id) : undefined;
    return { ...view, identityProvider: 'wecom' as const, gitlabOAuthEnabled: false, wecomOAuthEnabled: true, wecomIdentity: row ? { corpId: configured!.corpId, userId: row.userid, displayName: row.displayname } : null };
  }
  async function groupsForUser(localUserId: string) {
    const row = binding(localUserId); if (!row) throw denied('WECOM_LINK_REQUIRED');
    const cached = cache.get(localUserId); if (cached?.version === row.version && cached.expiresAt > now()) return cached.groups.map(value => ({ ...value }));
    const failure = failures.get(localUserId); if (failure?.version === row.version && failure.expiresAt > now()) throw failure.denied ? denied() : unavailable();
    const current = pending.get(localUserId); if (current?.version === row.version) return (await current.promise).map(value => ({ ...value }));
    const entry = { version: row.version, promise: (async () => {
      const signal = AbortSignal.timeout(30_000), profile = await application.profile(row.userid, signal); assertBinding(row);
      const result = await application.groups(profile, signal); assertBinding(row); cache.set(localUserId, { version: row.version, groups: result.groups, expiresAt: result.expiresAt }); return result.groups;
    })() }; pending.set(localUserId, entry);
    try { const result = await entry.promise; failures.delete(localUserId); return result.map(value => ({ ...value })); }
    catch (error) { cache.delete(localUserId); if (binding(localUserId)?.version === row.version) failures.set(localUserId, { version: row.version, expiresAt: now() + 15_000, denied: error instanceof HttpError && error.status === 403 }); throw error; }
    finally { if (pending.get(localUserId) === entry) pending.delete(localUserId); }
  }
  const router = Router();
  for (const intent of ['login', 'link'] as const) router.get(`/auth/wecom/${intent}`, async (request, response) => {
    const target = returnPath(request.query.returnTo, origin), mode = request.query.mode;
    if (mode !== undefined && mode !== 'browser' && mode !== 'wecom') throw failed();
    const principal = intent === 'link' ? await human(request.headers.cookie) : null, session = principal ? await identity.getRealtimeSession(request.headers.cookie) : null;
    if (principal && (!session || session.user.id !== principal.user.id)) throw failed();
    const state = randomBytes(32).toString('hex'), proof = randomBytes(32).toString('base64url');
    database.prepare('DELETE FROM community_wecom_oauth_states WHERE expires_at <= ?').run(now());
    if (Number(database.prepare('SELECT COUNT(*) AS count FROM community_wecom_oauth_states').get()!.count) >= 1000) throw new HttpError(503, 'AUTH_CAPACITY', '登录请求较多，请稍后重试。');
    database.prepare('INSERT INTO community_wecom_oauth_states VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)').run(hash(state), hash(proof), issuer, intent, principal?.user.id ?? null, session?.sessionId ?? null, target, now(), now() + STATE_TTL);
    const mobile = mode === 'wecom' || mode === undefined && /\bwxwork\b/iu.test(request.headers['user-agent'] ?? ''), url = new URL(mobile ? 'https://open.weixin.qq.com/connect/oauth2/authorize' : 'https://login.work.weixin.qq.com/wwlogin/sso/login');
    for (const [key, value] of Object.entries({ appid: configured.corpId, agentid: configured.agentId, redirect_uri: configured.callbackUrl, state })) url.searchParams.set(key, value);
    if (mobile) { url.searchParams.set('response_type', 'code'); url.searchParams.set('scope', 'snsapi_base'); url.hash = 'wechat_redirect'; }
    else { url.searchParams.set('login_type', 'CorpApp'); url.searchParams.set('redirect_type', 'self'); url.searchParams.set('lang', 'zh'); }
    response.cookie(cookieName, proof, { ...cookieOptions, maxAge: STATE_TTL }); response.redirect(url.href);
  });
  router.get('/auth/wecom/callback', async (request, response) => {
    try {
      const state = request.query.state, code = request.query.code, proof = cookie(request.headers.cookie, cookieName);
      if (typeof state !== 'string' || !/^[a-f0-9]{64}$/u.test(state) || typeof code !== 'string' || !code || code.length > 4096 || /[\s\u0000-\u001f]/u.test(code) || !proof || request.query.error !== undefined) throw failed();
      const row = database.prepare('DELETE FROM community_wecom_oauth_states WHERE state_hash = ? AND cookie_hash = ? AND providerissuer = ? AND expires_at > ? RETURNING *').get(hash(state), hash(proof), issuer, now()) as { intent: 'login' | 'link'; linked_user_id: string | null; linked_session_id: string | null; return_to: string } | undefined;
      if (!row) throw failed();
      const ensureLink = async () => { if (row.intent !== 'link') return; const principal = await human(request.headers.cookie), session = await identity.getRealtimeSession(request.headers.cookie); if (principal.user.id !== row.linked_user_id || session?.sessionId !== row.linked_session_id) throw failed(); };
      await ensureLink(); const profile = await application.exchange(code); await ensureLink();
      const local = catalog.database.transaction(db => {
        const existing = db.prepare('SELECT user_id FROM community_wecom_identities WHERE providerissuer = ? AND userid = ?').get(provider, profile.userid) as { user_id: string } | undefined;
        if (row.intent === 'link' && existing && existing.user_id !== row.linked_user_id) throw failed();
        const localId = row.intent === 'link' ? row.linked_user_id! : existing?.user_id ?? randomUUID();
        if (!existing && row.intent === 'login') {
          const username = `wecom_${randomBytes(12).toString('hex')}`;
          db.prepare("INSERT INTO users (id, username, display_name, avatar_url, created_at, updated_at, kind) VALUES (?, ?, ?, NULL, ?, ?, 'human')").run(localId, username, profile.name, now(), now());
          db.prepare("INSERT INTO spaces (id, type, name, owner_user_id, created_at, updated_at) VALUES (?, 'personal', ?, ?, ?, ?)").run(randomUUID(), `${profile.name}的空间`, localId, now(), now());
        }
        const other = db.prepare('SELECT userid FROM community_wecom_identities WHERE providerissuer = ? AND user_id = ?').get(provider, localId) as { userid: string } | undefined;
        if (other && other.userid !== profile.userid) throw failed();
        db.prepare('INSERT INTO community_wecom_identities VALUES (?, ?, ?, ?, ?, ?) ON CONFLICT(providerissuer, userid) DO UPDATE SET displayname=excluded.displayname, version=excluded.version, updated_at=excluded.updated_at').run(provider, profile.userid, localId, profile.name, randomBytes(24).toString('base64url'), now());
        const user = db.prepare("SELECT id, username, display_name AS displayName, avatar_url AS avatarUrl FROM users WHERE id = ? AND kind = 'human'").get(localId) as unknown as User | undefined;
        if (!user) throw failed(); return user;
      });
      cache.delete(local.id); failures.delete(local.id);
      if (row.intent === 'login') { const issued = await identity.issueSession(local, 'browser'); response.cookie(identity.cookieName, issued.cookieValue, { httpOnly: true, sameSite: 'lax', secure: callback.protocol === 'https:', path: '/', maxAge: identity.sessionTtlMs }); }
      response.clearCookie(cookieName, cookieOptions); response.redirect(returnPath(row.return_to, origin));
    } catch { response.clearCookie(cookieName, cookieOptions); response.redirect('/login?oauthError=WECOM_OAUTH_FAILED'); }
  });
  router.delete('/auth/wecom', async (request, response) => {
    const principal = await human(request.headers.cookie), session = await identity.getSession(request.headers.cookie);
    if (!session.authenticated || !(session.passwordAuthEnabled && session.authenticationMethods.password || session.gitlabOAuthEnabled && session.authenticationMethods.externalIdentities.some(value => value.provider === 'gitlab'))) throw new HttpError(409, 'WECOM_LAST_METHOD', '企业微信是当前唯一可用的登录方式，不能解除关联。');
    database.prepare('DELETE FROM community_wecom_identities WHERE providerissuer = ? AND user_id = ?').run(provider, principal.user.id); cache.delete(principal.user.id); failures.delete(principal.user.id);
    response.json(decorateSession(await identity.getSession(request.headers.cookie)));
  });
  return { router, issuer, publicEnabled: true as const, groupsForUser, decorateSession };
}
