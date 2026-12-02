import { createHash, randomBytes } from 'node:crypto';
import { Router, type Request } from 'express';
import type { IdentityModule } from '../../../../../apps/workspace/server/src/modules/identity/identity.service.js';
import type { GitLabOAuthProvider, User } from '../../../../../apps/workspace/server/src/modules/identity/identity.types.js';
import { personInBrowser } from '../../../../../apps/workspace/server/src/modules/identity/principal-category.js';
import type { ServerConfig } from '../config.js';
import { HttpError } from '../errors.js';
import type { CommunityCatalog } from './catalog.js';

type GitLabConfig = NonNullable<ServerConfig['gitlabOAuth']>;
type Configuration = ServerConfig & { gitlabAccountLink?: GitLabConfig | null };
type Options = { catalog: CommunityCatalog; identity: IdentityModule; config: Configuration; now?: () => number; gitlabFetch?: typeof fetch; provider?: GitLabOAuthProvider };
type Binding = { userid: string; user_id: string; providerissuer: string; version: string };
type Actor = { user: User; sessionId: string; expiresAt: number; binding: Binding };
type State = { source_user_id: string; source_session_id: string; source_wecom_userid: string; source_wecom_version: string; verifier: string; expires_at: number };
type Review = { id: string; source_user_id: string; source_session_id: string; source_wecom_userid: string; source_wecom_version: string; target_user_id: string; gitlab_subject: string; gitlab_issuer: string; expires_at: number };
const STATE_TTL = 10 * 60_000, REVIEW_TTL = 5 * 60_000, ID = /^[A-Za-z0-9_-]{43}$/u;
function failure(code = 'ACCOUNT_MIGRATION_FAILED', message = '账号迁移验证未完成，请重新验证原 GitLab 账号。', status = 409) { return new HttpError(status, code, message); }
function hash(value: string) { return createHash('sha256').update(`office-account-migration-v1\0${value}`).digest('hex'); }
function numeric(value: unknown) { return typeof value === 'number' && Number.isSafeInteger(value) && value > 0 ? String(value) : typeof value === 'string' && /^[1-9]\d{0,19}$/u.test(value) ? value : null; }
function normalizeIssuer(value: string) {
  let url: URL; try { url = new URL(value); } catch { throw failure('INVALID_CONFIG'); }
  if (url.username || url.password || url.search || url.hash || url.protocol !== 'https:' && !(url.protocol === 'http:' && ['127.0.0.1', 'localhost', '[::1]'].includes(url.hostname))) throw failure('INVALID_CONFIG');
  return url.toString().replace(/\/+$/u, '');
}
function record(value: unknown) { if (!value || typeof value !== 'object' || Array.isArray(value)) throw failure(); return value as Record<string, unknown>; }
function proofCookie(header: string | undefined, name: string) {
  if (!header || header.length > 16_384) return null;
  const values = header.split(';').map(value => value.trim()).filter(value => value.startsWith(`${name}=`));
  const proof = values.length === 1 ? values[0].slice(name.length + 1) : ''; return ID.test(proof) ? proof : null;
}
function providerFor(config: GitLabConfig, fetcher: typeof fetch): GitLabOAuthProvider {
  const issuer = normalizeIssuer(config.issuerUrl), endpoint = (path: string) => new URL(path, `${issuer}/`);
  const json = async (path: string, init: RequestInit) => {
    try {
      const response = await fetcher(endpoint(path), { ...init, redirect: 'error', cache: 'no-store', signal: AbortSignal.timeout(10_000) });
      if (!response.ok || !response.body || Number(response.headers.get('content-length')) > 1024 * 1024 || response.headers.get('content-type')?.split(';')[0].trim().toLowerCase() !== 'application/json') { await response.body?.cancel(); throw failure(); }
      const reader = response.body.getReader(), chunks: Uint8Array[] = []; let size = 0;
      try { while (true) { const item = await reader.read(); if (item.done) break; size += item.value.byteLength; if (size > 1024 * 1024) throw failure(); chunks.push(item.value); } }
      finally { await reader.cancel().catch(() => {}); reader.releaseLock(); }
      return record(JSON.parse(Buffer.concat(chunks).toString('utf8')));
    } catch { throw failure('MIGRATION_PROVIDER_UNAVAILABLE', '暂时无法验证原 GitLab 账号，请检查旧 GitLab 配置或稍后重试。', 502); }
  };
  return {
    authorizationUrl(input) { const url = endpoint('oauth/authorize'); for (const [key, value] of Object.entries({ client_id: config.clientId, redirect_uri: config.callbackUrl, response_type: 'code', scope: 'read_user', state: input.state, code_challenge: input.codeChallenge, code_challenge_method: 'S256' })) url.searchParams.set(key, value); return url.href; },
    async exchangeCode(code, verifier) {
      const token = await json('oauth/token', { method: 'POST', headers: { accept: 'application/json', 'content-type': 'application/x-www-form-urlencoded' }, body: new URLSearchParams({ client_id: config.clientId, client_secret: config.clientSecret, grant_type: 'authorization_code', code, code_verifier: verifier, redirect_uri: config.callbackUrl }) });
      if (typeof token.access_token !== 'string' || !token.access_token || token.access_token.length > 8192 || /[\s\u0000-\u001f]/u.test(token.access_token)) throw failure();
      const profile = await json('api/v4/user', { headers: { accept: 'application/json', authorization: `Bearer ${token.access_token}` } }), id = numeric(profile.id);
      if (!id || profile.state !== 'active' || typeof profile.username !== 'string' || !profile.username.trim()) throw failure();
      return { subject: `${issuer}#${id}`, username: profile.username, displayName: typeof profile.name === 'string' ? profile.name : profile.username, avatarUrl: null };
    },
  };
}

/** Transfer a proven external login from an empty account; never merge or delete business data. */
export function createAccountMigration(options: Options) {
  const { catalog, identity, config } = options, database = catalog.database.connection, now = options.now ?? Date.now;
  const configured = config.gitlabAccountLink, publicEnabled = config.identityProvider === 'wecom' && Boolean(configured && config.wecomOAuth);
  const issuer = configured ? normalizeIssuer(configured.issuerUrl) : '', wecomProvider = `wecom:${config.wecomOAuth?.corpId ?? ''}`;
  if (configured) { const callback = new URL(configured.callbackUrl); if (callback.origin !== new URL(config.publicOrigin).origin || callback.pathname !== '/api/auth/gitlab/callback' || callback.username || callback.password || callback.search || callback.hash || callback.protocol !== 'https:' && !(callback.protocol === 'http:' && ['127.0.0.1', 'localhost', '[::1]'].includes(callback.hostname))) throw failure('INVALID_CONFIG'); }
  const provider = configured ? options.provider ?? providerFor(configured, options.gitlabFetch ?? fetch) : null;
  const cookieName = `${identity.cookieName}_account_migration`, cookieOptions = { httpOnly: true, sameSite: 'lax' as const, secure: new URL(config.publicOrigin).protocol === 'https:', path: '/api/auth' };
  database.exec(`CREATE TABLE IF NOT EXISTS community_account_migrations (
    source_user_id TEXT PRIMARY KEY REFERENCES users(id), target_user_id TEXT NOT NULL REFERENCES users(id), created_at INTEGER NOT NULL,
    gitlab_issuer TEXT NOT NULL, gitlab_subject TEXT NOT NULL, wecom_provider TEXT NOT NULL, wecom_userid TEXT NOT NULL, review_id TEXT NOT NULL UNIQUE);
    CREATE TABLE IF NOT EXISTS community_account_migration_states (
    state_hash TEXT PRIMARY KEY, cookie_hash TEXT NOT NULL, issuer TEXT NOT NULL, source_user_id TEXT NOT NULL, source_session_id TEXT NOT NULL,
    source_wecom_userid TEXT NOT NULL, source_wecom_version TEXT NOT NULL, verifier TEXT NOT NULL, expires_at INTEGER NOT NULL);
    CREATE TABLE IF NOT EXISTS community_account_migration_reviews (
    id TEXT PRIMARY KEY, source_user_id TEXT NOT NULL, source_session_id TEXT NOT NULL, source_wecom_userid TEXT NOT NULL,
    source_wecom_version TEXT NOT NULL, target_user_id TEXT NOT NULL, gitlab_subject TEXT NOT NULL, gitlab_issuer TEXT NOT NULL, expires_at INTEGER NOT NULL);
    CREATE TABLE IF NOT EXISTS community_account_migration_errors (
    source_session_id TEXT PRIMARY KEY, source_user_id TEXT NOT NULL, code TEXT NOT NULL, message TEXT NOT NULL, expires_at INTEGER NOT NULL)`);
  const retired = (userId: string) => Boolean(database.prepare('SELECT 1 FROM community_account_migrations WHERE source_user_id=?').get(userId));
  const tableExists = (table: string) => Boolean(database.prepare("SELECT 1 FROM sqlite_master WHERE type='table' AND name=?").get(table));
  const user = (id: string) => database.prepare("SELECT id, username, display_name AS displayName, avatar_url AS avatarUrl FROM users WHERE id=? AND kind='human'").get(id) as unknown as User | undefined;
  function binding(userId: string) { return database.prepare('SELECT userid, user_id, providerissuer, version FROM community_wecom_identities WHERE providerissuer=? AND user_id=?').get(wecomProvider, userId) as unknown as Binding | undefined; }
  async function actor(header: string | undefined): Promise<Actor> {
    const principal = await identity.requireInteractiveSession(header), session = await identity.getRealtimeSession(header);
    if (!personInBrowser(principal) || !session || session.user.id !== principal.user.id || retired(principal.user.id)) throw failure('MIGRATION_ACCOUNT_UNAVAILABLE', '当前账号或会话已变化，请重新登录。', 403);
    const current = publicEnabled && tableExists('community_wecom_identities') ? binding(principal.user.id) : null;
    if (!current) throw failure('MIGRATION_WECHAT_REQUIRED', '请在当前企业微信新账号中发起原 GitLab 账号迁移。', 403);
    return { user: principal.user, sessionId: session.sessionId, expiresAt: session.expiresAt, binding: current };
  }
  function assertActor(current: Actor, expected: Pick<Review, 'source_user_id' | 'source_session_id' | 'source_wecom_userid' | 'source_wecom_version'>) {
    const session = database.prepare("SELECT 1 FROM login_sessions WHERE id=? AND user_id=? AND expires_at>? AND write_source='browser'").get(current.sessionId, current.user.id, now()), bound = binding(current.user.id);
    if (!session || current.user.id !== expected.source_user_id || current.sessionId !== expected.source_session_id || bound?.userid !== expected.source_wecom_userid || bound.version !== expected.source_wecom_version || retired(current.user.id)) throw failure('MIGRATION_CONTEXT_CHANGED', '当前账号关联或登录会话已变化，请重新验证原 GitLab 账号。');
  }
  function target(review: Review): User {
    if (review.gitlab_issuer !== issuer || !review.gitlab_subject.startsWith(`${issuer}#`) || !numeric(review.gitlab_subject.slice(issuer.length + 1))) throw failure();
    const linked = database.prepare("SELECT user_id FROM external_identities WHERE provider='gitlab' AND provider_subject=?").get(review.gitlab_subject) as { user_id: string } | undefined;
    const found = linked && user(linked.user_id); if (!found || found.id !== review.target_user_id || retired(found.id)) throw failure('MIGRATION_TARGET_CHANGED', '原 GitLab 账号关联已变化或已停用，请重新验证。');
    return found;
  }
  function sourceBlockers(current: Actor): string[] {
    const id = current.user.id, reasons = new Set<string>(), check = (sql: string, parameters: string[], message: string) => { if (database.prepare(sql).get(...parameters)) reasons.add(message); };
    const personal = database.prepare("SELECT COUNT(*) AS count FROM spaces WHERE owner_user_id=? AND type='personal'").get(id)!;
    if (Number(personal.count) !== 1) reasons.add('当前账号的个人空间状态异常，暂不支持自动迁移。');
    check("SELECT 1 FROM spaces WHERE owner_user_id=? AND type<>'personal' LIMIT 1", [id], '当前账号拥有团队空间。');
    check('SELECT 1 FROM nodes WHERE created_by=? OR space_id IN (SELECT id FROM spaces WHERE owner_user_id=?) LIMIT 1', [id, id], '当前账号已有文件、文件夹或回收站内容。');
    check('SELECT 1 FROM users WHERE id=? AND email IS NOT NULL LIMIT 1', [id], '当前账号还关联了其他邮箱身份。');
    check('SELECT 1 FROM community_wecom_identities WHERE user_id=? AND NOT(providerissuer=? AND userid=?) LIMIT 1', [id, wecomProvider, current.binding.userid], '当前账号还关联了其他企业微信身份。');
    check("SELECT 1 FROM login_sessions WHERE user_id=? AND (write_source IS NOT 'browser' OR issued_for_pat_id IS NOT NULL OR issued_for_grant_id IS NOT NULL) LIMIT 1", [id], '当前账号存在自动化登录或访问凭据。');
    check("SELECT 1 FROM operations WHERE actor_user_id=? AND state='pending' LIMIT 1", [id], '当前账号有尚未完成的文件操作。');
    check("SELECT 1 FROM blob_upload_sessions WHERE state IN ('waiting_for_upload','uploaded','verifying') AND (actor_user_id=? OR target_space_id IN (SELECT id FROM spaces WHERE owner_user_id=?)) LIMIT 1", [id, id], '当前账号有正在进行的上传。');
    for (const table of ['html_view_drafts', 'skill_drafts']) check(`SELECT 1 FROM ${table} WHERE state IN ('receiving','pending') AND (author_user_id=? OR space_id IN (SELECT id FROM spaces WHERE owner_user_id=?)) LIMIT 1`, [id, id], '当前账号有尚未处理的草稿。');
    const exempt = new Set(['users', 'spaces', 'login_sessions', 'community_wecom_identities', 'sign_in_codes', 'community_wecom_oauth_states', 'recent_resources', 'space_pins', 'space_stars', 'community_document_share_opened', 'operations', 'blob_upload_sessions', 'html_view_drafts', 'skill_drafts', 'community_account_migrations', 'community_account_migration_states', 'community_account_migration_reviews', 'community_account_migration_errors']);
    const names: Record<string, string> = { password_credentials: '当前账号已有密码登录凭据。', external_identities: '当前账号还关联了其他第三方登录身份。', community_gitlab_credentials: '当前账号还保存了 GitLab 授权。', personal_access_tokens: '当前账号已有个人访问令牌。', oauth_grants: '当前账号已有自动化授权。', space_members: '当前账号已加入团队或管理成员。', node_grants: '当前账号仍有文件授权记录。', community_document_share_users: '当前账号已被指定为文件分享接收人。', community_document_share_policies: '当前账号已有文件分享设置。', content_permission_collaborators: '当前账号已有内容协作授权。', agents: '当前账号已有代理或代理认领记录。' };
    const tables = database.prepare("SELECT name FROM sqlite_master WHERE type='table' AND name NOT LIKE 'sqlite_%'").all() as { name: string }[];
    for (const item of tables) {
      if (exempt.has(item.name)) continue;
      if (!/^[A-Za-z_][A-Za-z0-9_]*$/u.test(item.name)) { reasons.add('数据库中存在暂不支持自动迁移的业务记录。'); continue; }
      const keys = database.prepare(`PRAGMA foreign_key_list("${item.name}")`).all() as Array<{ table: string; from: string }>;
      for (const key of keys) if (key.table === 'users') {
        if (!/^[A-Za-z_][A-Za-z0-9_]*$/u.test(key.from)) throw failure();
        check(`SELECT 1 FROM "${item.name}" WHERE "${key.from}"=? LIMIT 1`, [id], names[item.name] ?? '当前账号仍有关联的协作、授权或业务记录。');
      }
    }
    return [...reasons];
  }
  function reviewData(current: Actor, review: Review) {
    assertActor(current, review); const destination = target(review), same = destination.id === current.user.id;
    const sourceReasons = sourceBlockers(current), blockers = same ? [] : [...sourceReasons], bound = binding(destination.id);
    if (!same && bound && bound.userid !== review.source_wecom_userid) blockers.push('原 GitLab 账号已关联另一个企业微信身份，不能覆盖。');
    return { id: review.id, source: { id: current.user.id, username: current.user.username, displayName: current.user.displayName }, target: { id: destination.id, username: destination.username, displayName: destination.displayName }, sourceEmpty: sourceReasons.length === 0, blockers, expiresAt: review.expires_at, ...(same ? { alreadyLinked: true as const } : {}) };
  }
  function purge() { for (const table of ['community_account_migration_states', 'community_account_migration_reviews', 'community_account_migration_errors']) database.prepare(`DELETE FROM ${table} WHERE expires_at<=?`).run(now()); }
  function saveError(current: Actor, code: string, message: string) { database.prepare('INSERT INTO community_account_migration_errors VALUES (?, ?, ?, ?, ?) ON CONFLICT(source_session_id) DO UPDATE SET code=excluded.code,message=excluded.message,expires_at=excluded.expires_at').run(current.sessionId, current.user.id, code, message, now() + REVIEW_TTL); }
  const router = Router();
  router.get('/auth/account-migration', async (request, response) => {
    if (!publicEnabled) { await identity.requireInteractiveSession(request.headers.cookie); response.json({ enabled: false, status: 'idle' }); return; }
    const current = await actor(request.headers.cookie);
    const review = database.prepare('SELECT * FROM community_account_migration_reviews WHERE source_session_id=? AND source_user_id=? ORDER BY expires_at DESC LIMIT 1').get(current.sessionId, current.user.id) as unknown as Review | undefined;
    if (review && review.expires_at > now()) { try { const value = reviewData(current, review); response.json({ enabled: true, status: value.blockers.length ? 'blocked' : 'review', review: value }); } catch { response.json({ enabled: true, status: 'blocked', error: { code: 'MIGRATION_CONTEXT_CHANGED', message: '账号关联信息已变化，请重新验证原 GitLab 账号。' } }); } return; }
    const error = database.prepare('SELECT code,message FROM community_account_migration_errors WHERE source_session_id=? AND source_user_id=? AND expires_at>?').get(current.sessionId, current.user.id, now());
    response.json({ enabled: true, status: error ? 'blocked' : 'idle', ...(error ? { error } : review ? { error: { code: 'MIGRATION_REVIEW_EXPIRED', message: '迁移确认已过期，请重新验证原 GitLab 账号。' } } : {}) });
  });
  router.get('/auth/account-migration/gitlab/start', async (request, response) => {
    if (!publicEnabled || !provider) throw failure('MIGRATION_DISABLED', '尚未配置原 GitLab 账号验证。', 403);
    const current = await actor(request.headers.cookie), state = randomBytes(32).toString('hex'), proof = randomBytes(32).toString('base64url'), verifier = randomBytes(32).toString('base64url'); purge();
    database.prepare('DELETE FROM community_account_migration_states WHERE source_session_id=?').run(current.sessionId); database.prepare('DELETE FROM community_account_migration_reviews WHERE source_session_id=?').run(current.sessionId); database.prepare('DELETE FROM community_account_migration_errors WHERE source_session_id=?').run(current.sessionId);
    if (Number(database.prepare('SELECT COUNT(*) AS count FROM community_account_migration_states').get()!.count) >= 1000) throw failure('AUTH_CAPACITY', '验证请求较多，请稍后重试。', 503);
    database.prepare('INSERT INTO community_account_migration_states VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)').run(hash(state), hash(proof), issuer, current.user.id, current.sessionId, current.binding.userid, current.binding.version, verifier, Math.min(current.expiresAt, now() + STATE_TTL));
    response.cookie(cookieName, proof, { ...cookieOptions, maxAge: STATE_TTL }); response.redirect(provider.authorizationUrl({ state, codeChallenge: createHash('sha256').update(verifier).digest('base64url') }));
  });
  router.get('/auth/gitlab/callback', async (request, response, next) => {
    const proof = proofCookie(request.headers.cookie, cookieName); if (!publicEnabled || !provider || !proof) { next(); return; }
    let current: Actor | undefined;
    try {
      current = await actor(request.headers.cookie); const state = request.query.state, code = request.query.code;
      if (typeof state !== 'string' || !/^[a-f0-9]{64}$/u.test(state) || typeof code !== 'string' || !code || code.length > 4096 || /[\s\u0000-\u001f]/u.test(code) || request.query.error !== undefined) throw failure();
      const stored = database.prepare('DELETE FROM community_account_migration_states WHERE state_hash=? AND cookie_hash=? AND issuer=? AND source_user_id=? AND source_session_id=? AND expires_at>? RETURNING *').get(hash(state), hash(proof), issuer, current.user.id, current.sessionId, now()) as unknown as State | undefined;
      if (!stored) throw failure(); assertActor(current, stored);
      const external = await provider.exchangeCode(code, stored.verifier); assertActor(current, stored);
      if (!external.subject.startsWith(`${issuer}#`) || !numeric(external.subject.slice(issuer.length + 1))) throw failure();
      const linked = database.prepare("SELECT user_id FROM external_identities WHERE provider='gitlab' AND provider_subject=?").get(external.subject) as { user_id: string } | undefined;
      if (!linked || !user(linked.user_id) || retired(linked.user_id)) throw failure('MIGRATION_TARGET_NOT_FOUND', '此 GitLab 身份尚未关联可用的原 OfficeLab 账号，请确认使用原 GitLab 账号。');
      const review: Review = { id: randomBytes(32).toString('base64url'), source_user_id: current.user.id, source_session_id: current.sessionId, source_wecom_userid: current.binding.userid, source_wecom_version: current.binding.version, target_user_id: linked.user_id, gitlab_subject: external.subject, gitlab_issuer: issuer, expires_at: Math.min(current.expiresAt, now() + REVIEW_TTL) };
      database.prepare('DELETE FROM community_account_migration_reviews WHERE source_session_id=?').run(current.sessionId);
      database.prepare('INSERT INTO community_account_migration_reviews VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)').run(review.id, review.source_user_id, review.source_session_id, review.source_wecom_userid, review.source_wecom_version, review.target_user_id, review.gitlab_subject, review.gitlab_issuer, review.expires_at);
      database.prepare('DELETE FROM community_account_migration_errors WHERE source_session_id=?').run(current.sessionId);
      response.clearCookie(cookieName, cookieOptions); response.redirect('/home?accountMigration=review');
    } catch (error) {
      if (current) { const safe = error instanceof HttpError && ['MIGRATION_TARGET_NOT_FOUND', 'MIGRATION_PROVIDER_UNAVAILABLE', 'MIGRATION_CONTEXT_CHANGED'].includes(error.code); saveError(current, safe ? error.code : 'ACCOUNT_MIGRATION_FAILED', safe ? error.message : '账号迁移验证未完成，请重新验证原 GitLab 账号。'); }
      response.clearCookie(cookieName, cookieOptions); response.redirect('/home?accountMigration=failed');
    }
  });
  router.post('/auth/account-migration/confirm', async (request: Request, response) => {
    if (!publicEnabled) throw failure('MIGRATION_DISABLED', '尚未启用账号迁移。', 403);
    if (request.get('origin') !== new URL(config.publicOrigin).origin) throw failure('ORIGIN_REJECTED', '请从当前 OfficeLab 页面确认迁移。', 403);
    const input = record(request.body); if (Object.keys(input).length !== 1 || typeof input.reviewId !== 'string' || !ID.test(input.reviewId)) throw failure('INVALID_INPUT', '迁移确认信息不正确。', 400);
    const current = await actor(request.headers.cookie); let prepared: Awaited<ReturnType<typeof identity.issueSession>> | undefined, preparedSession: string | undefined;
    try {
      const result = await catalog.mutations.run(async () => {
        const review = database.prepare('SELECT * FROM community_account_migration_reviews WHERE id=? AND source_user_id=? AND source_session_id=? AND expires_at>?').get(String(input.reviewId), current.user.id, current.sessionId, now()) as unknown as Review | undefined;
        if (!review) throw failure('MIGRATION_REVIEW_EXPIRED', '迁移确认已过期或已使用，请重新验证。');
        const value = reviewData(current, review), destination = target(review);
        if (value.alreadyLinked) { database.prepare('DELETE FROM community_account_migration_reviews WHERE id=?').run(review.id); return { migrated: false as const, alreadyLinked: true as const, user: destination }; }
        if (value.blockers.length) throw failure('MIGRATION_BLOCKED', value.blockers.join(' '));
        prepared = await identity.issueSession(destination, 'browser');
        const session = await identity.getRealtimeSession(`${identity.cookieName}=${prepared.cookieValue}`); if (!session || session.user.id !== destination.id) throw failure(); preparedSession = session.sessionId;
        catalog.database.transaction(db => {
          const liveReview = db.prepare('SELECT * FROM community_account_migration_reviews WHERE id=? AND source_user_id=? AND source_session_id=? AND expires_at>?').get(review.id, current.user.id, current.sessionId, now()) as unknown as Review | undefined;
          if (!liveReview) throw failure('MIGRATION_REVIEW_EXPIRED', '迁移确认已过期或已使用，请重新验证。');
          const latest = reviewData(current, liveReview); if (latest.blockers.length || latest.alreadyLinked) throw failure('MIGRATION_BLOCKED', latest.blockers.join(' ') || '账号关联已变化，请重新验证。');
          const moved = db.prepare('UPDATE community_wecom_identities SET user_id=?, version=?, updated_at=? WHERE providerissuer=? AND userid=? AND user_id=? AND version=?').run(destination.id, randomBytes(24).toString('base64url'), now(), wecomProvider, liveReview.source_wecom_userid, current.user.id, liveReview.source_wecom_version);
          if (Number(moved.changes) !== 1) throw failure('MIGRATION_CONTEXT_CHANGED', '企业微信关联已变化，请重新验证。');
          db.prepare('INSERT INTO community_account_migrations VALUES (?, ?, ?, ?, ?, ?, ?, ?)').run(current.user.id, destination.id, now(), issuer, review.gitlab_subject, wecomProvider, review.source_wecom_userid, review.id);
          db.prepare('DELETE FROM login_sessions WHERE user_id=?').run(current.user.id); db.prepare('DELETE FROM sign_in_codes WHERE subject_user_id=?').run(current.user.id);
          if (tableExists('community_wecom_oauth_states')) db.prepare('DELETE FROM community_wecom_oauth_states WHERE linked_user_id=?').run(current.user.id);
          for (const table of ['community_account_migration_states', 'community_account_migration_reviews', 'community_account_migration_errors']) db.prepare(`DELETE FROM ${table} WHERE source_user_id=?`).run(current.user.id);
        });
        return { migrated: true as const, user: destination };
      });
      if (result.migrated && prepared) response.cookie(identity.cookieName, prepared.cookieValue, { httpOnly: true, sameSite: 'lax', secure: cookieOptions.secure, path: '/', maxAge: identity.sessionTtlMs });
      response.json(result);
    } catch (error) {
      if (prepared) try { await identity.logout(`${identity.cookieName}=${prepared.cookieValue}`); } catch { if (preparedSession) database.prepare('DELETE FROM login_sessions WHERE id=?').run(preparedSession); }
      throw error;
    }
  });
  return { router, publicEnabled, retired };
}
