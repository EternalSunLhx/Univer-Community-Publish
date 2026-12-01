import { createCipheriv, createDecipheriv, randomBytes } from 'node:crypto';
import { chmodSync, closeSync, constants, existsSync, fstatSync, fsyncSync, lstatSync, mkdirSync, openSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import type { DatabaseSync } from 'node:sqlite';
import type { GitLabOAuthProvider } from '../../../../../apps/workspace/server/src/modules/identity/identity.types.js';
import type { ServerConfig } from '../config.js';
import { HttpError } from '../errors.js';

const CACHE_TTL = 5 * 60_000, MAX_PAGES = 20, PAGE_SIZE = 100, MAX_JSON = 1024 * 1024;
export interface GitLabGroup { id: string; fullPath: string }
export interface GitLabGroupCredential { subject: string; accessToken: string; refreshToken: string | null; expiresAt: number }
interface CredentialRow { user_id: string; issuer: string; subject: string; encrypted: string; version: string }
interface ActiveCredential { row: CredentialRow; credential: GitLabGroupCredential }
interface Options { now?: () => number; fetcher?: typeof fetch }
class RemoteStatus extends Error { constructor(readonly status: number) { super('GitLab request rejected'); } }
function reauthorize() { return new HttpError(403, 'GITLAB_REAUTH_REQUIRED', '请重新通过 GitLab 关联并授权 read_api，以验证当前群组权限。'); }
function unavailable() { return new HttpError(502, 'GITLAB_GROUPS_UNAVAILABLE', '暂时无法验证 GitLab 群组，请稍后重试；当前请求未获得群组授权。'); }
function storageFailure() { return new HttpError(503, 'GITLAB_CREDENTIAL_STORAGE_UNAVAILABLE', 'GitLab 授权加密存储不可用；若密钥缺失，请恢复原密钥后重试。'); }
function record(value: unknown): Record<string, unknown> { if (!value || typeof value !== 'object' || Array.isArray(value)) throw unavailable(); return value as Record<string, unknown>; }
function numericId(value: unknown): string | null { return typeof value === 'number' && Number.isSafeInteger(value) && value > 0 ? String(value) : typeof value === 'string' && /^[1-9]\d{0,19}$/u.test(value) ? value : null; }
function secret(value: unknown): value is string { return typeof value === 'string' && value.length > 0 && value.length <= 8192 && !/[\s\u0000-\u001f\u007f]/u.test(value); }
function normalizeIssuer(value: string): string {
  let url: URL; try { url = new URL(value); } catch { throw storageFailure(); }
  const local = ['localhost', '127.0.0.1', '[::1]'].includes(url.hostname);
  if ((url.protocol !== 'https:' && !(local && url.protocol === 'http:')) || url.username || url.password || url.search || url.hash) throw storageFailure();
  return url.toString().replace(/\/+$/u, '');
}

/** Owned extension table only; no upstream schema version or identity records are changed. */
export class GitLabGroups {
  readonly issuer: string;
  private readonly key: Buffer;
  private readonly now: () => number;
  private readonly fetcher: typeof fetch;
  private readonly pending = new Map<string, { version: string; promise: Promise<GitLabGroup[]> }>();
  private readonly refreshing = new Map<string, Promise<ActiveCredential>>();
  private readonly cache = new Map<string, { version: string; expiresAt: number; groups: GitLabGroup[] }>();
  private readonly failures = new Map<string, { version: string; expiresAt: number; reauthorize: boolean }>();
  constructor(private readonly database: DatabaseSync, private readonly config: NonNullable<ServerConfig['gitlabOAuth']>, directory: string, options: Options = {}) {
    this.issuer = normalizeIssuer(config.issuerUrl); this.now = options.now ?? Date.now; this.fetcher = options.fetcher ?? fetch;
    database.exec(`CREATE TABLE IF NOT EXISTS community_gitlab_credentials (
      user_id TEXT PRIMARY KEY REFERENCES users(id) ON DELETE CASCADE,
      issuer TEXT NOT NULL, subject TEXT NOT NULL, encrypted TEXT NOT NULL, version TEXT NOT NULL, updated_at INTEGER NOT NULL)`);
    this.key = this.loadKey(directory);
  }
  private loadKey(directory: string): Buffer {
    try {
      const path = resolve(directory); mkdirSync(path, { recursive: true, mode: 0o700 });
      if (lstatSync(path).isSymbolicLink() || !lstatSync(path).isDirectory()) throw storageFailure();
      const filename = join(path, 'gitlab-groups.key');
      if (!existsSync(filename)) {
        if (this.database.prepare('SELECT 1 FROM community_gitlab_credentials LIMIT 1').get()) throw storageFailure();
        let descriptor: number | undefined;
        try { descriptor = openSync(filename, constants.O_WRONLY | constants.O_CREAT | constants.O_EXCL | (constants.O_NOFOLLOW ?? 0), 0o600); writeFileSync(descriptor, randomBytes(32)); fsyncSync(descriptor); }
        catch (error) { if (!existsSync(filename)) throw error; }
        finally { if (descriptor !== undefined) closeSync(descriptor); }
      }
      const info = lstatSync(filename);
      if (!info.isFile() || info.isSymbolicLink() || info.nlink !== 1 || info.size !== 32) throw storageFailure();
      if (process.platform !== 'win32') { chmodSync(path, 0o700); chmodSync(filename, 0o600); }
      const descriptor = openSync(filename, constants.O_RDONLY | (constants.O_NOFOLLOW ?? 0));
      try { const current = fstatSync(descriptor); if (!current.isFile() || current.nlink !== 1 || current.size !== 32) throw storageFailure(); return readFileSync(descriptor); }
      finally { closeSync(descriptor); }
    } catch { throw storageFailure(); }
  }
  private endpoint(path: string) { return new URL(path, `${this.issuer}/`); }
  private async json(path: string, init: RequestInit = {}, outerSignal?: AbortSignal): Promise<{ value: unknown; response: Response }> {
    try {
      const response = await this.fetcher(this.endpoint(path), { ...init, redirect: 'error', cache: 'no-store', signal: outerSignal ? AbortSignal.any([outerSignal, AbortSignal.timeout(10_000)]) : AbortSignal.timeout(10_000) });
      if (!response.ok) { await response.body?.cancel(); throw new RemoteStatus(response.status); }
      if (response.headers.get('content-type')?.split(';')[0].trim().toLowerCase() !== 'application/json' || Number(response.headers.get('content-length')) > MAX_JSON || !response.body) { await response.body?.cancel(); throw unavailable(); }
      const reader = response.body.getReader(), chunks: Uint8Array[] = []; let size = 0;
      try { while (true) { const next = await reader.read(); if (next.done) break; size += next.value.byteLength; if (size > MAX_JSON) throw unavailable(); chunks.push(next.value); } }
      finally { await reader.cancel().catch(() => {}); reader.releaseLock(); }
      return { value: JSON.parse(Buffer.concat(chunks).toString('utf8')), response };
    } catch (error) { if (error instanceof RemoteStatus) throw error; throw unavailable(); }
  }
  private bearer(accessToken: string) { return { accept: 'application/json', authorization: `Bearer ${accessToken}` }; }
  private tokens(value: unknown, subject: string): GitLabGroupCredential {
    const data = record(value);
    if (!secret(data.access_token) || data.refresh_token !== undefined && data.refresh_token !== null && !secret(data.refresh_token)
      || data.token_type !== undefined && (typeof data.token_type !== 'string' || data.token_type.toLowerCase() !== 'bearer')
      || typeof data.expires_in !== 'number' || !Number.isSafeInteger(data.expires_in) || data.expires_in < 1 || data.expires_in > 31_536_000) throw reauthorize();
    if (data.scope !== undefined && (typeof data.scope !== 'string' || !data.scope.split(/\s+/u).includes('read_api') || !data.scope.split(/\s+/u).includes('read_user'))) throw reauthorize();
    return { subject, accessToken: data.access_token, refreshToken: typeof data.refresh_token === 'string' ? data.refresh_token : null, expiresAt: this.now() + data.expires_in * 1000 };
  }
  /** PKCE/state stay owned by the existing identity module; token capture stays request-local. */
  provider(capture: (credential: GitLabGroupCredential) => void): GitLabOAuthProvider {
    return {
      authorizationUrl: input => {
        const url = this.endpoint('oauth/authorize');
        for (const [key, value] of Object.entries({ client_id: this.config.clientId, redirect_uri: this.config.callbackUrl, response_type: 'code', scope: 'read_user read_api', state: input.state, code_challenge: input.codeChallenge, code_challenge_method: 'S256' })) url.searchParams.set(key, value);
        return url.href;
      },
      exchangeCode: async (code, verifier) => {
        try {
          const exchanged = record((await this.json('oauth/token', { method: 'POST', headers: { accept: 'application/json', 'content-type': 'application/x-www-form-urlencoded' }, body: new URLSearchParams({ client_id: this.config.clientId, client_secret: this.config.clientSecret, grant_type: 'authorization_code', code, redirect_uri: this.config.callbackUrl, code_verifier: verifier }) })).value);
          const credential = this.tokens(exchanged, ''), profile = record((await this.json('api/v4/user', { headers: this.bearer(credential.accessToken) })).value), id = numericId(profile.id);
          if (!id || profile.state !== 'active' || typeof profile.username !== 'string' || !profile.username.trim() || profile.username.length > 255) throw reauthorize();
          credential.subject = `${this.issuer}#${id}`; capture(credential);
          return { subject: credential.subject, username: profile.username.trim(), displayName: typeof profile.name === 'string' && profile.name.trim() ? profile.name.trim() : profile.username.trim(), avatarUrl: typeof profile.avatar_url === 'string' ? profile.avatar_url : null };
        } catch { throw reauthorize(); }
      },
    };
  }
  private binding(userId: string): string | null {
    const row = this.database.prepare("SELECT provider_subject FROM external_identities WHERE user_id = ? AND provider = 'gitlab'").get(userId) as { provider_subject: string } | undefined;
    return row?.provider_subject ?? null;
  }
  private aad(row: Pick<CredentialRow, 'user_id' | 'issuer' | 'subject' | 'version'>) { return Buffer.from(JSON.stringify(['community-gitlab-credential-v1', row.user_id, row.issuer, row.subject, row.version])); }
  private encrypt(row: Pick<CredentialRow, 'user_id' | 'issuer' | 'subject' | 'version'>, credential: GitLabGroupCredential) {
    const iv = randomBytes(12), cipher = createCipheriv('aes-256-gcm', this.key, iv); cipher.setAAD(this.aad(row));
    const body = Buffer.concat([cipher.update(JSON.stringify(credential), 'utf8'), cipher.final()]);
    return ['v1', iv.toString('base64'), cipher.getAuthTag().toString('base64'), body.toString('base64')].join('.');
  }
  private decrypt(row: CredentialRow): GitLabGroupCredential {
    try {
      const [version, iv, tag, body, extra] = row.encrypted.split('.'); if (version !== 'v1' || extra !== undefined) throw reauthorize();
      const decipher = createDecipheriv('aes-256-gcm', this.key, Buffer.from(iv, 'base64')); decipher.setAAD(this.aad(row)); decipher.setAuthTag(Buffer.from(tag, 'base64'));
      const data = record(JSON.parse(Buffer.concat([decipher.update(Buffer.from(body, 'base64')), decipher.final()]).toString('utf8')));
      if (data.subject !== row.subject || !secret(data.accessToken) || data.refreshToken !== null && !secret(data.refreshToken) || typeof data.expiresAt !== 'number' || !Number.isSafeInteger(data.expiresAt)) throw reauthorize();
      return data as unknown as GitLabGroupCredential;
    } catch { throw reauthorize(); }
  }
  storeCredential(userId: string, credential: GitLabGroupCredential) {
    const id = credential.subject.startsWith(`${this.issuer}#`) ? numericId(credential.subject.slice(this.issuer.length + 1)) : null;
    if (!id || this.binding(userId) !== credential.subject || !secret(credential.accessToken) || credential.refreshToken !== null && !secret(credential.refreshToken) || !Number.isSafeInteger(credential.expiresAt) || credential.expiresAt <= this.now()) throw reauthorize();
    const row = { user_id: userId, issuer: this.issuer, subject: credential.subject, version: randomBytes(24).toString('base64url') };
    this.database.prepare(`INSERT INTO community_gitlab_credentials (user_id, issuer, subject, encrypted, version, updated_at) VALUES (?, ?, ?, ?, ?, ?)
      ON CONFLICT(user_id) DO UPDATE SET issuer=excluded.issuer, subject=excluded.subject, encrypted=excluded.encrypted, version=excluded.version, updated_at=excluded.updated_at`)
      .run(userId, row.issuer, row.subject, this.encrypt(row, credential), row.version, this.now());
    this.cache.delete(userId); this.failures.delete(userId);
  }
  removeUser(userId: string) { this.database.prepare('DELETE FROM community_gitlab_credentials WHERE user_id = ?').run(userId); this.cache.delete(userId); this.failures.delete(userId); }
  private current(userId: string): ActiveCredential {
    const row = this.database.prepare('SELECT user_id, issuer, subject, encrypted, version FROM community_gitlab_credentials WHERE user_id = ?').get(userId) as unknown as CredentialRow | undefined;
    if (!row || row.issuer !== this.issuer || this.binding(userId) !== row.subject) { this.cache.delete(userId); throw reauthorize(); }
    return { row, credential: this.decrypt(row) };
  }
  private assertCurrent(active: ActiveCredential) { if (this.current(active.row.user_id).row.version !== active.row.version) throw reauthorize(); }
  private async refresh(active: ActiveCredential, signal: AbortSignal): Promise<ActiveCredential> {
    const userId = active.row.user_id, existing = this.refreshing.get(userId); if (existing) return existing;
    const operation = (async () => {
      this.assertCurrent(active); if (!active.credential.refreshToken) throw reauthorize();
      try {
        const result = await this.json('oauth/token', { method: 'POST', headers: { accept: 'application/json', 'content-type': 'application/x-www-form-urlencoded' }, body: new URLSearchParams({ client_id: this.config.clientId, client_secret: this.config.clientSecret, grant_type: 'refresh_token', refresh_token: active.credential.refreshToken, redirect_uri: this.config.callbackUrl }) }, signal);
        const credential = this.tokens(result.value, active.row.subject); if (!credential.refreshToken) throw reauthorize();
        const row = { ...active.row, version: randomBytes(24).toString('base64url') };
        if (this.binding(userId) !== row.subject) throw reauthorize();
        const changed = this.database.prepare('UPDATE community_gitlab_credentials SET encrypted = ?, version = ?, updated_at = ? WHERE user_id = ? AND version = ?').run(this.encrypt(row, credential), row.version, this.now(), userId, active.row.version);
        if (!changed.changes) throw reauthorize();
        this.cache.delete(userId); return this.current(userId);
      } catch (error) {
        const current = this.current(userId); if (current.row.version !== active.row.version) return current;
        if (error instanceof RemoteStatus && [400, 401, 403].includes(error.status) || error instanceof HttpError && error.code === 'GITLAB_REAUTH_REQUIRED') { this.database.prepare('DELETE FROM community_gitlab_credentials WHERE user_id = ? AND version = ?').run(userId, active.row.version); this.cache.delete(userId); throw reauthorize(); }
        throw unavailable();
      }
    })();
    this.refreshing.set(userId, operation); try { return await operation; } finally { if (this.refreshing.get(userId) === operation) this.refreshing.delete(userId); }
  }
  async groupsForUser(userId: string): Promise<GitLabGroup[]> {
    const active = this.current(userId), cached = this.cache.get(userId);
    if (cached && cached.version === active.row.version && cached.expiresAt > this.now()) return cached.groups.map(group => ({ ...group }));
    const failure = this.failures.get(userId); if (failure && failure.version === active.row.version && failure.expiresAt > this.now()) throw failure.reauthorize ? reauthorize() : unavailable();
    const pending = this.pending.get(userId); if (pending?.version === active.row.version) return (await pending.promise).map(group => ({ ...group }));
    const entry = { version: active.row.version, promise: this.loadGroups(active) }; this.pending.set(userId, entry);
    try { const groups = await entry.promise; this.failures.delete(userId); return groups.map(group => ({ ...group })); }
    catch (error) {
      const latest = this.database.prepare('SELECT version FROM community_gitlab_credentials WHERE user_id = ?').get(userId) as { version: string } | undefined;
      if (latest?.version === active.row.version) this.failures.set(userId, { version: active.row.version, expiresAt: this.now() + 15_000, reauthorize: error instanceof HttpError && error.code === 'GITLAB_REAUTH_REQUIRED' });
      throw error;
    } finally { if (this.pending.get(userId) === entry) this.pending.delete(userId); }
  }
  private async loadGroups(initial: ActiveCredential): Promise<GitLabGroup[]> {
    const signal = AbortSignal.timeout(30_000); let active = initial;
    try {
      if (active.credential.expiresAt <= this.now() + 30_000) active = await this.refresh(active, signal);
      for (let attempt = 0; attempt < 2; attempt++) {
        try {
          this.assertCurrent(active);
          const profile = record((await this.json('api/v4/user', { headers: this.bearer(active.credential.accessToken) }, signal)).value);
          if (`${this.issuer}#${numericId(profile.id)}` !== active.row.subject || profile.state !== 'active') throw reauthorize();
          // external:true users are allowed only for the groups returned as their
          // actual memberships; no public/visible-group fallback is permitted.
          const groups = new Map<string, GitLabGroup>(), paths = new Map<string, string>();
          for (let page = 1; page <= MAX_PAGES; page++) {
            this.assertCurrent(active);
            const path = `api/v4/groups?all_available=false&per_page=${PAGE_SIZE}&page=${page}&order_by=id&sort=asc`;
            const { value, response } = await this.json(path, { headers: this.bearer(active.credential.accessToken) }, signal);
            if (!Array.isArray(value) || value.length > PAGE_SIZE) throw unavailable();
            for (const item of value) {
              const data = record(item), id = numericId(data.id), fullPath = data.full_path;
              if (!id || typeof fullPath !== 'string' || !fullPath || fullPath.length > 1024 || fullPath !== fullPath.trim() || /[\s\\?#\u0000-\u001f\u007f]/u.test(fullPath) || fullPath.split('/').some(part => !part || part === '.' || part === '..') || groups.has(id) && groups.get(id)!.fullPath !== fullPath || paths.has(fullPath) && paths.get(fullPath) !== id) throw unavailable();
              groups.set(id, { id, fullPath }); paths.set(fullPath, id);
            }
            const next = response.headers.get('x-next-page');
            if (next !== null && next !== '' && next !== String(page + 1)) throw unavailable();
            const complete = next === '' || next === null && value.length < PAGE_SIZE;
            if (complete) {
              this.assertCurrent(active); const result = [...groups.values()];
              this.cache.set(active.row.user_id, { version: active.row.version, expiresAt: Math.min(active.credential.expiresAt, this.now() + CACHE_TTL), groups: result }); return result;
            }
          }
          throw unavailable();
        } catch (error) {
          if (error instanceof RemoteStatus && error.status === 401 && attempt === 0) { active = await this.refresh(active, signal); continue; }
          if (error instanceof RemoteStatus && [401, 403].includes(error.status)) throw reauthorize();
          throw error;
        }
      }
      throw reauthorize();
    } catch (error) { this.cache.delete(initial.row.user_id); if (error instanceof HttpError) throw error; throw unavailable(); }
  }
}
