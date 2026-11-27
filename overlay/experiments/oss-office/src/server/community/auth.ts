import { AsyncLocalStorage } from 'node:async_hooks';
import { createHash } from 'node:crypto';
import { Router, type Response } from 'express';
import { ApplicationError } from '../../../../../apps/workspace/server/src/middleware/errors.js';
import { createIdentityModule } from '../../../../../apps/workspace/server/src/modules/identity/identity.service.js';
import { createGitLabOAuthProvider } from '../../../../../apps/workspace/server/src/modules/identity/gitlab-oauth.js';
import type { GitLabOAuthProvider } from '../../../../../apps/workspace/server/src/modules/identity/identity.types.js';
import { personInBrowser } from '../../../../../apps/workspace/server/src/modules/identity/principal-category.js';
import type { ServerConfig } from '../config.js';
import { COMMUNITY_COOKIE } from '../authority.js';
import { HttpError } from '../errors.js';
import type { CommunityCatalog } from './catalog.js';

export interface AuthTestDependencies { gitlabOAuthProvider?: GitLabOAuthProvider; oauthStateSecret?: string; now?: () => number }
const NONCE_PAYLOAD = JSON.stringify({ purpose: 'community-gitlab-state', version: 1 });
function oauthFailure() { return new ApplicationError('GITLAB_OAUTH_FAILED', 400, 'GitLab sign-in was not completed. Start sign-in again.'); }
function stateHash(state: string) { return createHash('sha256').update(`community-gitlab-state\0${state}`).digest('hex'); }

export async function createCommunityAuth(catalog: CommunityCatalog, config: ServerConfig, dependencies: AuthTestDependencies = {}) {
  const now = dependencies.now ?? Date.now;
  const attempt = new AsyncLocalStorage<string>();
  if (config.gitlabOAuth) {
    let callback: URL;
    try { callback = new URL(config.gitlabOAuth.callbackUrl); }
    catch { throw new HttpError(400, 'INVALID_CONFIG', 'GITLAB_CALLBACK_URL must use this application\'s callback URL.'); }
    const loopback = ['localhost', '127.0.0.1', '[::1]'].includes(callback.hostname);
    if ((callback.protocol !== 'https:' && !(callback.protocol === 'http:' && loopback))
      || callback.origin !== new URL(config.publicOrigin).origin || callback.pathname !== '/api/auth/gitlab/callback'
      || callback.username || callback.password || callback.search || callback.hash) {
      throw new HttpError(400, 'INVALID_CONFIG', 'GITLAB_CALLBACK_URL must use this application\'s callback URL.');
    }
  }
  const configured = dependencies.gitlabOAuthProvider ?? (config.gitlabOAuth ? createGitLabOAuthProvider(config.gitlabOAuth) : null);
  const oauthStateSecret = dependencies.oauthStateSecret ?? config.gitlabOAuth?.clientSecret;
  const provider: GitLabOAuthProvider | null = configured ? {
    authorizationUrl: (input) => configured.authorizationUrl(input),
    async exchangeCode(code, verifier) {
      const hash = attempt.getStore();
      if (!hash) throw oauthFailure();
      const at = now();
      const nonce = await catalog.identityRepository.redeemSignInCode('oauth_code', hash, at);
      if (!nonce || nonce.state !== 'consumed' || nonce.expiresAt <= at || nonce.payload !== NONCE_PAYLOAD) throw oauthFailure();
      return configured.exchangeCode(code, verifier);
    },
  } : null;
  const identity = createIdentityModule({
    repository: catalog.identityRepository, cookieName: config.sessionCookieName ?? COMMUNITY_COOKIE, sessionTtlMs: config.sessionTtlMs ?? 24 * 60 * 60_000,
    now, passwordAuthEnabled: config.passwordAuthEnabled ?? true, emailAuthEnabled: false, agentCreateLimitPerHour: 0,
    gitlabOAuthProvider: provider, ...(oauthStateSecret ? { oauthStateSecret } : {}),
  });
  await identity.initialize();
  const router = Router();
  const secure = new URL(config.publicOrigin).protocol === 'https:';
  const cookieOptions = { httpOnly: true, sameSite: 'lax' as const, secure, path: '/' };
  function issue(response: Response, value: string) { response.cookie(identity.cookieName, value, { ...cookieOptions, maxAge: identity.sessionTtlMs }); }
  async function requireBrowser(cookie: string | undefined) {
    const principal = await identity.requireInteractiveSession(cookie);
    if (!personInBrowser(principal)) throw new HttpError(403, 'FORBIDDEN', 'Use an interactive human account.');
    return principal;
  }
  router.get('/session', async (request, response) => {
    const session = await identity.getSession(request.headers.cookie);
    if (session.authenticated) await requireBrowser(request.headers.cookie);
    response.json(session);
  });
  router.post('/auth/password/register', async (request, response) => {
    if (config.registrationEnabled === false) throw new HttpError(403, 'REGISTRATION_DISABLED', 'Account registration is disabled.');
    const result = await identity.registerWithPassword({ username: request.body?.username, displayName: request.body?.displayName, password: request.body?.password });
    issue(response, result.cookieValue); response.status(201).json(result.view);
  });
  router.post('/auth/password/login', async (request, response) => {
    const result = await identity.loginWithPassword({ username: request.body?.username, password: request.body?.password }, 'browser');
    issue(response, result.cookieValue); response.json(result.view);
  });
  for (const path of ['/auth/password/logout', '/auth/logout']) router.post(path, async (request, response) => {
    await identity.logout(request.headers.cookie); response.clearCookie(identity.cookieName, cookieOptions); response.status(204).end();
  });
  for (const intent of ['login', 'link'] as const) router.get(`/auth/gitlab/${intent}`, async (request, response) => {
    if (intent === 'link') await requireBrowser(request.headers.cookie);
    const result = await identity.startGitLabOAuth({ intent, returnTo: request.query.returnTo ?? '/home', cookieHeader: request.headers.cookie });
    const state = new URL(result.authorizationUrl).searchParams.get('state');
    if (!state) throw oauthFailure();
    const stored = await catalog.identityRepository.putSignInCode({
      kind: 'oauth_code', codeHash: stateHash(state), userCodeHash: null, subjectUserId: null,
      payload: NONCE_PAYLOAD, createdAt: now(), expiresAt: now() + 10 * 60_000,
    }, { expiredBefore: now(), capacity: 10_000 });
    if (stored !== 'stored') throw new HttpError(503, 'AUTH_CAPACITY', 'Sign-in is busy. Try again shortly.');
    response.cookie(identity.gitlabOAuthCookieName, result.cookieValue, { ...cookieOptions, maxAge: 10 * 60_000 });
    response.redirect(result.authorizationUrl);
  });
  router.get('/auth/gitlab/callback', async (request, response) => {
    try {
      const state = typeof request.query.state === 'string' ? request.query.state : '';
      const result = await attempt.run(stateHash(state), () => identity.finishGitLabOAuth({
        code: request.query.code, state: request.query.state, providerError: request.query.error,
        oauthCookieHeader: request.headers.cookie, sessionCookieHeader: request.headers.cookie,
      }));
      response.clearCookie(identity.gitlabOAuthCookieName, cookieOptions);
      if (result.issuedSession) issue(response, result.issuedSession.cookieValue);
      response.redirect(result.returnTo);
    } catch {
      response.clearCookie(identity.gitlabOAuthCookieName, cookieOptions);
      response.redirect('/login?oauthError=GITLAB_OAUTH_FAILED');
    }
  });
  router.delete('/auth/gitlab', async (request, response) => { await requireBrowser(request.headers.cookie); response.json(await identity.unlinkGitLab(request.headers.cookie)); });
  return { identity, router };
}
