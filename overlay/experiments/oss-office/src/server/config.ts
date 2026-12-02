import { resolve } from 'node:path';
import { invalid } from './errors.js';

export interface ServerConfig {
  host: string;
  port: number;
  dataDirectory: string;
  publicOrigin: string;
  staticDirectory?: string;
  passwordAuthEnabled?: boolean;
  registrationEnabled?: boolean;
  sessionTtlMs?: number;
  sessionCookieName?: string;
  identityProvider?: 'gitlab' | 'wecom';
  gitlabOAuth?: { issuerUrl: string; clientId: string; clientSecret: string; callbackUrl: string } | null;
  /** Authenticated account recovery only; never enables an inactive login provider. */
  gitlabAccountLink?: { issuerUrl: string; clientId: string; clientSecret: string; callbackUrl: string } | null;
  gitlabAccountLinkError?: string;
  wecomOAuth?: { corpId: string; agentId: string; appSecret: string; callbackUrl: string } | null;
  wecomShare?: { corpId: string; appSecret: string } | null;
}

export const MAX_UPDATE_BYTES = 2 * 1024 * 1024;
export const MAX_DOCUMENT_BYTES = 16 * 1024 * 1024;
export const MAX_ASSET_BYTES = 10 * 1024 * 1024;

export function origin(value: string): string {
  try {
    const url = new URL(value);
    if (!['http:', 'https:'].includes(url.protocol) || url.username || url.password || url.pathname !== '/' || url.search || url.hash) throw new Error();
    return url.origin;
  } catch {
    throw invalid('Configure a valid HTTP or HTTPS origin without a path or credentials.');
  }
}

export function loadServerConfig(environment = process.env): ServerConfig {
  const port = Number(environment.POC_PORT ?? '18084');
  if (!Number.isSafeInteger(port) || port < 1 || port > 65535) throw invalid('POC_PORT is invalid.');
  const publicOrigin = origin(environment.POC_PUBLIC_ORIGIN ?? `http://127.0.0.1:${port}`);
  const identityProvider = environment.OFFICE_IDENTITY_PROVIDER?.trim() || 'gitlab';
  if (identityProvider !== 'gitlab' && identityProvider !== 'wecom') throw invalid('OFFICE_IDENTITY_PROVIDER must be gitlab or wecom.');
  const clientId = environment.GITLAB_CLIENT_ID?.trim();
  const clientSecret = environment.GITLAB_CLIENT_SECRET?.trim();
  if (identityProvider === 'gitlab' && Boolean(clientId) !== Boolean(clientSecret)) throw invalid('GITLAB_CLIENT_ID and GITLAB_CLIENT_SECRET must be configured together.');
  const issuerUrl = environment.GITLAB_ISSUER_URL?.trim();
  if (identityProvider === 'gitlab' && clientId && !issuerUrl) throw invalid('GITLAB_ISSUER_URL is required when GitLab sign-in is enabled.');
  const passwordAuthEnabled = flag(environment.PASSWORD_AUTH_ENABLED, true);
  const sessionCookieName = environment.OFFICE_SESSION_COOKIE_NAME?.trim();
  if (sessionCookieName && !/^[A-Za-z][A-Za-z0-9_-]{0,63}$/u.test(sessionCookieName)) throw invalid('OFFICE_SESSION_COOKIE_NAME is invalid.');
  const wecomEnabled = flag(environment.WECOM_SHARE_ENABLED, false);
  const corpId = environment.WECOM_CORP_ID?.trim(), appSecret = environment.WECOM_APP_SECRET?.trim();
  const agentId = environment.WECOM_AGENT_ID?.trim();
  const wecomLogin = identityProvider === 'wecom';
  if ((wecomEnabled || wecomLogin) && (!corpId || !/^[A-Za-z0-9_-]{2,128}$/u.test(corpId) || !appSecret || appSecret.length > 512)) {
    throw invalid('WECOM_CORP_ID and WECOM_APP_SECRET are required for enterprise WeCom login or sharing.');
  }
  if (wecomLogin && (!agentId || !/^[1-9][0-9]{0,15}$/u.test(agentId))) throw invalid('WECOM_AGENT_ID is required for enterprise WeCom login.');
  if (!passwordAuthEnabled && !(wecomLogin ? corpId && agentId && appSecret : clientId && clientSecret)) throw invalid('Keep password sign-in enabled until the selected identity provider is configured.');
  let gitlabAccountLink: ServerConfig['gitlabAccountLink'] = null, gitlabAccountLinkError: string | undefined;
  if (wecomLogin && issuerUrl && clientId && clientSecret) {
    try {
      const issuer = new URL(origin(issuerUrl));
      const callback = new URL(environment.GITLAB_CALLBACK_URL?.trim() || `${publicOrigin}/api/auth/gitlab/callback`);
      const local = (url: URL) => ['localhost', '127.0.0.1', '[::1]'].includes(url.hostname);
      if (issuer.protocol !== 'https:' && !(issuer.protocol === 'http:' && local(issuer))) throw new Error();
      if (callback.origin !== publicOrigin || callback.pathname !== '/api/auth/gitlab/callback' || callback.username || callback.password || callback.search || callback.hash
        || callback.protocol !== 'https:' && !(callback.protocol === 'http:' && local(callback))) throw new Error();
      gitlabAccountLink = { issuerUrl: issuer.origin, clientId, clientSecret, callbackUrl: callback.href };
    } catch {
      // An obsolete secondary callback must not take the active WeCom login offline.
      gitlabAccountLinkError = '原 GitLab 配置不可用于账号关联：请检查 HTTPS 地址，并将 GITLAB_CALLBACK_URL 与当前 OfficeLab 入口保持一致，路径为 /api/auth/gitlab/callback。';
    }
  }
  return {
    host: environment.POC_HOST ?? '127.0.0.1', port,
    dataDirectory: resolve(environment.POC_DATA_DIR ?? '.data/oss-community'), publicOrigin,
    identityProvider, passwordAuthEnabled, registrationEnabled: flag(environment.REGISTRATION_ENABLED, true),
    wecomShare: wecomEnabled ? { corpId: corpId!, appSecret: appSecret! } : null,
    ...(sessionCookieName ? { sessionCookieName } : {}),
    gitlabOAuth: identityProvider === 'gitlab' && clientId && clientSecret ? {
      issuerUrl: origin(issuerUrl!),
      clientId, clientSecret, callbackUrl: environment.GITLAB_CALLBACK_URL?.trim() || `${publicOrigin}/api/auth/gitlab/callback`,
    } : null,
    gitlabAccountLink, ...(gitlabAccountLinkError ? { gitlabAccountLinkError } : {}),
    wecomOAuth: wecomLogin ? {
      corpId: corpId!, agentId: agentId!, appSecret: appSecret!,
      callbackUrl: environment.WECOM_CALLBACK_URL?.trim() || `${publicOrigin}/api/auth/wecom/callback`,
    } : null,
    ...(environment.POC_PUBLIC_DIRECTORY ? { staticDirectory: resolve(environment.POC_PUBLIC_DIRECTORY) } : {}),
  };
}

function flag(value: string | undefined, fallback: boolean): boolean {
  if (value === undefined || value === '') return fallback;
  if (value === 'true') return true;
  if (value === 'false') return false;
  throw invalid('Boolean configuration values must be true or false.');
}
