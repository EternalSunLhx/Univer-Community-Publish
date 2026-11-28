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
  gitlabOAuth?: { issuerUrl: string; clientId: string; clientSecret: string; callbackUrl: string } | null;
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
  const clientId = environment.GITLAB_CLIENT_ID?.trim();
  const clientSecret = environment.GITLAB_CLIENT_SECRET?.trim();
  if (Boolean(clientId) !== Boolean(clientSecret)) throw invalid('GITLAB_CLIENT_ID and GITLAB_CLIENT_SECRET must be configured together.');
  const issuerUrl = environment.GITLAB_ISSUER_URL?.trim();
  if (clientId && !issuerUrl) throw invalid('GITLAB_ISSUER_URL is required when GitLab sign-in is enabled.');
  const passwordAuthEnabled = flag(environment.PASSWORD_AUTH_ENABLED, true);
  const sessionCookieName = environment.OFFICE_SESSION_COOKIE_NAME?.trim();
  if (sessionCookieName && !/^[A-Za-z][A-Za-z0-9_-]{0,63}$/u.test(sessionCookieName)) throw invalid('OFFICE_SESSION_COOKIE_NAME is invalid.');
  if (!passwordAuthEnabled && !clientId) throw invalid('Keep password sign-in enabled until GitLab is configured.');
  const wecomEnabled = flag(environment.WECOM_SHARE_ENABLED, false);
  const corpId = environment.WECOM_CORP_ID?.trim(), appSecret = environment.WECOM_APP_SECRET?.trim();
  if (wecomEnabled && (!corpId || !/^[A-Za-z0-9_-]{2,128}$/u.test(corpId) || !appSecret || appSecret.length > 512)) {
    throw invalid('WECOM_CORP_ID and WECOM_APP_SECRET are required when WECOM_SHARE_ENABLED=true.');
  }
  return {
    host: environment.POC_HOST ?? '127.0.0.1', port,
    dataDirectory: resolve(environment.POC_DATA_DIR ?? '.data/oss-community'), publicOrigin,
    passwordAuthEnabled, registrationEnabled: flag(environment.REGISTRATION_ENABLED, true),
    wecomShare: wecomEnabled ? { corpId: corpId!, appSecret: appSecret! } : null,
    ...(sessionCookieName ? { sessionCookieName } : {}),
    gitlabOAuth: clientId && clientSecret ? {
      issuerUrl: origin(issuerUrl!),
      clientId, clientSecret, callbackUrl: environment.GITLAB_CALLBACK_URL?.trim() || `${publicOrigin}/api/auth/gitlab/callback`,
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
