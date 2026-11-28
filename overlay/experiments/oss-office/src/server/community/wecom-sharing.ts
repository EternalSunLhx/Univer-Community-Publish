import { createHash, randomBytes } from 'node:crypto';
import { HttpError, invalid } from '../errors.js';
import type { ServerConfig } from '../config.js';

interface Credential { value: string; expires: number }

/** Self-built WeCom applications need the enterprise config signature, not agentConfig. */
export class WecomSharing {
  private token?: Credential;
  private ticket?: Credential;
  private pending?: Promise<string>;
  constructor(private readonly config: NonNullable<ServerConfig['wecomShare']>, private readonly publicOrigin: string,
    private readonly fetcher: typeof fetch = fetch, private readonly now: () => number = Date.now) {}

  publicConfig() { return { enabled: true as const, corpId: this.config.corpId }; }

  private async request(path: string, parameters: Record<string, string>): Promise<Record<string, unknown>> {
    try {
      const url = new URL(path, 'https://qyapi.weixin.qq.com');
      for (const [key, value] of Object.entries(parameters)) url.searchParams.set(key, value);
      const response = await this.fetcher(url, { signal: AbortSignal.timeout(8000), redirect: 'error' });
      if (!response.ok) throw new Error();
      const result: unknown = await response.json();
      if (!result || typeof result !== 'object' || Array.isArray(result)) throw new Error();
      return result as Record<string, unknown>;
    } catch {
      // Fetch errors can contain credential-bearing URLs; never return or log their cause.
      throw new HttpError(502, 'WECOM_UNAVAILABLE', '暂时无法连接企业微信接口，请检查服务器网络后重试。');
    }
  }

  private credential(result: Record<string, unknown>, key: string): Credential {
    const expires = result.expires_in, value = result[key];
    if (result.errcode && result.errcode !== 0 || typeof value !== 'string' || !value || value.length > 4096
      || typeof expires !== 'number' || !Number.isFinite(expires) || expires < 60 || expires > 86400) {
      const code = Number.isSafeInteger(result.errcode) ? `（错误码 ${result.errcode}）` : '';
      throw new HttpError(502, 'WECOM_AUTH_FAILED', `企业微信鉴权失败${code}，请检查 CorpID、应用 Secret 和可信 IP。`);
    }
    return { value, expires: this.now() + Math.max(1, expires - Math.min(120, expires / 2)) * 1000 };
  }

  private async loadTicket(): Promise<string> {
    for (let attempt = 0; attempt < 2; attempt++) {
      if (!this.token || this.token.expires <= this.now()) {
        this.token = this.credential(await this.request('/cgi-bin/gettoken', { corpid: this.config.corpId, corpsecret: this.config.appSecret }), 'access_token');
      }
      const result = await this.request('/cgi-bin/get_jsapi_ticket', { access_token: this.token.value });
      if (attempt === 0 && [40001, 40014, 42001].includes(Number(result.errcode))) { this.token = undefined; continue; }
      this.ticket = this.credential(result, 'ticket'); return this.ticket.value;
    }
    throw new HttpError(502, 'WECOM_AUTH_FAILED', '企业微信接口凭据已失效，请检查应用配置后重试。');
  }

  private getTicket(): Promise<string> {
    if (this.ticket && this.ticket.expires > this.now()) return Promise.resolve(this.ticket.value);
    return this.pending ??= this.loadTicket().finally(() => { this.pending = undefined; });
  }

  async signature(value: unknown) {
    if (typeof value !== 'string' || value.length > 8192) throw invalid('A valid application page URL is required.');
    let url: URL;
    try { url = new URL(value); } catch { throw invalid('A valid application page URL is required.'); }
    if (url.origin !== this.publicOrigin || url.username || url.password
      || !['/', '/home', '/poc', '/poc/'].includes(url.pathname)) {
      throw new HttpError(403, 'WECOM_URL_REJECTED', '只能为当前工作台的同源页面生成企业微信签名。');
    }
    url.hash = '';
    const ticket = await this.getTicket(), nonceStr = randomBytes(18).toString('hex'), timestamp = Math.floor(this.now() / 1000);
    const signature = createHash('sha1').update(`jsapi_ticket=${ticket}&noncestr=${nonceStr}&timestamp=${timestamp}&url=${url.href}`).digest('hex');
    return { timestamp, nonceStr, signature };
  }
}
