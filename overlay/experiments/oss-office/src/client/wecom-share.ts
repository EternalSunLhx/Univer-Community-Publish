import { jsonBody, requestJson } from './workspace-api.js';
import { WECOM_SDK_VERSION, WECOM_SDK_PATH, WECOM_SDK_INTEGRITY } from '../shared/wecom-sdk.js';

export { WECOM_SDK_VERSION, WECOM_SDK_PATH, WECOM_SDK_INTEGRITY } from '../shared/wecom-sdk.js';

export interface WecomShareConfig { enabled: boolean; corpId?: string }
export interface WecomSignature { timestamp: number; nonceStr: string; signature: string }
export interface WecomShareLink { title: string; link: string; desc?: string; imgUrl?: string }
export type WecomShareResult = 'shared' | 'cancelled';
export interface WecomNativeDriver { share(link: WecomShareLink): Promise<WecomShareResult> }
export type WecomNativeLoader = (corpId: string, signature: (url: string) => Promise<WecomSignature>) => Promise<WecomNativeDriver>;
export interface WecomSharing {
  configuration(): Promise<WecomShareConfig>;
  share(link: WecomShareLink): Promise<WecomShareResult>;
}

interface WecomResult { errMsg: string; errCode: number }
interface WecomSdk {
  SDK_VERSION: string;
  env: { isWeCom: boolean };
  register(options: { corpId: string; jsApiList: string[]; getConfigSignature(url: string): Promise<WecomSignature> }): void;
  checkJsApi(options: { jsApiList: string[] }): Promise<WecomResult & { checkResult: Record<string, boolean> }>;
  shareAppMessage(options: { title: string; desc: string; link: string; imgUrl: string }): Promise<WecomResult>;
}
const sdkLoads = new WeakMap<Document, Promise<WecomSdk>>();
function currentSdk(): WecomSdk | undefined {
  const sdk = (window as unknown as { ww?: WecomSdk }).ww;
  return sdk?.SDK_VERSION === WECOM_SDK_VERSION && typeof sdk.register === 'function' && typeof sdk.shareAppMessage === 'function'
    && typeof sdk.checkJsApi === 'function' ? sdk : undefined;
}
function loadSdk(): Promise<WecomSdk> {
  const existing = currentSdk(); if (existing) return Promise.resolve(existing);
  const cached = sdkLoads.get(document); if (cached) return cached;
  const target = document;
  const pending = new Promise<WecomSdk>((resolve, reject) => {
    const script = target.createElement('script'); script.src = WECOM_SDK_PATH;
    script.async = true; script.integrity = WECOM_SDK_INTEGRITY; script.crossOrigin = 'anonymous';
    script.dataset.wecomSdk = WECOM_SDK_VERSION;
    const timer = setTimeout(() => fail(), 15_000);
    const fail = () => { clearTimeout(timer); script.remove(); reject(new Error('企业微信分享组件未能加载，请重试或复制文件链接。')); };
    script.addEventListener('error', fail, { once: true });
    script.addEventListener('load', () => {
      const sdk = currentSdk(); if (!sdk) { fail(); return; }
      clearTimeout(timer); resolve(sdk);
    }, { once: true });
    target.head.append(script);
  }).catch(error => { sdkLoads.delete(target); throw error; });
  sdkLoads.set(target, pending); return pending;
}

const nativeKeyword = (error: unknown) => error && typeof error === 'object' && 'errMsg' in error
  ? String(error.errMsg).split(':').at(-1)?.trim().split(/\s/u)[0]?.toLowerCase() : undefined;

export const loadWecomNative: WecomNativeLoader = async (corpId, signature) => {
  const sdk = await loadSdk();
  if (!sdk.env?.isWeCom) throw new Error('请在企业微信客户端中打开此页面，再分享到联系人或群。');
  sdk.register({ corpId, jsApiList: ['shareAppMessage'], getConfigSignature: signature });
  const capabilities = await sdk.checkJsApi({ jsApiList: ['shareAppMessage'] });
  if (capabilities.checkResult?.shareAppMessage !== true) throw new Error('当前企业微信客户端不支持此分享方式，请更新客户端或复制文件链接。');
  return { async share(link) {
    try {
      await sdk.shareAppMessage({ title: link.title, link: link.link,
        desc: link.desc ?? '打开文件后仍需登录并具备访问权限。', imgUrl: link.imgUrl ?? new URL('/share-icon.png', location.origin).href });
      return 'shared';
    } catch (error) {
      if (nativeKeyword(error) === 'cancel') return 'cancelled';
      throw new Error('企业微信分享未完成，请重试或复制文件链接。', { cause: error });
    }
  } };
};

/** The native driver opens the client's recipient picker; this client never sends messages from the server. */
export class WecomShareClient implements WecomSharing {
  private config?: Promise<WecomShareConfig>;
  private driver?: Promise<WecomNativeDriver>;

  constructor(private readonly fetcher: typeof fetch, private readonly loadNative: WecomNativeLoader = loadWecomNative) {}

  configuration(): Promise<WecomShareConfig> {
    return this.config ??= requestJson<WecomShareConfig>('/api/integrations/wecom', { signal: AbortSignal.timeout(10_000) }, this.fetcher).catch(error => {
      this.config = undefined; throw error;
    });
  }

  async share(link: WecomShareLink): Promise<WecomShareResult> {
    const config = await this.configuration();
    if (!config.enabled) throw new Error('尚未启用企业微信分享，请复制文件链接。');
    if (!config.corpId?.trim()) throw new Error('企业微信分享配置不完整，请联系管理员。');
    if (new URL(link.link, location.href).origin !== location.origin) throw new Error('只能分享当前工作台的文件链接。');
    const driver = await (this.driver ??= this.loadNative(config.corpId, url => requestJson<WecomSignature>(
      '/api/integrations/wecom/signature', { method: 'POST', ...jsonBody({ url }), signal: AbortSignal.timeout(10_000) }, this.fetcher,
    )).catch(error => { this.driver = undefined; throw error; }));
    return driver.share(link);
  }
}
