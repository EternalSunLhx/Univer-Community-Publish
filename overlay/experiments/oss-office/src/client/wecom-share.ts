import { WorkspaceError, jsonBody, requestJson } from './workspace-api.js';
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
  register(options: { corpId: string; jsApiList: string[]; getConfigSignature(url: string): Promise<WecomSignature>;
    onConfigFail(error: unknown): void; onConfigSuccess(): void }): void;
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

type WecomStage = '请求页面签名' | '页面鉴权' | '接口检测' | '转发';
class WecomShareError extends Error {}

/** SDK rejections are ordinary objects. Display only known reasons and numeric codes, never raw credential-bearing payloads. */
export function wecomFailure(stage: WecomStage, error: unknown): Error {
  if (error instanceof WecomShareError) return error;
  const value = error && typeof error === 'object' ? error as Record<string, unknown> : {};
  const raw = [value.errMsg, value.err_msg, value.message, typeof error === 'string' ? error : undefined]
    .find((item): item is string => typeof item === 'string')?.slice(0, 4096)
    .replace(/\bhttps?:\/\/\S+/giu, '[URL]').replace(/_/gu, ' ') ?? '';
  const numeric = [value.errCode, value.errcode].map(item => typeof item === 'string' && /^-?\d{1,10}$/u.test(item) ? Number(item) : item)
    .find((item): item is number => typeof item === 'number' && Number.isSafeInteger(item));
  const serverCode = error instanceof WorkspaceError ? /错误码 (\d{1,10})/u.exec(error.message)?.[1] : undefined;
  const code = numeric ?? (serverCode === undefined ? undefined : Number(serverCode));
  const protocol = error instanceof WorkspaceError ? `，HTTP ${error.status}` : '';
  let reason: string;
  if (error instanceof WorkspaceError && ['WECOM_URL_REJECTED', 'ORIGIN_REJECTED'].includes(error.code)) {
    reason = '当前页面地址与 POC_PUBLIC_ORIGIN 不一致，请核对协议、域名和端口。';
  } else if (error instanceof WorkspaceError && error.status === 401) {
    reason = '工作台登录已失效，请重新登录。';
  } else if (error instanceof WorkspaceError && error.code === 'WECOM_AUTH_FAILED') {
    reason = '服务端获取企微凭据失败，请运行 wecom-check.mjs 检查 token、ticket 和可信 IP。';
  } else if (/invalid\s*(?:url\s*)?domain|url\s*domain|域名/iu.test(raw)) {
    reason = '当前页面域名未通过此应用的 JS-SDK 授权，请检查可信域名及归属校验。';
  } else if (/(?:invalid|wrong|bad|incorrect)\s*signature|signature\s*(?:invalid|fail(?:ed|ure)?|(?:verify|verification)\s*fail(?:ed)?|mismatch|error)|签名/iu.test(raw)) {
    reason = '页面签名未通过，请核对实际访问地址、端口、查询参数及服务端时间。';
  } else if (/function\s*not\s*exist|not\s*support|unsupported|not\s*implemented/iu.test(raw)) {
    reason = '当前企微客户端不支持此接口，请更新客户端或复制文件链接。';
  } else if (/corpid|corp\s*id|app\s*id|企业身份/iu.test(raw)) {
    reason = '企微企业身份不匹配，请核对应用所属企业与客户端当前企业。';
  } else if (/permission|denied|forbidden|not\s+authorized|未授权|权限/iu.test(raw)) {
    reason = '当前企业、应用或用户没有此接口权限，请核对应用可见范围与企微当前企业。';
  } else if (/timeout|timed?\s*out|超时/iu.test(raw)) {
    reason = '接口响应超时，请检查企微客户端网络后重试。';
  } else if (/abort/iu.test(raw)) {
    reason = '页面地址在鉴权期间发生变化，请刷新当前页面后重试。';
  } else if (/invalid\s*(?:param|argument)|参数/iu.test(raw)) {
    reason = '企微客户端拒绝了接口参数，请记录阶段与错误码。';
  } else if (/system\s*error|internal\s*error/iu.test(raw)) {
    reason = '企微客户端返回系统错误，请刷新页面后重试。';
  } else if (/network|fetch|连接|网络/iu.test(raw)) {
    reason = '页面请求未能完成，请检查访问地址、登录状态和网络后重试。';
  } else {
    reason = '未取得可识别的失败原因，请记录阶段与错误码，或复制文件链接。';
  }
  const heading = stage === '转发' ? '企业微信分享未完成（转发阶段）' : `企业微信${stage}失败`;
  return new WecomShareError(`${heading}${code === undefined ? protocol : `（错误码 ${code}${protocol}）`}：${reason}`);
}

export const loadWecomNative: WecomNativeLoader = async (corpId, signature) => {
  const sdk = await loadSdk();
  if (!sdk.env?.isWeCom) throw new Error('请在企业微信客户端中打开此页面，再分享到联系人或群。');
  let configFailure: { error: unknown } | undefined;
  let capabilities: Awaited<ReturnType<WecomSdk['checkJsApi']>>;
  try {
    sdk.register({ corpId, jsApiList: ['shareAppMessage'],
      getConfigSignature: async url => {
        try { return await signature(url); } catch (error) { throw wecomFailure('请求页面签名', error); }
      },
      onConfigFail: error => { configFailure = { error }; },
      onConfigSuccess: () => { configFailure = undefined; },
    });
    capabilities = await sdk.checkJsApi({ jsApiList: ['shareAppMessage'] });
  } catch (error) {
    throw wecomFailure(configFailure ? '页面鉴权' : '接口检测', configFailure ? configFailure.error : error);
  }
  if (capabilities.checkResult?.shareAppMessage !== true) throw new Error('当前企业微信客户端不支持此分享方式，请更新客户端或复制文件链接。');
  return { async share(link) {
    try {
      await sdk.shareAppMessage({ title: link.title, link: link.link,
        desc: link.desc ?? '打开文件后仍需登录并具备访问权限。', imgUrl: link.imgUrl ?? new URL('/share-icon.png', location.origin).href });
      return 'shared';
    } catch (error) {
      if (nativeKeyword(error) === 'cancel') return 'cancelled';
      throw wecomFailure(configFailure ? '页面鉴权' : '转发', configFailure ? configFailure.error : error);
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
