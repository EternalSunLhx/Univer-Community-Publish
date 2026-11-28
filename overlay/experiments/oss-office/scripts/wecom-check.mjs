import { isIP } from 'node:net';

const corpId = process.env.WECOM_CORP_ID?.trim();
const secret = process.env.WECOM_APP_SECRET?.trim();
if (!corpId || !secret) {
  console.log('Missing WECOM_CORP_ID or WECOM_APP_SECRET in the container.');
  process.exitCode = 1;
} else {
  let token;
  for (const [stage, path, key] of [
    ['gettoken', '/cgi-bin/gettoken', 'access_token'],
    ['get_jsapi_ticket', '/cgi-bin/get_jsapi_ticket', 'ticket'],
  ]) {
    try {
      const url = new URL(path, 'https://qyapi.weixin.qq.com');
      const params = token ? { access_token: token } : { corpid: corpId, corpsecret: secret };
      for (const [name, value] of Object.entries(params)) url.searchParams.set(name, value);
      const response = await fetch(url, { redirect: 'error', signal: AbortSignal.timeout(8000) });
      const data = await response.json();
      const code = Number.isSafeInteger(data?.errcode) ? data.errcode : null;
      const ok = response.ok && (code === null || code === 0) && typeof data?.[key] === 'string' && Boolean(data[key]);
      const report = { stage, http: response.status, errcode: code, ok };
      const match = /from ip:\s*([^\s,;]+)/i.exec(typeof data?.errmsg === 'string' ? data.errmsg : '');
      const address = match?.[1]?.replace(/^\[|\]$/g, '');
      if (address && isIP(address)) report.exit_ip = address;
      console.log(JSON.stringify(report));
      if (!ok) { process.exitCode = 1; break; }
      if (stage === 'gettoken') token = data.access_token;
    } catch {
      console.log(JSON.stringify({ stage, ok: false, error: 'Network, TLS, HTTP redirect, or response parsing failed.' }));
      process.exitCode = 1;
      break;
    }
  }
}
