import assert from 'node:assert/strict';
import test from 'node:test';
import { wecomFailure } from './wecom-share.js';
import { WorkspaceError } from './workspace-api.js';

test('SDK ordinary-object failures expose a useful stage, numeric code and known cause without echoing payloads', () => {
  const samples = [
    ['config:invalid_signature', /页面签名未通过/u],
    ['config:invalidsignature', /页面签名未通过/u],
    ['config:invalid_url_domain', /域名未通过/u],
    ['config:invalidurldomain', /域名未通过/u],
    ['config:permissiondenied', /没有此接口权限/u],
    ['config:invalid corpid', /企业身份不匹配/u],
    ['checkJsApi:functionnotexist', /不支持此接口/u],
    ['config:timeout', /响应超时/u],
    ['SDK Error: Aborted', /页面地址.*发生变化/u],
    ['shareAppMessage:invalidparams', /拒绝了接口参数/u],
    ['config:system error', /系统错误/u],
    ['config:unrecognized detail', /未取得可识别/u],
  ] as const;
  for (const [errMsg, expected] of samples) {
    const failure = wecomFailure('页面鉴权', { errMsg: `${errMsg}; https://private.test/?signature=PRIVATE_SIGNATURE`, errCode: -1,
      access_token: 'PRIVATE_ACCESS_TOKEN', ticket: 'PRIVATE_TICKET', signature: 'PRIVATE_SIGNATURE' });
    assert.ok(failure instanceof Error); assert.match(failure.message, /页面鉴权.*错误码 -1/u); assert.match(failure.message, expected);
    assert.doesNotMatch(failure.message, /PRIVATE|https:|private\.test|access_token/u);
    assert.equal(failure.cause, undefined);
  }
});

test('workbench signature HTTP errors retain their actionable origin, login or backend credential stage', () => {
  for (const code of ['WECOM_URL_REJECTED', 'ORIGIN_REJECTED']) {
    const failure = wecomFailure('请求页面签名', new WorkspaceError(403, code, 'PRIVATE_BACKEND_RESPONSE'));
    assert.match(failure.message, /请求页面签名.*HTTP 403/u); assert.match(failure.message, /POC_PUBLIC_ORIGIN/u);
    assert.doesNotMatch(failure.message, /PRIVATE/u);
  }
  assert.match(wecomFailure('请求页面签名', new WorkspaceError(401, 'UNAUTHORIZED', 'PRIVATE')).message, /登录已失效/u);
  const auth = wecomFailure('请求页面签名', new WorkspaceError(502, 'WECOM_AUTH_FAILED', '企业微信鉴权失败（错误码 60020），PRIVATE_TOKEN'));
  assert.match(auth.message, /错误码 60020.*HTTP 502/u); assert.match(auth.message, /可信 IP/u); assert.doesNotMatch(auth.message, /PRIVATE/u);
  assert.equal(wecomFailure('页面鉴权', auth), auth, 'A signature request rejection must not be mislabeled as a native config failure.');
});

test('unknown SDK payloads, strings and hostile markup never become raw dialog diagnostics', () => {
  for (const value of [undefined, null, 'PRIVATE_SECRET', new Error('PRIVATE_SECRET'), { errMsg: '<img src=x onerror=PRIVATE_SECRET>', errCode: 'PRIVATE_SECRET' }]) {
    const failure = wecomFailure('接口检测', value);
    assert.match(failure.message, /接口检测失败/u); assert.doesNotMatch(failure.message, /PRIVATE|<img|onerror|（错误码/u);
  }
  assert.match(wecomFailure('转发', { err_msg: 'shareAppMessage:permission denied', errcode: 1001 }).message, /分享未完成.*转发阶段.*错误码 1001.*权限/u);
  assert.match(wecomFailure('页面鉴权', { errMsg: 'config:invalidsignature', errCode: '-10004' }).message, /错误码 -10004/u);
  const unknown = wecomFailure('页面鉴权', { errMsg: 'config:unknown PRIVATE_NONCE PRIVATE_SIGNATURE PRIVATE_TICKET PRIVATE_TOKEN', errCode: 99123 });
  assert.match(unknown.message, /未取得可识别/u); assert.doesNotMatch(unknown.message, /PRIVATE/u);
});
