import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { readFile } from 'node:fs/promises';
import test from 'node:test';
import { JSDOM } from 'jsdom';
import { WECOM_SDK_VERSION, WECOM_SDK_PATH, WECOM_SDK_INTEGRITY } from '../shared/wecom-sdk.js';

test('the pinned official vendor artifact exposes the required sharing contract without invoking native APIs', async t => {
  assert.equal(WECOM_SDK_PATH, `/vendor/wecom/${WECOM_SDK_VERSION}/wecom.global.prod.js`);
  const bytes = await readFile(new URL(`../../public${WECOM_SDK_PATH}`, import.meta.url));
  assert.equal(`sha384-${createHash('sha384').update(bytes).digest('base64')}`, WECOM_SDK_INTEGRITY);
  const dom = new JSDOM('<!doctype html><title>SDK contract</title>', { url: 'https://office.test:16666/', runScripts: 'outside-only' });
  t.after(() => dom.window.close());
  let networkCalls = 0;
  const noNetwork = () => { networkCalls++; throw new Error('Loading the SDK contract must not contact a native bridge or a remote service.'); };
  Object.defineProperty(dom.window, 'fetch', { value: noNetwork, configurable: true });
  Object.defineProperty(dom.window.XMLHttpRequest.prototype, 'open', { value: noNetwork, configurable: true });
  dom.window.eval(bytes.toString('utf8'));
  const sdk = Reflect.get(dom.window, 'ww') as { SDK_VERSION: string; env: Record<string, unknown>;
    register: unknown; checkJsApi: unknown; shareAppMessage: unknown };
  assert.ok(sdk); assert.equal(sdk.SDK_VERSION, WECOM_SDK_VERSION);
  for (const key of ['register', 'checkJsApi', 'shareAppMessage'] as const) assert.equal(typeof sdk[key], 'function', `The official SDK must continue exposing ${key}.`);
  assert.equal(typeof sdk.env.isWeCom, 'boolean'); assert.equal(typeof sdk.env.isWeChat, 'boolean');
  assert.equal(networkCalls, 0); assert.equal(dom.window.document.querySelector('script[src]'), null);
});
