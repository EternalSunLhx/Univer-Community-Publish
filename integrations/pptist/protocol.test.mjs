// SPDX-License-Identifier: AGPL-3.0-only
import assert from 'node:assert/strict';
import test from 'node:test';
import { CHANNEL, acceptsMessage, canonicalSnapshot } from './overrides/office-protocol.mjs';
import { adaptSource, allowedLicense } from './build.mjs';

test('frame bridge accepts only the exact parent origin, source, channel and per-frame token', () => {
  const parent = {}; const token = '0123456789abcdef';
  const event = { source: parent, origin: 'http://office.test', data: { channel: CHANNEL, token, id: 'load-1', type: 'load' } };
  assert.equal(acceptsMessage(event, parent, event.origin, token), true);
  for (const changed of [{ source: {} }, { origin: 'https://evil.test' }, { data: { ...event.data, token: 'wrong' } },
    { data: { ...event.data, channel: 'wrong' } }, { data: { ...event.data, id: '' } }, { data: { ...event.data, type: 'eval' } }]) {
    assert.equal(acceptsMessage({ ...event, ...changed }, parent, event.origin, token), false);
  }
});

test('canonical snapshots preserve editable native elements and reject remote assets and unsupported media', () => {
  const text = { id: 'text', type: 'text', content: '<p>可编辑内容</p>', left: 10, top: 20, width: 200, height: 40 };
  const snapshot = canonicalSnapshot({ slides: [{ id: 'slide', elements: [text] }] });
  assert.deepEqual(snapshot.slides[0].elements[0], text);
  assert.equal(snapshot.viewportRatio, 0.5625);
  assert.equal(canonicalSnapshot({}).slides.length, 1);
  assert.throws(() => canonicalSnapshot({ slides: [] }), /1–200/u);
  assert.throws(() => canonicalSnapshot({ slides: [{ id: 'slide', elements: [{ type: 'video' }] }] }), /音频或视频/u);
  assert.throws(() => canonicalSnapshot({ slides: [{ id: 'slide', elements: [{ type: 'image', src: 'https://remote.test/pixel.png' }] }] }), /图片/u);
  assert.throws(() => canonicalSnapshot({ viewportSize: Number.NaN }), /尺寸/u);
  assert.equal(canonicalSnapshot({ slides: [{ id: 'slide', elements: [{ type: 'image', src: 'data:image/png;base64,aGVsbG8=' }] }] }).slides.length, 1);
});

test('an upstream change cannot silently bypass the compatibility patch', () => {
  assert.throws(() => adaptSource('src/hooks/useExport.ts', 'an incompatible upstream export'), /no longer matches/u);
  assert.throws(() => adaptSource('unknown.ts', ''), /Unexpected/u);
});

test('production dependency licenses fail closed for missing or unrecognized expressions', () => {
  for (const license of ['MIT', '0BSD', '(MIT OR GPL-3.0-or-later)', '(MIT AND Zlib)']) assert.equal(allowedLicense(license), true);
  for (const license of [undefined, '', 'UNLICENSED', 'SEE LICENSE IN LICENSE', '(MIT AND Proprietary)']) assert.equal(allowedLicense(license), false);
});
