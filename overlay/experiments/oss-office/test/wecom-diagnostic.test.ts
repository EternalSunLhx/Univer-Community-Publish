import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import { spawnSync } from 'node:child_process';
import test from 'node:test';

const source = await readFile(new URL('../scripts/wecom-check.mjs', import.meta.url), 'utf8');
const privateValues = ['PRIVATE_CORP_ID', 'PRIVATE_APP_SECRET', 'PRIVATE_TOKEN', 'PRIVATE_TICKET'];
const fixtures = [
  { name: 'token IP denial', values: [{ errcode: 60020, errmsg: 'not allowed, from ip: 203.0.113.7, more info' }], codes: [60020], ip: '203.0.113.7', status: 1 },
  { name: 'ticket IP denial after a successful token', values: [{ access_token: privateValues[2] },
    { errcode: 60020, errmsg: `not allowed, from ip: 203.0.113.8, more info ${privateValues.join(' ')}` }], codes: [null, 60020], ip: '203.0.113.8', status: 1 },
  { name: 'both credentials accepted', values: [{ access_token: privateValues[2] }, { errcode: 0, ticket: privateValues[3] }], codes: [null, 0], status: 0 },
  { name: 'network errors with a credential-bearing URL', values: [], networkError: true, codes: [undefined], status: 1 },
  { name: 'missing container configuration', values: [], missing: true, codes: [], status: 1 },
];

for (const fixture of fixtures) test(`diagnostic safely reports ${fixture.name} without sending messages or printing credentials`, () => {
  const setup = `const values=${JSON.stringify(fixture.values)};let calls=0;
    globalThis.fetch=async(url)=>{
      if(${fixture.missing ?? false})throw Error('Unexpected request without configuration');
      if(url.origin!=='https://qyapi.weixin.qq.com')throw Error('Unexpected remote host');
      if(calls===0 && (url.pathname!=='/cgi-bin/gettoken'||url.searchParams.get('corpsecret')!=='PRIVATE_APP_SECRET'))throw Error('Unexpected token request');
      if(calls===1 && (url.pathname!=='/cgi-bin/get_jsapi_ticket'||url.searchParams.get('access_token')!=='PRIVATE_TOKEN'))throw Error('Unexpected ticket request');
      if(${fixture.networkError ?? false})throw Error('https://qyapi.weixin.qq.com/?corpsecret=PRIVATE_APP_SECRET');
      if(calls>=values.length)throw Error('Unexpected additional API call');
      return {ok:true,status:200,json:async()=>values[calls++]};
    };`;
  const result = spawnSync(process.execPath, ['--input-type=module', '-e', setup + source], {
    encoding: 'utf8', env: { ...process.env, WECOM_CORP_ID: fixture.missing ? '' : privateValues[0], WECOM_APP_SECRET: fixture.missing ? '' : privateValues[1] },
  });
  assert.equal(result.status, fixture.status, result.stderr);
  const output = result.stdout + result.stderr;
  for (const value of privateValues) assert.ok(!output.includes(value), 'Credential must not appear in diagnostic output');
  if (fixture.missing) { assert.match(output, /Missing WECOM_CORP_ID or WECOM_APP_SECRET/u); return; }
  const rows = result.stdout.trim().split('\n').map(line => JSON.parse(line) as { errcode?: number | null; exit_ip?: string; ok: boolean });
  assert.deepEqual(rows.map(row => row.errcode), fixture.codes);
  if (fixture.ip) assert.equal(rows.at(-1)!.exit_ip, fixture.ip);
  assert.equal(rows.at(-1)!.ok, fixture.status === 0);
});
