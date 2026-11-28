import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { readFile } from 'node:fs/promises';
import ts from 'typescript';

const provenance = JSON.parse(await readFile(new URL('../public/vendor/wecom/provenance.json', import.meta.url), 'utf8'));
assert.match(provenance.version, /^(0|[1-9]\d*)\.(0|[1-9]\d*)\.(0|[1-9]\d*)$/u);
const directory = new URL(`../public/vendor/wecom/${provenance.version}/`, import.meta.url);
const bytes = await readFile(new URL('wecom.global.prod.js', directory));
assert.equal(provenance.name, '@wecom/jssdk');
assert.equal(provenance.license, 'MIT');
assert.equal(provenance.tarball, `https://registry.npmjs.org/@wecom/jssdk/-/jssdk-${provenance.version}.tgz`);
assert.match(provenance.integrity, /^sha512-[A-Za-z0-9+/]+=*$/u);
assert.equal(provenance.sha256, createHash('sha256').update(bytes).digest('hex'));
assert.equal(provenance.sha384, createHash('sha384').update(bytes).digest('base64'));
const expected = new Map([
  ['WECOM_SDK_VERSION', provenance.version],
  ['WECOM_SDK_PATH', `/vendor/wecom/${provenance.version}/wecom.global.prod.js`],
  ['WECOM_SDK_INTEGRITY', `sha384-${provenance.sha384}`],
]);
const source = ts.createSourceFile('wecom-sdk.ts', await readFile(new URL('../src/shared/wecom-sdk.ts', import.meta.url), 'utf8'), ts.ScriptTarget.Latest);
for (const statement of source.statements) {
  assert.ok(ts.isVariableStatement(statement));
  for (const value of statement.declarationList.declarations) {
    assert.ok(ts.isIdentifier(value.name) && value.initializer && ts.isStringLiteral(value.initializer));
    assert.ok(expected.has(value.name.text));
    assert.equal(value.initializer.text, expected.get(value.name.text)); expected.delete(value.name.text);
  }
}
assert.equal(expected.size, 0, 'Generated client SDK identity must match the exact vendored bytes.');
assert.match(await readFile(new URL('LICENSE.txt', directory), 'utf8'), /Permission is hereby granted, free of charge/u);
console.log(`Official WeCom SDK ${provenance.version} vendor integrity and MIT notice PASS.`);
