import { build } from 'esbuild';
import { mkdir, copyFile, readFile, writeFile } from 'node:fs/promises';
import { resolve } from 'node:path';

const productSource = resolve('../../apps/workspace/server/src');
const output = resolve('dist/server');
await mkdir(output, { recursive: true });
const result = await build({
  entryPoints: ['src/server/main.ts'], outfile: 'dist/server/main.js',
  bundle: true, packages: 'external', platform: 'node', format: 'esm', target: 'node24',
  sourcemap: true, metafile: true,
  nodePaths: [resolve('node_modules')],
});
const forbidden = (id) => /@univerjs-pro|@univer-cli|@univerjs-labs|integrations[\\/]univer[\\/]/u.test(id);
const inputs = Object.keys(result.metafile.inputs);
const imports = Object.values(result.metafile.outputs).flatMap(value => value.imports);
const denied = [...inputs, ...imports.map(value=>value.path)].filter(forbidden);
if (denied.length) throw new Error(`The standalone runtime includes a restricted SDK dependency: ${JSON.stringify(denied)}`);
const code = await readFile(resolve(output, 'main.js'), 'utf8');
if (/WORKSPACE_ORIGIN|UNIVER_LICENSE_KEY|UNIVER_LICENSE|resolveUniverLicense|createCollaborationRuntime/u.test(code)) {
  throw new Error('The standalone server still contains the retired upstream or commercial runtime assembly.');
}
await copyFile(resolve(productSource, 'db/sqlite/schema.sql'), resolve(output, 'schema.sql'));
await writeFile(resolve(output, 'community-server-audit.json'), JSON.stringify({
  restrictedSdkModules: 0, inputModuleCount: inputs.length,
  externalDependencies: [...new Set(imports.filter(value=>value.external).map(value=>value.path))].sort(),
  productSource: 'apps/workspace/server/src', sdkVersion: JSON.parse(await readFile('package.json', 'utf8')).dependencies['@univerjs/core'],
}, null, 2)+'\n');
await writeFile(resolve(output, 'build-metafile.json'), JSON.stringify(result.metafile, null, 2)+'\n');
console.log('Standalone product server bundled; restricted SDK audit passed.');
