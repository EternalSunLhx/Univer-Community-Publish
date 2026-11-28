import assert from 'node:assert/strict';
import { existsSync } from 'node:fs';
import { readFile, readdir, realpath } from 'node:fs/promises';
import { basename, dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { builtinModules } from 'node:module';
import test from 'node:test';
import { SDK_VERSION } from '../src/shared/sdk-version.js';

const ROOT = fileURLToPath(new URL('../', import.meta.url));
// The icon renderer and its SVG data publish independently from the engine SDK.
const INDEPENDENTLY_VERSIONED = new Set(['@univerjs/icons', '@univerjs/icons-svg']);
const OSS_LICENSES = new Set([
  'MIT', 'Apache-2.0', 'BSD-2-Clause', 'BSD-3-Clause', 'BSD-4-Clause', 'ISC', '0BSD', 'Unlicense', 'CC0-1.0',
  'CC-BY-3.0', 'CC-BY-4.0', 'BlueOak-1.0.0', 'Python-2.0', 'Zlib', 'Unicode-DFS-2016', 'Unicode-3.0',
  'WTFPL', 'BSL-1.0', 'Artistic-2.0', 'AFL-2.1', 'AFL-3.0', 'MPL-2.0', 'LGPL-2.1-only',
  'LGPL-2.1-or-later', 'LGPL-3.0-only', 'LGPL-3.0-or-later', 'GPL-2.0-only', 'GPL-2.0-or-later',
  'GPL-3.0-only', 'GPL-3.0-or-later', 'AGPL-3.0-only', 'AGPL-3.0-or-later', 'OpenSSL',
]);
interface Manifest {
  name: string;
  version: string;
  license?: string | { type?: string };
  dependencies?: Record<string, string>;
  optionalDependencies?: Record<string, string>;
  peerDependencies?: Record<string, string>;
  peerDependenciesMeta?: Record<string, { optional?: boolean }>;
}

function assertOpenLicense(manifest: Manifest): void {
  const expression = typeof manifest.license === 'string' ? manifest.license : manifest.license?.type;
  assert.ok(expression, `${manifest.name}@${manifest.version} has no declared license`);
  const identifiers = expression.replace(/[()]/g, ' ').split(/\s+/).filter(word => word && word !== 'AND' && word !== 'OR');
  assert.ok(identifiers.length > 0 && identifiers.every(id => OSS_LICENSES.has(id)), `${manifest.name}@${manifest.version}: review license ${expression}`);
}

async function locatePackage(from: string, name: string): Promise<string | null> {
  let directory = from;
  for (;;) {
    if (basename(directory) !== 'node_modules') {
      const candidate = join(directory, 'node_modules', name, 'package.json');
      if (existsSync(candidate)) return realpath(candidate);
    }
    const parent = dirname(directory);
    if (parent === directory) return null;
    directory = parent;
  }
}

async function productionPackages(): Promise<Manifest[]> {
  const root = JSON.parse(await readFile(join(ROOT, 'package.json'), 'utf8')) as Manifest;
  const pending: { from: string; name: string; spec: string; optional: boolean }[] = Object.entries(root.dependencies ?? {}).map(([name, spec]) => ({ from: ROOT, name, spec, optional: false }));
  const visited = new Set<string>();
  const packages: Manifest[] = [];
  while (pending.length) {
    const item = pending.shift()!;
    assert.doesNotMatch(item.spec, /^(?:file:|link:|workspace:|https?:|git(?:\+|:)|github:)/, `${item.name} must use a published package`);
    const path = await locatePackage(item.from, item.name);
    if (item.optional && !path) continue;
    assert.ok(path, `Missing production dependency ${item.name}`);
    if (visited.has(path)) continue;
    visited.add(path);
    const manifest = JSON.parse(await readFile(path, 'utf8')) as Manifest;
    assert.equal(manifest.name, item.name, `Package alias ${item.name} requires explicit audit`);
    assert.doesNotMatch(manifest.name, /^@(?:univerjs-pro|univer-cli|univerjs-labs)\//, `Commercial/legacy SDK boundary: ${manifest.name}`);
    if (manifest.name.startsWith('@univerjs/') && !INDEPENDENTLY_VERSIONED.has(manifest.name)) assert.equal(manifest.version, SDK_VERSION, `${manifest.name} SDK release mismatch`);
    assertOpenLicense(manifest);
    packages.push(manifest);
    const from = dirname(path);
    for (const [name, spec] of Object.entries(manifest.dependencies ?? {})) pending.push({ from, name, spec, optional: Object.hasOwn(manifest.optionalDependencies ?? {}, name) });
    for (const [name, spec] of Object.entries(manifest.optionalDependencies ?? {})) if (!Object.hasOwn(manifest.dependencies ?? {}, name)) pending.push({ from, name, spec, optional: true });
    for (const [name, spec] of Object.entries(manifest.peerDependencies ?? {})) if (!Object.hasOwn(manifest.dependencies ?? {}, name)) pending.push({ from, name, spec, optional: manifest.peerDependenciesMeta?.[name]?.optional === true });
  }
  return packages;
}

async function sourceFiles(directory: string): Promise<string[]> {
  const result: string[] = [];
  for (const entry of await readdir(directory, { withFileTypes: true })) {
    const path = join(directory, entry.name);
    if (entry.isDirectory()) result.push(...await sourceFiles(path));
    else if (/\.[cm]?[jt]sx?$/.test(entry.name) && !entry.name.endsWith('.test.ts')) result.push(path);
  }
  return result;
}

test('production dependencies resolve to declared open-source packages without Pro or legacy headless SDKs', async (t) => {
  const packages = await productionPackages();
  assert.ok(packages.length > 100, 'Audit must traverse the installed transitive graph, not only direct dependencies');
  t.diagnostic(`${packages.length} installed production package instances inspected; no Pro/legacy SDK packages`);
});

test('standalone runtime sources and lockfile do not import commercial SDKs or forward old Workspace sessions', async () => {
  const manifest = JSON.parse(await readFile(join(ROOT, 'package.json'), 'utf8')) as Manifest;
  for (const [name, version] of Object.entries(manifest.dependencies ?? {})) {
    assert.doesNotMatch(name, /^@(?:univerjs-pro|univer-cli|univerjs-labs)\//);
    if (name.startsWith('@univerjs/')) assert.equal(version, SDK_VERSION);
  }
  const lockfile = await readFile(join(ROOT, 'pnpm-lock.yaml'), 'utf8');
  assert.doesNotMatch(lockfile, /@univerjs-pro(?:\/|\+)|@univer-cli(?:\/|\+)|@univerjs-labs(?:\/|\+)/);
  for (const path of await sourceFiles(join(ROOT, 'src'))) {
    const source = await readFile(path, 'utf8');
    const imports = [...source.matchAll(/(?:from\s*|import\s*\(\s*|require\s*\(\s*|import\s*)['"]([^'"]+)['"]/g)].map(match => match[1]!);
    for (const spec of imports) {
      assert.doesNotMatch(spec, /^@(?:univerjs-pro|univer-cli|univerjs-labs)\//, `${path}: commercial/legacy import`);
      assert.doesNotMatch(spec, /packages\/client-core|generated\/license|^file:/, `${path}: old editor implementation dependency`);
    }
    if (path.includes(`${join('src', 'server')}`)) {
      assert.doesNotMatch(source, /\bWORKSPACE_ORIGIN\b|\bWorkspaceClient\b|['"`]workspace_session=/, `${path}: still depends on the old authentication service`);
    }
  }
});

test('a built standalone server includes only declared external packages and no commercial assembly', { skip: !existsSync(join(ROOT, 'dist/server/community-server-audit.json')) }, async () => {
  const report = JSON.parse(await readFile(join(ROOT, 'dist/server/community-server-audit.json'), 'utf8')) as { restrictedSdkModules: number; inputModuleCount: number; sdkVersion: string; externalDependencies: string[] };
  assert.equal(report.restrictedSdkModules, 0); assert.equal(report.sdkVersion, SDK_VERSION); assert.ok(report.inputModuleCount > 20);
  const metafile = JSON.parse(await readFile(join(ROOT, 'dist/server/build-metafile.json'), 'utf8')) as { inputs: Record<string, unknown> };
  assert.equal(Object.keys(metafile.inputs).length, report.inputModuleCount);
  for (const name of Object.keys(metafile.inputs)) assert.doesNotMatch(name, /@univerjs-pro|@univer-cli|@univerjs-labs|integrations[\\/]univer[\\/]/);
  const manifest = JSON.parse(await readFile(join(ROOT, 'package.json'), 'utf8')) as Manifest;
  for (const name of report.externalDependencies) {
    if (name.startsWith('node:') || builtinModules.includes(name)) continue;
    const packageName = name.startsWith('@') ? name.split('/').slice(0, 2).join('/') : name.split('/')[0]!;
    assert.ok(Object.hasOwn(manifest.dependencies ?? {}, packageName), `Packaged server dependency ${packageName} is not in the runtime manifest`);
  }
  const server = await readFile(join(ROOT, 'dist/server/main.js'), 'utf8');
  assert.doesNotMatch(server, /WORKSPACE_ORIGIN|UNIVER_LICENSE_KEY|UNIVER_LICENSE|resolveUniverLicense|createCollaborationRuntime/);
});

test('a built client artifact carries a community module audit and no old provider boundary', { skip: !existsSync(join(ROOT, 'dist/client/community-build-audit.json')) }, async () => {
  const report = JSON.parse(await readFile(join(ROOT, 'dist/client/community-build-audit.json'), 'utf8')) as { commercialModules: number; moduleCount: number; sdkVersion: string };
  assert.equal(report.commercialModules, 0); assert.equal(report.sdkVersion, SDK_VERSION);
  assert.ok(report.moduleCount > 100, 'The build audit must inspect the real module graph');
  for (const path of await sourceFiles(join(ROOT, 'dist/client'))) {
    const source = await readFile(path, 'utf8');
    assert.doesNotMatch(source, /@univerjs-pro\/|@univer-cli\/|WORKSPACE_ORIGIN|['"`]workspace_session=/, `${path}: generated artifact crosses the standalone boundary`);
  }
});
