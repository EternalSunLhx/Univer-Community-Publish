import { createReadStream } from 'node:fs';
import { readFile, writeFile, stat, readdir } from 'node:fs/promises';
import { createHash } from 'node:crypto';
import { execFileSync } from 'node:child_process';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';

const restricted = /@univerjs-pro|@univer-cli|@univerjs-labs/u;
const independentlyVersioned = new Set(['@univerjs/icons', '@univerjs/icons-svg']);
async function json(path) { return JSON.parse(await readFile(path, 'utf8')); }
async function sha256(path) {
  const hash = createHash('sha256');
  for await (const chunk of createReadStream(path)) hash.update(chunk);
  return hash.digest('hex');
}

export async function auditDependencies(graphPath, outputPath, sdkVersion) {
  if (!/^\d+\.\d+\.\d+$/.test(sdkVersion ?? '')) throw new Error('Dependency audit needs an exact stable SDK version.');
  const graph = await json(graphPath);
  if (!Array.isArray(graph) || !graph.length || restricted.test(JSON.stringify(graph))) throw new Error('The production dependency graph is empty or includes a restricted SDK.');
  const names = new Set();
  const sdk = new Map();
  const pending = [...graph];
  while (pending.length) {
    const value = pending.pop();
    if (!value || typeof value !== 'object') continue;
    for (const kind of ['dependencies', 'optionalDependencies']) for (const [name, entry] of Object.entries(value[kind] ?? {})) {
      names.add(name);
      if (name.startsWith('@univerjs/') && !independentlyVersioned.has(name)) {
        const version = /^\d+\.\d+\.\d+/.exec(entry.version ?? '')?.[0];
        if (version !== sdkVersion) throw new Error(`Coupled Community SDK version mismatch: ${name}.`);
        sdk.set(name, version);
      }
      pending.push(entry);
    }
  }
  if (!sdk.size || !names.has('express') || !names.has('yjs')) throw new Error('The production dependency graph is incomplete.');
  const result = { status: 'PASS', restrictedSdkModules: 0, sdkVersion, packageNameCount: names.size,
    communityPackages: Object.fromEntries([...sdk].sort()), packageNames: [...names].sort() };
  await writeFile(outputPath, JSON.stringify(result, null, 2) + '\n', { flag: 'wx' });
  return result;
}

export async function buildMetadata(planPath, output) {
  const plan = await json(planPath);
  if (plan.schema_version !== 2 || !/^\d{8}-\d{4}$/.test(plan.publication_version ?? '')
    || plan.image !== 'ghcr.io/eternalsunlhx/univer-community' || plan.image_tag !== plan.publication_version
    || plan.release_tag !== `univer-community-${plan.publication_version}` || plan.offline_image !== `univer-community:${plan.publication_version}`
    || !/^[0-9a-f]{40}$/.test(plan.maintenance_sha ?? '') || !/^[0-9a-f]{64}$/.test(plan.fingerprint ?? '')) throw new Error('The build plan is missing immutable publication identities.');
  const verification = await json(join(output, 'verification.json'));
  const smoke = await json(join(output, 'smoke-image.json'));
  const imageId = (await readFile(join(output, 'image-id.txt'), 'utf8')).trim();
  const base = (await readFile(join(output, 'base-image.txt'), 'utf8')).trim();
  if (!/^sha256:[0-9a-f]{64}$/.test(imageId) || !/^node:\d+\.\d+\.\d+-bookworm-slim@sha256:[0-9a-f]{64}$/.test(base)) throw new Error('Docker image/base identities are incomplete.');
  if (base.split('-bookworm-slim@')[0] !== `node:${plan.components?.node?.version}`) throw new Error('The Node base does not match the selected release.');
  const required = ['typecheck', 'tests', 'production_build', 'production_dependencies', 'image_smoke'];
  if (verification.status !== 'PASS' || required.some(key => verification[key] !== 'PASS') || verification.image_id !== imageId
    || smoke.status !== 'PASS' || smoke.image_id !== imageId || smoke.persistentMounts !== 0 || smoke.user !== '1026:100' || smoke.platform !== 'linux/amd64') throw new Error('The exact image did not pass every required build/smoke gate.');
  for (const filename of ['typecheck.log', 'tests.log', 'build.log', 'smoke-image.log']) if (!(await stat(join(output, filename))).size) throw new Error(`Missing verification evidence: ${filename}.`);
  for (const filename of ['dependency-audit.json', 'bundle-dependency-audit.json']) {
    const audit = await json(join(output, filename));
    if (audit.status !== 'PASS' || audit.restrictedSdkModules !== 0 || audit.sdkVersion !== plan.components?.univer?.version) throw new Error('Production graph audit does not match the selected SDK.');
  }
  for (const [filename, field] of [['community-server-audit.json', 'restrictedSdkModules'], ['community-build-audit.json', 'commercialModules']]) {
    if ((await json(join(output, filename)))[field] !== 0) throw new Error('A bundled application SDK boundary check failed.');
  }
  let inspected;
  try { inspected = JSON.parse(execFileSync('docker', ['image', 'inspect', imageId], { encoding: 'utf8', timeout: 30_000, stdio: ['ignore', 'pipe', 'pipe'] }))[0]; }
  catch { throw new Error('The verified Docker image is no longer available locally.'); }
  if (inspected.Id !== imageId || inspected.Os !== 'linux' || inspected.Architecture !== 'amd64' || inspected.Config?.User !== '1026:100') throw new Error('Docker image identity/platform/user differs from the verified build.');
  if (!(inspected.RepoTags ?? []).includes(plan.offline_image)) throw new Error('The short offline image reference does not identify the verified image.');
  const archive = `univer-community-${plan.publication_version}-linux-amd64.tar`;
  const archivePath = join(output, archive);
  if ((await stat(archivePath)).size < 1024) throw new Error('The Synology image archive is missing or empty.');
  const archiveAudit = await json(join(output, 'offline-archive-audit.json'));
  if (archiveAudit.status !== 'PASS' || archiveAudit.image_id !== imageId || archiveAudit.archive_filename !== archive
    || JSON.stringify(archiveAudit.repo_tags) !== JSON.stringify([plan.offline_image])) throw new Error('The saved archive has not passed the short-name/date-tag verification.');
  const testsLog = await readFile(join(output, 'tests.log'), 'utf8');
  let presentation;
  if (plan.components?.pptist) {
    presentation = await json(join(output, 'presentation-component.json'));
    if (presentation.name !== 'PPTist' || presentation.commit !== plan.components.pptist.identity.commit
      || presentation.license !== 'AGPL-3.0-only' || presentation.nativeEditablePptx !== true
      || presentation.productionDependencyAudit !== 'PASS'
      || !/^[0-9a-f]{64}$/.test(presentation.lockSha256 ?? '')
      || !/^[0-9a-f]{64}$/.test(presentation.sourceArchiveSha256 ?? '')) throw new Error('The presentation build identity or license/source audit failed.');
  }
  const testCount = /(?:#|ℹ) tests (\d+)/u.exec(testsLog)?.[1];
  const wecom = await json(join(output, 'bundle/dist/client/vendor/wecom/provenance.json'));
  if (wecom.name !== '@wecom/jssdk' || wecom.license !== 'MIT' || !/^\d+\.\d+\.\d+$/.test(wecom.version ?? '')
    || await sha256(join(output, `bundle/dist/client/vendor/wecom/${wecom.version}/wecom.global.prod.js`)) !== wecom.sha256
    || !smoke.checks.includes('wecom-vendor-integrity-and-notice')) throw new Error('The bundled WeCom SDK identity was not verified.');
  const result = { ...plan, image_id: imageId, local_image_digest: imageId, local_image_digest_kind: 'docker-local-image-id',
    local_repo_digests: inspected.RepoDigests ?? [], base_image: base, archive_filename: archive,
    archive_sha256: await sha256(archivePath), lockfile_sha256: await sha256(join(output, 'pnpm-lock.yaml')),
    platform: 'linux/amd64', runtime_user: '1026:100', tests: 'PASS', ...(testCount ? { tests_count: Number(testCount) } : {}),
    typecheck: 'PASS', production_build: 'PASS', production_dependencies: 'PASS', image_smoke: 'PASS',
    smoke_checks: smoke.checks, offline_archive_audit: 'PASS', built_at: new Date().toISOString(),
    ...(presentation ? { presentation } : {}), wecom_sdk: wecom,
    artifacts: (await readdir(output, { withFileTypes: true })).filter(entry => entry.isFile()).map(entry => entry.name).sort() };
  await writeFile(join(output, 'build-result.json'), JSON.stringify(result, null, 2) + '\n', { flag: 'wx' });
  return result;
}

if (process.argv[1] && import.meta.url === pathToFileURL(resolve(process.argv[1])).href) {
  try {
    if (process.argv[2] === 'audit-dependencies' && process.argv.length === 6) {
      const result = await auditDependencies(resolve(process.argv[3]), resolve(process.argv[4]), process.argv[5]);
      console.log(`Production dependency audit PASS: ${result.packageNameCount} package names; no restricted SDK.`);
    } else if (process.argv.length === 4) {
      const result = await buildMetadata(resolve(process.argv[2]), resolve(process.argv[3]));
      console.log(`Build metadata recorded: ${result.archive_filename} (${result.archive_sha256}).`);
    } else throw new Error('usage: node ci/build-metadata.mjs PLAN OUTPUT | audit-dependencies GRAPH RECEIPT SDK_VERSION');
  } catch (error) { console.error(`Build metadata failed: ${error.message}`); process.exitCode = 1; }
}
