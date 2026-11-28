// SPDX-License-Identifier: AGPL-3.0-only
import { cp, mkdir, readFile, writeFile, realpath, stat, rm, readdir } from 'node:fs/promises';
import { resolve, dirname, relative, join, isAbsolute } from 'node:path';
import { fileURLToPath } from 'node:url';
import { spawnSync } from 'node:child_process';
import { createHash } from 'node:crypto';

export const UPSTREAM_COMMIT = 'f3b57809f553d80782357639e292a475fe71a9ca';
const integration = dirname(fileURLToPath(import.meta.url));
const publisher = resolve(integration, '../..');

function run(command, args, cwd, capture = false) {
  const result = spawnSync(command, args, { cwd, encoding: 'utf8', stdio: capture ? 'pipe' : 'inherit' });
  if (result.error) throw result.error;
  if (result.status !== 0) throw new Error(`${command} failed (${result.status}): ${capture ? result.stderr : 'see output'}`);
  return result.stdout?.trim() ?? '';
}

function replaceOnce(text, before, after, file) {
  if (text.split(before).length !== 2) throw new Error(`PPTist compatibility patch no longer matches ${file}`);
  return text.replace(before, after);
}

export function adaptSource(file, input) {
  let text = input.replace(/\r\n/gu, '\n');
  const patch = (before, after) => { text = replaceOnce(text, before, after, file); };
  if (file === 'src/hooks/useImport.ts') {
    patch("import { loadGoogleFonts } from '@/utils/font'\n", '');
    patch('  const importPPTXFile = (files: FileList | File[], options?: { cover?: boolean; fixedViewport?: boolean }) => {',
      '  const importPPTXFile = async (files: FileList | File[], options?: { cover?: boolean; fixedViewport?: boolean }) => {');
    const start = text.indexOf('  const importPPTXFile = async ');
    const ending = text.indexOf('\n  return {\n    importSpecificFile,', start);
    if (start < 0 || ending < 0) throw new Error('PPTist import boundary changed');
    let body = text.slice(start, ending);
    body = replaceOnce(body, '    if (!file) return', "    if (!file) throw new Error('请选择 PPTX 文件。')", file);
    body = replaceOnce(body, '    const reader = new FileReader()\n    reader.onload = async e => {', '    try {', file);
    body = replaceOnce(body, 'parse(e.target!.result as ArrayBuffer, {', 'parse(await file.arrayBuffer(), {', file);
    body = replaceOnce(body, "        message.error('无法正确读取 / 解析该文件')\n        return", "        throw new Error('无法读取或解析此 PPTX 文件。')", file);
    body = replaceOnce(body, '      if (json.usedFonts && json.usedFonts.length) loadGoogleFonts(json.usedFonts)\n', '', file);
    body = replaceOnce(body, '      exporting.value = false\n    }\n    reader.readAsArrayBuffer(file)', '    } finally { exporting.value = false }', file);
    text = text.slice(0, start) + body + text.slice(ending);
  }
  else if (file === 'src/hooks/useExport.ts') {
    patch('  const exportPPTX = (_slides: Slide[], masterOverwrite: boolean, ignoreMedia: boolean) => {',
      '  const exportPPTX = async (_slides: Slide[], masterOverwrite: boolean, ignoreMedia: boolean, asArrayBuffer = false) => {');
    patch([
      '    setTimeout(() => {',
      '      pptx.writeFile({ fileName: `${title.value}.pptx` }).then(() => exporting.value = false).catch(() => {',
      '        exporting.value = false',
      "        message.error('导出失败')",
      '      })',
      '    }, 200)',
    ].join('\n'), [
      '    try {',
      "      if (asArrayBuffer) return await pptx.write({ outputType: 'arraybuffer' }) as ArrayBuffer",
      '      await pptx.writeFile({ fileName: `${title.value}.pptx` })',
      '    } finally { exporting.value = false }',
    ].join('\n'));
  }
  else if (file === 'src/views/Editor/CanvasTool/index.vue') {
    patch('            <PopoverMenuItem center @click="openImageLibPanel(); imageMenuVisible = false"><i-icon-park-outline:picture class="icon" /> 在线图库</PopoverMenuItem>\n', '');
    const start = text.indexOf('      <Popover trigger="click" v-model:value="mediaInputVisible"');
    const end = text.indexOf('      <div class="insert-handler-item" :class="{ \'active\': showSymbolPanel }"', start);
    if (start < 0 || end < 0) throw new Error('PPTist media menu boundary changed');
    text = text.slice(0, start) + text.slice(end);
    patch("import MediaInput from './MediaInput.vue'\n", '');
  }
  else if (file === 'src/views/Editor/Thumbnails/index.vue') {
    const start = text.indexOf('      <Popover trigger="click" placement="bottom-start" v-model:value="presetLayoutPopoverVisible"');
    const end = text.indexOf('      </Popover>', start);
    if (start < 0 || end < 0) throw new Error('PPTist template menu boundary changed');
    text = text.slice(0, start) + text.slice(end + '      </Popover>'.length);
    patch("import Templates from './Templates.vue'\n", '');
  }
  else if (file === 'src/views/Editor/Toolbar/common/RichTextBase.vue') {
    const start = text.indexOf('      <Popover trigger="click" v-model:value="AIPopoverVisible"');
    const end = text.indexOf('      </Popover>', start);
    if (start < 0 || end < 0) throw new Error('PPTist AI menu boundary changed');
    text = text.slice(0, start) + text.slice(end + '      </Popover>'.length);
    patch("import api from '@/services'\n", '');
    patch("import { htmlToText } from '@/utils/common'\n", '');
    const aiStart = text.indexOf('const execAI = async (command: string) => {');
    const aiEnd = text.indexOf('\n</script>', aiStart);
    if (aiStart < 0 || aiEnd < 0) throw new Error('PPTist AI command boundary changed');
    text = text.slice(0, aiStart) + text.slice(aiEnd);
  }
  else if (file === 'src/hooks/useGlobalHotkey.ts') {
    patch("      mainStore.setDialogForExport('pdf')", "      window.print()");
  }
  else if (file === 'vite.config.ts') {
    patch("  base: '',", "  base: '',\n  publicDir: false,");
    const start = text.indexOf('  server: {');
    const end = text.indexOf('  css: {', start);
    if (start < 0 || end < 0) throw new Error('PPTist dev proxy configuration changed');
    text = text.slice(0, start) + text.slice(end);
  }
  else if (file === 'src/main.ts') patch("import '@/assets/styles/font.scss'\n", '');
  else if (file === 'src/views/components/element/ProsemirrorEditor.vue') {
    patch("import { computed, onMounted, onUnmounted, useTemplateRef, watch } from 'vue'",
      "import { computed, onMounted, onBeforeUnmount, onUnmounted, useTemplateRef, watch } from 'vue'");
    patch('const handleBlur = () => {\n  mainStore.setDisableHotkeysState(false)',
      'const handleBlur = () => {\n  handleInput.flush()\n  mainStore.setDisableHotkeysState(false)');
    patch('onUnmounted(() => {\n  editorView && editorView.destroy()\n})',
      'onBeforeUnmount(() => {\n  handleInput.flush()\n  handleInput.cancel()\n  handleClick.cancel()\n})\nonUnmounted(() => {\n  editorView && editorView.destroy()\n})');
  }
  else throw new Error(`Unexpected PPTist adaptation target: ${file}`);
  return text;
}

const LICENSES = new Set(['MIT', 'ISC', 'Apache-2.0', 'BSD-2-Clause', 'BSD-3-Clause', '0BSD', 'MPL-2.0',
  'AGPL-3.0-only', 'AGPL-3.0-or-later', 'GPL-3.0-only', 'GPL-3.0-or-later', 'LGPL-2.1-only', 'LGPL-2.1-or-later',
  'LGPL-3.0-only', 'LGPL-3.0-or-later', 'CC0-1.0', 'Unlicense', 'Zlib', 'OFL-1.1', 'BSL-1.0', 'BlueOak-1.0.0']);

export function allowedLicense(license) {
  return typeof license === 'string' && license.length > 0
    && license.replace(/[()]/gu, '').split(/\s+(?:AND|OR)\s+/u).every(part => LICENSES.has(part.trim()));
}

async function auditProduction(workdir, npm) {
  const tree = JSON.parse(run(npm, ['ls', '--omit=dev', '--all', '--json'], workdir, true));
  const paths = run(npm, ['ls', '--omit=dev', '--all', '--parseable'], workdir, true).split(/\r?\n/u);
  const packages = [];
  const notices = ['Third-party notices for the bundled PPTist presentation editor.\nThe component is AGPL-3.0; dependency terms below remain their original licenses.\n'];
  for (const path of new Set(paths)) {
    if (resolve(path) === resolve(workdir)) continue;
    const bytes = await readFile(join(path, 'package.json'));
    const item = JSON.parse(bytes);
    if (/^@(?:univerjs-pro|univer-cli|univerjs-labs)(?:\/|$)/u.test(item.name)) throw new Error(`Restricted SDK in PPTist production dependencies: ${item.name}`);
    if (!allowedLicense(item.license)) throw new Error(`Unapproved or missing production license: ${item.name}@${item.version}: ${String(item.license)}`);
    const files = (await readdir(path, { withFileTypes: true })).filter(entry => entry.isFile() && /^(?:licen[cs]e|copying|notice)(?:[. _-]|$)/iu.test(entry.name));
    const licenseFiles = [];
    notices.push(`\n${'='.repeat(72)}\n${item.name}@${item.version}\nDeclared license: ${item.license}\n`);
    for (const file of files) {
      const content = await readFile(join(path, file.name), 'utf8');
      if (!content.trim()) throw new Error(`Empty dependency license document: ${item.name}/${file.name}`);
      licenseFiles.push({ name: file.name, sha256: createHash('sha256').update(content).digest('hex') });
      notices.push(`\n--- ${file.name} ---\n${content}\n`);
    }
    if (!licenseFiles.length) {
      const readme = (await readdir(path, { withFileTypes: true })).find(entry => entry.isFile() && /^readme(?:\.|$)/iu.test(entry.name));
      notices.push('No standalone license file was included in this installed npm package. The following is its original package metadata; no missing license text has been fabricated.\n');
      notices.push(JSON.stringify({ name: item.name, version: item.version, license: item.license, author: item.author, contributors: item.contributors, repository: item.repository }, null, 2) + '\n');
      if (readme) notices.push(`\n--- ${readme.name} (original upstream readme) ---\n${await readFile(join(path, readme.name), 'utf8')}\n`);
    }
    packages.push({ name: item.name, version: item.version, license: item.license, manifestSha256: createHash('sha256').update(bytes).digest('hex'), licenseFiles });
  }
  if (!packages.length) throw new Error('PPTist production dependency audit was empty.');
  return { status: 'PASS', packageCount: packages.length, packages: packages.sort((a, b) => a.name.localeCompare(b.name)), npmTree: tree, notices: notices.join('\n') };
}

function inside(parent, child) {
  const value = relative(parent, child);
  return value === '' || !value.startsWith('..') && !isAbsolute(value);
}

export async function buildPptist(options) {
  const source = await realpath(options.source);
  const workdir = resolve(options.workdir);
  const output = resolve(options.output);
  const expectedCommit = options.commit ?? UPSTREAM_COMMIT;
  if (!/^[a-f0-9]{40}$/u.test(expectedCommit)) throw new Error('PPTist commit must be a full 40-character SHA.');
  if (inside(source, workdir) || inside(publisher, workdir) || inside(workdir, source)
    || inside(source, output) || inside(workdir, output)) throw new Error('Use separate upstream, build and output directories.');
  if (!output.endsWith(join('dist', 'client', 'presentation'))) throw new Error('PPTist output must be the application dist/client/presentation directory.');
  if (run('git', ['rev-parse', 'HEAD'], source, true) !== expectedCommit) throw new Error('Unexpected PPTist upstream revision.');
  if (run('git', ['-c', 'core.autocrlf=true', '-c', 'core.filemode=false', 'status', '--porcelain', '--untracked-files=no'], source, true)) throw new Error('PPTist upstream checkout must be clean.');
  const sourceCommit = run('git', ['rev-parse', 'HEAD'], source, true);
  const npmLock = await readFile(join(source, 'package-lock.json'));
  await mkdir(workdir, { recursive: true });
  await cp(source, workdir, { recursive: true, filter: path => !['.git', 'node_modules', 'dist'].some(part => relative(source, path).split(/[\\/]/u).includes(part)) });
  const patches = [
    'src/hooks/useImport.ts', 'src/hooks/useExport.ts', 'src/hooks/useGlobalHotkey.ts', 'src/views/Editor/CanvasTool/index.vue',
    'src/views/Editor/Thumbnails/index.vue', 'src/views/Editor/Toolbar/common/RichTextBase.vue', 'vite.config.ts', 'src/main.ts',
    'src/views/components/element/ProsemirrorEditor.vue',
  ];
  for (const file of patches) await writeFile(join(workdir, file), adaptSource(file, await readFile(join(workdir, file), 'utf8')));
  const overrides = {
    'OfficeApp.vue': 'src/App.vue', 'office-protocol.mjs': 'src/office-protocol.mjs', 'office-protocol.d.mts': 'src/office-protocol.d.mts',
    'Editor.vue': 'src/views/Editor/index.vue', 'EditorHeader.vue': 'src/views/Editor/EditorHeader/index.vue',
    'services.ts': 'src/services/index.ts', 'usePasteDataTransfer.ts': 'src/hooks/usePasteDataTransfer.ts', 'font.ts': 'src/configs/font.ts', 'index.html': 'index.html',
  };
  for (const [from, to] of Object.entries(overrides)) await cp(join(integration, 'overrides', from), join(workdir, to));
  const npm = process.platform === 'win32' ? 'npm.cmd' : 'npm';
  run(npm, ['ci', '--ignore-scripts', '--no-audit', '--no-fund'], workdir);
  const dependencyAudit = await auditProduction(workdir, npm);
  run(join(workdir, 'node_modules', '.bin', process.platform === 'win32' ? 'vue-tsc.cmd' : 'vue-tsc'), ['--noEmit', '-p', 'tsconfig.app.json'], workdir);
  run(npm, ['run', 'build-only', '--', '--base', '/presentation/'], workdir);
  // The validated destination is exclusively this component's generated browser output.
  await rm(output, { recursive: true, force: true });
  await mkdir(output, { recursive: true });
  await cp(join(workdir, 'dist'), output, { recursive: true });
  await cp(join(source, 'LICENSE'), join(output, 'LICENSE.txt'));
  const archiveSource = `${workdir}.corresponding-source`;
  await mkdir(archiveSource, { recursive: true });
  await cp(workdir, join(archiveSource, 'pptist'), { recursive: true,
    filter: path => !['node_modules', 'dist', '.corresponding-source', '.git'].some(part => relative(workdir, path).split(/[\\/]/u).includes(part)) });
  await cp(integration, join(archiveSource, 'integration'), { recursive: true });
  run('tar', ['--exclude=pptist/src/assets/fonts', '--exclude=pptist/public', '-czf', join(output, 'source.tar.gz'), '-C', archiveSource, 'pptist', 'integration'], workdir);
  const image = await stat(join(output, 'source.tar.gz'));
  if (image.size < 1000) throw new Error('PPTist corresponding source archive is incomplete.');
  await writeFile(join(output, 'component.json'), JSON.stringify({ name: 'PPTist', license: 'AGPL-3.0-only', upstream: 'https://github.com/pipipi-pikachu/PPTist',
    commit: sourceCommit, lockSha256: createHash('sha256').update(npmLock).digest('hex'), correspondingSource: 'source.tar.gz',
    sourceArchiveSha256: createHash('sha256').update(await readFile(join(output, 'source.tar.gz'))).digest('hex'),
    productionDependencyAudit: 'PASS', productionPackageCount: dependencyAudit.packageCount, nativeEditablePptx: true }, null, 2) + '\n');
  const { notices, ...auditJson } = dependencyAudit;
  await writeFile(join(output, 'production-dependency-audit.json'), JSON.stringify(auditJson, null, 2) + '\n');
  await writeFile(join(output, 'THIRD-PARTY-NOTICES.txt'), notices);
  console.log(`PPTist local editor and corresponding source built: ${output}`);
}

if (process.argv[1] && resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  const options = Object.fromEntries(process.argv.slice(2).map(arg => { const at = arg.indexOf('='); if (!arg.startsWith('--') || at < 3) throw new Error('Use --source=PATH --workdir=PATH --output=PATH'); return [arg.slice(2, at), arg.slice(at + 1)]; }));
  if (!options.source || !options.workdir || !options.output) throw new Error('Use --source=PATH --workdir=PATH --output=PATH');
  await buildPptist(options);
}
