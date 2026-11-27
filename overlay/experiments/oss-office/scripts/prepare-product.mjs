import { existsSync } from 'node:fs';
import { mkdir, readFile, symlink } from 'node:fs/promises';
import { resolve, relative } from 'node:path';
import { fileURLToPath } from 'node:url';

const application = fileURLToPath(new URL('../', import.meta.url));
const product = resolve(application, '../../apps/workspace');
const schema = resolve(product, 'server/src/db/sqlite/schema.sql');
if (!existsSync(schema)) throw new Error('Keep the supplied apps/workspace product sources alongside experiments/oss-office.');
const manifest = JSON.parse(await readFile(resolve(product, 'package.json'), 'utf8'));
if (manifest.type !== 'module') throw new Error('Workspace product sources must retain their ESM package boundary.');
const modules = resolve(product, 'node_modules');
if (!existsSync(modules)) {
  await mkdir(product, { recursive: true });
  // Selected server-side product modules share this application's dependency
  // graph. This does not compose or build the original Workspace Browser.
  const target = process.platform === 'win32' ? resolve(application, 'node_modules') : relative(product, resolve(application, 'node_modules'));
  await symlink(target, modules, process.platform === 'win32' ? 'junction' : 'dir');
}
