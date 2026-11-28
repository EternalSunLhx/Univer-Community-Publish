import { mkdir, readdir } from 'node:fs/promises';
import { resolve } from 'node:path';
import { execFileSync } from 'node:child_process';
import { readFile } from 'node:fs/promises';

const [planPath, directory] = process.argv.slice(2);
if (!planPath || !directory || process.argv.length !== 4) throw new Error('Use fetch.mjs PLAN EMPTY_SOURCE_DIRECTORY');
const plan = JSON.parse(await readFile(planPath, 'utf8'));
const identity = plan.components?.pptist?.identity;
if (!identity || identity.repository !== 'pipipi-pikachu/PPTist'
  || !/^[a-f0-9]{40}$/u.test(identity.commit ?? '') || !/^[a-f0-9]{40}$/u.test(identity.tree ?? '')) {
  throw new Error('The verified plan must select the exact official PPTist commit and tree.');
}
const target = resolve(directory);
await mkdir(target, { recursive: true });
if ((await readdir(target)).length) throw new Error('PPTist source must use a new empty directory.');
const git = (...args) => execFileSync('git', args, { cwd: target, encoding: 'utf8', stdio: ['ignore', 'pipe', 'pipe'] }).trim();
git('init', '-q');
git('-c', 'credential.helper=', 'fetch', '--depth=1', '--no-tags', 'https://github.com/pipipi-pikachu/PPTist.git', identity.commit);
git('-c', 'core.autocrlf=false', 'checkout', '-q', '--detach', identity.commit);
if (git('rev-parse', 'HEAD') !== identity.commit || git('rev-parse', 'HEAD^{tree}') !== identity.tree) throw new Error('PPTist source differs from the selected official identity.');
console.log(`Verified official PPTist source: ${identity.commit}`);
