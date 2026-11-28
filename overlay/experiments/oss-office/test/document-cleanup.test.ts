import assert from 'node:assert/strict';
import { randomUUID } from 'node:crypto';
import { mkdir, mkdtemp, readFile, rm, rmdir, symlink, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import test from 'node:test';
import { DocumentStore } from '../src/server/store.js';

test('permanent document cleanup removes all content and images, preserves other files and is idempotent', async t => {
  const directory = await mkdtemp(join(tmpdir(), 'office-document-cleanup-'));
  const store = new DocumentStore(directory); await store.initialize();
  t.after(async () => { await store.close(); await rm(directory, { recursive: true, force: true }); });
  const removed = randomUUID(), kept = randomUUID(), native = randomUUID();
  await store.create({ id: removed, nodeId: randomUUID(), title: 'Removed', schemaVersion: 1 }, Uint8Array.of(1));
  await store.create({ id: kept, nodeId: randomUUID(), title: 'Kept', schemaVersion: 1 }, Uint8Array.of(2));
  await store.create({ id: native, nodeId: randomUUID(), title: 'Native', schemaVersion: 1, kind: 'doc' }, Buffer.from('{}'));
  const image = await store.writeAsset(removed, Uint8Array.from([137, 80, 78, 71, 13, 10, 26, 10]), 'image/png');
  await store.removeDocument(removed); await store.removeDocument(removed); await store.removeDocument(native);
  await assert.rejects(readFile(join(directory, 'documents', removed, 'assets', image.id + '.bin')), { code: 'ENOENT' });
  await assert.rejects(store.record(removed)); await assert.rejects(store.record(native));
  assert.equal((await store.record(kept)).title, 'Kept');
  await assert.rejects(store.removeDocument('../outside'));
});

test('cleanup refuses a symlink target and never traverses into its external directory', async t => {
  const directory = await mkdtemp(join(tmpdir(), 'office-cleanup-links-'));
  const outside = await mkdtemp(join(tmpdir(), 'office-cleanup-outside-'));
  const store = new DocumentStore(directory); await store.initialize();
  t.after(async () => { await store.close(); await rm(directory, { recursive: true, force: true }); await rm(outside, { recursive: true, force: true }); });
  const id = randomUUID(); await writeFile(join(outside, 'keep.txt'), 'keep');
  await symlink(outside, join(directory, 'documents', id), 'dir');
  await assert.rejects(store.removeDocument(id), /unexpected document cleanup target/u);
  assert.equal(await readFile(join(outside, 'keep.txt'), 'utf8'), 'keep');
});

test('cleanup refuses a redirected documents parent and cannot remove files after releasing its ownership lock', async t => {
  const directory = await mkdtemp(join(tmpdir(), 'office-cleanup-parent-'));
  const outside = await mkdtemp(join(tmpdir(), 'office-cleanup-parent-outside-'));
  const store = new DocumentStore(directory); await store.initialize();
  t.after(async () => { await store.close(); await rm(directory, { recursive: true, force: true }); await rm(outside, { recursive: true, force: true }); });
  const id = randomUUID(); await mkdir(join(outside, id)); await writeFile(join(outside, id, 'keep.txt'), 'keep');
  await rmdir(join(directory, 'documents')); await symlink(outside, join(directory, 'documents'), 'dir');
  await assert.rejects(store.removeDocument(id), /redirected document directory/u);
  await store.close();
  await assert.rejects(store.removeDocument(id), /document store is not open/u);
  assert.equal(await readFile(join(outside, id, 'keep.txt'), 'utf8'), 'keep');
});
