import assert from 'node:assert/strict';
import { test } from 'node:test';
import { assertNotDelegatedPageWrite, isDelegatedHtmlPageFilename } from '../../../apps/workspace/server/src/modules/blobs/html-view-guard.js';
import type { Principal } from '../../../apps/workspace/server/src/modules/identity/identity.types.js';

test('reserved HTML page filename policy needs no rendering SDK', () => {
  for (const name of ['page.univer.html', 'page.UNIVER.HTML', ' page.univer.html', '.univer.html', 'folder/page.univer.html']) {
    assert.equal(isDelegatedHtmlPageFilename(name), true, name);
  }
  for (const name of ['page.univer.html ', 'page.univer.html?x', 'page.univer.html.bak', 'a.html', 'sheet.xlsx']) {
    assert.equal(isDelegatedHtmlPageFilename(name), false, name);
  }
  const actor: Principal = { tokenIssued: true, user: { id: 'fixture', username: 'fixture', displayName: 'Fixture', avatarUrl: null, kind: 'human' }, writeSource: null };
  assert.throws(() => assertNotDelegatedPageWrite(actor, ['report.univer.html']), (error: any) => error.code === 'HTML_VIEW_DRAFT_REQUIRED' && error.status === 403);
  assert.doesNotThrow(() => assertNotDelegatedPageWrite(actor, ['report.xlsx']));
  assert.doesNotThrow(() => assertNotDelegatedPageWrite({ ...actor, tokenIssued: false }, ['report.univer.html']));
});
