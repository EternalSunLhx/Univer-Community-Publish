from __future__ import annotations

import copy
from datetime import datetime, timezone
import json
from pathlib import Path
import subprocess
import tempfile
import unittest
from unittest.mock import patch

from ci import release_common as common
from ci import watch

TARGET = 'EternalSunLhx/Univer-Community-Publish'
SOURCE, OLD, COMMIT, TREE, TAG_OBJECT = ('a' * 40, 'b' * 40, 'c' * 40, 'd' * 40, 'e' * 40)
CONFIG = {'schema_version': 1, 'repository': TARGET, 'upstream': common.UPSTREAM, 'workflow': common.WORKFLOW,
          'image': 'ghcr.io/eternalsunlhx/univer-community', 'platform': 'linux/amd64', 'components': [
              {'id': 'workspace', 'repository': common.UPSTREAM, 'tag_pattern': r'v([0-9]+\.[0-9]+\.[0-9]+)'},
              {'id': 'ws', 'repository': 'websockets/ws', 'tag_pattern': r'v?([0-9]+\.[0-9]+\.[0-9]+)'},
              {'id': 'node', 'repository': 'nodejs/node', 'tag_pattern': r'v([0-9]+\.[0-9]+\.[0-9]+)'}]}
UP = {'repository': common.UPSTREAM, 'release_id': 17, 'tag': 'v0.23.0', 'tag_object': COMMIT, 'commit': COMMIT,
      'tree': TREE, 'published_at': '2026-11-20T10:00:00Z', 'html_url': 'https://github.com/dream-num/univer-workspace/releases/tag/v0.23.0'}
COMPONENTS = {'workspace': {'identity': UP, 'version': '0.23.0', 'summary': 'Workspace changes'}}
for _key, _repo, _tag, _version in (('ws', 'websockets/ws', '8.19.0', '8.19.0'), ('node', 'nodejs/node', 'v26.1.0', '26.1.0')):
    COMPONENTS[_key] = {'identity': {**UP, 'repository': _repo, 'release_id': 18 if _key == 'ws' else 19,
                       'tag': _tag, 'html_url': f'https://github.com/{_repo}/releases/tag/{_tag}'},
                       'version': _version, 'summary': _key + ' changes'}
FINGERPRINT = common.components_fingerprint(COMPONENTS)
NOW = datetime(2026, 11, 28, 0, 30, 42, tzinfo=timezone.utc)


class FakeApi:
    def __init__(self):
        self.calls = []; self.releases = []; self.runs = []; self.source = SOURCE
        self.release = {'id': UP['release_id'], 'tag_name': UP['tag'], 'draft': False, 'prerelease': False,
                        'published_at': UP['published_at'], 'html_url': UP['html_url']}
        self.object = {'type': 'commit', 'sha': COMMIT}; self.annotations = {}; self.commit = COMMIT
        self.dispatch_status = 204; self.snapshots = 0; self.on_snapshot = None
        self.component_releases = {value['identity']['repository']: [{
            'id': value['identity']['release_id'], 'tag_name': value['identity']['tag'], 'draft': False, 'prerelease': False,
            'published_at': value['identity']['published_at'], 'html_url': value['identity']['html_url'], 'body': value['summary']
        }] for key, value in COMPONENTS.items() if key != 'workspace'}

    def request(self, method, path, data=None):
        self.calls.append((method, path, data))
        if method == 'POST':
            assert path == f'/repos/{TARGET}/actions/workflows/{common.WORKFLOW}/dispatches'
            assert data['ref'] == 'main' and set(data['inputs']) == {'official_tag', 'expected_commit', 'expected_fingerprint'}
            assert data['inputs']['official_tag'] == UP['tag'] and data['inputs']['expected_commit'] == self.commit
            assert common.SHA256.fullmatch(data['inputs']['expected_fingerprint'])
            return self.dispatch_status, None
        if path == f'/repos/{TARGET}/git/ref/heads/main':
            return 200, {'ref': 'refs/heads/main', 'object': {'type': 'commit', 'sha': self.source}}
        prefix = '/repos/' + common.UPSTREAM + '/'
        if path.startswith(prefix + 'releases?'):
            self.snapshots += 1
            if self.on_snapshot: self.on_snapshot(self)
            return 200, [copy.deepcopy(self.release)]
        if path in (prefix + 'releases/latest', prefix + 'releases/tags/' + UP['tag']):
            self.snapshots += 1
            if self.on_snapshot:
                self.on_snapshot(self)
            return 200, copy.deepcopy(self.release)
        if path == prefix + 'git/ref/tags/' + self.release['tag_name']:
            return 200, {'ref': 'refs/tags/' + self.release['tag_name'], 'object': copy.deepcopy(self.object)}
        if path.startswith(prefix + 'git/tags/'):
            return 200, copy.deepcopy(self.annotations[path.rsplit('/', 1)[-1]])
        if path == prefix + 'git/commits/' + self.commit:
            return 200, {'sha': self.commit, 'tree': {'sha': TREE}}
        for repository, releases in self.component_releases.items():
            component_prefix = '/repos/' + repository + '/'
            if path.startswith(component_prefix + 'releases?'):
                page = int(path.rsplit('=', 1)[-1]); return 200, copy.deepcopy(releases[(page-1)*100:page*100])
            if path.startswith(component_prefix + 'git/ref/tags/'):
                tag = path.rsplit('/', 1)[-1]
                return 200, {'ref': 'refs/tags/' + tag, 'object': {'type': 'commit', 'sha': COMMIT}}
            if path == component_prefix + 'git/commits/' + COMMIT:
                return 200, {'sha': COMMIT, 'tree': {'sha': TREE}}
        if path.startswith(f'/repos/{TARGET}/releases?'):
            page = int(path.rsplit('=', 1)[-1]); return 200, copy.deepcopy(self.releases[(page-1)*100:page*100])
        if path == f'/repos/{TARGET}/actions/workflows/{common.WORKFLOW}':
            return 200, {'id': 31, 'state': 'active', 'path': '.github/workflows/' + common.WORKFLOW}
        if path.startswith(f'/repos/{TARGET}/actions/workflows/31/runs?'):
            page = int(path.rsplit('=', 1)[-1]); return 200, {'workflow_runs': copy.deepcopy(self.runs[(page-1)*100:page*100])}
        raise AssertionError('Unexpected API read: ' + path)


class VersionApi:
    def __init__(self, releases=None, tags=None):
        self.releases = releases or []; self.tags = tags or []; self.calls = []

    def request(self, method, path, data=None):
        self.calls.append((method, path, data))
        assert method == 'GET' and data is None
        page = int(path.rsplit('=', 1)[-1])
        values = self.releases if '/releases?' in path else self.tags
        return 200, copy.deepcopy(values[(page-1)*100:page*100])


def attempt(**changes):
    run = {'id': 81, 'run_number': 5, 'event': 'workflow_dispatch', 'head_branch': 'main', 'head_sha': OLD,
           'workflow_id': 31, 'path': '.github/workflows/' + common.WORKFLOW, 'repository': {'full_name': TARGET},
           'display_title': 'Workspace v0.23.0 build 5 components ' + FINGERPRINT, 'created_at': '2026-11-20T11:00:00Z',
           'html_url': f'https://github.com/{TARGET}/actions/runs/81', 'status': 'completed', 'conclusion': 'failure'}
    run.update(changes); return run


def receipt(**changes):
    value = {'schema_version': 1, 'status': 'complete', 'upstream': copy.deepcopy(UP), 'maintenance_sha': OLD,
             'run_id': 81, 'run_number': 5, 'image_digest': 'sha256:' + '1'*64, 'archive_sha256': '2'*64,
             'components': copy.deepcopy(COMPONENTS)}
    value.update(changes)
    if 'upstream' in changes and 'components' not in changes:
        value['components']['workspace']['identity'] = copy.deepcopy(value['upstream'])
    value['fingerprint'] = changes.get('fingerprint', common.components_fingerprint(value['components']))
    return value


def publication(value=None, **changes):
    value = value or receipt(); tag = common.receipt_publication_tag(value)
    release = {'id': 22, 'tag_name': tag, 'draft': False, 'prerelease': False,
               'html_url': f'https://github.com/{TARGET}/releases/tag/{tag}',
               'body': 'Downloads\n' + common.RECEIPT_PREFIX + json.dumps(value) + ' -->'}
    release.update(changes); return release


class WatchTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory(); self.repo = Path(self.temp.name)
        (self.repo / 'release-config.json').write_text(json.dumps(CONFIG), encoding='utf-8')
        self.api = FakeApi()

    def tearDown(self):
        self.temp.cleanup()

    def check(self, **kwargs):
        return watch.check_and_dispatch(self.api, self.repo, SOURCE, source_checker=lambda sha: sha in (SOURCE, OLD), **kwargs)

    def posts(self):
        return [call for call in self.api.calls if call[0] != 'GET']

    def test_first_stable_dispatch_is_only_explicit_pinned_main_workflow(self):
        result = self.check(); self.assertTrue(result['dispatched']); self.assertEqual(len(self.posts()), 1)
        self.assertEqual(result['upstream'], UP); self.assertEqual(self.api.snapshots, 2)

    def test_probe_has_no_writes(self):
        self.assertTrue(self.check(probe=True)['needs_build']); self.assertEqual(self.posts(), [])

    def test_component_update_rebuilds_same_workspace_despite_old_receipt_and_attempt(self):
        self.api.releases = [publication()]; self.api.runs = [attempt()]
        newer = self.api.component_releases['websockets/ws'][0]
        newer.update(id=25, tag_name='8.20.0', html_url='https://github.com/websockets/ws/releases/tag/8.20.0')
        result = self.check()
        self.assertTrue(result['dispatched']); self.assertEqual(result['upstream'], UP)
        self.assertEqual(result['components']['ws']['version'], '8.20.0')
        self.assertNotEqual(result['fingerprint'], FINGERPRINT)
        self.assertEqual(self.posts()[0][2]['inputs']['expected_fingerprint'], result['fingerprint'])

    def test_generic_components_select_numeric_max_stable_and_ignore_false_marked_alpha(self):
        repository = 'nodejs/node'; existing = self.api.component_releases[repository][0]
        def node_release(tag, number):
            return {**existing, 'tag_name': tag, 'id': number,
                    'html_url': f'https://github.com/{repository}/releases/tag/{tag}'}
        self.api.component_releases[repository] = [node_release('v24.9.0', 21), node_release('v27.0.0-alpha.1', 22),
            node_release('v24.10.0', 23), node_release('v26.1.0', 24), {**node_release('v28.0.0', 25), 'prerelease': True}]
        result = common.components_snapshot(self.api, CONFIG)
        self.assertEqual(result['node']['version'], '26.1.0')
        self.assertEqual(result['ws']['identity']['tag'], '8.19.0')

    def test_component_selection_reads_next_page_instead_of_assuming_release_date_order(self):
        old = self.api.component_releases['nodejs/node'][0]
        self.api.component_releases['nodejs/node'] = [{**old, 'tag_name': 'nightly', 'id': index+100} for index in range(100)] + [old]
        self.assertEqual(common.components_snapshot(self.api, CONFIG)['node']['version'], '26.1.0')

    def test_summary_change_does_not_change_identity_or_trigger_build(self):
        self.api.releases = [publication()]
        self.api.component_releases['websockets/ws'][0]['body'] = '# Fixes\n' + ' '.join('word'+str(index) for index in range(60))
        result = self.check()
        self.assertEqual(result['reason'], 'published'); self.assertEqual(result['fingerprint'], FINGERPRINT)
        self.assertLessEqual(len(result['components']['ws']['summary'].split()), 24)
        self.assertEqual(self.posts(), [])

    def test_release_summary_skips_exceljs_greetings_and_contributors_for_real_fixes(self):
        body = '''## Dear ExcelJS Enthusiasts,
Your commitment helps our community. Thank you for sharing feedback!
Together, we innovate.
## Changelog Highlights:
* fix: conditional formatting loses number formats by @maintainer in https://github.com/exceljs/exceljs/pull/1
* Support inline string cells by @contributor in https://github.com/exceljs/exceljs/pull/2
## New Contributors
* @new made their first contribution in https://github.com/exceljs/exceljs/pull/2
**Full Changelog**: https://github.com/exceljs/exceljs/compare/v4.3.0...v4.4.0
'''
        summary = common._release_summary(body, 'exceljs 4.4.0')
        self.assertIn('conditional formatting loses number formats', summary)
        self.assertIn('inline string cells', summary)
        self.assertNotIn('commitment', summary); self.assertNotIn('Enthusiasts', summary)
        self.assertNotIn('first contribution', summary); self.assertNotIn('https://', summary)

    def test_release_summary_prefers_pino_runtime_compatibility_to_dev_dependency_bumps(self):
        body = '''## What's Changed
* build(deps-dev): bump typescript from 5.8 to 5.9 by @dependabot[bot] in https://example.invalid/1
* build(deps-dev): bump tsd from 0.32 to 0.33 by @dependabot[bot] in https://example.invalid/2
* Update for pino@10 by @maintainer in https://example.invalid/3
**Full Changelog**: https://example.invalid/compare
'''
        summary = common._release_summary(body, 'pino-http 11.0.0')
        self.assertEqual(summary, 'Update for pino@10')

    def test_release_summary_preserves_meaningful_opening_and_prioritizes_fix_security_performance(self):
        opening = 'Univer 1.6.2 expands worksheet protection and fixes Excel paste behavior.'
        self.assertEqual(common._release_summary(opening+'\n\n## Fixes\n- Fix a separate detail.', 'univer'), opening)
        body = '## Changes\n- chore: refresh release scripts\n- Fix paste selection\n- Security: prevent unauthorized access\n- Improve sorting performance'
        summary = common._release_summary(body, 'editor')
        self.assertTrue(summary.startswith('Security: prevent unauthorized access'))
        self.assertIn('Fix paste selection', summary); self.assertIn('sorting performance', summary)
        self.assertNotIn('release scripts', summary)

    def test_release_summary_labels_maintenance_and_does_not_invent_features_for_empty_notes(self):
        summary = common._release_summary('## Updates\n- build(deps-dev): bump eslint from 8 to 9', 'library 1.2.3')
        self.assertTrue(summary.startswith('Dependency/tooling maintenance:'))
        self.assertIn('eslint', summary)
        empty = common._release_summary('## New Contributors\n- @someone\n\n**Full Changelog**: https://example.invalid', 'library 1.2.3')
        self.assertIn('no specific changes listed', empty)
        self.assertNotIn('@someone', empty)

    def test_release_summary_has_both_word_and_character_limits_without_changing_fingerprints(self):
        for body in ('Fix '+'word '*100, '修复'+('长文本'*300), None):
            with self.subTest(body=str(body)[:20]):
                summary = common._release_summary(body, 'library 1.2.3')
                self.assertLessEqual(len(summary.split()), 24); self.assertLessEqual(len(summary), 400)
                matrix = copy.deepcopy(COMPONENTS); matrix['workspace']['summary'] = summary
                self.assertEqual(common.components_fingerprint(matrix), FINGERPRINT)

    def test_same_component_tag_with_new_release_identity_fails_instead_of_rebuilding(self):
        self.api.releases = [publication()]
        self.api.component_releases['websockets/ws'][0]['id'] = 100
        with self.assertRaisesRegex(ValueError, 'immutable identity'): self.check()
        self.assertEqual(self.posts(), [])

    def test_old_workspace_receipt_does_not_hide_changed_shared_component_tag(self):
        old_components = copy.deepcopy(COMPONENTS)
        old_components['workspace']['identity'].update(tag='v0.22.0', release_id=10,
            html_url='https://github.com/dream-num/univer-workspace/releases/tag/v0.22.0')
        old_components['workspace']['version'] = '0.22.0'
        self.api.releases = [publication(receipt(upstream=old_components['workspace']['identity'], components=old_components))]
        self.api.component_releases['nodejs/node'][0]['published_at'] = '2026-11-21T10:00:00Z'
        with self.assertRaisesRegex(ValueError, 'immutable identity'): self.check()

    def test_missing_component_forged_fingerprint_or_wrong_config_repository_are_rejected(self):
        matrix = copy.deepcopy(COMPONENTS); del matrix['ws']
        with self.assertRaises(ValueError): common.validate_components(matrix, CONFIG)
        matrix = copy.deepcopy(COMPONENTS); matrix['ws']['identity']['repository'] = 'unrelated/ws'
        matrix['ws']['identity']['html_url'] = 'https://github.com/unrelated/ws/releases/tag/8.19.0'
        with self.assertRaises(ValueError): common.validate_components(matrix, CONFIG)
        with self.assertRaises(ValueError): common.validate_receipt(receipt(fingerprint='f'*64))

    def test_unpinned_manual_attempt_does_not_suppress_a_known_component_matrix(self):
        self.api.runs = [attempt(display_title='Workspace v0.23.0 build 5 components manual')]
        self.assertTrue(self.check()['dispatched'])

    def test_component_matrix_change_between_reads_prevents_dispatch(self):
        def changed(api):
            if api.snapshots == 2:
                release = api.component_releases['websockets/ws'][0]
                release.update(id=25, tag_name='8.20.0', html_url='https://github.com/websockets/ws/releases/tag/8.20.0')
        self.api.on_snapshot = changed
        with self.assertRaisesRegex(ValueError, 'matrix changed'): self.check()
        self.assertEqual(self.posts(), [])

    def test_concurrent_publication_appearing_after_final_snapshot_prevents_dispatch(self):
        def published(api):
            if api.snapshots == 2: api.releases = [publication()]
        self.api.on_snapshot = published
        self.assertEqual(self.check()['reason'], 'publication_or_attempt_appeared')
        self.assertEqual(self.posts(), [])

    def test_original_annotated_tag_object_is_preserved(self):
        self.api.object = {'type': 'tag', 'sha': TAG_OBJECT}
        self.api.annotations[TAG_OBJECT] = {'sha': TAG_OBJECT, 'object': {'type': 'commit', 'sha': COMMIT}}
        self.assertEqual(common.stable_snapshot(self.api)['tag_object'], TAG_OBJECT)

    def test_exact_tag_selection_never_uses_latest(self):
        self.assertEqual(common.stable_snapshot(self.api, UP['tag']), UP)
        self.assertFalse(any(path.endswith('/latest') for _, path, _ in self.api.calls))

    def test_unstable_and_noncanonical_releases_stop_without_dispatch(self):
        for changes in ({'draft': True}, {'prerelease': True}, {'tag_name': 'v0.23.0-beta'}, {'tag_name': 'latest'},
                        {'html_url': 'https://evil.invalid/release'}, {'id': True}, {'published_at': '2026-11-20'}):
            with self.subTest(changes=changes):
                self.api = FakeApi(); self.api.release.update(changes)
                with self.assertRaises((ValueError, AssertionError)):
                    self.check()
                self.assertEqual(self.posts(), [])

    def test_annotation_cycle_and_excessive_nesting_fail(self):
        self.api.object = {'type': 'tag', 'sha': TAG_OBJECT}
        self.api.annotations[TAG_OBJECT] = {'sha': TAG_OBJECT, 'object': dict(self.api.object)}
        with self.assertRaises(ValueError): common.stable_snapshot(self.api)
        for index in range(9):
            sha = f'{index:040x}'; next_sha = f'{index+1:040x}'
            self.api.annotations[sha] = {'sha': sha, 'object': {'type': 'tag', 'sha': next_sha}}
        self.api.object = {'type': 'tag', 'sha': f'{0:040x}'}
        with self.assertRaises(ValueError): common.stable_snapshot(self.api)

    def test_published_receipt_deduplicates_even_without_run_history(self):
        self.api.releases = [publication()]
        result = self.check(); self.assertEqual(result['reason'], 'published'); self.assertEqual(self.posts(), [])
        self.assertFalse(any('/actions/workflows/' in path for _, path, _ in self.api.calls))

    def test_clean_migrated_public_tag_deduplicates_the_original_component_matrix(self):
        value = receipt(schema_version=2, publication_version='20261128-0812', release_tag='univer-community-20261128-0812',
                        image_tag=common.publication_tag(UP, 5))
        self.api.releases = [publication(value)]
        result = self.check()
        self.assertEqual(result['reason'], 'published')
        self.assertEqual(result['publication']['tag'], 'univer-community-20261128-0812')
        self.assertEqual(value['image_tag'], 'workspace-v0.23.0-build.5')
        self.assertEqual(result['fingerprint'], FINGERPRINT)
        self.assertEqual(self.posts(), [])

    def test_v2_public_version_can_be_independent_while_clean_image_matches_public_tag(self):
        value = receipt(schema_version=2, publication_version='20261128-0830', release_tag='univer-community-20261128-0830',
                        image_tag='univer-community-20261128-0830')
        self.assertEqual(common.validate_receipt(value), value)
        self.assertEqual(common.receipt_publication_tag(value), 'univer-community-20261128-0830')
        self.api.releases = [publication(value)]
        self.assertEqual(self.check()['reason'], 'published')
        self.assertEqual(self.posts(), [])

    def test_v2_short_offline_image_and_raw_date_registry_tag_preserve_published_dedup(self):
        value = receipt(schema_version=2, publication_version='20261128-0830', release_tag='univer-community-20261128-0830',
                        image_tag='20261128-0830', offline_image='univer-community:20261128-0830')
        self.assertEqual(common.validate_receipt(value), value)
        self.api.releases = [publication(value)]
        self.assertEqual(self.check()['reason'], 'published')
        self.assertEqual(self.posts(), [])

    def test_v2_raw_date_image_requires_exact_short_alias_without_mixed_legacy_fields(self):
        valid = receipt(schema_version=2, publication_version='20261128-0830', release_tag='univer-community-20261128-0830',
                        image_tag='20261128-0830', offline_image='univer-community:20261128-0830')
        for invalid in ({key: value for key, value in valid.items() if key != 'offline_image'},
                        {**valid, 'offline_image': 'other:20261128-0830'},
                        {**valid, 'offline_image': 'ghcr.io/eternalsunlhx/univer-community:20261128-0830'},
                        {**valid, 'offline_image': 'univer-community:20261128-0831'},
                        {**valid, 'image_tag': valid['release_tag']},
                        {**valid, 'image_tag': common.publication_tag(UP, 5)}):
            with self.subTest(invalid=invalid):
                with self.assertRaises(ValueError): common.validate_receipt(invalid)

    def test_v2_receipt_rejects_forged_public_version_release_or_migrated_image_tag(self):
        valid = receipt(schema_version=2, publication_version='20261128-0830', release_tag='univer-community-20261128-0830',
                        image_tag=common.publication_tag(UP, 5))
        for key, invalid in (('publication_version', 'v0.1.0'), ('publication_version', '2026.11.28-0830'),
                             ('publication_version', '20261128-083000'), ('publication_version', '20260230-0830'),
                             ('release_tag', 'workspace-20261128-0830'), ('release_tag', 'univer-community-20261128-0830-build.5'),
                             ('image_tag', 'workspace-v0.23.0-build.4'), ('image_tag', 'univer-community-20261128-0831'),
                             ('schema_version', True)):
            with self.subTest(field=key, invalid=invalid):
                value = {**valid, key: invalid}
                with self.assertRaises(ValueError): common.validate_receipt(value)
        self.api.releases = [publication(valid, tag_name='workspace-v0.23.0-build.5')]
        with self.assertRaises(ValueError): self.check()
        self.assertEqual(self.posts(), [])

    def test_v1_history_still_parses_and_uses_the_original_unique_publication_tag(self):
        original = receipt()
        parsed = common.parse_receipt(common.RECEIPT_PREFIX+json.dumps(original)+' -->')
        self.assertEqual(parsed, original)
        self.assertNotIn('publication_version', parsed)
        self.assertEqual(common.receipt_publication_tag(parsed), 'workspace-v0.23.0-build.5')
        self.api.releases = [publication(original)]
        self.assertEqual(self.check()['reason'], 'published')
        self.assertEqual(self.posts(), [])

    def test_own_version_is_the_actual_beijing_minute_independent_of_upstream_version(self):
        api = VersionApi()
        self.assertEqual(common.next_publication_version(api, TARGET, NOW), '20261128-0830')
        self.assertEqual(common.community_tag('20261128-0830'), 'univer-community-20261128-0830')
        rollover = datetime(2026, 11, 27, 16, 1, 59, tzinfo=timezone.utc)
        self.assertEqual(common.next_publication_version(api, TARGET, rollover), '20261128-0001')

    def test_date_allocator_includes_drafts_and_bare_tags_without_inventing_a_counter(self):
        reserved = {'id': 22, 'tag_name': 'univer-community-20261128-0812', 'draft': True, 'body': '<!-- pending -->'}
        api = VersionApi([reserved], [{'name': 'univer-community-20261128-0829'}, {'name': 'univer-community-20261128-0828'}])
        self.assertEqual(common.next_publication_version(api, TARGET, NOW), '20261128-0830')
        self.assertEqual(len(api.calls), 2)

    def test_clean_published_matrix_and_pending_draft_versions_are_not_reused(self):
        complete = receipt(schema_version=2, publication_version='20261128-0812', release_tag='univer-community-20261128-0812',
                           image_tag='workspace-v0.23.0-build.5')
        for tag in ('univer-community-20261128-0830', 'univer-community-20261128-0831'):
            with self.subTest(tag=tag):
                api = VersionApi([publication(complete), {'id': 23, 'tag_name': tag, 'draft': True, 'body': 'reserved'}])
                with self.assertRaisesRegex(ValueError, 'already reserved or precedes'):
                    common.next_publication_version(api, TARGET, NOW)

    def test_legacy_semver_build_history_remains_readable_without_affecting_date_version(self):
        api = VersionApi([publication(receipt())], [{'name': 'workspace-v99.9.9-build.100'}])
        self.assertEqual(common.next_publication_version(api, TARGET, NOW), '20261128-0830')

    def test_version_allocator_rejects_malformed_receipts_or_forged_public_tags(self):
        complete = receipt(schema_version=2, publication_version='20261128-0812', release_tag='univer-community-20261128-0812',
                           image_tag='univer-community-20261128-0812')
        for release in ({'tag_name': 'univer-community-20261128-0812', 'body': common.RECEIPT_PREFIX+'{} -->'},
                        publication(complete, tag_name='univer-community-20261128-0813')):
            with self.subTest(release=release):
                with self.assertRaises(ValueError): common.next_publication_version(VersionApi([release]), TARGET, NOW)
        with self.assertRaises(ValueError):
            common.next_publication_version(VersionApi(tags=[{'name': 'univer-community-20260230-0830'}]), TARGET, NOW)

    def test_version_allocator_paginates_and_rejects_unknown_or_unbounded_history(self):
        unrelated = [{'id': index+100, 'tag_name': 'other-'+str(index), 'body': None} for index in range(100)]
        api = VersionApi(unrelated+[{'id': 1, 'tag_name': 'univer-community-20261128-0829', 'draft': True}])
        self.assertEqual(common.next_publication_version(api, TARGET, NOW), '20261128-0830')
        with self.assertRaises(ValueError): common.next_publication_version(VersionApi(unrelated*5), TARGET, NOW)
        class Unavailable:
            def request(inner, method, path, data=None): return 503, None
        with self.assertRaises(RuntimeError): common.next_publication_version(Unavailable(), TARGET, NOW)

    def test_publication_minute_rejects_noncalendar_dates_extra_seconds_and_naive_clocks(self):
        for invalid in ('2026.11.28-0830', '20261128-083000', '20260229-0830', '20261301-0830',
                        '20261128-2400', '20261128-0860', 'v0.1.0', '2026112-0830'):
            with self.subTest(invalid=invalid):
                with self.assertRaises(ValueError): common.checked_publication_version(invalid)
        self.assertEqual(common.checked_publication_version('20240229-2359'), '20240229-2359')
        with self.assertRaises(ValueError):
            common.next_publication_version(VersionApi(), TARGET, datetime(2026, 11, 28, 8, 30))

    def test_upstream_retarget_or_changed_release_identity_is_never_deduplicated(self):
        for field, value in (('commit', 'f'*40), ('tag_object', 'f'*40), ('tree', 'f'*40), ('release_id', 99),
                             ('published_at', '2026-11-21T10:00:00Z')):
            with self.subTest(field=field):
                self.api = FakeApi(); changed = copy.deepcopy(UP); changed[field] = value
                self.api.releases = [publication(receipt(upstream=changed))]
                with self.assertRaises(ValueError): self.check()
                self.assertEqual(self.posts(), [])

    def test_invalid_receipts_and_unpublished_or_foreign_builds_fail_closed(self):
        for invalid in (publication(draft=True), publication(tag_name='v0.23.0'),
                        publication(receipt(maintenance_sha='f'*40)), publication(receipt(run_id=True)),
                        publication(receipt(image_digest='sha256:bad')), publication(body=common.RECEIPT_PREFIX+'{} -->'),
                        publication(body=common.RECEIPT_PREFIX+'{}')):
            with self.subTest(invalid=invalid):
                self.api = FakeApi(); self.api.releases = [invalid]
                with self.assertRaises(ValueError): self.check()
                self.assertEqual(self.posts(), [])

    def test_pending_failed_cancelled_successful_attempts_require_no_automatic_retry(self):
        for status, conclusion in (('queued', None), ('in_progress', None), ('completed', 'failure'),
                                   ('completed', 'cancelled'), ('completed', 'success')):
            with self.subTest(status=status, conclusion=conclusion):
                self.api = FakeApi(); self.api.runs = [attempt(status=status, conclusion=conclusion)]
                result = self.check(); self.assertEqual(result['reason'], 'existing_attempt'); self.assertEqual(self.posts(), [])
                self.assertEqual(result['manual_retry_required'], status == 'completed')

    def test_unrelated_attempts_cannot_suppress_packaging(self):
        for changes in ({'repository': {'full_name': 'foreign/repo'}}, {'head_sha': 'f'*40}, {'workflow_id': 32},
                        {'workflow_id': True}, {'event': 'push'}, {'head_branch': 'feature'}, {'run_number': 6},
                        {'display_title': 'Workspace v0.22.0 build 5'}, {'created_at': '2026-11-19T10:00:00Z'}):
            with self.subTest(changes=changes):
                self.api = FakeApi(); self.api.runs = [attempt(**changes)]
                self.assertTrue(self.check()['dispatched'])

    def test_main_or_upstream_moving_between_reads_never_dispatches(self):
        def change(api):
            if api.snapshots == 1: api.source = OLD
        self.api.on_snapshot = change
        with self.assertRaises(ValueError): self.check()
        self.assertEqual(self.posts(), [])
        self.api = FakeApi()
        def retag(api):
            if api.snapshots == 2:
                api.commit = 'f'*40; api.object = {'type': 'commit', 'sha': api.commit}
        self.api.on_snapshot = retag
        with self.assertRaises(ValueError): self.check()
        self.assertEqual(self.posts(), [])

    def test_pagination_finds_receipt_and_legitimate_attempt_on_second_page(self):
        self.api.releases = [{'body': 'unrelated'} for _ in range(100)] + [publication()]
        self.assertEqual(self.check()['reason'], 'published')
        self.api = FakeApi(); self.api.runs = [attempt(display_title='unrelated') for _ in range(100)] + [attempt()]
        self.assertEqual(self.check()['reason'], 'existing_attempt')

    def test_unbounded_history_or_api_error_does_not_mean_no_prior_build(self):
        self.api.runs = [attempt(display_title='unrelated') for _ in range(500)]
        with self.assertRaises(ValueError): self.check()
        self.assertEqual(self.posts(), [])
        self.api = FakeApi(); original = self.api.request
        def unavailable(method, path, data=None):
            return (503, None) if '/releases?' in path else original(method, path, data)
        self.api.request = unavailable
        with self.assertRaises(RuntimeError): self.check()
        self.assertEqual(self.posts(), [])

    def test_rejected_dispatch_has_no_other_mutations(self):
        self.api.dispatch_status = 403
        with self.assertRaises(RuntimeError): self.check()
        self.assertEqual(len(self.posts()), 1)

    def test_public_api_rejects_foreign_host_and_redirects_without_exposing_token(self):
        api = common.Api('secret-fixture')
        for path in ('https://evil.invalid/repos/a/b/releases', '//evil.invalid/repos/a/b/releases', '/repos/a/b/../releases'):
            with self.assertRaises(ValueError): api.request('GET', path)
        self.assertIsNone(common.NoRedirect().redirect_request(None, None, 302, '', {}, 'https://evil.invalid'))
        from urllib.error import HTTPError
        with patch.object(api.opener, 'open', side_effect=HTTPError('https://api.github.com/test', 302, 'secret-fixture', {}, None)):
            self.assertEqual(api.request('GET', '/repos/a/b/releases'), (302, None))

    def test_real_git_ancestry_accepts_maintenance_history_not_unrelated_source(self):
        subprocess.run(['git', 'init', '-q', str(self.repo)], check=True)
        def git(*args):
            return subprocess.check_output(['git', '-C', str(self.repo), *args], text=True).strip()
        git('config', 'user.name', 'fixture'); git('config', 'user.email', 'fixture@example.invalid')
        git('add', 'release-config.json'); git('commit', '-qm', 'maintenance'); first = git('rev-parse', 'HEAD')
        (self.repo/'README').write_text('later', encoding='utf-8'); git('add', 'README'); git('commit', '-qm', 'later')
        latest = git('rev-parse', 'HEAD')
        self.assertTrue(watch.maintenance_snapshot(self.repo, first, latest, CONFIG))
        self.assertFalse(watch.maintenance_snapshot(self.repo, latest, first, CONFIG))


if __name__ == '__main__':
    unittest.main()
