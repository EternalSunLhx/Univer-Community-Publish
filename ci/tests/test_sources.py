from __future__ import annotations

import base64
import copy
import hashlib
import json
from pathlib import Path
import tempfile
import unittest
from urllib.parse import unquote

from ci import release_common as common
from ci import watch
from ci.tests.test_watch import CONFIG, COMPONENTS, SOURCE, OLD, FakeApi, publication, receipt


TAG_SPEC = {'id': 'sanitize-html', 'repository': 'apostrophecms/apostrophe', 'source': 'tags',
            'tag_prefix': 'sanitize-html@',
            'tag_pattern': r'sanitize-html@([0-9]+\.[0-9]+\.[0-9]+)', 'packages': ['sanitize-html'],
            'package_path': 'packages/sanitize-html/package.json', 'package_name': 'sanitize-html'}
BRANCH_SPEC = {'id': 'pptist', 'repository': 'pipipi-pikachu/PPTist', 'source': 'branch', 'branch': 'master',
               'packages': [], 'package_path': 'package.json', 'package_name': 'pptist'}
SOURCE_CONFIG = copy.deepcopy(CONFIG)
SOURCE_CONFIG['components'] += [TAG_SPEC, BRANCH_SPEC]
DATE = '2026-11-27T10:00:00Z'
TAG_SHA, BRANCH_SHA, NEXT_SHA = '1' * 40, '2' * 40, '3' * 40


class SourceApi(FakeApi):
    def __init__(self):
        super().__init__()
        self.tag_commit = TAG_SHA; self.branch_commit = BRANCH_SHA
        self.head_reads = 0; self.change_second_head = False
        self.tag_package_version = '2.18.2'; self.branch_package_version = '2.0.0'
        self.tags = ['v4.0.0', 'sanitize-html@2.18.1', 'sanitize-html@2.18.2-alpha.1',
                     'sanitize-html@2.18.2', '@apostrophecms/sanitize-html-stable@2.99.0']
        self.bad_blob = False

    def request(self, method, path, data=None):
        for spec in (TAG_SPEC, BRANCH_SPEC):
            prefix = '/repos/' + spec['repository'] + '/'
            if not path.startswith(prefix):
                continue
            self.calls.append((method, path, data))
            assert method == 'GET' and data is None
            suffix = unquote(path[len(prefix):])
            if suffix.startswith('git/matching-refs/tags/'):
                prefix_name = suffix.removeprefix('git/matching-refs/tags/')
                return 200, [{'ref': 'refs/tags/' + name} for name in self.tags if name.startswith(prefix_name)]
            if suffix == 'git/ref/heads/master':
                self.head_reads += 1
                if self.change_second_head and self.head_reads == 2:
                    self.branch_commit = NEXT_SHA
                return 200, {'ref': 'refs/heads/master', 'object': {'type': 'commit', 'sha': self.branch_commit}}
            if suffix.startswith('git/ref/tags/'):
                tag = suffix.removeprefix('git/ref/tags/')
                return 200, {'ref': 'refs/tags/' + tag, 'object': {'type': 'commit', 'sha': self.tag_commit}}
            if suffix.startswith('git/commits/'):
                sha = suffix.rsplit('/', 1)[-1]
                return 200, {'sha': sha, 'tree': {'sha': '4' * 40}, 'committer': {'date': DATE},
                             'message': 'fix: preserve exported text\n\nDetailed implementation notes.'}
            if suffix.startswith('contents/'):
                path = suffix.split('?', 1)[0].removeprefix('contents/')
                version = self.tag_package_version if spec['source'] == 'tags' else self.branch_package_version
                raw = json.dumps({'name': spec['package_name'], 'version': version}).encode()
                sha = hashlib.sha1(b'blob ' + str(len(raw)).encode() + b'\0' + raw).hexdigest()
                return 200, {'type': 'file', 'path': path, 'encoding': 'base64', 'size': len(raw),
                             'sha': 'f' * 40 if self.bad_blob else sha,
                             'content': base64.b64encode(raw).decode() + '\n'}
            raise AssertionError('Unexpected source API read: ' + suffix)
        return super().request(method, path, data)


class SourceTests(unittest.TestCase):
    def setUp(self):
        temporary = tempfile.TemporaryDirectory(); self.addCleanup(temporary.cleanup)
        self.repo = Path(temporary.name)
        (self.repo / 'release-config.json').write_text(json.dumps(SOURCE_CONFIG), encoding='utf-8')
        self.api = SourceApi()

    def check(self, **kwargs):
        return watch.check_and_dispatch(self.api, self.repo, SOURCE,
                                        source_checker=lambda sha: sha in (SOURCE, OLD), **kwargs)

    def matrix(self):
        return common.components_snapshot(self.api, SOURCE_CONFIG)

    def writes(self):
        return [call for call in self.api.calls if call[0] != 'GET']

    def test_official_monorepo_tag_selects_package_version_without_fabricating_a_release(self):
        value = common.component_snapshot(self.api, TAG_SPEC)
        identity = value['identity']
        self.assertEqual(value['version'], '2.18.2')
        self.assertEqual(identity['tag'], 'sanitize-html@2.18.2')
        self.assertEqual(identity['kind'], 'tag')
        self.assertEqual(identity['commit'], TAG_SHA)
        self.assertEqual(identity['html_url'], 'https://github.com/apostrophecms/apostrophe/tree/sanitize-html@2.18.2')
        self.assertNotIn('release_id', identity); self.assertNotIn('published_at', identity)
        self.assertTrue(any('%40' in path for _, path, _ in self.api.calls))

    def test_branch_identity_and_version_are_read_from_the_immutable_selected_commit(self):
        value = common.component_snapshot(self.api, BRANCH_SPEC)
        self.assertEqual(value['version'], '2.0.0'); self.assertEqual(value['identity']['branch'], 'master')
        self.assertEqual(value['identity']['commit'], BRANCH_SHA)
        self.assertNotIn('tag', value['identity']); self.assertNotIn('release_id', value['identity'])
        paths = [path for _, path, _ in self.api.calls]
        self.assertIn('/repos/pipipi-pikachu/PPTist/contents/package.json?ref=' + BRANCH_SHA, paths)

    def test_same_package_version_new_branch_commit_dispatches_a_real_new_build(self):
        before = self.matrix(); old_fingerprint = common.components_fingerprint(before)
        self.api.releases = [publication(receipt(components=before))]
        self.api.branch_commit = NEXT_SHA
        result = self.check()
        self.assertTrue(result['dispatched']); self.assertEqual(len(self.writes()), 1)
        self.assertEqual(result['components']['pptist']['version'], before['pptist']['version'])
        self.assertNotEqual(result['fingerprint'], old_fingerprint)
        self.assertEqual(self.writes()[0][2]['inputs']['expected_fingerprint'], result['fingerprint'])

    def test_unchanged_branch_and_tag_skip_with_a_verified_complete_receipt(self):
        current = self.matrix(); self.api.releases = [publication(receipt(components=current))]
        result = self.check()
        self.assertFalse(result['needs_build']); self.assertEqual(result['reason'], 'published')
        self.assertEqual(self.writes(), [])

    def test_moved_stable_tag_fails_before_dispatch_instead_of_rebuilding_mutated_version(self):
        before = self.matrix(); self.api.releases = [publication(receipt(components=before))]
        self.api.tag_commit = NEXT_SHA
        with self.assertRaisesRegex(ValueError, 'immutable identity'):
            self.check()
        self.assertEqual(self.writes(), [])

    def test_branch_moving_while_dispatch_is_prepared_stops_before_any_write(self):
        self.api.change_second_head = True
        with self.assertRaisesRegex(ValueError, 'matrix changed'):
            self.check()
        self.assertEqual(self.writes(), [])

    def test_verify_branch_bytes_remain_valid_after_head_advances_and_tag_move_is_rejected(self):
        branch = common.component_snapshot(self.api, BRANCH_SPEC)['identity']
        tag = common.component_snapshot(self.api, TAG_SPEC)['identity']
        self.api.branch_commit = NEXT_SHA; head_reads = self.api.head_reads
        self.assertEqual(common.verify_component_source(self.api, branch), branch)
        self.assertEqual(self.api.head_reads, head_reads)
        self.api.tag_commit = NEXT_SHA
        with self.assertRaisesRegex(ValueError, 'immutable selected'):
            common.verify_component_source(self.api, tag)

    def test_package_manifest_must_match_name_version_and_git_blob(self):
        self.api.tag_package_version = '4.0.0'
        with self.assertRaisesRegex(ValueError, 'tag and its package version'):
            common.component_snapshot(self.api, TAG_SPEC)
        self.api.tag_package_version = '2.18.2'; self.api.bad_blob = True
        with self.assertRaisesRegex(ValueError, 'Git blob identity'):
            common.component_snapshot(self.api, BRANCH_SPEC)
        self.api.bad_blob = False; self.api.branch_package_version = '2.1.0-beta.1'
        with self.assertRaisesRegex(ValueError, 'name/version'):
            common.component_snapshot(self.api, BRANCH_SPEC)

    def test_source_kind_repository_ref_and_identity_fields_cannot_be_forged(self):
        matrix = self.matrix()
        for key, field, value in [('pptist', 'kind', 'tag'), ('pptist', 'branch', 'main'),
                                  ('sanitize-html', 'tag', 'v4.0.0'), ('sanitize-html', 'repository', 'other/repo'),
                                  ('pptist', 'release_id', 123), ('sanitize-html', 'published_at', DATE)]:
            changed = copy.deepcopy(matrix); changed[key]['identity'][field] = value
            with self.subTest(key=key, field=field), self.assertRaises(ValueError):
                common.validate_components(changed, SOURCE_CONFIG)

    def test_old_release_identity_and_receipt_contract_is_unchanged(self):
        common.validate_components(COMPONENTS, CONFIG)
        for item in COMPONENTS.values():
            self.assertEqual(set(item['identity']), common.SNAPSHOT_FIELDS)
            self.assertNotIn('kind', item['identity'])
        old = receipt()
        self.assertIs(common.validate_receipt(old), old)

    def test_registry_rejects_branch_tag_impersonation_and_unbound_package_path(self):
        for field, value in [('tag_pattern', r'v([0-9]+\.[0-9]+\.[0-9]+)'),
                             ('branch', '../main'), ('package_path', '../package.json'),
                             ('package_name', ''), ('source', 'npm')]:
            config = copy.deepcopy(SOURCE_CONFIG); config['components'][-1][field] = value
            with self.subTest(field=field), self.assertRaises(ValueError):
                common.component_specs(config)


if __name__ == '__main__':
    unittest.main()
