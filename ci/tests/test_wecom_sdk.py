from __future__ import annotations

import base64
import copy
from datetime import datetime, timezone
import gzip
import hashlib
import io
import json
from pathlib import Path
import tarfile
import tempfile
import unittest
from unittest.mock import patch

from ci import wecom_sdk as sdk

ROOT = Path(__file__).resolve().parents[2]
TARGET = 'EternalSunLhx/Univer-Community-Publish'
SOURCE, TREE, OTHER = 'a' * 40, 'b' * 40, 'd' * 40
NOW = datetime(2026, 11, 28, tzinfo=timezone.utc)
UP = {'repository': 'dream-num/univer-workspace', 'release_id': 1, 'tag': 'v0.7.1',
      'tag_object': 'c' * 40, 'commit': 'c' * 40, 'tree': 'e' * 40,
      'published_at': '2026-11-20T10:00:00Z',
      'html_url': 'https://github.com/dream-num/univer-workspace/releases/tag/v0.7.1'}
TYPES = '''export declare function register(options: RegisterOptions): void;
export declare function ensureConfigReady(): Promise<void>;
export declare function checkJsApi(params: {jsApiList: string[]}): Promise<void>;
export declare function shareAppMessage(params: {title: string; desc: string; link: string; imgUrl: string}): Promise<void>;
interface RegisterOptions { getConfigSignature(url: string): {nonceStr: string; signature: string} }
export declare const SDK_VERSION: string;
export declare const env: {isWeCom: boolean};
'''


def artifact(ver='2.4.5', *, script=None, types=TYPES, extras=(), package=None):
    script = script if script is not None else (f"var ww = {{SDK_VERSION:'{ver}',env:{{isWeCom:false}},register(){{}},shareAppMessage(){{}},checkJsApi(){{}},ensureConfigReady(){{}}}};\n").encode()
    package = package or {'name': sdk.NAME, 'version': ver, 'license': 'MIT'}
    entries = [('package/package.json', json.dumps(package).encode()),
               ('package/dist/wecom.global.prod.js', script), ('package/types/index.d.ts', types.encode())]
    stream = io.BytesIO()
    with tarfile.open(fileobj=stream, mode='w:gz') as archive:
        for name, data in entries + list(extras):
            if isinstance(name, tarfile.TarInfo):
                archive.addfile(name, io.BytesIO(data) if data else None)
            else:
                member = tarfile.TarInfo(name); member.size = len(data); archive.addfile(member, io.BytesIO(data))
    blob = stream.getvalue()
    metadata = {'name': sdk.NAME, 'version': ver, 'license': 'MIT', 'dist': {
        'tarball': sdk.tarball(ver), 'integrity': 'sha512-' + base64.b64encode(hashlib.sha512(blob).digest()).decode()}}
    return metadata, blob


class Registry:
    def __init__(self, previous, candidate):
        self.calls = []; self.archive = candidate[1]
        old, new = previous[0], candidate[0]
        self.metadata = {'name': sdk.NAME, 'dist-tags': {'latest': new['version']},
                         'versions': {old['version']: copy.deepcopy(old), new['version']: copy.deepcopy(new)},
                         'time': {old['version']: '2026-01-01T00:00:00Z', new['version']: '2026-11-01T00:00:00Z'}}

    def get(self, url, limit):
        self.calls.append((url, limit))
        return json.dumps(self.metadata).encode() if url == sdk.REGISTRY else self.archive


class Api:
    def __init__(self, files):
        self.calls = []; self.source = SOURCE; self.blobs = {}; self.trees = {TREE: dict(files)}
        self.files = {SOURCE: dict(files)}; self.created = {}; self.runs = []
        self.dispatch_status = 204; self.patch_status = 200; self.history_message = 'Manual verified initial SDK pin'
        self.history_sha = None
        self.refs = 0; self.move_at = None; self.move_after_patch = False; self.run_state = 'active'

    def run(self, ref=SOURCE):
        return {'id': 101, 'workflow_id': 77, 'path': '.github/workflows/' + sdk.common.WORKFLOW,
                'repository': {'full_name': TARGET}, 'event': 'workflow_dispatch', 'head_branch': 'main',
                'head_sha': ref, 'status': 'queued', 'conclusion': None, 'display_title': 'Workspace v0.7.1 build 1 components manual'}

    def request(self, method, path, data=None):
        self.calls.append((method, path, copy.deepcopy(data)))
        prefix = f'/repos/{TARGET}/'
        if path == prefix + 'git/ref/heads/main':
            self.refs += 1
            if self.move_at == self.refs: self.source = OTHER
            return 200, {'ref': 'refs/heads/main', 'object': {'type': 'commit', 'sha': self.source, 'url': 'https://api.github.com/commit'}}
        if method == 'POST' and path == prefix + 'git/blobs':
            value = base64.b64decode(data['content']); sha = sdk.blob_sha(value); self.blobs[sha] = value
            return 201, {'sha': sha}
        if method == 'POST' and path == prefix + 'git/trees':
            files = dict(self.trees[data['base_tree']])
            for entry in data['tree']: files[entry['path']] = self.blobs[entry['sha']]
            sha = hashlib.sha1(json.dumps(data, sort_keys=True).encode()).hexdigest(); self.trees[sha] = files
            return 201, {'sha': sha}
        if method == 'POST' and path == prefix + 'git/commits':
            sha = hashlib.sha1(json.dumps(data, sort_keys=True).encode()).hexdigest()
            commit = {'sha': sha, 'tree': {'sha': data['tree']}, 'parents': [{'sha': item} for item in data['parents']]}
            self.created[sha] = commit; self.files[sha] = dict(self.trees[data['tree']]); self.history_message = data['message']
            self.history_sha = sha
            return 201, copy.deepcopy(commit)
        if method == 'PATCH' and path == prefix + 'git/refs/heads/main':
            assert data['force'] is False
            if self.patch_status != 200: self.source = OTHER; return self.patch_status, None
            self.source = data['sha']; result = {'ref': 'refs/heads/main', 'object': {'type': 'commit', 'sha': self.source}}
            if self.move_after_patch: self.source = OTHER
            return 200, result
        if path.startswith(prefix + 'git/commits/'):
            sha = path.rsplit('/', 1)[-1]
            return 200, self.created.get(sha, {'sha': sha, 'tree': {'sha': TREE}})
        if path.startswith(prefix + 'commits?'):
            return 200, [{'sha': self.history_sha or self.source, 'commit': {'message': self.history_message}}]
        if path == prefix + 'actions/workflows/' + sdk.common.WORKFLOW:
            return 200, {'id': 77, 'path': '.github/workflows/' + sdk.common.WORKFLOW, 'state': self.run_state}
        if path.startswith(prefix + 'actions/workflows/77/runs?'):
            page = int(path.rsplit('=', 1)[-1]); return 200, {'workflow_runs': copy.deepcopy(self.runs[(page - 1) * 100:page * 100])}
        if path.startswith(prefix + 'contents/'):
            filename, ref = path[len(prefix + 'contents/'):].split('?ref=')
            value = self.files.get(ref, {}).get(filename)
            if value is None: return 404, None
            return 200, {'type': 'file', 'path': filename, 'encoding': 'base64', 'size': len(value),
                         'content': base64.b64encode(value).decode(), 'sha': sdk.blob_sha(value)}
        if method == 'POST' and path == prefix + 'actions/workflows/' + sdk.common.WORKFLOW + '/dispatches':
            if self.dispatch_status == 204: self.runs.append(self.run(self.source))
            return self.dispatch_status, None
        raise AssertionError((method, path))


class WecomSdkTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory(); self.addCleanup(self.tmp.cleanup); self.repo = Path(self.tmp.name)
        (self.repo / 'release-config.json').write_bytes((ROOT / 'release-config.json').read_bytes())
        self.previous = artifact('2.4.4'); self.candidate = artifact()
        self.current, self.initial_files = sdk.unpack(self.previous[1], self.previous[0]); self.write_files(self.initial_files)
        self.registry = Registry(self.previous, self.candidate); self.api = Api(self.initial_files)

    def write_files(self, files):
        for path, data in files.items():
            target = self.repo / path; target.parent.mkdir(parents=True, exist_ok=True); target.write_bytes(data)

    def check(self, source=SOURCE):
        return sdk.check_and_dispatch(self.api, self.repo, source, registry=self.registry, upstream_resolver=lambda api: UP, now=NOW)

    def mutations(self):
        return [call for call in self.api.calls if call[0] != 'GET']

    def test_verified_stable_update_changes_only_four_pin_paths_and_explicitly_dispatches_full_pipeline(self):
        self.api.runs = [self.api.run(SOURCE)]  # Same old component matrix cannot deduplicate the new SDK.
        result = self.check(); self.assertTrue(result['updated']); self.assertTrue(result['dispatched'])
        self.assertEqual(result['version'], '2.4.5'); self.assertNotEqual(self.api.source, SOURCE)
        tree = next(data for method, path, data in self.api.calls if method == 'POST' and path.endswith('/git/trees'))
        new = sdk.validate_manifest(json.loads(self.api.files[self.api.source][sdk.MANIFEST]))
        self.assertEqual({entry['path'] for entry in tree['tree']}, {sdk.MANIFEST, sdk.CONSTANTS, sdk.sdk_path(new), sdk.sdk_path(new).rsplit('/', 1)[0] + '/LICENSE.txt'})
        self.assertIn(sdk.sdk_path(self.current), self.api.files[self.api.source], 'Old versions are retained, never recursively removed.')
        dispatch = self.api.calls[-1]
        self.assertEqual(dispatch[2], {'ref': 'main', 'inputs': {'official_tag': UP['tag'], 'expected_commit': UP['commit'], 'expected_maintenance': self.api.source}})
        self.assertEqual(sdk.current_pin(self.repo), self.current, 'Git data writes must not mutate the checkout or unrelated local files.')

    def test_unchanged_manually_pinned_sdk_does_not_write_or_dispatch(self):
        self.registry = Registry(self.previous, self.previous)
        result = self.check(); self.assertEqual(result['reason'], 'unchanged'); self.assertEqual(self.mutations(), [])
        self.assertEqual(len(self.registry.calls), 1)

    def test_failed_dispatch_is_retried_from_committed_pin_without_a_second_commit_then_deduplicated(self):
        self.api.dispatch_status = 500
        with self.assertRaisesRegex(RuntimeError, 'dispatch failed'): self.check()
        new_source = self.api.source; self.assertNotEqual(new_source, SOURCE)
        self.write_files(self.api.files[new_source]); self.api.dispatch_status = 204; self.api.calls.clear()
        result = self.check(new_source); self.assertFalse(result['updated']); self.assertTrue(result['dispatched'])
        self.assertEqual([call for call in self.mutations() if not call[1].endswith('/dispatches')], [])
        self.api.calls.clear(); result = self.check(new_source)
        self.assertEqual(result['reason'], 'existing-build'); self.assertEqual(self.mutations(), [])

    def test_ambiguous_dispatch_network_result_is_deduplicated_by_exact_sdk_build_snapshot(self):
        self.check(); new_source = self.api.source; self.write_files(self.api.files[new_source]); self.api.calls.clear()
        for state in ('queued', 'in_progress', 'completed'):
            with self.subTest(state=state):
                self.api.runs[-1]['status'] = state; self.api.runs[-1]['conclusion'] = 'success' if state == 'completed' else None
                result = self.check(new_source)
                self.assertEqual(result['reason'], 'existing-build'); self.assertEqual(self.mutations(), [])

    def test_pin_commit_followed_by_documentation_main_advance_recovers_using_the_current_head(self):
        self.api.move_after_patch = True
        with self.assertRaisesRegex(ValueError, 'main moved'): self.check()
        pin = self.api.history_sha; self.assertIsNotNone(pin)
        self.api.files[OTHER] = dict(self.api.files[pin]); self.write_files(self.api.files[OTHER])
        self.api.move_after_patch = False; self.api.calls.clear()
        result = self.check(OTHER)
        self.assertFalse(result['updated']); self.assertTrue(result['dispatched']); self.assertEqual(result['maintenance_sha'], OTHER)
        self.assertEqual(self.mutations()[-1][2]['inputs']['expected_maintenance'], OTHER)
        self.assertFalse(any(path.endswith('/git/blobs') for _, path, _ in self.mutations()))

    def test_main_movement_after_dispatch_does_not_permanently_deduplicate_a_guard_rejected_run(self):
        self.check(); pin = self.api.source; self.write_files(self.api.files[pin])
        self.api.source = OTHER; self.api.files[OTHER] = dict(self.api.files[pin]); self.api.calls.clear()
        stale = self.api.run(OTHER); stale['display_title'] += ' SDK ' + pin; stale['status'] = 'completed'
        self.api.runs = [stale]
        result = self.check(OTHER); self.assertTrue(result['dispatched'])
        self.assertEqual(self.mutations()[-1][2]['inputs']['expected_maintenance'], OTHER)
        self.api.calls.clear(); self.assertEqual(self.check(OTHER)['reason'], 'existing-build'); self.assertEqual(self.mutations(), [])

    def test_a_correct_old_checkout_that_failed_after_main_advanced_can_retry_the_new_head(self):
        self.check(); pin = self.api.source; self.write_files(self.api.files[pin])
        self.api.source = OTHER; self.api.files[OTHER] = dict(self.api.files[pin]); self.api.calls.clear()
        old = self.api.run(pin); old.update(status='completed', conclusion='failure')
        old['display_title'] += ' SDK ' + pin
        self.api.runs = [old]
        self.assertTrue(self.check(OTHER)['dispatched'])
        self.assertEqual(self.mutations()[-1][2]['inputs']['expected_maintenance'], OTHER)

    def test_same_head_failed_build_requires_manual_review_instead_of_hourly_retrying_a_broken_sdk(self):
        self.check(); pin = self.api.source; self.write_files(self.api.files[pin]); self.api.calls.clear()
        self.api.runs[-1].update(status='completed', conclusion='failure')
        result = self.check(pin)
        self.assertEqual(result['reason'], 'existing-build'); self.assertEqual(result['attempt']['conclusion'], 'failure')
        self.assertEqual(self.mutations(), [])

    def test_accepted_dispatch_with_no_observable_run_is_safely_retried_by_the_next_watcher(self):
        self.check(); source = self.api.source; self.write_files(self.api.files[source])
        self.api.runs.clear(); self.api.calls.clear()
        self.assertTrue(self.check(source)['dispatched'])
        self.assertEqual(len(self.mutations()), 1); self.assertTrue(self.mutations()[0][1].endswith('/dispatches'))

    def test_main_movement_before_or_during_fast_forward_never_force_pushes_or_dispatches(self):
        self.api.source = OTHER
        with self.assertRaisesRegex(ValueError, 'main moved'): self.check()
        self.assertEqual(self.mutations(), [])
        for mode in ('before-patch', 'patch-rejection', 'after-patch'):
            with self.subTest(mode=mode):
                self.api = Api(self.initial_files)
                if mode == 'before-patch': self.api.move_at = 3
                elif mode == 'patch-rejection': self.api.patch_status = 422
                else: self.api.move_after_patch = True
                with self.assertRaises((ValueError, RuntimeError)): self.check()
                self.assertFalse(any(path.endswith('/dispatches') for _, path, _ in self.mutations()))
                self.assertTrue(all(data.get('force') is False for method, _, data in self.mutations() if method == 'PATCH'))

    def test_pin_failure_never_dispatches_and_mismatched_git_blob_identity_is_rejected(self):
        original = self.api.request
        def request(method, path, data=None):
            status, value = original(method, path, data)
            if method == 'POST' and path.endswith('/git/blobs'): value['sha'] = OTHER
            return status, value
        self.api.request = request
        with self.assertRaisesRegex(ValueError, 'blob identity'): self.check()
        self.assertEqual(self.api.source, SOURCE); self.assertFalse(any(method == 'PATCH' for method, _, _ in self.api.calls))

    def test_beta_latest_is_ignored_while_downgrades_and_republished_versions_fail_closed(self):
        self.registry.metadata['dist-tags']['latest'] = '2.5.0-beta.1'
        self.assertEqual(self.check()['reason'], 'nonstable-latest'); self.assertEqual(self.mutations(), [])
        self.registry.metadata['dist-tags']['latest'] = '2.4.3'
        with self.assertRaisesRegex(ValueError, 'downgrade'): self.check()
        self.registry = Registry(self.previous, self.previous)
        self.registry.metadata['versions']['2.4.4']['dist']['integrity'] = 'sha512-' + base64.b64encode(b'x' * 64).decode()
        with self.assertRaisesRegex(ValueError, 'immutable'): self.check()
        self.assertEqual(self.mutations(), [])

    def test_registry_identity_license_url_version_time_and_integrity_are_strict(self):
        changes = [lambda r: r.update(name='some-other-sdk'), lambda r: r['versions']['2.4.5'].update(name='other'),
                   lambda r: r['versions']['2.4.5'].update(version='2.4.6'), lambda r: r['versions']['2.4.5'].update(license='GPL-3.0'),
                   lambda r: r['versions']['2.4.5'].update(deprecated='unsafe'), lambda r: r['time'].update({'2.4.5': '2099-01-01T00:00:00Z'}),
                   lambda r: r['time'].pop('2.4.5'), lambda r: r['versions'].pop('2.4.4')]
        for location in ('https://evil.test/jssdk-2.4.5.tgz', 'http://registry.npmjs.org/@wecom/jssdk/-/jssdk-2.4.5.tgz', sdk.tarball('2.4.5') + '?mirror=1'):
            changes.append(lambda r, value=location: r['versions']['2.4.5']['dist'].update(tarball=value))
        for value in ('sha1-deadbeef', 'sha512-invalid', 'sha512-' + base64.b64encode(b'x' * 63).decode()):
            changes.append(lambda r, value=value: r['versions']['2.4.5']['dist'].update(integrity=value))
        baseline = copy.deepcopy(self.registry.metadata)
        for change in changes:
            with self.subTest(change=change):
                self.registry.metadata = copy.deepcopy(baseline); change(self.registry.metadata)
                with self.assertRaises(ValueError): self.check()
                self.assertEqual(self.mutations(), []); self.assertEqual(sdk.current_pin(self.repo), self.current)

    def test_archive_corruption_and_package_metadata_disagreement_fail_before_any_git_write(self):
        self.registry.archive += b'changed'
        with self.assertRaisesRegex(ValueError, 'SHA-512'): self.check()
        for patch in ({'name': 'other'}, {'version': '2.4.6'}, {'license': 'GPL-3.0'}):
            with self.subTest(patch=patch):
                candidate = artifact(package={**{'name': sdk.NAME, 'version': '2.4.5', 'license': 'MIT'}, **patch})
                self.registry = Registry(self.previous, candidate)
                with self.assertRaisesRegex(ValueError, 'Archive package'): self.check()
        self.assertEqual(self.mutations(), [])

    def test_archive_rejects_traversal_absolute_backslash_drive_paths_duplicates_and_links(self):
        evil = [('package/../outside', b'x'), ('/outside', b'x'), ('package\\outside', b'x'), ('package/C:/outside', b'x'),
                ('package/dist/wecom.global.prod.js', b'duplicate')]
        for kind in (tarfile.SYMTYPE, tarfile.LNKTYPE):
            member = tarfile.TarInfo('package/link'); member.type = kind; member.linkname = '/etc/passwd'; evil.append((member, b''))
        for extra in evil:
            with self.subTest(extra=str(extra[0])):
                self.registry = Registry(self.previous, artifact(extras=[extra]))
                with self.assertRaisesRegex(ValueError, 'Unsafe'): self.check()
                self.assertEqual(self.mutations(), [])
        self.assertFalse((self.repo / 'outside').exists())

    def test_archive_limits_and_required_browser_sharing_contract_block_unsupported_future_releases(self):
        candidates = [artifact(script=b'var other={};'), artifact(types=TYPES.replace('shareAppMessage', 'removed')),
                      artifact(types=TYPES.replace('checkJsApi', 'removed')), artifact(script=b"var ww={SDK_VERSION:'2.4.5',register(){},shareAppMessage(){},ensureConfigReady(){}};"),
                      artifact(types=TYPES.replace('register(', 'oldRegister(')), artifact(types=TYPES.replace('const env:', 'const removed:')),
                      artifact(types=TYPES.replace('const SDK_VERSION:', 'const removed:')),
                      artifact(script=b'\xff\xfe'), artifact(extras=[('package/huge', b'x' * (sdk.MAX_FILE + 1))]),
                      artifact(extras=[(f'package/extra-{i}', b'') for i in range(257)]),
                      artifact(extras=[('package/LICENSE.txt', b'GPL license only')])]
        for candidate in candidates:
            with self.subTest(integrity=candidate[0]['dist']['integrity']):
                self.registry = Registry(self.previous, candidate)
                with self.assertRaises(ValueError): self.check()
                self.assertEqual(self.mutations(), [])

    def test_an_optional_unused_sdk_helper_can_change_without_blocking_the_actual_client_contract(self):
        metadata, blob = artifact(types=TYPES.replace('ensureConfigReady', 'removedUnusedHelper'))
        manifest, files = sdk.unpack(blob, metadata)
        self.assertEqual(manifest['version'], '2.4.5'); self.assertIn(sdk.CONSTANTS, files)

    def test_gzip_expansion_is_bounded_before_tar_or_pax_header_processing(self):
        self.registry.archive = gzip.compress(b'x' * (sdk.MAX_EXPANDED + 1))
        self.registry.metadata['versions']['2.4.5']['dist']['integrity'] = 'sha512-' + base64.b64encode(hashlib.sha512(self.registry.archive).digest()).decode()
        with self.assertRaisesRegex(ValueError, 'expanded beyond'): self.check()
        self.assertEqual(self.mutations(), [])

    def test_upstream_mit_attribution_is_preserved_when_the_package_adds_its_own_license_file(self):
        attribution = b'MIT License\nCopyright Official SDK authors\nPermission is hereby granted, free of charge.\n'
        metadata, blob = artifact(extras=[('package/LICENSE', attribution)])
        manifest, files = sdk.unpack(blob, metadata)
        self.assertIn(attribution, files[sdk.sdk_path(manifest).rsplit('/', 1)[0] + '/LICENSE.txt'])

    def test_current_pin_tampering_or_local_path_escape_blocks_every_update(self):
        script = self.repo / sdk.sdk_path(self.current); original = script.read_bytes(); script.write_bytes(original + b'changed')
        with self.assertRaisesRegex(ValueError, 'Current SDK bytes'): self.check()
        script.write_bytes(original); pin = self.repo / sdk.CONSTANTS; pin.write_bytes(b'wrong constants')
        with self.assertRaisesRegex(ValueError, 'Current SDK bytes'): self.check()
        self.write_files(self.initial_files)
        with self.assertRaisesRegex(ValueError, 'Unsafe'): sdk.read_local(self.repo, '../outside')
        self.assertEqual(self.mutations(), [])

    def test_text_notice_and_generated_constants_remain_valid_in_a_windows_crlf_checkout(self):
        for filename in (sdk.CONSTANTS, sdk.sdk_path(self.current).rsplit('/', 1)[0] + '/LICENSE.txt'):
            path = self.repo / filename; path.write_bytes(path.read_bytes().replace(b'\n', b'\r\n'))
        self.assertEqual(sdk.current_pin(self.repo), self.current)

    def test_ambiguous_or_inactive_build_history_does_not_mean_no_prior_attempt(self):
        self.api.run_state = 'disabled_manually'
        with self.assertRaisesRegex(ValueError, 'workflow identity'): self.check()
        self.assertFalse(any(path.endswith('/dispatches') for _, path, _ in self.api.calls))
        self.api = Api(self.initial_files); self.api.runs = [self.api.run(SOURCE) for _ in range(500)]
        with self.assertRaisesRegex(ValueError, 'bounded window'): self.check()
        self.assertFalse(any(path.endswith('/dispatches') for _, path, _ in self.api.calls))

    def test_registry_transport_never_accepts_a_mirror_url_or_an_oversized_response(self):
        registry = sdk.Registry()
        with self.assertRaisesRegex(ValueError, 'exact official'): registry.get('https://evil.test/package.tgz', 100)
        class Response:
            status = 200
            def __enter__(self): return self
            def __exit__(self, *args): pass
            def geturl(self): return sdk.REGISTRY
            def read(self, limit): return b'x' * limit
        class Opener:
            def open(self, *args, **kwargs): return Response()
        registry.opener = Opener()
        with self.assertRaisesRegex(ValueError, 'size limit'): registry.get(sdk.REGISTRY, 10)

    def test_workflow_is_main_only_has_bounded_write_permissions_and_pins_release_maintenance(self):
        workflow = (ROOT / '.github/workflows/wecom-sdk-watch.yml').read_text()
        self.assertIn("cron: '41 * * * *'", workflow); self.assertIn("github.ref == 'refs/heads/main'", workflow)
        self.assertIn('contents: write', workflow); self.assertIn('actions: write', workflow)
        self.assertIn('persist-credentials: false', workflow); self.assertNotIn('pull_request', workflow)
        self.assertIn('python3 -B -m unittest discover -s ci/tests -v', workflow)
        release = (ROOT / '.github/workflows/synology-release.yml').read_text()
        self.assertIn('expected_maintenance:', release); self.assertIn("expected != os.environ['GITHUB_SHA']", release)
        self.assertNotIn('git push --force', workflow); self.assertNotIn('print(os.environ', workflow)


if __name__ == '__main__':
    unittest.main()
