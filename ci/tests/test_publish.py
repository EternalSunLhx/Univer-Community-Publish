from __future__ import annotations

import copy
import json
import os
from pathlib import Path
import tempfile
import unittest
from unittest.mock import patch

from ci import publish
from ci import release_common as common


ROOT = Path(__file__).resolve().parents[2]
MAINTENANCE = 'a' * 40
IMAGE_ID = 'sha256:' + 'b' * 64
IMAGE_DIGEST = 'sha256:' + 'c' * 64
GATES = ('typecheck', 'tests', 'production_build', 'production_dependencies', 'image_smoke')
SMOKE_CHECKS = ['health', 'runtime-user-and-platform', 'production-html-and-javascript',
                'password-registration-and-session', 'personal-space-and-sheet-creation', 'xlsx-export']


class NoWritesApi:
    def __init__(self):
        self.calls = []

    def request(self, method, path, data=None):
        self.calls.append((method, path, data))
        raise AssertionError('Invalid metadata must be rejected before any publication API request')


class DraftApi:
    token = 'unused-fixture-token'

    def __init__(self, target, tag, existing_body=None, *, by_tag_missing=False):
        self.target, self.tag, self.existing_body = target, tag, existing_body
        self.calls = []
        self.by_tag_missing = by_tag_missing
        self.listed = []
        self.fresh = None
        if by_tag_missing and existing_body is not None:
            self.listed = [self.record()]

    def record(self):
        return {'id': 22, 'tag_name': self.tag, 'draft': True, 'prerelease': False, 'body': self.existing_body}

    def request(self, method, path, data=None):
        self.calls.append((method, path, data))
        if method == 'GET' and path == f'/repos/{self.target}/releases/tags/{self.tag}':
            if self.existing_body is None or self.by_tag_missing:
                return 404, None
            return 200, self.record()
        if method == 'GET' and path.startswith(f'/repos/{self.target}/releases?'):
            page = int(path.rsplit('=', 1)[-1])
            return 200, self.listed[(page-1)*100:page*100]
        if method == 'GET' and path == f'/repos/{self.target}/releases/22':
            return 200, self.fresh if self.fresh is not None else self.record()
        if method == 'GET' and path == f'/repos/{self.target}/git/ref/tags/{self.tag}':
            return 404, None
        if method == 'POST' and path == f'/repos/{self.target}/releases':
            return 201, {'id': 22, **data}
        raise AssertionError('Unexpected API request in disposable publication fixture')


class PublishTests(unittest.TestCase):
    def setUp(self):
        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.root = Path(temporary.name)
        self.repo = self.root / 'maintenance'
        self.directory = self.root / 'artifacts'
        self.repo.mkdir(); self.directory.mkdir()
        self.config = common.load_config(ROOT)
        self.write(self.repo / 'release-config.json', self.config)
        (self.repo / 'patches').mkdir(); (self.repo / 'ci').mkdir()
        (self.repo / 'patches/workspace-community.patch').write_text('fixture patch\n', encoding='utf-8')
        self.write(self.repo / 'ci/product-files.json', {'formatVersion': 1, 'productFiles': []})
        self.components = {}
        for number, spec in enumerate(self.config['components'], start=1):
            version = {'workspace': '0.7.1', 'univer': '1.6.2', 'node': '24.22.3'}.get(spec['id'], '1.2.3')
            tag = ('sanitize-html@' if spec.get('source') == 'tags' else 'v') + version
            self.components[spec['id']] = {'identity': {
                'repository': spec['repository'], 'release_id': number, 'tag': tag,
                'tag_object': f'{number:040x}', 'commit': f'{number + 100:040x}', 'tree': f'{number + 200:040x}',
                'published_at': '2026-11-20T10:00:00Z',
                'html_url': f'https://github.com/{spec["repository"]}/releases/tag/{tag}'},
                'version': version, 'summary': spec['id'] + ' release fixes'}
            if spec.get('source') in ('tags', 'branch'):
                identity = self.components[spec['id']]['identity']
                del identity['release_id']
                identity['committed_at'] = identity.pop('published_at')
                identity['kind'] = 'tag' if spec['source'] == 'tags' else 'branch'
                if spec['source'] == 'tags':
                    identity['html_url'] = f'https://github.com/{spec["repository"]}/tree/{tag}'
                else:
                    del identity['tag']; del identity['tag_object']
                    identity['branch'] = spec['branch']
                    identity['html_url'] = f'https://github.com/{spec["repository"]}/commit/{identity["commit"]}'
        upstream = self.components['workspace']['identity']
        tag = common.publication_tag(upstream, 5)
        archive = self.directory / f'univer-community-{upstream["tag"]}-linux-amd64.tar'
        archive.write_bytes(b'fixture verified archive\n' * 100)
        (self.directory / 'pnpm-lock.yaml').write_text('lockfileVersion: 9.0\n', encoding='utf-8')
        self.result = {'schema_version': 1, 'repository': self.config['repository'], 'upstream': copy.deepcopy(upstream),
                       'components': copy.deepcopy(self.components), 'fingerprint': common.components_fingerprint(self.components),
                       'maintenance_sha': MAINTENANCE, 'run_id': 501, 'run_number': 5,
                       'release_tag': tag, 'image': self.config['image'], 'image_tag': tag, 'image_id': IMAGE_ID,
                       'platform': 'linux/amd64', 'runtime_user': '1026:100', 'archive_filename': archive.name,
                       'archive_sha256': publish.sha256(archive), 'lockfile_sha256': publish.sha256(self.directory / 'pnpm-lock.yaml'),
                       'patch_sha256': publish.sha256(self.repo / 'patches/workspace-community.patch'),
                       'product_manifest_sha256': publish.sha256(self.repo / 'ci/product-files.json'),
                       'base_image': 'node:24.22.3-bookworm-slim@sha256:' + 'd' * 64,
                       **{key: 'PASS' for key in GATES}}
        self.verification = {'status': 'PASS', 'image_id': IMAGE_ID, **{key: 'PASS' for key in GATES}}
        self.smoke = {'status': 'PASS', 'image_id': IMAGE_ID, 'platform': 'linux/amd64', 'user': '1026:100',
                      'persistentMounts': 0, 'checks': SMOKE_CHECKS,
                      'completed_at': '2026-11-28T00:00:00Z', 'elapsed_ms': 1000}
        self.write_receipts()
        self.environment = patch.object(publish.os, 'environ', {**os.environ, 'GITHUB_RUN_ID': '501', 'GITHUB_RUN_NUMBER': '5', 'GITHUB_SHA': MAINTENANCE, 'GITHUB_STEP_SUMMARY': ''})
        self.environment.start(); self.addCleanup(self.environment.stop)

    @staticmethod
    def write(path, value):
        path.write_text(json.dumps(value, ensure_ascii=False) + '\n', encoding='utf-8')

    def write_receipts(self):
        self.write(self.directory / 'build-result.json', self.result)
        self.write(self.directory / 'verification.json', self.verification)
        self.write(self.directory / 'smoke-image.json', self.smoke)

    def readonly_run(self, *args, **kwargs):
        self.assertEqual(args, ('git', '-C', str(self.repo), 'rev-parse', 'HEAD'), 'No Docker or other production command may run for invalid metadata')
        return MAINTENANCE

    def verify(self, result=None):
        with patch.object(publish, 'run', side_effect=self.readonly_run):
            return publish.verify_result(self.repo, self.directory, result or self.result)

    def assert_rejected_without_publication(self):
        self.write_receipts()
        api = NoWritesApi()
        with patch.object(publish, 'run', side_effect=self.readonly_run):
            with self.assertRaises(ValueError):
                publish.publish(self.repo, self.directory, api)
        self.assertEqual(api.calls, [])

    def complete(self, value=None):
        return {**copy.deepcopy(value or self.result), 'status': 'complete', 'image_digest': IMAGE_DIGEST}

    def use_date_version(self, version='20261128-0830', *, migrated=False):
        legacy_image = self.result['image_tag']
        tag = common.community_tag(version)
        self.result.update(schema_version=2, publication_version=version, release_tag=tag,
                           image_tag=legacy_image if migrated else version)
        archive = self.directory / ('univer-community-' + version + '-linux-amd64.tar')
        original = self.directory / self.result['archive_filename']
        if archive != original:
            original.rename(archive)
        self.result['archive_filename'] = archive.name
        if migrated:
            self.result.update(status='complete', image_digest=IMAGE_DIGEST)
        else:
            self.result.update(offline_image='univer-community:' + version, offline_archive_audit='PASS')
            self.write(self.directory/'offline-archive-audit.json', {'status': 'PASS', 'image_id': IMAGE_ID,
                       'repo_tags': [self.result['offline_image']], 'archive_filename': archive.name})
        self.write_receipts()

    def public_record(self, value=None, **changes):
        value = value or self.complete()
        tag = common.receipt_publication_tag(value)
        record = {'id': 22, 'tag_name': tag, 'name': tag, 'draft': False, 'prerelease': False,
                  'html_url': f'https://github.com/{self.config["repository"]}/releases/tag/{tag}',
                  'body': common.RECEIPT_PREFIX + json.dumps(value) + ' -->'}
        record.update(changes)
        return record

    def pending_body(self, **changes):
        seal = {key: self.result[key] for key in ('archive_sha256', 'maintenance_sha', 'fingerprint', 'image_id', 'run_id')}
        seal.update(changes)
        return publish.PENDING_PREFIX + json.dumps(seal, sort_keys=True, separators=(',', ':')) + ' -->'

    def run_until_load(self, api, *args, **kwargs):
        if args[0] == 'git':
            return self.readonly_run(*args, **kwargs)
        if args[:2] == ('docker', 'load'):
            api.calls.append(('DOCKER_LOAD', args, None))
            raise RuntimeError('Fixture stopped before any Docker write')
        raise AssertionError('No login, push, or real Docker command is allowed in this fixture')

    def test_exact_verified_archive_and_receipts_are_accepted(self):
        self.assertEqual(self.verify(), self.directory / self.result['archive_filename'])

    def test_date_community_version_is_independent_from_the_official_workspace_baseline(self):
        self.use_date_version()
        self.assertEqual(self.result['upstream']['tag'], 'v0.7.1')
        self.assertEqual(self.verify().name, 'univer-community-20261128-0830-linux-amd64.tar')
        self.assertEqual(self.result['release_tag'], 'univer-community-20261128-0830')
        self.assertEqual(self.result['image_tag'], '20261128-0830')
        self.assertEqual(self.result['offline_image'], 'univer-community:20261128-0830')

    def test_date_build_rejects_nonminute_or_invalid_calendar_versions_before_writes(self):
        self.use_date_version()
        for version in ('v0.1.0', '2026.11.28-083000', '20261128-083000', '20260230-0830', '20261128-2460'):
            with self.subTest(version=version):
                self.result.update(publication_version=version, release_tag='univer-community-' + version,
                                   image_tag=version, offline_image='univer-community:' + version)
                self.assert_rejected_without_publication()

    def test_new_date_version_build_cannot_use_a_legacy_image_or_baseline_archive_name(self):
        self.use_date_version()
        self.result['image_tag'] = common.publication_tag(self.result['upstream'], self.result['run_number'])
        self.assert_rejected_without_publication()
        self.result['image_tag'] = self.result['publication_version']
        self.result['archive_filename'] = 'univer-community-v0.7.1-linux-amd64.tar'
        self.assert_rejected_without_publication()

    def test_short_offline_image_contract_and_archive_audit_are_required_before_any_writes(self):
        self.use_date_version()
        audit_path = self.directory/'offline-archive-audit.json'
        original = json.loads(audit_path.read_text(encoding='utf-8'))
        registry_image = self.result['image'] + ':' + self.result['image_tag']
        for field, value in (('status', 'FAIL'), ('image_id', 'sha256:' + 'f' * 64),
                             ('repo_tags', [registry_image]), ('repo_tags', [self.result['offline_image'], registry_image]),
                             ('archive_filename', 'other-linux-amd64.tar')):
            with self.subTest(field=field, value=value):
                audit = {**original, field: value}
                self.write(audit_path, audit)
                self.assert_rejected_without_publication()
        audit_path.unlink()
        self.assert_rejected_without_publication()
        self.write(audit_path, original)
        self.result['offline_archive_audit'] = 'FAIL'
        self.assert_rejected_without_publication()

    def test_short_offline_name_and_raw_registry_date_cannot_be_replaced_by_qualified_aliases(self):
        self.use_date_version()
        self.result['offline_image'] = self.result['image'] + ':' + self.result['publication_version']
        self.assert_rejected_without_publication()
        self.result['offline_image'] = 'univer-community:' + self.result['publication_version']
        self.result['image_tag'] = self.result['release_tag']
        self.assert_rejected_without_publication()

    def test_migrated_complete_receipt_can_confirm_the_same_old_archive_without_any_writes(self):
        original_hash = self.result['archive_sha256']
        self.use_date_version('20261128-0829', migrated=True)
        self.assertEqual(self.verify().name, 'univer-community-20261128-0829-linux-amd64.tar')
        record = self.public_record()
        calls = []

        class MigratedApi:
            def request(inner, method, path, data=None):
                calls.append((method, path, data))
                self.assertEqual(method, 'GET')
                self.assertEqual(path, f'/repos/{self.config["repository"]}/releases/tags/univer-community-20261128-0829')
                return 200, record

        with patch.object(publish, 'verify_sources'), patch.object(publish, 'run', side_effect=self.readonly_run), \
                patch.object(publish, 'upload_asset') as upload:
            publish.publish(self.repo, self.directory, MigratedApi())
        upload.assert_not_called()
        self.assertEqual(len(calls), 1)
        self.assertEqual(self.result['archive_sha256'], original_hash)
        receipt = common.parse_receipt(record['body'])
        self.assertEqual(receipt['release_tag'], 'univer-community-20261128-0829')
        self.assertEqual(receipt['image_tag'], 'workspace-v0.7.1-build.5')
        self.assertEqual(receipt['image_id'], IMAGE_ID)

    def test_migration_receipt_cannot_create_a_new_date_release_or_resume_a_draft(self):
        self.use_date_version('20261128-0829', migrated=True)
        for existing_body in (None, self.pending_body()):
            with self.subTest(existing=existing_body is not None):
                api = DraftApi(self.config['repository'], self.result['release_tag'], existing_body)
                with patch.object(publish, 'verify_sources'), patch.object(publish, 'run', side_effect=self.readonly_run):
                    with self.assertRaisesRegex(ValueError, 'legacy'):
                        publish.publish(self.repo, self.directory, api)
                self.assertTrue(all(method == 'GET' for method, _, _ in api.calls))

    def test_date_receipt_cannot_deduplicate_another_release_or_noncanonical_published_url(self):
        self.use_date_version('20261128-0829', migrated=True)
        wrong_receipt = self.complete()
        wrong_receipt.update(publication_version='20261128-0830', release_tag=common.community_tag('20261128-0830'))
        for record in (self.public_record(body=common.RECEIPT_PREFIX + json.dumps(wrong_receipt) + ' -->'),
                       self.public_record(html_url=f'https://github.com/{self.config["repository"]}/releases/tag/workspace-v0.7.1-build.5'),
                       self.public_record(draft=True), self.public_record(prerelease=True)):
            calls = []
            class WrongReleaseApi:
                def request(inner, method, path, data=None):
                    calls.append((method, path, data))
                    self.assertEqual(method, 'GET')
                    return 200, record
            with self.subTest(record=record), patch.object(publish, 'verify_sources'), patch.object(publish, 'run', side_effect=self.readonly_run):
                with self.assertRaisesRegex(ValueError, 'another build'):
                    publish.publish(self.repo, self.directory, WrongReleaseApi())
            self.assertTrue(all(method == 'GET' for method, _, _ in calls))

    def test_latest_lookup_accepts_the_migrated_date_tag_and_exact_legacy_image(self):
        self.use_date_version('20261128-0829', migrated=True)
        record = self.public_record()
        class LatestApi:
            def request(inner, method, path, data=None):
                self.assertEqual(method, 'GET')
                self.assertEqual(path, f'/repos/{self.config["repository"]}/releases/latest')
                return 200, record
        self.assertTrue(publish.allows_latest(LatestApi(), self.config['repository'], self.result))
        record['tag_name'] = 'workspace-v0.7.1-build.5'
        with self.assertRaises(ValueError):
            publish.allows_latest(LatestApi(), self.config['repository'], self.result)

    def test_latest_order_uses_date_versions_and_keeps_legacy_history_behind_the_date_scheme(self):
        legacy = self.complete()
        self.use_date_version('20261128-0830')
        record = None
        class LatestApi:
            def request(inner, method, path, data=None):
                self.assertEqual(method, 'GET')
                return 200, record
        for version, run_number, expected in (('20261128-0829', 100, True), ('20261128-0830', 5, True), ('20261128-0831', 1, False)):
            value = self.complete()
            tag = common.community_tag(version)
            value.update(publication_version=version, release_tag=tag, image_tag=version,
                         offline_image='univer-community:' + version, run_number=run_number)
            record = self.public_record(value)
            with self.subTest(version=version):
                self.assertEqual(publish.allows_latest(LatestApi(), self.config['repository'], self.result), expected)
        record = self.public_record(legacy)
        self.assertTrue(publish.allows_latest(LatestApi(), self.config['repository'], self.result))
        record = self.public_record(self.complete())
        self.assertFalse(publish.allows_latest(LatestApi(), self.config['repository'], legacy))

    def test_reserved_date_release_cannot_be_overwritten_by_other_image_or_archive_bytes(self):
        self.use_date_version('20261128-0830')
        for field, value in (('archive_sha256', 'f' * 64), ('image_id', 'sha256:' + 'f' * 64)):
            complete = self.complete()
            complete[field] = value
            record = self.public_record(complete)
            calls = []
            class CollisionApi:
                def request(inner, method, path, data=None):
                    calls.append((method, path, data))
                    self.assertEqual(method, 'GET')
                    return 200, record
            with self.subTest(field=field), patch.object(publish, 'verify_sources'), patch.object(publish, 'run', side_effect=self.readonly_run):
                with self.assertRaisesRegex(ValueError, 'another build'):
                    publish.publish(self.repo, self.directory, CollisionApi())
            self.assertEqual(len(calls), 1)

    def test_new_date_version_publishes_its_own_tag_name_and_archive_with_an_older_official_baseline(self):
        self.use_date_version('20261128-0830')
        outer = self
        docker_calls = []
        class PublishingApi(DraftApi):
            def request(inner, method, path, data=None):
                if method == 'GET' and path.endswith('/releases/latest'):
                    return 404, None
                if method == 'GET' and path.endswith('/git/ref/heads/main'):
                    return 200, {'object': {'sha': MAINTENANCE}}
                if method == 'PATCH':
                    inner.calls.append((method, path, data))
                    return 200, {'id': 22, 'tag_name': inner.tag, 'draft': False, 'prerelease': False,
                                 'html_url': f'https://github.com/{inner.target}/releases/tag/{inner.tag}'}
                return super().request(method, path, data)
        api = PublishingApi(self.config['repository'], self.result['release_tag'])
        def local_run(*args, **kwargs):
            if args[0] == 'git': return self.readonly_run(*args, **kwargs)
            docker_calls.append(args)
            if args[:3] == ('docker', 'image', 'inspect'):
                self.assertIn(args[3], ('univer-community:20261128-0830', outer.result['image'] + ':20261128-0830'))
                return json.dumps([{'Id': IMAGE_ID, 'Architecture': 'amd64', 'Os': 'linux',
                                    'RepoDigests': [self.result['image'] + '@' + IMAGE_DIGEST]}])
            if args[:2] in (('docker', 'load'), ('docker', 'tag'), ('docker', 'login'), ('docker', 'push')): return ''
            raise AssertionError('Unexpected publication command')
        with patch.object(publish, 'verify_sources'), patch.object(publish, 'run', side_effect=local_run), \
                patch.object(publish, 'upload_asset') as upload, patch.object(publish, 'components_snapshot', return_value=self.components):
            publish.publish(self.repo, self.directory, api)
        reservations = [data for method, _, data in api.calls if method == 'POST']
        updates = [data for method, _, data in api.calls if method == 'PATCH']
        self.assertEqual(reservations[0]['tag_name'], 'univer-community-20261128-0830')
        self.assertEqual(reservations[0]['name'], 'Univer Community 20261128-0830')
        self.assertEqual(updates[0]['name'], 'Univer Community 20261128-0830')
        receipt = common.parse_receipt(updates[0]['body'])
        self.assertEqual(receipt['upstream']['tag'], 'v0.7.1')
        self.assertEqual(receipt['publication_version'], '20261128-0830')
        self.assertEqual(receipt['release_tag'], 'univer-community-20261128-0830')
        self.assertEqual(receipt['image_tag'], '20261128-0830')
        self.assertEqual(receipt['offline_image'], 'univer-community:20261128-0830')
        self.assertEqual(receipt['archive_filename'], 'univer-community-20261128-0830-linux-amd64.tar')
        self.assertEqual(upload.call_count, 2)
        human = updates[0]['body'].split(common.RECEIPT_PREFIX)[0]
        self.assertIn('社区版本 **20261128-0830**', human)
        self.assertIn('Workspace 稳定源码基线 **v0.7.1**', human)
        self.assertIn('`image: univer-community:20261128-0830`', human)
        self.assertIn('GHCR 在线镜像：`' + self.result['image'] + ':20261128-0830`', human)
        self.assertEqual(docker_calls[0], ('docker', 'load', '-i', str(self.directory/self.result['archive_filename'])))
        self.assertEqual(docker_calls[1], ('docker', 'image', 'inspect', 'univer-community:20261128-0830'))
        self.assertEqual(docker_calls[2], ('docker', 'tag', IMAGE_ID, self.result['image'] + ':20261128-0830'))
        self.assertEqual(docker_calls[4], ('docker', 'push', self.result['image'] + ':20261128-0830'))
        self.assertEqual(docker_calls[5], ('docker', 'image', 'inspect', self.result['image'] + ':20261128-0830'))

    def test_archive_or_lockfile_checksum_failure_has_no_publication_side_effects(self):
        for key in ('archive_sha256', 'lockfile_sha256'):
            with self.subTest(field=key):
                before = self.result[key]
                self.result[key] = 'f' * 64
                self.assert_rejected_without_publication()
                self.result[key] = before

    def test_archive_outside_artifact_directory_is_rejected_before_publication(self):
        self.result['archive_filename'] = '../outside-linux-amd64.tar'
        self.assert_rejected_without_publication()

    def test_immutable_maintenance_and_component_identity_mismatches_never_publish(self):
        for field, value in [('maintenance_sha', 'f' * 40), ('fingerprint', 'f' * 64),
                             ('image_tag', 'workspace-v0.7.1-build.6'), ('patch_sha256', 'f' * 64),
                             ('product_manifest_sha256', 'f' * 64)]:
            with self.subTest(field=field):
                before = self.result[field]
                self.result[field] = value
                self.assert_rejected_without_publication()
                self.result[field] = before

    def test_build_result_must_belong_to_the_current_workflow_run(self):
        for field in ('run_id', 'run_number'):
            with self.subTest(field=field):
                before = self.result[field]
                self.result[field] += 1
                self.assert_rejected_without_publication()
                self.result[field] = before

    def test_every_build_gate_must_pass_even_when_overall_status_says_pass(self):
        for field in GATES:
            with self.subTest(gate=field):
                self.verification[field] = 'FAIL'
                self.assert_rejected_without_publication()
                self.verification[field] = 'PASS'

    def test_smoke_receipt_must_bind_the_same_image_user_platform_and_disposable_data(self):
        for field, value in [('image_id', 'sha256:' + 'f' * 64), ('user', '0:0'),
                             ('platform', 'linux/arm64'), ('persistentMounts', 1)]:
            with self.subTest(field=field):
                before = self.smoke[field]
                self.smoke[field] = value
                self.assert_rejected_without_publication()
                self.smoke[field] = before

    def test_verification_receipt_cannot_reuse_another_images_pass(self):
        self.verification['image_id'] = 'sha256:' + 'f' * 64
        self.assert_rejected_without_publication()

    def test_draft_reserves_exact_verified_bytes_before_any_docker_write(self):
        api = DraftApi(self.config['repository'], self.result['release_tag'])
        with patch.object(publish, 'verify_sources'), patch.object(publish, 'run', side_effect=lambda *args, **kwargs: self.run_until_load(api, *args, **kwargs)):
            with self.assertRaisesRegex(RuntimeError, 'Fixture stopped'):
                publish.publish(self.repo, self.directory, api)
        reservations = [call for call in api.calls if call[0] == 'POST']
        self.assertEqual(len(reservations), 1)
        self.assertTrue(reservations[0][2]['draft'])
        self.assertEqual(reservations[0][2]['name'], 'workspace-v0.7.1')
        self.assertEqual(reservations[0][2]['tag_name'], self.result['release_tag'])
        self.assertEqual(reservations[0][2]['body'], self.pending_body())
        self.assertLess(api.calls.index(reservations[0]), next(index for index, call in enumerate(api.calls) if call[0] == 'DOCKER_LOAD'))

    def test_matching_pending_draft_resumes_the_same_bytes_without_replacing_the_seal(self):
        api = DraftApi(self.config['repository'], self.result['release_tag'], self.pending_body())
        with patch.object(publish, 'verify_sources'), patch.object(publish, 'run', side_effect=lambda *args, **kwargs: self.run_until_load(api, *args, **kwargs)):
            with self.assertRaisesRegex(RuntimeError, 'Fixture stopped'):
                publish.publish(self.repo, self.directory, api)
        self.assertEqual([call for call in api.calls if call[0] not in ('GET', 'DOCKER_LOAD')], [])
        self.assertEqual(len([call for call in api.calls if call[0] == 'DOCKER_LOAD']), 1)

    def test_by_tag_404_still_finds_pending_draft_and_resumes_same_release_id(self):
        api = DraftApi(self.config['repository'], self.result['release_tag'], self.pending_body(), by_tag_missing=True)
        # Keep a full first page to exercise authenticated draft pagination.
        api.listed = [{'id': index+100, 'tag_name': 'unrelated-'+str(index), 'draft': True} for index in range(100)] + api.listed
        with patch.object(publish, 'verify_sources'), patch.object(publish, 'run', side_effect=lambda *args, **kwargs: self.run_until_load(api, *args, **kwargs)):
            with self.assertRaisesRegex(RuntimeError, 'Fixture stopped'):
                publish.publish(self.repo, self.directory, api)
        self.assertEqual([call for call in api.calls if call[0] not in ('GET', 'DOCKER_LOAD')], [])
        self.assertTrue(any(path.endswith('page=2') for method, path, _ in api.calls if method == 'GET'))
        self.assertTrue(any(path.endswith('/releases/22') for method, path, _ in api.calls if method == 'GET'))

    def test_ambiguous_draft_or_changed_fresh_release_identity_rejected_before_writes(self):
        for mode in ('duplicate', 'changed-id', 'changed-tag'):
            with self.subTest(mode=mode):
                api = DraftApi(self.config['repository'], self.result['release_tag'], self.pending_body(), by_tag_missing=True)
                if mode == 'duplicate': api.listed.append({**api.record(), 'id': 23})
                if mode == 'changed-id': api.fresh = {**api.record(), 'id': 23}
                if mode == 'changed-tag': api.fresh = {**api.record(), 'tag_name': 'different-build'}
                with patch.object(publish, 'verify_sources'), patch.object(publish, 'run', side_effect=self.readonly_run):
                    with self.assertRaises(ValueError): publish.publish(self.repo, self.directory, api)
                self.assertTrue(all(method == 'GET' for method, _, _ in api.calls))

    def test_draft_listing_failure_or_unbounded_listing_is_not_treated_as_missing(self):
        for mode in ('unavailable', 'unbounded'):
            api = DraftApi(self.config['repository'], self.result['release_tag'])
            if mode == 'unbounded':
                api.listed = [{'id': index+100, 'tag_name': 'other-'+str(index)} for index in range(500)]
            original = api.request
            def request(method, path, data=None):
                if mode == 'unavailable' and '/releases?' in path: return 503, None
                return original(method, path, data)
            with self.subTest(mode=mode), patch.object(api, 'request', side_effect=request):
                with patch.object(publish, 'verify_sources'), patch.object(publish, 'run', side_effect=self.readonly_run):
                    with self.assertRaises((RuntimeError, ValueError)):
                        publish.publish(self.repo, self.directory, api)
            self.assertTrue(all(method == 'GET' for method, _, _ in api.calls))

    def test_latest_eligibility_preserves_a_higher_completed_build_number(self):
        for previous_number, expected in ((4, True), (5, True), (6, False)):
            value = self.complete(); value['run_number'] = previous_number
            tag = common.publication_tag(value['upstream'], previous_number)
            value.update(release_tag=tag, image_tag=tag)
            latest = {'id': 23, 'tag_name': tag, 'draft': False, 'prerelease': False,
                      'html_url': f'https://github.com/{self.config["repository"]}/releases/tag/{tag}',
                      'body': common.RECEIPT_PREFIX+json.dumps(value)+' -->'}
            class LatestApi:
                def request(inner, method, path, data=None):
                    self.assertEqual(method, 'GET'); self.assertTrue(path.endswith('/releases/latest'))
                    return 200, latest
            with self.subTest(previous_number=previous_number):
                self.assertEqual(publish.allows_latest(LatestApi(), self.config['repository'], self.result), expected)

    def test_reversed_build_completion_publishes_older_build_without_replacing_latest(self):
        (self.repo/'deploy').mkdir()
        (self.repo/'deploy/compose.yaml').write_text('image: fixture:REPLACE_WITH_RELEASE_TAG\n', encoding='utf-8')
        for name in ('extra.log', 'extra.json', 'extra.yaml', 'extra.txt', 'SHA256SUMS', 'unverified-linux-amd64.tar'):
            (self.directory/name).write_text('Actions-only verification fixture\n', encoding='utf-8')
        outer = self
        class PublishingApi(DraftApi):
            def request(inner, method, path, data=None):
                if method == 'GET' and path.endswith('/releases/latest'):
                    newer = outer.complete(); newer['run_number'] = 6
                    tag = common.publication_tag(newer['upstream'], 6)
                    newer.update(release_tag=tag, image_tag=tag)
                    return 200, {'id': 23, 'tag_name': tag, 'draft': False, 'prerelease': False,
                                 'html_url': f'https://github.com/{inner.target}/releases/tag/{tag}',
                                 'body': common.RECEIPT_PREFIX+json.dumps(newer)+' -->'}
                if method == 'GET' and path.endswith('/git/ref/heads/main'):
                    return 200, {'object': {'sha': MAINTENANCE}}
                if method == 'PATCH':
                    inner.calls.append((method, path, data))
                    return 200, {'id': 22, 'tag_name': inner.tag, 'draft': False,
                                 'html_url': f'https://github.com/{inner.target}/releases/tag/{inner.tag}'}
                return super().request(method, path, data)
        api = PublishingApi(self.config['repository'], self.result['release_tag'])
        def local_run(*args, **kwargs):
            if args[0] == 'git': return self.readonly_run(*args, **kwargs)
            if args[:3] == ('docker', 'image', 'inspect'):
                return json.dumps([{'Id': IMAGE_ID, 'Architecture': 'amd64', 'Os': 'linux',
                                    'RepoDigests': [self.result['image']+'@'+IMAGE_DIGEST]}])
            if args[:2] in (('docker', 'load'), ('docker', 'login'), ('docker', 'push')): return ''
            raise AssertionError('Unexpected publication command')
        with patch.object(publish, 'verify_sources'), patch.object(publish, 'run', side_effect=local_run), \
                patch.object(publish, 'upload_asset') as upload, patch.object(publish, 'components_snapshot', return_value=self.components):
            publish.publish(self.repo, self.directory, api)
        archive = self.directory/self.result['archive_filename']
        checksums = self.directory/'SHA256SUMS'
        self.assertEqual(upload.call_count, 2)
        self.assertCountEqual([item.args for item in upload.call_args_list],
                              [(api, self.config['repository'], 22, archive),
                               (api, self.config['repository'], 22, checksums)])
        self.assertEqual(checksums.read_text(encoding='utf-8'), self.result['archive_sha256'] + '  ' + archive.name + '\n')
        reservations = [data for method, _, data in api.calls if method == 'POST']
        self.assertEqual(len(reservations), 1)
        self.assertEqual(reservations[0]['name'], 'workspace-v0.7.1')
        self.assertEqual(reservations[0]['tag_name'], 'workspace-v0.7.1-build.5')
        updates = [data for method, _, data in api.calls if method == 'PATCH']
        self.assertEqual(len(updates), 1); self.assertEqual(updates[0]['make_latest'], 'false')
        self.assertEqual(updates[0]['name'], 'workspace-v0.7.1')
        receipt = common.parse_receipt(updates[0]['body'])
        self.assertEqual(receipt['run_number'], 5)
        self.assertEqual(receipt['release_tag'], 'workspace-v0.7.1-build.5')
        self.assertEqual(receipt['image_tag'], 'workspace-v0.7.1-build.5')

    def test_completed_build_dedup_uses_immutable_tag_and_receipt_despite_clean_release_name(self):
        tag = self.result['release_tag']
        complete = self.complete()
        record = {'id': 22, 'tag_name': tag, 'name': 'workspace-v0.7.1', 'draft': False, 'prerelease': False,
                  'html_url': f'https://github.com/{self.config["repository"]}/releases/tag/{tag}',
                  'body': common.RECEIPT_PREFIX + json.dumps(complete) + ' -->'}
        calls = []

        class CompletedApi:
            def request(inner, method, path, data=None):
                calls.append((method, path, data))
                self.assertEqual(method, 'GET', 'An already published immutable build must not be modified')
                self.assertEqual(path, f'/repos/{self.config["repository"]}/releases/tags/{tag}')
                return 200, record

        with patch.object(publish, 'verify_sources'), patch.object(publish, 'run', side_effect=self.readonly_run), \
                patch.object(publish, 'upload_asset') as upload:
            publish.publish(self.repo, self.directory, CompletedApi())
        upload.assert_not_called()
        self.assertEqual(len(calls), 1)
        self.assertEqual(record['tag_name'], 'workspace-v0.7.1-build.5')
        self.assertEqual(common.parse_receipt(record['body'])['image_tag'], 'workspace-v0.7.1-build.5')

    def test_draft_for_other_bytes_or_run_is_rejected_without_docker_or_release_writes(self):
        for field, value in [('archive_sha256', 'f' * 64), ('image_id', 'sha256:' + 'f' * 64),
                             ('fingerprint', 'f' * 64), ('maintenance_sha', 'f' * 40), ('run_id', 502)]:
            with self.subTest(field=field):
                api = DraftApi(self.config['repository'], self.result['release_tag'], self.pending_body(**{field: value}))
                with patch.object(publish, 'verify_sources'), patch.object(publish, 'run', side_effect=self.readonly_run):
                    with self.assertRaisesRegex(ValueError, 'draft'):
                        publish.publish(self.repo, self.directory, api)
                self.assertTrue(all(call[0] == 'GET' for call in api.calls))

    def test_previous_changelog_receipt_is_found_after_a_full_page_of_drafts(self):
        receipt = self.complete()
        draft_page = [{'id': number, 'draft': True, 'tag_name': f'draft-{number}'} for number in range(100)]
        previous = {'draft': False, 'tag_name': 'workspace-v0.7.1-build.4',
                    'body': common.RECEIPT_PREFIX + json.dumps(receipt) + ' -->'}
        calls = []

        class HistoryApi:
            def request(inner, method, path, data=None):
                calls.append((method, path))
                if method != 'GET':
                    raise AssertionError('Changelog history is read-only')
                return 200, draft_page if path.endswith('page=1') else [previous]

        self.assertEqual(publish.previous_receipt(HistoryApi(), self.config['repository'], self.result['release_tag']), receipt)
        self.assertEqual(len(calls), 2)

    def test_notes_show_only_changed_component_with_its_official_release_and_compare_links(self):
        previous = self.complete()
        old = previous['components']['univer']
        old['version'] = '1.6.1'
        old['identity'].update(tag='v1.6.1', release_id=200, commit='f' * 40,
                               html_url='https://github.com/dream-num/univer/releases/tag/v1.6.1')
        previous['fingerprint'] = common.components_fingerprint(previous['components'])
        notes = publish.release_notes(self.complete(), previous, self.config)
        human = notes.split(common.RECEIPT_PREFIX)[0]
        self.assertIn('v1.6.1 → v1.6.2', human)
        self.assertIn('https://github.com/dream-num/univer/releases/tag/v1.6.2', human)
        self.assertIn('https://github.com/dream-num/univer/compare/v1.6.1...v1.6.2', human)
        workspace_name = next(spec['name'] for spec in self.config['components'] if spec['id'] == 'workspace')
        changes = human.split('### 本次组件版本')[0]
        self.assertNotIn('| ' + workspace_name + ' |', changes)
        inventory = human.split('### 本次组件版本')[1]
        for spec in self.config['components']:
            self.assertIn('| ' + spec['name'] + ' |', inventory)
            self.assertIn(self.result['components'][spec['id']]['identity']['html_url'], inventory)
        self.assertEqual(common.parse_receipt(notes)['fingerprint'], self.result['fingerprint'])

    def test_notes_treat_summary_only_changes_as_maintenance_not_an_upstream_release(self):
        current = self.complete()
        current['components']['univer']['summary'] = 'Clearer summary without a new official release'
        human = publish.release_notes(current, self.complete(), self.config).split(common.RECEIPT_PREFIX)[0]
        self.assertIn('维护重打包', human)
        self.assertNotIn('v1.6.2 → v1.6.2', human)

    def test_notes_link_to_readme_and_actions_without_promising_removed_release_attachments(self):
        human = publish.release_notes(self.complete(), None, self.config).split(common.RECEIPT_PREFIX)[0]
        self.assertNotIn('附件 `compose.yaml`', human)
        self.assertNotIn('随附件提供', human)
        self.assertRegex(human, r'https://github\.com/' + self.config['repository'] + r'(?:#readme|/blob/(?:main|[0-9a-f]{40})/README\.md)')
        self.assertIn(f'https://github.com/{self.config["repository"]}/actions/runs/501', human)
        self.assertIn(self.result['archive_sha256'], human)

    def test_wecom_release_notes_compare_the_tested_sdk_and_retain_immutable_receipt(self):
        sdk = json.loads((ROOT/'overlay/experiments/oss-office/public/vendor/wecom/provenance.json').read_text(encoding='utf-8'))
        current = self.complete(); current['wecom_sdk'] = sdk
        previous = self.complete(); previous['wecom_sdk'] = {**sdk, 'version': '0.1.0',
            'tarball': 'https://registry.npmjs.org/@wecom/jssdk/-/jssdk-0.1.0.tgz'}
        human = publish.release_notes(current, previous, self.config).split(common.RECEIPT_PREFIX)[0]
        self.assertIn('0.1.0 → ' + sdk['version'], human)
        self.assertIn('企业微信 JS-SDK', human)
        self.assertNotIn('| 维护重打包 |', human)
        self.assertEqual(common.validate_receipt(current)['wecom_sdk'], sdk)
        previous['wecom_sdk'] = {**sdk, 'sha256': 'f' * 64}
        with self.assertRaisesRegex(ValueError, 'immutable WeCom'):
            publish.release_notes(current, previous, self.config)

    def test_wecom_receipt_rejects_prerelease_foreign_origin_and_invalid_digest_before_publication(self):
        sdk = json.loads((ROOT/'overlay/experiments/oss-office/public/vendor/wecom/provenance.json').read_text(encoding='utf-8'))
        common.validate_wecom_sdk(sdk)
        for key, value in [('version', '2.4.5-beta.1'), ('license', 'unknown'), ('tarball', 'https://example.com/evil.tgz'),
                           ('sha256', 'no'), ('sha384', 'bad'), ('integrity', 'sha512-bad'), ('documentation', 'https://example.com/')]:
            with self.subTest(key=key):
                record = self.complete(); record['wecom_sdk'] = {**sdk, key: value}
                with self.assertRaises(ValueError): common.validate_receipt(record)

    def test_wecom_result_must_match_maintenance_pin_and_exact_script_bytes(self):
        source = ROOT/'overlay/experiments/oss-office/public/vendor/wecom'
        sdk = json.loads((source/'provenance.json').read_text(encoding='utf-8'))
        target = self.repo/'overlay/experiments/oss-office/public/vendor/wecom'
        (target/sdk['version']).mkdir(parents=True)
        self.write(target/'provenance.json', sdk)
        script = target/sdk['version']/'wecom.global.prod.js'
        script.write_bytes((source/sdk['version']/'wecom.global.prod.js').read_bytes())
        self.result['wecom_sdk'] = sdk
        self.assertEqual(self.verify().name, self.result['archive_filename'])
        script.write_bytes(b'changed after verification')
        self.assert_rejected_without_publication()

    def test_wecom_publish_checks_pinned_npm_metadata_without_credentials(self):
        from io import BytesIO
        sdk = json.loads((ROOT/'overlay/experiments/oss-office/public/vendor/wecom/provenance.json').read_text(encoding='utf-8'))
        metadata = {'name': sdk['name'], 'version': sdk['version'], 'license': 'MIT',
                    'dist': {'tarball': sdk['tarball'], 'integrity': sdk['integrity']}}
        def response(request, timeout):
            self.assertTrue(request.full_url.startswith('https://registry.npmjs.org/'))
            self.assertNotIn('Authorization', request.headers)
            return BytesIO(json.dumps(metadata).encode())
        with patch.object(publish.urllib.request, 'urlopen', side_effect=response):
            publish.verify_wecom_registry(sdk)
            metadata['dist']['integrity'] = 'changed'
            with self.assertRaisesRegex(ValueError, 'Official WeCom'):
                publish.verify_wecom_registry(sdk)

    def test_notes_escape_component_summary_table_separators_and_comment_openers(self):
        current = self.complete()
        current['components']['univer']['summary'] = 'Fix | calculation\n<!-- unexpected marker'
        human = publish.release_notes(current, None, self.config).split(common.RECEIPT_PREFIX)[0]
        self.assertIn('Fix / calculation  unexpected marker', human)
        self.assertNotIn('<!--', human)


if __name__ == '__main__':
    unittest.main()
