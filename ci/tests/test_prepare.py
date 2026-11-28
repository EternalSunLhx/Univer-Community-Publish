from __future__ import annotations

import copy
import json
import os
from pathlib import Path
import shutil
import subprocess
import tempfile
import unittest
from unittest.mock import patch

from ci import prepare
from ci import release_common as common

ROOT = Path(__file__).resolve().parents[2]


class PrepareTests(unittest.TestCase):
    """Real disposable Git source/patch fixtures; no network or public mutations."""
    def setUp(self):
        self.temporary = tempfile.TemporaryDirectory(); self.addCleanup(self.temporary.cleanup)
        self.root = Path(self.temporary.name); self.repo = self.root/'maintenance'; self.repo.mkdir()
        self.config = common.load_config(ROOT)
        self.base_manifest = json.loads((ROOT/'overlay/experiments/oss-office/package.json').read_text(encoding='utf-8'))
        self.official = self.root/'official'; self.official.mkdir()
        self.git(self.official, 'init', '-q'); self.git(self.official, 'config', 'user.name', 'fixture')
        self.git(self.official, 'config', 'user.email', 'fixture@example.invalid')
        self.git(self.official, 'config', 'core.autocrlf', 'false')
        self.product_path = 'apps/workspace/server/src/fixture.ts'
        source = self.official/self.product_path; source.parent.mkdir(parents=True)
        source.write_text('export const fixture = "official";\n', encoding='utf-8')
        (self.official/'LICENSE').write_text('Official fixture license\n', encoding='utf-8')
        self.git(self.official, 'add', '.'); self.git(self.official, 'commit', '-qm', 'official source')
        official_sha = self.git(self.official, 'rev-parse', 'HEAD')
        official_tree = self.git(self.official, 'rev-parse', 'HEAD^{tree}')
        source.write_text('export const fixture = "community";\n', encoding='utf-8')
        patch_bytes = subprocess.check_output(['git', '-C', str(self.official), 'diff', '--binary', '--full-index'])
        (self.repo/'patches').mkdir(); (self.repo/'patches/workspace-community.patch').write_bytes(patch_bytes)
        prepare.write_json(self.repo/'ci/product-files.json', {'formatVersion': 1, 'productFiles': [self.product_path]})
        prepare.write_json(self.repo/'release-config.json', self.config)
        self.application = self.repo/'overlay/experiments/oss-office'
        prepare.write_json(self.application/'package.json', self.base_manifest)
        (self.application/'src/shared').mkdir(parents=True)
        (self.application/'src/shared/sdk-version.ts').write_text('export const SDK_VERSION = "old";\n', encoding='utf-8')
        self.components = {}
        for index, spec in enumerate(self.config['components']):
            version = {'workspace': '0.7.1', 'univer': '9.8.7', 'node': '26.1.0'}.get(spec['id'], '8.7.6')
            tag = ('sanitize-html@' if spec.get('source') == 'tags' else
                   'v' if spec.get('tag_pattern', '').startswith('v(') else '') + version
            self.components[spec['id']] = {'identity': {
                'repository': spec['repository'], 'release_id': index+1, 'tag': tag,
                'tag_object': official_sha if spec['id'] == 'workspace' else f'{index+100:040x}',
                'commit': official_sha if spec['id'] == 'workspace' else f'{index+200:040x}',
                'tree': official_tree if spec['id'] == 'workspace' else f'{index+300:040x}',
                'published_at': '2026-11-20T10:00:00Z',
                'html_url': f'https://github.com/{spec["repository"]}/releases/tag/{tag}'},
                'version': version, 'summary': spec['id'] + ' current release changes'}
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
        self.git(self.repo, 'init', '-q'); self.git(self.repo, 'config', 'user.name', 'fixture')
        self.git(self.repo, 'config', 'user.email', 'fixture@example.invalid')
        self.git(self.repo, 'add', '.'); self.git(self.repo, 'commit', '-qm', 'maintenance')
        self.maintenance_sha = self.git(self.repo, 'rev-parse', 'HEAD')
        self.environment = patch.object(prepare.os, 'environ', {**os.environ, 'GITHUB_SHA': ''})
        self.environment.start(); self.addCleanup(self.environment.stop)

    @staticmethod
    def git(repo, *args):
        return subprocess.check_output(['git', '-C', str(repo), *args], text=True, stderr=subprocess.PIPE).strip()

    def plan(self, **kwargs):
        with patch.object(prepare, 'components_snapshot', return_value=copy.deepcopy(self.components)), \
                patch.object(prepare, 'next_publication_version', return_value='20261128-0830'):
            return prepare.create_plan(self.repo, object(), run_number=5, run_id=501, **kwargs)

    def materialize(self, plan, destination=None):
        self.commands = []; original = prepare.command
        def local_source(*args, cwd=None):
            self.commands.append(args)
            if 'fetch' in args:
                # Replace only network transport. Real Git still checks out the actual
                # fixture commit/tree and applies the actual patch below. Copying the
                # object store also avoids Git-for-Windows' sandboxed MSYS transport.
                self.assertEqual(args[-2], 'https://github.com/'+common.UPSTREAM+'.git')
                self.assertEqual(args[-1], self.components['workspace']['identity']['commit'])
                shutil.copytree(self.official/'.git/objects', Path(cwd)/'.git/objects', dirs_exist_ok=True)
                return ''
            return original(*args, cwd=cwd)
        with patch.object(prepare, 'command', side_effect=local_source):
            return prepare.materialize(self.repo, plan, destination or self.root/'source')

    def test_plan_binds_exact_source_components_hashes_and_run_identity(self):
        plan = self.plan()
        self.assertEqual(plan['maintenance_sha'], self.maintenance_sha)
        self.assertEqual(plan['upstream'], self.components['workspace']['identity'])
        self.assertEqual(plan['fingerprint'], common.components_fingerprint(plan['components']))
        self.assertEqual(plan['schema_version'], 2)
        self.assertEqual(plan['publication_version'], '20261128-0830')
        self.assertEqual(plan['release_tag'], 'univer-community-20261128-0830')
        self.assertEqual(plan['image'], self.config['image'])
        self.assertEqual(plan['image_tag'], '20261128-0830')
        self.assertEqual(plan['offline_image'], 'univer-community:20261128-0830')
        self.assertEqual(plan['patch_sha256'], prepare.digest(self.repo/'patches/workspace-community.patch'))
        self.assertEqual(plan['product_manifest_sha256'], prepare.digest(self.repo/'ci/product-files.json'))

    def test_explicit_older_workspace_never_inherits_latest_release_summary(self):
        old = {**self.components['workspace']['identity'], 'release_id': 90, 'tag': 'v0.6.0',
               'html_url': 'https://github.com/dream-num/univer-workspace/releases/tag/v0.6.0'}
        with patch.object(prepare, 'stable_snapshot', return_value=old) as selected:
            plan = self.plan(official_tag='v0.6.0')
        selected.assert_called_once(); self.assertEqual(selected.call_args.args[1], 'v0.6.0')
        workspace = plan['components']['workspace']
        self.assertEqual(workspace['version'], '0.6.0'); self.assertIn('v0.6.0', workspace['summary'])
        self.assertNotIn('current release changes', workspace['summary'])
        self.assertEqual(plan['upstream'], old)

    def test_explicit_current_workspace_keeps_correct_current_summary(self):
        with patch.object(prepare, 'stable_snapshot', return_value=copy.deepcopy(self.components['workspace']['identity'])):
            plan = self.plan(official_tag='v0.7.1')
        self.assertEqual(plan['components']['workspace']['summary'], self.components['workspace']['summary'])

    def test_dispatch_commit_fingerprint_and_maintenance_mismatch_rejected(self):
        with self.assertRaises(ValueError): self.plan(expected_commit='f'*40)
        with self.assertRaises(ValueError): self.plan(expected_fingerprint='f'*64)
        with patch.object(prepare.os, 'environ', {**os.environ, 'GITHUB_SHA': 'f'*40}):
            with self.assertRaises(ValueError): self.plan()
        with patch.object(prepare, 'components_snapshot', return_value=self.components):
            for number, run_id in ((True, 1), (1, True), (0, 1), (1, -1)):
                with self.subTest(number=number, run_id=run_id):
                    with self.assertRaises(ValueError):
                        prepare.create_plan(self.repo, object(), run_number=number, run_id=run_id)

    def test_real_production_dependency_registry_covers_all_exact_and_wildcard_packages(self):
        changes = prepare.update_dependencies(self.application, self.components, self.config)
        updated = json.loads((self.application/'package.json').read_text(encoding='utf-8'))
        self.assertEqual(updated['devDependencies'], self.base_manifest['devDependencies'])
        self.assertEqual(updated['packageManager'], self.base_manifest['packageManager'])
        changed = {item['package']: item for item in changes}
        for spec in self.config['components']:
            for pattern in spec['packages']:
                names = [name for name in updated['dependencies'] if name.startswith(pattern[:-1])] if pattern.endswith('*') else [pattern]
                for name in names:
                    self.assertEqual(updated['dependencies'][name], self.components[spec['id']]['version'])
                    self.assertEqual(changed[name]['component'], spec['id'])
        self.assertEqual(set(changed), set(updated['dependencies']))
        self.assertIn('"9.8.7"', (self.application/'src/shared/sdk-version.ts').read_text(encoding='utf-8'))

    def test_only_exact_verified_production_versions_are_exempted_from_release_age(self):
        workspace = self.application/'pnpm-workspace.yaml'
        workspace.write_text('packages:\n  - .\nminimumReleaseAge: 1440\n', encoding='utf-8')
        prepare.update_dependencies(self.application, self.components, self.config)
        first = workspace.read_text(encoding='utf-8')
        self.assertIn('minimumReleaseAge: 1440\n', first)
        dependencies = json.loads((self.application/'package.json').read_text())['dependencies']
        entries = [json.loads(line[4:]) for line in first.splitlines() if line.startswith('  - "')]
        self.assertEqual(set(entries), {name+'@'+version for name, version in dependencies.items()})
        self.assertNotIn('*', '\n'.join(entries))
        self.assertNotIn('typescript', '\n'.join(entries))
        prepare.update_dependencies(self.application, self.components, self.config)
        self.assertEqual(workspace.read_text(encoding='utf-8'), first)

    def test_uncovered_dependency_unmatched_mapping_and_overlapping_owner_do_not_write(self):
        cases = ['uncovered', 'unmatched', 'overlap']
        for case in cases:
            with self.subTest(case=case):
                manifest = copy.deepcopy(self.base_manifest); config = copy.deepcopy(self.config)
                if case == 'uncovered': manifest['dependencies']['unmonitored-package'] = '1.0.0'
                if case == 'unmatched': config['components'][0]['packages'] = ['not-installed-package']
                if case == 'overlap':
                    next(spec for spec in config['components'] if spec['id'] == 'univer')['packages'].append('react')
                prepare.write_json(self.application/'package.json', manifest)
                before = (self.application/'package.json').read_bytes()
                with self.assertRaises(ValueError): prepare.update_dependencies(self.application, self.components, config)
                self.assertEqual((self.application/'package.json').read_bytes(), before)
                self.assertEqual((self.application/'src/shared/sdk-version.ts').read_text(encoding='utf-8'), 'export const SDK_VERSION = "old";\n')

    def test_dependency_update_is_idempotent(self):
        prepare.update_dependencies(self.application, self.components, self.config)
        expected = (self.application/'package.json').read_bytes()
        self.assertEqual(prepare.update_dependencies(self.application, self.components, self.config), [])
        self.assertEqual((self.application/'package.json').read_bytes(), expected)

    def test_materialize_real_official_commit_patch_copy_overlay_and_provenance(self):
        plan = self.plan(); result = self.materialize(plan)
        output = self.root/'source'
        self.assertIn('"community"', (output/self.product_path).read_text(encoding='utf-8'))
        self.assertEqual((output/'LICENSE').read_text(encoding='utf-8'), 'Official fixture license\n')
        self.assertEqual(result['selected_product_files'], [{'path': self.product_path, 'sha256': prepare.digest(output/self.product_path)}])
        self.assertEqual(json.loads((output/'source-provenance.json').read_text(encoding='utf-8')), result)
        self.assertEqual(json.loads((output/'apps/workspace/package.json').read_text(encoding='utf-8')), {'type': 'module'})
        self.assertFalse((output/'.git').exists())
        self.assertEqual(result['image_tag'], '20261128-0830')
        self.assertEqual(result['offline_image'], 'univer-community:20261128-0830')
        checks = [command for command in self.commands if command[:2] == ('git', 'apply')]
        self.assertEqual(len(checks), 2); self.assertIn('--check', checks[0]); self.assertNotIn('--check', checks[1])

    def test_materialize_rejects_missing_foreign_or_mixed_offline_image_alias_before_fetch(self):
        original = self.plan()
        cases = [{**original, 'offline_image': 'other:20261128-0830'},
                 {**original, 'offline_image': 'ghcr.io/eternalsunlhx/univer-community:20261128-0830'},
                 {**original, 'offline_image': 'univer-community:20261128-0831'},
                 {**original, 'image_tag': original['release_tag']},
                 {key: value for key, value in original.items() if key != 'offline_image'}]
        for plan in cases:
            with self.subTest(plan=plan):
                with self.assertRaisesRegex(ValueError, 'publication identity'): self.materialize(plan)
                self.assertFalse(any('fetch' in command for command in self.commands))
                self.assertFalse((self.root/'source').exists())

    def test_materialize_retains_old_schema1_and_full_date_schema2_source_read_compatibility(self):
        current = self.plan()
        for schema in (1, 2):
            with self.subTest(schema=schema):
                plan = {key: value for key, value in current.items() if key != 'offline_image'}
                if schema == 1:
                    plan['schema_version'] = 1; plan.pop('publication_version')
                    plan['release_tag'] = common.publication_tag(plan['upstream'], plan['run_number'])
                plan['image_tag'] = plan['release_tag']
                result = self.materialize(plan, self.root/('legacy-source-'+str(schema)))
                self.assertEqual(result['image_tag'], plan['image_tag'])
                self.assertNotIn('offline_image', result)

    def test_materialize_rejects_forged_source_matrix_publication_identity_and_schema_before_fetch(self):
        original = self.plan()
        mutations = [lambda plan: plan.update(upstream={**plan['upstream'], 'commit': 'f'*40}),
                     lambda plan: plan.update(fingerprint='f'*64), lambda plan: plan.update(schema_version=True),
                     lambda plan: plan.update(run_id=True), lambda plan: plan.update(repository='foreign/repo'),
                     lambda plan: plan.update(image='ghcr.io/foreign/image'), lambda plan: plan.update(platform='linux/arm64'),
                     lambda plan: plan.update(release_tag='workspace-v0.7.1-build.9')]
        for mutate in mutations:
            plan = copy.deepcopy(original); mutate(plan)
            with self.subTest(plan=plan):
                with self.assertRaises(ValueError): self.materialize(plan)
                self.assertFalse(any('fetch' in command for command in self.commands))
                self.assertFalse((self.root/'source').exists())

    def test_materialize_rejects_changed_maintenance_or_pinned_input_bytes_before_fetch(self):
        plan = self.plan(); wrong = {**plan, 'maintenance_sha': 'f'*40}
        with self.assertRaises(ValueError): self.materialize(wrong)
        patch_path = self.repo/'patches/workspace-community.patch'; original = patch_path.read_bytes()
        patch_path.write_bytes(original+b'changed')
        with self.assertRaises(ValueError): self.materialize(plan)
        patch_path.write_bytes(original)
        prepare.write_json(self.repo/'ci/product-files.json', {'productFiles': ['different.ts']})
        with self.assertRaises(ValueError): self.materialize(plan)
        self.assertFalse(any('fetch' in command for command in self.commands))

    def test_official_tree_mismatch_and_patch_conflict_abort_without_source_provenance(self):
        plan = self.plan(); forged = copy.deepcopy(plan)
        forged['components']['workspace']['identity']['tree'] = 'f'*40
        forged['upstream'] = forged['components']['workspace']['identity']
        forged['fingerprint'] = common.components_fingerprint(forged['components'])
        with self.assertRaisesRegex(ValueError, 'source tree'): self.materialize(forged)
        self.assertFalse((self.root/'source/source-provenance.json').exists())
        patch_path = self.repo/'patches/workspace-community.patch'
        patch_path.write_text('not a valid patch\n', encoding='utf-8'); plan = self.plan()
        with self.assertRaises(subprocess.CalledProcessError): self.materialize(plan)
        self.assertFalse((self.root/'source/source-provenance.json').exists())

    def test_selected_source_rejects_traversal_cross_platform_paths_and_missing_files(self):
        invalid = ('../escape.ts', '/absolute.ts', 'apps/workspace/server/src/../../outside.ts',
                   'apps/workspace/server/src/./fixture.ts', 'apps/workspace/server/src//fixture.ts',
                   'apps/workspace/server/src/..\\escape.ts', 'apps/workspace/server/src/fixture.ts:stream',
                   'apps/workspace/browser/src/fixture.ts', 'apps/workspace/server/src/missing.ts')
        for name in invalid:
            with self.subTest(name=name):
                with self.assertRaises(ValueError): prepare.selected_source(self.official, name)
        source, relative = prepare.selected_source(self.official, self.product_path)
        self.assertEqual(source, self.official/self.product_path); self.assertEqual(relative.as_posix(), self.product_path)

    def test_selected_source_rejects_a_resolved_parent_escape(self):
        source = self.official/self.product_path; original = Path.resolve
        def redirected(path, *args, **kwargs):
            return self.root/'outside.ts' if path == source else original(path, *args, **kwargs)
        with patch.object(Path, 'resolve', redirected):
            with self.assertRaises(ValueError): prepare.selected_source(self.official, self.product_path)

    def test_output_guards_preserve_existing_data_and_maintenance_tree(self):
        plan = self.plan(); existing = self.root/'existing'; existing.mkdir()
        sentinel = existing/'keep.txt'; sentinel.write_text('keep', encoding='utf-8')
        for destination in (existing, self.repo, self.repo/'overlay/new-source', self.root):
            with self.subTest(destination=destination):
                with self.assertRaises(ValueError): self.materialize(plan, destination)
        self.assertEqual(sentinel.read_text(encoding='utf-8'), 'keep')
        self.assertFalse((self.repo/'overlay/new-source').exists())


if __name__ == '__main__':
    unittest.main()
