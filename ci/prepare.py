"""Compose an official immutable Workspace source and the community overlay."""
from __future__ import annotations

import argparse
import hashlib
import json
import os
from pathlib import Path, PurePosixPath
import re
import shutil
import subprocess
import tempfile

try:
    from .release_common import (Api, checked_sha, community_tag, components_fingerprint, components_snapshot,
                                 load_config, next_publication_version, positive, publication_tag, stable_snapshot, validate_components)
except ImportError:
    from release_common import (Api, checked_sha, community_tag, components_fingerprint, components_snapshot,
                                load_config, next_publication_version, positive, publication_tag, stable_snapshot, validate_components)


def digest(path):
    return hashlib.sha256(Path(path).read_bytes()).hexdigest()


def command(*args, cwd=None):
    result = subprocess.run(args, cwd=cwd, check=True, text=True, capture_output=True)
    return result.stdout.strip()


def write_json(path, value):
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(value, ensure_ascii=False, indent=2) + '\n', encoding='utf-8')


def create_plan(repo, api, official_tag=None, expected_commit=None, expected_fingerprint=None,
                run_number=1, run_id=1):
    config = load_config(repo)
    components = components_snapshot(api, config)
    if official_tag:
        selected = stable_snapshot(api, official_tag)
        if selected != components['workspace']['identity']:
            components['workspace']['summary'] = 'Workspace ' + selected['tag'] + ' official release; see its release notes.'
        components['workspace']['identity'] = selected
        components['workspace']['version'] = official_tag.removeprefix('v')
    validate_components(components, config)
    upstream = components['workspace']['identity']
    fingerprint = components_fingerprint(components)
    if expected_commit and checked_sha(expected_commit) != upstream['commit']:
        raise ValueError('The dispatched official source changed; a new watch run is required.')
    if expected_fingerprint and expected_fingerprint != fingerprint:
        raise ValueError('Component releases changed after dispatch; rebuild the current candidate.')
    positive(run_number); positive(run_id)
    maintenance = checked_sha(command('git', 'rev-parse', 'HEAD', cwd=repo))
    if os.environ.get('GITHUB_SHA') and os.environ['GITHUB_SHA'] != maintenance:
        raise ValueError('The maintenance checkout differs from the workflow snapshot.')
    patch = Path(repo) / 'patches/workspace-community.patch'
    manifest = Path(repo) / 'ci/product-files.json'
    publication_version = next_publication_version(api, config['repository'])
    release_tag = community_tag(publication_version)
    return {'schema_version': 2, 'publication_version': publication_version, 'upstream': upstream, 'components': components,
            'fingerprint': fingerprint, 'maintenance_sha': maintenance,
            'run_id': run_id, 'run_number': run_number, 'release_tag': release_tag,
            'repository': config['repository'], 'image': config['image'], 'image_tag': publication_version,
            'offline_image': 'univer-community:' + publication_version,
            'platform': config['platform'], 'patch_sha256': digest(patch),
            'product_manifest_sha256': digest(manifest)}


def update_dependencies(application, components, config=None):
    application = Path(application)
    manifest_path = application / 'package.json'
    manifest = json.loads(manifest_path.read_text(encoding='utf-8'))
    config = config if config is not None else load_config(Path(__file__).resolve().parents[1])
    validate_components(components, config)
    if not isinstance(manifest.get('dependencies'), dict):
        raise ValueError('An explicit production dependency map is required')
    covered = set()
    changes = []
    for spec in config['components']:
        version = components[spec['id']]['version']
        for pattern in spec.get('packages', []):
            names = [name for name in manifest['dependencies']
                     if (name.startswith(pattern[:-1]) if pattern.endswith('*') else name == pattern)]
            if not names:
                raise ValueError('A monitored package mapping no longer matches the application: ' + pattern)
            for name in names:
                if name in covered:
                    raise ValueError('A production dependency has more than one official monitor: ' + name)
                before = manifest['dependencies'][name]
                if before != version:
                    changes.append({'package': name, 'before': before, 'after': version,
                                    'component': spec['id']})
                manifest['dependencies'][name] = version
                covered.add(name)
    missing = set(manifest['dependencies']) - covered
    if missing:
        raise ValueError('Production dependencies missing an official update monitor: ' + ', '.join(sorted(missing)))
    write_json(manifest_path, manifest)
    # The recorded official releases are intentionally selected immediately.
    # Keep the age policy for every other (including transitive) dependency.
    workspace = application / 'pnpm-workspace.yaml'
    if workspace.is_file():
        marker = '# Generated exact official-release exceptions; keep transitive age policy.\n'
        text = workspace.read_text(encoding='utf-8').split(marker, 1)[0].rstrip() + '\n'
        if re.search(r'^minimumReleaseAgeExclude:', text, flags=re.M):
            raise ValueError('Review existing release-age exceptions before generating official pins')
        text += marker + 'minimumReleaseAgeExclude:\n'
        text += ''.join('  - ' + json.dumps(name + '@' + version) + '\n' for name, version in sorted(manifest['dependencies'].items()))
        workspace.write_text(text, encoding='utf-8')
    (application / 'src/shared/sdk-version.ts').write_text(
        '// Generated from the verified official component release.\n'
        + 'export const SDK_VERSION = ' + json.dumps(components['univer']['version']) + ';\n', encoding='utf-8')
    return changes


def selected_source(official, name):
    if (not isinstance(name, str) or len(name) > 512
            or not re.fullmatch(r'apps/workspace/server/src/[A-Za-z0-9_./-]+', name)
            or any(part in ('', '.', '..') for part in name.split('/'))):
        raise ValueError('Unexpected selected source path')
    relative = PurePosixPath(name)
    source = Path(official).joinpath(*relative.parts)
    if (not source.resolve().is_relative_to(Path(official).resolve()) or source.is_symlink() or not source.is_file()):
        raise ValueError('A required product source is missing or redirected: ' + name)
    return source, Path(*relative.parts)


def materialize(repo, plan, output):
    repo, output = Path(repo).resolve(), Path(output).resolve()
    if output == repo or output.is_relative_to(repo) or repo.is_relative_to(output):
        raise ValueError('The temporary source directory must be outside the maintenance checkout.')
    if output.exists() and any(output.iterdir()):
        raise ValueError('Use a new empty source directory; an existing checkout is never replaced.')
    config = load_config(repo)
    if not isinstance(plan, dict) or type(plan.get('schema_version')) is not int or plan['schema_version'] not in (1, 2):
        raise ValueError('Unsupported build plan')
    validate_components(plan['components'], config)
    if plan.get('upstream') != plan['components']['workspace']['identity']:
        raise ValueError('Official source identity differs from the component matrix.')
    if components_fingerprint(plan['components']) != plan['fingerprint']:
        raise ValueError('Component matrix checksum differs from the build plan.')
    positive(plan.get('run_id')); positive(plan.get('run_number')); checked_sha(plan.get('maintenance_sha'))
    expected_tag = (community_tag(plan.get('publication_version')) if plan['schema_version'] == 2
                    else publication_tag(plan['upstream'], plan['run_number']))
    if plan['schema_version'] == 2 and 'offline_image' in plan:
        image_identity_matches = (plan.get('image_tag') == plan['publication_version']
                                  and plan['offline_image'] == 'univer-community:' + plan['publication_version'])
    else:
        image_identity_matches = ('offline_image' not in plan
                                  and plan.get('image_tag') in (expected_tag, publication_tag(plan['upstream'], plan['run_number'])))
    if (any(plan.get(key) != config[key] for key in ('repository', 'image', 'platform'))
            or plan.get('release_tag') != expected_tag or not image_identity_matches):
        raise ValueError('Build publication identity differs from its configured maintenance inputs.')
    if command('git', 'rev-parse', 'HEAD', cwd=repo) != plan['maintenance_sha']:
        raise ValueError('The build must use the recorded maintenance commit.')
    patch = repo / 'patches/workspace-community.patch'
    manifest_path = repo / 'ci/product-files.json'
    if digest(patch) != plan['patch_sha256'] or digest(manifest_path) != plan['product_manifest_sha256']:
        raise ValueError('Maintenance source inputs changed after preparation.')
    inventory = json.loads(manifest_path.read_text(encoding='utf-8'))
    files = inventory.get('productFiles')
    if (not isinstance(files, list) or not 1 <= len(files) <= 4096
            or any(not isinstance(name, str) for name in files) or len(set(files)) != len(files)):
        raise ValueError('An explicit unique product source inventory is required.')
    commit = checked_sha(plan['upstream']['commit'])
    copied = []
    output.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(prefix='univer-official-') as temporary:
        official = Path(temporary)
        command('git', 'init', '-q', str(official))
        command('git', '-c', 'credential.helper=', 'fetch', '--depth=1', '--no-tags',
                'https://github.com/' + config['upstream'] + '.git', commit, cwd=official)
        command('git', '-c', 'core.autocrlf=false', 'checkout', '-q', '--detach', commit, cwd=official)
        if command('git', 'rev-parse', 'HEAD^{tree}', cwd=official) != plan['upstream']['tree']:
            raise ValueError('Official source tree differs from its release identity.')
        command('git', 'apply', '--check', '--whitespace=error', str(patch), cwd=official)
        command('git', 'apply', '--whitespace=error', str(patch), cwd=official)
        for name in files:
            source, relative = selected_source(official, name)
            target = output / relative
            target.parent.mkdir(parents=True, exist_ok=True)
            shutil.copyfile(source, target)
            copied.append({'path': name, 'sha256': digest(target)})
        for name in ('LICENSE', 'NOTICE'):
            if (official / name).is_file():
                shutil.copyfile(official / name, output / name)
    write_json(output / 'apps/workspace/package.json', {'type': 'module'})
    shutil.copytree(repo / 'overlay', output, dirs_exist_ok=True)
    application = output / 'experiments/oss-office'
    changes = update_dependencies(application, plan['components'], config)
    plan = {**plan, 'dependency_changes': changes, 'selected_product_files': copied}
    write_json(output / 'source-provenance.json', plan)
    return plan


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('action', choices=('plan', 'materialize'))
    parser.add_argument('--repo', type=Path, default=Path(__file__).resolve().parents[1])
    parser.add_argument('--output', type=Path, required=True)
    parser.add_argument('--plan', type=Path)
    parser.add_argument('--official-tag')
    parser.add_argument('--expected-commit')
    parser.add_argument('--expected-fingerprint')
    parser.add_argument('--run-number', type=int, default=int(os.environ.get('GITHUB_RUN_NUMBER', '1')))
    parser.add_argument('--run-id', type=int, default=int(os.environ.get('GITHUB_RUN_ID', '1')))
    args = parser.parse_args()
    if args.action == 'plan':
        plan = create_plan(args.repo, Api(), args.official_tag, args.expected_commit,
                           args.expected_fingerprint, args.run_number, args.run_id)
        write_json(args.output, plan)
    else:
        if not args.plan:
            parser.error('--plan is required when materializing source')
        materialize(args.repo, json.loads(args.plan.read_text(encoding='utf-8')), args.output)
    print('Verified release inputs prepared: ' + str(args.output))


if __name__ == '__main__':
    main()
