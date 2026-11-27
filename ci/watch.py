"""Watch official stable releases. Its only mutation is one explicit main dispatch."""
from __future__ import annotations

import argparse
import json
import os
from pathlib import Path
import re
import subprocess

try:
    from . import release_common as common
except ImportError:
    import release_common as common

MAX_PAGES = 5


def maintenance_snapshot(repo, candidate, snapshot, config):
    common.checked_sha(candidate); common.checked_sha(snapshot)
    if subprocess.run(['git', '-C', str(repo), 'merge-base', '--is-ancestor', candidate, snapshot], capture_output=True).returncode:
        return False
    result = subprocess.run(['git', '-C', str(repo), 'show', candidate + ':release-config.json'], capture_output=True)
    if result.returncode:
        return False
    try:
        value = json.loads(result.stdout)
    except (ValueError, UnicodeError):
        return False
    return (isinstance(value, dict) and type(value.get('schema_version')) is int and value['schema_version'] == 1
            and all(value.get(key) == config[key] for key in ('repository', 'upstream', 'workflow')))


def current_main(api, target, source_sha):
    ref = common.require_json(api, '/repos/' + target + '/git/ref/heads/main')
    if (ref.get('ref') != 'refs/heads/main' or ref.get('object', {}).get('type') != 'commit'
            or ref['object'].get('sha') != source_sha):
        raise ValueError('Maintenance main moved; wait for a watcher using the new snapshot')


def published_receipt(api, target, components, fingerprint, source_checker):
    matched = []
    for page in range(1, MAX_PAGES + 1):
        status, releases = api.request('GET', f'/repos/{target}/releases?per_page=100&page={page}')
        if status != 200 or not isinstance(releases, list) or len(releases) > 100:
            raise RuntimeError('Could not inspect publication receipts')
        for release in releases:
            if not isinstance(release, dict):
                raise ValueError('Invalid release listing')
            receipt = common.parse_receipt(release.get('body'))
            if receipt is None:
                continue
            for key, previous in receipt['components'].items():
                current = components.get(key)
                if (current and previous['identity']['repository'] == current['identity']['repository']
                        and previous['identity']['tag'] == current['identity']['tag']
                        and previous['identity'] != current['identity']):
                    raise ValueError('Previously recorded official component version changed its immutable identity')
            if receipt['fingerprint'] != fingerprint:
                continue
            tag = common.publication_tag(receipt['upstream'], receipt['run_number'])
            if (type(release.get('id')) is not int or release['id'] <= 0
                    or release.get('tag_name') != tag or release.get('draft') is not False
                    or release.get('prerelease') is not False
                    or release.get('html_url') != f'https://github.com/{target}/releases/tag/{tag}'
                    or source_checker(receipt['maintenance_sha']) is not True):
                raise ValueError('Complete receipt is not a verified published maintenance build')
            matched.append({'release_id': release['id'], 'tag': tag, 'run_id': receipt['run_id']})
        if len(releases) < 100:
            return matched[-1] if matched else None
    raise ValueError('Publication receipt listing exceeded its bounded window; no duplicate was dispatched')


def previous_attempt(api, target, workflow_name, upstream, fingerprint, source_checker):
    workflow = common.require_json(api, f'/repos/{target}/actions/workflows/{workflow_name}')
    workflow_id = common.positive(workflow.get('id'))
    if workflow.get('state') != 'active' or workflow.get('path') != '.github/workflows/' + workflow_name:
        raise ValueError('Unexpected packaging workflow identity or state')
    title = re.compile('Workspace ' + re.escape(upstream['tag']) + r' build ([1-9][0-9]*) components ' + fingerprint)
    for page in range(1, MAX_PAGES + 1):
        result = common.require_json(api, f'/repos/{target}/actions/workflows/{workflow_id}/runs?event=workflow_dispatch&branch=main&per_page=100&page={page}')
        runs = result.get('workflow_runs')
        if not isinstance(runs, list) or len(runs) > 100:
            raise ValueError('Invalid packaging workflow history')
        older = False
        for run in runs:
            if not isinstance(run, dict):
                raise ValueError('Invalid workflow attempt')
            created = common.timestamp(run.get('created_at'))
            older |= created < common.timestamp(upstream['published_at'])
            match = title.fullmatch(run['display_title']) if isinstance(run.get('display_title'), str) else None
            if (type(run.get('id')) is int and run['id'] > 0 and run.get('event') == 'workflow_dispatch'
                    and run.get('head_branch') == 'main' and isinstance(run.get('head_sha'), str)
                    and common.SHA.fullmatch(run['head_sha']) and type(run.get('workflow_id')) is int
                    and run['workflow_id'] == workflow_id and run.get('path') == '.github/workflows/' + workflow_name
                    and run.get('repository', {}).get('full_name') == target and match
                    and type(run.get('run_number')) is int and run['run_number'] > 0
                    and match.group(1) == str(run['run_number']) and created >= common.timestamp(upstream['published_at'])
                    and run.get('html_url') == f'https://github.com/{target}/actions/runs/{run["id"]}'
                    and source_checker(run['head_sha']) is True):
                if run.get('status') not in ('queued', 'in_progress', 'completed', 'waiting', 'requested', 'pending'):
                    raise ValueError('Unknown existing workflow state requires manual review')
                return run
        if len(runs) < 100 or older:
            return None
    raise ValueError('Workflow history exceeded its bounded window; no duplicate was dispatched')


def check_and_dispatch(api, repo, source_sha, *, probe=False, source_checker=None):
    config = common.load_config(repo); target = config['repository']; workflow = config['workflow']
    common.checked_sha(source_sha)
    if source_checker is None:
        source_checker = lambda candidate: maintenance_snapshot(repo, candidate, source_sha, config)
    if source_checker(source_sha) is not True:
        raise ValueError('Watcher must use a committed maintenance snapshot')
    current_main(api, target, source_sha)
    components = common.components_snapshot(api, config)
    fingerprint = common.components_fingerprint(components)
    upstream = components['workspace']['identity']
    published = published_receipt(api, target, components, fingerprint, source_checker)
    if published:
        return {'needs_build': False, 'dispatched': False, 'reason': 'published', 'upstream': upstream,
                'components': components, 'fingerprint': fingerprint, 'publication': published}
    attempt = previous_attempt(api, target, workflow, upstream, fingerprint, source_checker)
    if attempt:
        return {'needs_build': False, 'dispatched': False, 'reason': 'existing_attempt', 'upstream': upstream,
                'run_id': attempt['id'], 'run_url': attempt['html_url'], 'status': attempt['status'],
                'conclusion': attempt.get('conclusion'), 'manual_retry_required': attempt['status'] == 'completed',
                'components': components, 'fingerprint': fingerprint}
    if probe:
        return {'needs_build': True, 'dispatched': False, 'reason': 'new_release', 'upstream': upstream,
                'components': components, 'fingerprint': fingerprint}
    current_main(api, target, source_sha)
    if common.components_fingerprint(common.components_snapshot(api, config)) != fingerprint:
        raise ValueError('Official stable component matrix changed before dispatch')
    published = published_receipt(api, target, components, fingerprint, source_checker)
    attempt = None if published else previous_attempt(api, target, workflow, upstream, fingerprint, source_checker)
    if published or attempt:
        return {'needs_build': False, 'dispatched': False, 'reason': 'publication_or_attempt_appeared',
                'upstream': upstream, 'components': components, 'fingerprint': fingerprint}
    current_main(api, target, source_sha)
    # Dispatch only main and explicit pinned upstream identity; never mutate refs or state branches.
    payload = {'ref': 'main', 'inputs': {'official_tag': upstream['tag'], 'expected_commit': upstream['commit'],
                                       'expected_fingerprint': fingerprint}}
    status, _ = api.request('POST', f'/repos/{target}/actions/workflows/{workflow}/dispatches', payload)
    if status != 204:
        raise RuntimeError('Packaging dispatch was not accepted (HTTP ' + str(status) + ')')
    return {'needs_build': True, 'dispatched': True, 'reason': 'new_release', 'upstream': upstream,
            'components': components, 'fingerprint': fingerprint}


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument('--repo', type=Path, default=Path.cwd())
    parser.add_argument('--probe', action='store_true')
    args = parser.parse_args(); config = common.load_config(args.repo)
    if (os.environ.get('GITHUB_ACTIONS') != 'true' or os.environ.get('GITHUB_REPOSITORY') != config['repository']
            or os.environ.get('GITHUB_REF') != 'refs/heads/main'
            or os.environ.get('GITHUB_EVENT_NAME') not in ('schedule', 'workflow_dispatch')):
        parser.error('Watcher runs only in its configured repository on main')
    source = common.checked_sha(os.environ.get('GITHUB_SHA'))
    actual = subprocess.check_output(['git', '-C', str(args.repo), 'rev-parse', 'HEAD'], text=True).strip()
    if actual != source:
        raise ValueError('Watcher checkout differs from the workflow snapshot')
    if not os.environ.get('GH_TOKEN'):
        raise ValueError('A job-scoped GH_TOKEN is required')
    result = check_and_dispatch(common.Api(), args.repo, source, probe=args.probe)
    print(json.dumps(result, indent=2))
    if output := os.environ.get('GITHUB_OUTPUT'):
        with open(output, 'a', encoding='utf-8') as stream:
            stream.write('needs_build=' + str(result['needs_build']).lower() + '\n')
    if summary := os.environ.get('GITHUB_STEP_SUMMARY'):
        with open(summary, 'a', encoding='utf-8') as stream:
            stream.write('Official **' + result['upstream']['tag'] + '**: ' + result['reason'] + '.\n')
            if result.get('run_url'):
                stream.write('Existing attempt: ' + result['run_url'] + '. Failed/cancelled attempts require a manual packaging retry.\n')
    return 0


if __name__ == '__main__':
    raise SystemExit(main())
