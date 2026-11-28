"""Pin official npm WeCom releases and dispatch the existing verified image pipeline."""
from __future__ import annotations

import argparse
import base64
import gzip
from datetime import datetime, timezone
import hashlib
import io
import json
import os
from pathlib import Path, PurePosixPath
import re
import subprocess
import tarfile
import urllib.request
from urllib.parse import quote

try:
    from . import release_common as common
except ImportError:
    import release_common as common

NAME = '@wecom/jssdk'
REGISTRY = 'https://registry.npmjs.org/@wecom%2Fjssdk'
APP = 'overlay/experiments/oss-office/'
MANIFEST = APP + 'public/vendor/wecom/provenance.json'
CONSTANTS = APP + 'src/shared/wecom-sdk.ts'
DOCS = 'https://developer.work.weixin.qq.com/document/path/90547'
SHARE_API = 'https://developer.work.weixin.qq.com/document/path/100505'
MESSAGE = 'Update official WeCom JS-SDK to '
FIELDS = {'name', 'version', 'license', 'tarball', 'integrity', 'sha256', 'sha384', 'documentation', 'share_api'}
MAX_ARCHIVE = 4 * 1024 * 1024
MAX_FILE = 2 * 1024 * 1024
MAX_EXPANDED = 16 * 1024 * 1024
MAX_PAGES = 5
REQUIRED_APIS = ('register', 'shareAppMessage', 'checkJsApi')


def version(value):
    if not isinstance(value, str) or not common.VERSION.fullmatch(value):
        raise ValueError('Expected a stable WeCom SDK x.y.z version')
    return tuple(map(int, value.split('.')))


def decode(value, size):
    try:
        result = base64.b64decode(value, validate=True)
    except (ValueError, TypeError):
        raise ValueError('Invalid WeCom SDK base64 identity') from None
    if len(result) != size:
        raise ValueError('Invalid WeCom SDK digest size')
    return result


def integrity(value):
    if not isinstance(value, str) or not value.startswith('sha512-'):
        raise ValueError('The official SDK requires a SHA-512 npm integrity')
    return decode(value[7:], 64)


def tarball(ver):
    version(ver)
    return f'https://registry.npmjs.org/@wecom/jssdk/-/jssdk-{ver}.tgz'


def validate_manifest(value):
    if (not isinstance(value, dict) or set(value) != FIELDS or value.get('name') != NAME
            or value.get('license') != 'MIT' or value.get('documentation') != DOCS or value.get('share_api') != SHARE_API):
        raise ValueError('Unsupported WeCom SDK provenance contract')
    version(value.get('version')); integrity(value.get('integrity'))
    if value['tarball'] != tarball(value['version']) or not isinstance(value['sha256'], str) or not common.SHA256.fullmatch(value['sha256']):
        raise ValueError('Invalid official SDK source/hash')
    decode(value['sha384'], 48)
    return value


def constants(manifest):
    return ("// Generated from the verified official npm artifact by ci/wecom_sdk.py.\n"
            f"export const WECOM_SDK_VERSION = '{manifest['version']}';\n"
            f"export const WECOM_SDK_PATH = '/vendor/wecom/{manifest['version']}/wecom.global.prod.js';\n"
            f"export const WECOM_SDK_INTEGRITY = 'sha384-{manifest['sha384']}';\n").encode()


def sdk_path(manifest):
    return APP + f"public/vendor/wecom/{manifest['version']}/wecom.global.prod.js"


def license_notice(ver, upstream_license=None):
    if upstream_license:
        return (f'{NAME} {ver}\nOfficial npm package license: MIT.\n\n'.encode() + upstream_license)
    # The currently published package declares MIT but contains no separate license file.
    return (f'{NAME} {ver}\nLicense: MIT, as declared in the official npm package.json.\n'
            'The published tarball contains no separate copyright or license file.\n'
            'Source and integrity are recorded in provenance.json. The standard MIT text follows.\n\n'
            'MIT License\n\n'
            'Permission is hereby granted, free of charge, to any person obtaining a copy\n'
            'of this software and associated documentation files (the "Software"), to deal\n'
            'in the Software without restriction, including without limitation the rights\n'
            'to use, copy, modify, merge, publish, distribute, sublicense, and/or sell\n'
            'copies of the Software, and to permit persons to whom the Software is\n'
            'furnished to do so, subject to the following conditions:\n\n'
            'The above copyright notice and this permission notice shall be included in all\n'
            'copies or substantial portions of the Software.\n\n'
            'THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR\n'
            'IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,\n'
            'FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE\n'
            'AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER\n'
            'LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,\n'
            'OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE\n'
            'SOFTWARE.\n').encode()


def read_local(repo, path, limit=MAX_FILE):
    root = Path(repo).resolve(); target = root / path
    if not target.resolve().is_relative_to(root) or target.is_symlink() or not target.is_file() or target.stat().st_size > limit:
        raise ValueError('Unsafe or oversized local SDK pin file')
    return target.read_bytes()


def current_pin(repo):
    manifest = validate_manifest(json.loads(read_local(repo, MANIFEST, 16384)))
    script = read_local(repo, sdk_path(manifest))
    if (hashlib.sha256(script).hexdigest() != manifest['sha256']
            or hashlib.sha384(script).digest() != decode(manifest['sha384'], 48)
            or read_local(repo, CONSTANTS).replace(b'\r\n', b'\n') != constants(manifest)):
        raise ValueError('Current SDK bytes/constants differ from their recorded pin')
    notice = read_local(repo, sdk_path(manifest).rsplit('/', 1)[0] + '/LICENSE.txt').replace(b'\r\n', b'\n')
    if not notice.startswith(f"{NAME} {manifest['version']}\n".encode()) or b'Permission is hereby granted' not in notice:
        raise ValueError('Current SDK MIT attribution is incomplete')
    return manifest


class Registry:
    def __init__(self):
        self.opener = urllib.request.build_opener(common.NoRedirect())

    def get(self, url, limit):
        if url != REGISTRY and not re.fullmatch(r'https://registry\.npmjs\.org/@wecom/jssdk/-/jssdk-[0-9]+\.[0-9]+\.[0-9]+\.tgz', url):
            raise ValueError('Only the exact official npm metadata/archive may be downloaded')
        try:
            request = urllib.request.Request(url, headers={'User-Agent': 'Univer-Community-Publish', 'Accept': 'application/json'})
            with self.opener.open(request, timeout=30) as response:
                if response.status != 200 or response.geturl() != url:
                    raise ValueError('Unexpected official npm response')
                data = response.read(limit + 1)
                if len(data) > limit:
                    raise ValueError('Official npm response exceeded its size limit')
                return data
        except (OSError, TimeoutError):
            raise RuntimeError('Official npm request failed; no SDK pin was changed') from None


def package_metadata(value, ver):
    if (not isinstance(value, dict) or value.get('name') != NAME or value.get('version') != ver
            or value.get('license') != 'MIT' or value.get('deprecated') or not isinstance(value.get('dist'), dict)
            or value['dist'].get('tarball') != tarball(ver)):
        raise ValueError('Official SDK package identity, MIT license or tarball changed')
    integrity(value['dist'].get('integrity'))
    return value


def select_metadata(registry, current, now=None):
    if not isinstance(registry, dict) or registry.get('name') != NAME or not isinstance(registry.get('versions'), dict) or not isinstance(registry.get('time'), dict):
        raise ValueError('Invalid official SDK registry metadata')
    previous = package_metadata(registry['versions'].get(current['version']), current['version'])
    if previous['dist']['integrity'] != current['integrity']:
        raise ValueError('Previously pinned official SDK version changed its immutable npm integrity')
    latest = registry.get('dist-tags', {}).get('latest') if isinstance(registry.get('dist-tags'), dict) else None
    if isinstance(latest, str) and re.fullmatch(r'[0-9]+\.[0-9]+\.[0-9]+[-+][0-9A-Za-z.+-]+', latest):
        return None
    version(latest)
    if version(latest) < version(current['version']):
        raise ValueError('Official SDK latest would downgrade the existing pin')
    selected = package_metadata(registry['versions'].get(latest), latest)
    for ver in {current['version'], latest}:
        published = common.timestamp(registry['time'].get(ver))
        if published > (now or datetime.now(timezone.utc)):
            raise ValueError('Official SDK version has a future publication timestamp')
    return selected


def unpack(blob, metadata):
    if not isinstance(blob, bytes) or len(blob) > MAX_ARCHIVE or hashlib.sha512(blob).digest() != integrity(metadata['dist']['integrity']):
        raise ValueError('Official SDK archive failed its npm SHA-512 integrity')
    selected = {}; seen = set(); size = 0
    wanted = {'package/package.json', 'package/dist/wecom.global.prod.js', 'package/types/index.d.ts', 'package/LICENSE', 'package/LICENSE.txt', 'package/LICENSE.md'}
    try:
        # Bound decompression before tarfile can process extended/PAX headers.
        with gzip.GzipFile(fileobj=io.BytesIO(blob)) as compressed:
            expanded = compressed.read(MAX_EXPANDED + 1)
        if len(expanded) > MAX_EXPANDED:
            raise ValueError('Official SDK archive expanded beyond its size limit')
        with tarfile.open(fileobj=io.BytesIO(expanded), mode='r:') as archive:
            for member in archive:
                raw = member.name.rstrip('/'); parts = raw.split('/')
                if (len(seen) >= 256 or not raw.startswith('package/') and raw != 'package'
                        or any(part in ('', '.', '..') or ':' in part for part in parts) or '\\' in raw
                        or PurePosixPath(raw).is_absolute() or raw in seen or not (member.isfile() or member.isdir())
                        or member.size < 0 or member.size > MAX_FILE):
                    raise ValueError('Unsafe or unbounded official SDK archive member')
                seen.add(raw); size += member.size
                if size > MAX_EXPANDED:
                    raise ValueError('Official SDK archive expanded beyond its size limit')
                if raw in wanted and member.isfile():
                    with archive.extractfile(member) as stream:
                        data = stream.read(MAX_FILE + 1)
                    if len(data) != member.size or len(data) > MAX_FILE:
                        raise ValueError('Incomplete official SDK archive member')
                    selected[raw] = data
    except (tarfile.TarError, OSError, EOFError):
        raise ValueError('Invalid official SDK tar archive') from None
    package = json.loads(selected.get('package/package.json', b'null'))
    if (not isinstance(package, dict) or any(package.get(key) != metadata[key] for key in ('name', 'version', 'license'))):
        raise ValueError('Archive package metadata differs from the official registry version')
    try:
        script = selected['package/dist/wecom.global.prod.js']; types = selected['package/types/index.d.ts'].decode('utf-8')
        source = script.decode('utf-8')
    except (KeyError, UnicodeError):
        raise ValueError('Official SDK bundle/type contract is missing') from None
    if (not re.search(r'\b(?:var|let|const)\s+ww\s*=', source) or not all(word in source for word in ('SDK_VERSION', 'env', 'isWeCom', metadata['version'], *REQUIRED_APIS))
            or not all(re.search(r'export\s+declare\s+function\s+' + name + r'\s*\(', types) for name in REQUIRED_APIS)
            or not all(re.search(r'export\s+declare\s+const\s+' + name + r'\s*:', types) for name in ('SDK_VERSION', 'env'))
            or not all(field in types for field in ('getConfigSignature', 'nonceStr', 'signature', 'title', 'desc', 'link', 'imgUrl'))):
        raise ValueError('Official SDK no longer satisfies the required browser sharing API contract')
    manifest = {'name': NAME, 'version': metadata['version'], 'license': 'MIT', 'tarball': metadata['dist']['tarball'],
                'integrity': metadata['dist']['integrity'], 'sha256': hashlib.sha256(script).hexdigest(),
                'sha384': base64.b64encode(hashlib.sha384(script).digest()).decode(), 'documentation': DOCS, 'share_api': SHARE_API}
    validate_manifest(manifest)
    notices = [selected[key] for key in ('package/LICENSE', 'package/LICENSE.txt', 'package/LICENSE.md') if key in selected]
    if len(notices) > 1 or notices and b'Permission is hereby granted' not in notices[0]:
        raise ValueError('Ambiguous or changed official SDK MIT license text')
    files = {MANIFEST: (json.dumps(manifest, indent=2) + '\n').encode(), CONSTANTS: constants(manifest), sdk_path(manifest): script,
             sdk_path(manifest).rsplit('/', 1)[0] + '/LICENSE.txt': license_notice(manifest['version'], notices[0] if notices else None)}
    return manifest, files


def main_ref(api, target, expected):
    value = common.require_json(api, f'/repos/{target}/git/ref/heads/main')
    if value.get('ref') != 'refs/heads/main' or value.get('object') != {'type': 'commit', 'sha': expected}:
        # GitHub may include an object URL in addition to type and sha.
        obj = value.get('object', {})
        if value.get('ref') != 'refs/heads/main' or obj.get('type') != 'commit' or obj.get('sha') != expected:
            raise ValueError('Maintenance main moved; a new watcher must retry its current snapshot')


def api_write(api, target, path, data, expected):
    status, value = api.request('POST', f'/repos/{target}/{path}', data)
    if status != expected or not isinstance(value, dict):
        raise RuntimeError('SDK pin GitHub write failed; no verified image was published')
    return value


def blob_sha(data):
    return hashlib.sha1(b'blob ' + str(len(data)).encode() + b'\0' + data).hexdigest()


def commit_pin(api, target, source, manifest, files):
    main_ref(api, target, source)
    baseline = common.require_json(api, f'/repos/{target}/git/commits/{source}')
    if baseline.get('sha') != source:
        raise ValueError('Unexpected SDK maintenance commit')
    tree = common.checked_sha(baseline.get('tree', {}).get('sha')); entries = []
    expected_paths = {MANIFEST, CONSTANTS, sdk_path(manifest), sdk_path(manifest).rsplit('/', 1)[0] + '/LICENSE.txt'}
    if set(files) != expected_paths:
        raise ValueError('SDK update attempted to change an unrelated path')
    for path, data in sorted(files.items()):
        blob = api_write(api, target, 'git/blobs', {'content': base64.b64encode(data).decode(), 'encoding': 'base64'}, 201)
        if blob.get('sha') != blob_sha(data):
            raise ValueError('GitHub returned a different SDK blob identity')
        entries.append({'path': path, 'mode': '100644', 'type': 'blob', 'sha': blob['sha']})
    created_tree = api_write(api, target, 'git/trees', {'base_tree': tree, 'tree': entries}, 201)
    tree_sha = common.checked_sha(created_tree.get('sha'))
    created = api_write(api, target, 'git/commits', {'message': MESSAGE + manifest['version'], 'tree': tree_sha, 'parents': [source]}, 201)
    new_sha = common.checked_sha(created.get('sha'))
    if created.get('tree', {}).get('sha') != tree_sha or [parent.get('sha') for parent in created.get('parents', [])] != [source]:
        raise ValueError('GitHub returned a different SDK commit binding')
    main_ref(api, target, source)
    status, value = api.request('PATCH', f'/repos/{target}/git/refs/heads/main', {'sha': new_sha, 'force': False})
    if status != 200 or not isinstance(value, dict) or value.get('ref') != 'refs/heads/main' or value.get('object', {}).get('sha') != new_sha:
        raise RuntimeError('SDK pin fast-forward rejected; wait for the next current-main watcher')
    return new_sha


def remote_file(api, target, ref, path, limit=MAX_FILE):
    status, value = api.request('GET', f'/repos/{target}/contents/{path}?ref={ref}')
    if status == 404:
        return None
    if status != 200 or not isinstance(value, dict) or value.get('type') != 'file' or value.get('encoding') != 'base64' or value.get('path') != path:
        raise RuntimeError('Could not verify an existing SDK build snapshot')
    if type(value.get('size')) is not int or not 0 <= value['size'] <= limit or not isinstance(value.get('content'), str):
        raise ValueError('Unbounded SDK build snapshot')
    try:
        data = base64.b64decode(''.join(value['content'].split()), validate=True)
    except ValueError:
        raise ValueError('Invalid SDK build snapshot encoding') from None
    if len(data) != value['size'] or value.get('sha') != blob_sha(data):
        raise ValueError('SDK build snapshot content hash differs')
    return data


def previous_attempt(api, target, manifest, current_source):
    workflow = common.require_json(api, f'/repos/{target}/actions/workflows/{common.WORKFLOW}')
    identity = common.positive(workflow.get('id'))
    if workflow.get('state') != 'active' or workflow.get('path') != '.github/workflows/' + common.WORKFLOW:
        raise ValueError('Unexpected SDK packaging workflow identity')
    for page in range(1, MAX_PAGES + 1):
        data = common.require_json(api, f'/repos/{target}/actions/workflows/{identity}/runs?event=workflow_dispatch&branch=main&per_page=100&page={page}')
        runs = data.get('workflow_runs')
        if not isinstance(runs, list) or len(runs) > 100:
            raise ValueError('Invalid SDK packaging workflow history')
        for run in runs:
            if not isinstance(run, dict):
                raise ValueError('Invalid SDK build identity')
            if run.get('event') != 'workflow_dispatch' or run.get('head_branch') != 'main':
                continue
            ref = common.checked_sha(run.get('head_sha'))
            if (run.get('workflow_id') != identity or run.get('path') != '.github/workflows/' + common.WORKFLOW
                    or run.get('repository', {}).get('full_name') != target or run.get('status') not in ('queued', 'in_progress', 'completed', 'waiting', 'requested', 'pending')):
                raise ValueError('Unexpected SDK build provenance/state')
            title = run.get('display_title')
            if not isinstance(title, str):
                raise ValueError('SDK build title is missing its dispatch identity')
            if ' SDK ' in title:
                marker = re.search(r' SDK ([a-f0-9]{40})$', title)
                if not marker:
                    raise ValueError('Invalid SDK maintenance dispatch marker')
                if marker.group(1) != ref:
                    # Main moved after dispatch: its checkout guard will reject this run.
                    continue
            if run['status'] == 'completed':
                conclusion = run.get('conclusion')
                if conclusion not in ('success', 'failure', 'neutral', 'cancelled', 'skipped', 'timed_out', 'action_required', 'stale', 'startup_failure'):
                    raise ValueError('Completed SDK build has an unknown conclusion')
                if conclusion != 'success' and ref != current_source:
                    # The checkout may be valid yet publication rejects a later main advance.
                    # Retry the newer maintenance snapshot; same-head failures need review.
                    continue
            raw = remote_file(api, target, ref, MANIFEST, 16384)
            if raw is None or validate_manifest(json.loads(raw)) != manifest:
                continue
            script = remote_file(api, target, ref, sdk_path(manifest)); pin = remote_file(api, target, ref, CONSTANTS)
            if script is None or hashlib.sha256(script).hexdigest() != manifest['sha256'] or pin != constants(manifest):
                raise ValueError('Existing SDK build differs from its recorded bytes')
            return {'id': common.positive(run.get('id')), 'status': run['status'], 'head_sha': ref,
                    'conclusion': run.get('conclusion')}
        if len(runs) < 100:
            return None
    raise ValueError('SDK build history exceeded its bounded window; no duplicate was dispatched')


def automatic_pin(api, target, source, manifest):
    status, values = api.request('GET', f'/repos/{target}/commits?sha={source}&path={quote(MANIFEST, safe="")}&per_page=1')
    if status != 200 or not isinstance(values, list) or len(values) > 1:
        raise RuntimeError('Could not verify the current SDK pin history')
    if not values:
        raise ValueError('Current SDK provenance has no committed history')
    commit = values[0]; ref = common.checked_sha(commit.get('sha'))
    if commit.get('commit', {}).get('message') != MESSAGE + manifest['version']:
        return False
    raw = remote_file(api, target, ref, MANIFEST, 16384)
    if raw is None or validate_manifest(json.loads(raw)) != manifest:
        raise ValueError('Automatic SDK pin history differs from the current verified SDK')
    return True


def check_and_dispatch(api, repo, source_sha, *, registry=None, upstream_resolver=common.stable_snapshot, now=None):
    config = common.load_config(repo); target = config['repository']; common.checked_sha(source_sha)
    if target != 'EternalSunLhx/Univer-Community-Publish':
        raise ValueError('SDK automation is restricted to the trusted publication repository')
    main_ref(api, target, source_sha)
    current = current_pin(repo); registry = registry or Registry()
    metadata = select_metadata(json.loads(registry.get(REGISTRY, 8 * 1024 * 1024)), current, now)
    if metadata is None:
        return {'updated': False, 'dispatched': False, 'reason': 'nonstable-latest', 'version': current['version']}
    updated = metadata['version'] != current['version']; source = source_sha
    if updated:
        candidate, files = unpack(registry.get(metadata['dist']['tarball'], MAX_ARCHIVE), metadata)
        upstream = common.validate_snapshot(upstream_resolver(api))
        source = commit_pin(api, target, source_sha, candidate, files)
    else:
        candidate = current
        if not automatic_pin(api, target, source, current):
            return {'updated': False, 'dispatched': False, 'reason': 'unchanged', 'version': current['version']}
        upstream = None
    main_ref(api, target, source)
    attempt = previous_attempt(api, target, candidate, source)
    if attempt:
        return {'updated': updated, 'dispatched': False, 'reason': 'existing-build', 'version': candidate['version'], 'attempt': attempt}
    upstream = upstream or common.validate_snapshot(upstream_resolver(api))
    main_ref(api, target, source)
    status, _ = api.request('POST', f'/repos/{target}/actions/workflows/{common.WORKFLOW}/dispatches',
                          {'ref': 'main', 'inputs': {'official_tag': upstream['tag'], 'expected_commit': upstream['commit'], 'expected_maintenance': source}})
    if status != 204:
        raise RuntimeError('SDK pin is committed but build dispatch failed; the next watcher will safely retry')
    return {'updated': updated, 'dispatched': True, 'reason': 'sdk-update', 'version': candidate['version'], 'maintenance_sha': source}


def main():
    parser = argparse.ArgumentParser(); parser.add_argument('--repo', type=Path, default=Path('.')); args = parser.parse_args()
    source = subprocess.check_output(['git', '-C', str(args.repo), 'rev-parse', 'HEAD'], text=True).strip()
    if (os.environ.get('GITHUB_REPOSITORY') != 'EternalSunLhx/Univer-Community-Publish'
            or os.environ.get('GITHUB_REF') != 'refs/heads/main' or os.environ.get('GITHUB_SHA') != source
            or os.environ.get('GITHUB_EVENT_NAME') not in ('schedule', 'workflow_dispatch')
            or subprocess.check_output(['git', '-C', str(args.repo), 'status', '--porcelain'], text=True).strip()):
        raise ValueError('SDK watcher requires a clean trusted main workflow snapshot')
    print(json.dumps(check_and_dispatch(common.Api(), args.repo, source), sort_keys=True))


if __name__ == '__main__':
    main()
