"""Small shared GitHub metadata and immutable source/publication contracts."""
from __future__ import annotations

from datetime import datetime, timedelta, timezone
import base64
import hashlib
import json
import os
from pathlib import Path
import re
import urllib.error
import urllib.request
from urllib.parse import quote

UPSTREAM = 'dream-num/univer-workspace'
WORKFLOW = 'synology-release.yml'
TAG = re.compile(r'v(?:0|[1-9][0-9]*)\.(?:0|[1-9][0-9]*)\.(?:0|[1-9][0-9]*)')
SHA = re.compile(r'[0-9a-f]{40}')
SHA256 = re.compile(r'[0-9a-f]{64}')
REPOSITORY = re.compile(r'[A-Za-z0-9_.-]+/[A-Za-z0-9_.-]+')
SNAPSHOT_FIELDS = frozenset(('repository', 'release_id', 'tag', 'tag_object', 'commit', 'tree', 'published_at', 'html_url'))
RECEIPT_PREFIX = '<!-- univer-community-release:'
VERSION = re.compile(r'(0|[1-9][0-9]*)\.(0|[1-9][0-9]*)\.(0|[1-9][0-9]*)')
TAG_FIELDS = frozenset(('kind', 'repository', 'tag', 'tag_object', 'commit', 'tree', 'committed_at', 'html_url'))
BRANCH_FIELDS = frozenset(('kind', 'repository', 'branch', 'commit', 'tree', 'committed_at', 'html_url'))


def checked_ref(value):
    if (not isinstance(value, str) or len(value) > 200 or not re.fullmatch(r'[A-Za-z0-9_@+./-]+', value)
            or any(part in ('', '.', '..') or part.endswith('.lock') for part in value.split('/'))
            or '..' in value or value.endswith('.')):
        raise ValueError('Expected an explicit bounded Git ref name')
    return value


def checked_sha(value):
    if not isinstance(value, str) or not SHA.fullmatch(value):
        raise ValueError('Expected a complete immutable Git SHA')
    return value


def positive(value):
    if type(value) is not int or value <= 0:
        raise ValueError('Expected a positive integer identity')
    return value


def checked_tag(value):
    if not isinstance(value, str) or not TAG.fullmatch(value):
        raise ValueError('Expected an explicit stable vMAJOR.MINOR.PATCH tag')
    return value


def checked_publication_version(value):
    if not isinstance(value, str) or not re.fullmatch(r'[0-9]{8}-[0-9]{4}', value):
        raise ValueError('Expected a Beijing publication minute in YYYYMMDD-HHmm format')
    try:
        datetime.strptime(value, '%Y%m%d-%H%M')
    except ValueError:
        raise ValueError('Publication version is not a real calendar date/minute') from None
    return value


def timestamp(value):
    if not isinstance(value, str) or not re.fullmatch(r'\d{4}-\d\d-\d\dT\d\d:\d\d:\d\d(?:\.\d{1,6})?Z', value):
        raise ValueError('Expected a complete UTC timestamp')
    return datetime.fromisoformat(value[:-1] + '+00:00')


def load_config(repo):
    config = json.loads((Path(repo) / 'release-config.json').read_text(encoding='utf-8'))
    if (not isinstance(config, dict) or type(config.get('schema_version')) is not int
            or config['schema_version'] != 1 or not isinstance(config.get('repository'), str)
            or not REPOSITORY.fullmatch(config['repository']) or config.get('upstream') != UPSTREAM
            or config.get('workflow') != WORKFLOW):
        raise ValueError('Unsupported release configuration')
    component_specs(config)
    return config


class NoRedirect(urllib.request.HTTPRedirectHandler):
    def redirect_request(self, req, fp, code, msg, headers, newurl):
        return None


class Api:
    """Only api.github.com repository endpoints; tokens never enter diagnostics."""
    def __init__(self, token=None):
        self.token = token if token is not None else os.environ.get('GH_TOKEN', '')
        self.opener = urllib.request.build_opener(NoRedirect())

    def request(self, method, path, data=None):
        if (method not in ('GET', 'POST', 'PATCH') or not isinstance(path, str)
                or not re.fullmatch(r'/repos/[A-Za-z0-9_.-]+/[A-Za-z0-9_.-]+/[A-Za-z0-9_./?=&%+-]+', path)
                or any(part in ('.', '..') for part in path.split('?')[0].split('/'))
                or (method == 'GET' and data is not None)
                or (method != 'GET' and not isinstance(data, dict))):
            raise ValueError('Unsupported GitHub API request')
        headers = {'Accept': 'application/vnd.github+json', 'X-GitHub-Api-Version': '2022-11-28',
                   'User-Agent': 'Univer-Community-Publish'}
        if self.token:
            headers['Authorization'] = 'Bearer ' + self.token
        payload = None if data is None else json.dumps(data).encode('utf-8')
        request = urllib.request.Request('https://api.github.com' + path, data=payload, headers=headers, method=method)
        try:
            with self.opener.open(request, timeout=30) as response:
                raw = response.read(4 * 1024 * 1024 + 1)
                if len(raw) > 4 * 1024 * 1024:
                    raise ValueError('GitHub metadata exceeded the response size limit')
                try:
                    return response.status, json.loads(raw) if raw else None
                except (UnicodeError, ValueError):
                    raise ValueError('GitHub metadata response was not valid JSON') from None
        except urllib.error.HTTPError as error:
            # In particular, do not follow or print redirect Locations or error bodies.
            return error.code, None
        except (urllib.error.URLError, TimeoutError):
            raise RuntimeError('GitHub metadata request could not complete') from None


def require_json(api, path):
    status, value = api.request('GET', path)
    if status != 200 or not isinstance(value, dict):
        raise RuntimeError('GitHub metadata request failed (HTTP ' + str(status) + ')')
    return value


def validate_component_identity(record, spec=None):
    if (not isinstance(record, dict) or not isinstance(record.get('repository'), str)
            or not REPOSITORY.fullmatch(record['repository'])):
        raise ValueError('Incomplete official source identity')
    kind = record.get('kind', 'release')
    expected = {'release': SNAPSHOT_FIELDS, 'tag': TAG_FIELDS, 'branch': BRANCH_FIELDS}.get(kind) if isinstance(kind, str) else None
    if expected is None or set(record) != expected:
        raise ValueError('Incomplete official source identity')
    if spec is not None and (record['repository'] != spec['repository']
            or kind != {'releases': 'release', 'tags': 'tag', 'branch': 'branch'}[spec.get('source', 'releases')]):
        raise ValueError('Component source differs from its configured repository/source kind')
    for field in ('commit', 'tree'):
        checked_sha(record[field])
    prefix = 'https://github.com/' + record['repository']
    if kind == 'release':
        if not isinstance(record.get('tag'), str) or not re.fullmatch(r'v?[0-9]+\.[0-9]+\.[0-9]+', record['tag']):
            raise ValueError('Invalid official stable release tag')
        positive(record['release_id']); checked_sha(record['tag_object']); timestamp(record['published_at'])
        url = prefix + '/releases/tag/' + record['tag']
    elif kind == 'tag':
        checked_ref(record['tag']); checked_sha(record['tag_object']); timestamp(record['committed_at'])
        url = prefix + '/tree/' + record['tag']
    else:
        checked_ref(record['branch']); timestamp(record['committed_at'])
        if spec is not None and record['branch'] != spec['branch']:
            raise ValueError('Component branch differs from its configured branch')
        url = prefix + '/commit/' + record['commit']
    if spec is not None and kind != 'branch' and not re.fullmatch(spec['tag_pattern'], record['tag']):
        raise ValueError('Component tag differs from its configured tag pattern')
    if record['html_url'] != url:
        raise ValueError('Official source URL differs from its source identity')
    return dict(record)


def validate_snapshot(record):
    value = validate_component_identity(record)
    if value['repository'] != UPSTREAM or 'kind' in value:
        raise ValueError('Workspace source must use its configured official repository')
    checked_tag(value['tag'])
    return value


def _release_snapshot(api, repository, release):
    actual = release.get('tag_name')
    if (not isinstance(actual, str) or not re.fullmatch(r'v?[0-9]+\.[0-9]+\.[0-9]+', actual)
            or release.get('draft') is not False or release.get('prerelease') is not False):
        raise ValueError('Only a published official stable release may be selected')
    prefix = '/repos/' + repository + '/'
    reference = require_json(api, prefix + 'git/ref/tags/' + actual)
    if reference.get('ref') != 'refs/tags/' + actual or not isinstance(reference.get('object'), dict):
        raise ValueError('Official tag lookup returned a different ref')
    obj = reference['object']; original = checked_sha(obj.get('sha')); seen = set()
    while obj.get('type') == 'tag':
        identity = checked_sha(obj.get('sha'))
        if identity in seen or len(seen) >= 8:
            raise ValueError('Official annotated tag chain is cyclic or too deep')
        seen.add(identity)
        annotation = require_json(api, prefix + 'git/tags/' + identity)
        if annotation.get('sha') != identity or not isinstance(annotation.get('object'), dict):
            raise ValueError('Official annotated tag object differs')
        obj = annotation['object']
    if obj.get('type') != 'commit':
        raise ValueError('Official release tag must resolve to a commit')
    commit = checked_sha(obj.get('sha'))
    value = require_json(api, prefix + 'git/commits/' + commit)
    if value.get('sha') != commit or not isinstance(value.get('tree'), dict):
        raise ValueError('Official commit lookup returned a different identity')
    return validate_component_identity({'repository': repository, 'release_id': release.get('id'), 'tag': actual,
        'tag_object': original, 'commit': commit, 'tree': value['tree'].get('sha'),
        'published_at': release.get('published_at'), 'html_url': release.get('html_url')})


def stable_snapshot(api, tag=None):
    suffix = 'latest' if tag is None else 'tags/' + checked_tag(tag)
    release = require_json(api, '/repos/' + UPSTREAM + '/releases/' + suffix)
    if tag is not None and release.get('tag_name') != tag:
        raise ValueError('Explicit workspace release lookup returned another tag')
    return validate_snapshot(_release_snapshot(api, UPSTREAM, release))


def component_specs(config):
    specs = config.get('components')
    if not isinstance(specs, list) or not 1 <= len(specs) <= 32:
        raise ValueError('An explicit bounded production component registry is required')
    result = {}
    for spec in specs:
        if (not isinstance(spec, dict) or not isinstance(spec.get('id'), str)
                or not re.fullmatch(r'[a-z][a-z0-9-]*', spec['id']) or spec['id'] in result
                or not isinstance(spec.get('repository'), str) or not REPOSITORY.fullmatch(spec['repository'])
                or spec.get('source', 'releases') not in ('releases', 'tags', 'branch')):
            raise ValueError('Invalid or duplicate production component specification')
        source = spec.get('source', 'releases')
        if source != 'branch':
            if not isinstance(spec.get('tag_pattern'), str) or len(spec['tag_pattern']) > 256:
                raise ValueError('Component stable tag pattern is required')
            pattern = re.compile(spec['tag_pattern'])
            if pattern.groups != 1:
                raise ValueError('Component tag pattern must capture exactly one stable version')
        else:
            checked_ref(spec.get('branch'))
            if 'tag_pattern' in spec:
                raise ValueError('A branch source must not impersonate a stable release tag')
        if source in ('tags', 'branch'):
            if source == 'tags':
                checked_ref(spec.get('tag_prefix'))
            path = spec.get('package_path')
            if (not isinstance(path, str) or len(path) > 200 or not re.fullmatch(r'[A-Za-z0-9_./-]+', path)
                    or any(part in ('', '.', '..') for part in path.split('/')) or not path.endswith('package.json')
                    or not isinstance(spec.get('package_name'), str)
                    or not re.fullmatch(r'(?:@[a-z0-9._-]+/)?[a-z0-9._-]+', spec['package_name'])):
                raise ValueError('A tag/branch source requires an explicit package name and manifest path')
        result[spec['id']] = spec
    if (result.get('workspace', {}).get('repository') != UPSTREAM
            or result['workspace'].get('source', 'releases') != 'releases'):
        raise ValueError('The component registry must include the official Workspace')
    return result


def _release_summary(body, fallback):
    def bounded(text):
        text = ' '.join(text.split()[:24])
        return text if len(text) <= 400 else text[:399].rstrip() + '…'

    def clean(text):
        text = re.sub(r'!\[[^\]]*\]\([^)]*\)', '', text)
        text = re.sub(r'\[([^\]]*)\]\([^)]*\)', r'\1', text)
        text = re.sub(r'\s+by\s+@[\w.-]+(?:\[bot\])?(?:\s+in\s+.*)?$', '', text)
        text = re.sub(r'https?://\S+', '', text)
        text = re.sub(r'^\s*(?:[-*+]|\d+[.)])\s+', '', text)
        return ' '.join(text.replace('**', '').replace('`', '').split()).strip(' -*:')

    boilerplate = re.compile(r'\b(dear|enthusiasts|thank(?:s|\s+you)?|gratitude|your commitment|your feedback|'
                             r'join our|dive in|together,? we|we are (?:excited|pleased)|first contribution)\b', re.I)
    metadata = re.compile(r'^(?:new\s+contributors?|contributors?|acknowledg\w*|full\s+changelog|downloads?|assets)\b', re.I)
    changes = re.compile(r'\b(feat(?:ure)?s?|fix(?:es|ed)?|correct\w*|resolv\w*|repair\w*|add\w*|support\w*|'
                         r'expand\w*|enable\w*|improv\w*|security|vulnerab\w*|CVE|perf(?:ormance)?|optim\w*|faster|speed)\b', re.I)
    dependency = re.compile(r'\b(deps?(?:-dev)?|dependenc\w*|devdependencies|actions/|typescript|eslint|prettier|tsd)\b|@types/', re.I)
    maintenance = re.compile(r'^(?:chore|build|ci|docs?|tests?|style|refactor)(?:\([^)]*\))?:|'
                             r'\b(readme|changelog|test matrix|testing workflow)\b', re.I)
    text = re.sub(r'```.*?```|<!--.*?-->', '', body if isinstance(body, str) else '', flags=re.S)
    candidates = []; paragraph = []; intro = None; seen_heading = False; ignored = False

    def remember(raw, opening=False):
        nonlocal intro
        value = clean(raw)
        if not value or boilerplate.search(value) or metadata.search(value) or not re.search(r'\w', value):
            return
        is_maintenance = bool(dependency.search(value) or maintenance.search(value))
        rank = 0 if re.search(r'\b(security|vulnerab\w*|CVE)\b', value, re.I) else 3 if is_maintenance else 1 if changes.search(value) else 2
        if opening and intro is None and rank <= 1:
            intro = value
        candidates.append((rank, len(candidates), value))

    def flush():
        if paragraph:
            remember(' '.join(paragraph), opening=not seen_heading)
            paragraph.clear()

    for raw in text.splitlines():
        heading = re.match(r'^\s*#{1,6}\s+(.+)', raw)
        if heading:
            flush(); seen_heading = True
            ignored = bool(metadata.search(clean(heading.group(1))))
            continue
        if ignored:
            continue
        if not raw.strip():
            flush()
        elif re.match(r'^\s*(?:[-*+]|\d+[.)])\s+', raw):
            flush(); remember(raw)
        elif not metadata.search(clean(raw)):
            paragraph.append(raw.strip())
    flush()
    if intro:
        return bounded(intro)
    relevant = [item for item in candidates if item[0] < 3] or candidates
    if not relevant:
        return bounded(fallback + ' — no specific changes listed; see official release notes.')
    relevant.sort()
    prefix = ''
    if all(item[0] == 3 for item in relevant):
        prefix = 'Dependency/tooling maintenance: ' if any(dependency.search(item[2]) for item in relevant) else 'Maintenance: '
    return bounded(prefix + '; '.join(item[2] for item in relevant[:3]))


def component_snapshot(api, spec):
    if spec.get('source', 'releases') == 'branch':
        identity, message = _git_source_snapshot(api, spec['repository'], 'branch', spec['branch'])
        version = _package_version(api, spec, identity['commit'])
        validate_component_identity(identity, spec)
        return {'identity': identity, 'version': version,
                'summary': _release_summary(message, spec['id'] + ' commit ' + identity['commit'][:12])}
    if spec.get('source') == 'tags':
        return _tag_component_snapshot(api, spec)
    candidates = []
    for page in range(1, 4):
        status, releases = api.request('GET', f'/repos/{spec["repository"]}/releases?per_page=100&page={page}')
        if status != 200 or not isinstance(releases, list) or len(releases) > 100:
            raise RuntimeError('Could not inspect official component stable releases')
        for release in releases:
            if not isinstance(release, dict):
                raise ValueError('Invalid official component release listing')
            tag = release.get('tag_name')
            match = re.fullmatch(spec['tag_pattern'], tag) if isinstance(tag, str) else None
            if release.get('draft') is False and release.get('prerelease') is False and match and VERSION.fullmatch(match.group(1)):
                version = match.group(1)
                candidates.append((tuple(map(int, version.split('.'))), version, release))
        if len(releases) < 100:
            break
    if not candidates:
        raise ValueError('No matching official stable release for component ' + spec['id'])
    highest = max(item[0] for item in candidates)
    selected = [item for item in candidates if item[0] == highest]
    if len(selected) != 1:
        raise ValueError('Ambiguous highest stable component release')
    _, version, release = selected[0]
    identity = _release_snapshot(api, spec['repository'], release)
    validate_component_identity(identity, spec)
    return {'identity': identity, 'version': version,
            'summary': _release_summary(release.get('body'), spec['id'] + ' ' + version)}


def _git_source_snapshot(api, repository, kind, name, *, pinned_commit=None):
    """Resolve a tag, or verify an already selected branch commit without moving it."""
    checked_ref(name)
    prefix = '/repos/' + repository + '/'
    original = None
    if pinned_commit is None:
        collection = 'tags' if kind == 'tag' else 'heads'
        ref = require_json(api, prefix + 'git/ref/' + collection + '/' + quote(name, safe=''))
        if ref.get('ref') != 'refs/' + collection + '/' + name or not isinstance(ref.get('object'), dict):
            raise ValueError('Official source lookup returned a different ref')
        obj = ref['object']; original = checked_sha(obj.get('sha')); seen = set()
        while kind == 'tag' and obj.get('type') == 'tag':
            identity = checked_sha(obj.get('sha'))
            if identity in seen or len(seen) >= 8:
                raise ValueError('Official annotated tag chain is cyclic or too deep')
            seen.add(identity)
            annotation = require_json(api, prefix + 'git/tags/' + identity)
            if annotation.get('sha') != identity or not isinstance(annotation.get('object'), dict):
                raise ValueError('Official annotated tag object differs')
            obj = annotation['object']
        if obj.get('type') != 'commit':
            raise ValueError('Official source ref must resolve to a commit')
        commit = checked_sha(obj.get('sha'))
    else:
        if kind != 'branch':
            raise ValueError('Only a branch snapshot can verify an immutable selected commit')
        commit = checked_sha(pinned_commit)
    value = require_json(api, prefix + 'git/commits/' + commit)
    if (value.get('sha') != commit or not isinstance(value.get('tree'), dict)
            or not isinstance(value.get('committer'), dict) or not isinstance(value.get('message'), str)):
        raise ValueError('Official commit lookup returned a different or incomplete identity')
    record = {'kind': kind, 'repository': repository, 'commit': commit, 'tree': value['tree'].get('sha'),
              'committed_at': value['committer'].get('date')}
    if kind == 'tag':
        record.update(tag=name, tag_object=original, html_url='https://github.com/' + repository + '/tree/' + name)
    else:
        record.update(branch=name, html_url='https://github.com/' + repository + '/commit/' + commit)
    return validate_component_identity(record), value['message']


def _package_version(api, spec, commit):
    path = spec['package_path']
    value = require_json(api, '/repos/' + spec['repository'] + '/contents/' + path + '?ref=' + checked_sha(commit))
    if (value.get('type') != 'file' or value.get('path') != path or value.get('encoding') != 'base64'
            or type(value.get('size')) is not int or not 0 < value['size'] <= 256 * 1024
            or not isinstance(value.get('content'), str) or len(value['content']) > 360 * 1024):
        raise ValueError('Official package manifest is missing, redirected, or too large')
    try:
        raw = base64.b64decode(''.join(value['content'].split()), validate=True)
        if len(raw) != value['size']:
            raise ValueError()
        expected = hashlib.sha1(b'blob ' + str(len(raw)).encode('ascii') + b'\0' + raw).hexdigest()
        if value.get('sha') != expected:
            raise ValueError()
        package = json.loads(raw.decode('utf-8'))
    except (ValueError, UnicodeError):
        raise ValueError('Official package manifest does not match its Git blob identity') from None
    if (not isinstance(package, dict) or package.get('name') != spec['package_name']
            or not isinstance(package.get('version'), str) or not VERSION.fullmatch(package['version'])):
        raise ValueError('Official package name/version differs from the selected source')
    return package['version']


def _tag_component_snapshot(api, spec):
    candidates = []
    # Matching refs is an unpaginated Git API; a package prefix avoids walking
    # thousands of unrelated monorepo tags or trusting their date/name order.
    prefix = checked_ref(spec['tag_prefix'])
    status, tags = api.request('GET', '/repos/' + spec['repository'] + '/git/matching-refs/tags/' + quote(prefix, safe=''))
    if status != 200 or not isinstance(tags, list) or len(tags) > 2000:
        raise RuntimeError('Could not inspect bounded official component stable tags')
    for tag in tags:
        if (not isinstance(tag, dict) or not isinstance(tag.get('ref'), str)
                or not tag['ref'].startswith('refs/tags/' + prefix)):
            raise ValueError('Invalid or redirected official tag listing')
        name = tag['ref'].removeprefix('refs/tags/')
        match = re.fullmatch(spec['tag_pattern'], name)
        if match and VERSION.fullmatch(match.group(1)):
            candidates.append((tuple(map(int, match.group(1).split('.'))), match.group(1), name))
    if not candidates:
        raise ValueError('No matching official stable tag for component ' + spec['id'])
    selected = [item for item in candidates if item[0] == max(candidate[0] for candidate in candidates)]
    if len(selected) != 1:
        raise ValueError('Ambiguous highest stable component tag')
    _, version, name = selected[0]
    identity, message = _git_source_snapshot(api, spec['repository'], 'tag', name)
    validate_component_identity(identity, spec)
    if _package_version(api, spec, identity['commit']) != version:
        raise ValueError('Official stable tag and its package version differ')
    return {'identity': identity, 'version': version, 'summary': _release_summary(message, spec['id'] + ' ' + version)}


def verify_component_source(api, identity):
    """Verify selected bytes; a later branch head does not retarget the selection."""
    expected = validate_component_identity(identity)
    kind = expected.get('kind', 'release')
    if kind == 'release':
        release = require_json(api, f'/repos/{expected["repository"]}/releases/{expected["release_id"]}')
        actual = _release_snapshot(api, expected['repository'], release)
    else:
        actual, _ = _git_source_snapshot(api, expected['repository'], kind,
            expected['tag'] if kind == 'tag' else expected['branch'],
            pinned_commit=expected['commit'] if kind == 'branch' else None)
    if actual != expected:
        raise ValueError('Official component changed its immutable selected source identity')
    return actual


def assert_component_identity_continuity(previous, current):
    before, after = validate_component_identity(previous), validate_component_identity(current)
    if (before['repository'] == after['repository'] and before.get('kind') != 'branch'
            and after.get('kind') != 'branch' and before.get('tag') == after.get('tag') and before != after):
        raise ValueError('Previously recorded official component version changed its immutable identity')


def validate_components(components, config=None):
    if not isinstance(components, dict) or not 1 <= len(components) <= 32 or 'workspace' not in components:
        raise ValueError('Incomplete component snapshot matrix')
    specs = component_specs(config) if config is not None else None
    if specs is not None and set(components) != set(specs):
        raise ValueError('Component snapshot matrix differs from the configured registry')
    for key, value in components.items():
        if (not isinstance(key, str) or not re.fullmatch(r'[a-z][a-z0-9-]*', key) or not isinstance(value, dict)
                or set(value) != {'identity', 'version', 'summary'} or not isinstance(value.get('version'), str)
                or not VERSION.fullmatch(value['version']) or not isinstance(value.get('summary'), str)
                or len(value['summary'].split()) > 24):
            raise ValueError('Invalid component snapshot')
        identity = validate_component_identity(value['identity'], specs[key] if specs is not None else None)
        if identity.get('kind') != 'branch':
            pattern = specs[key]['tag_pattern'] if specs is not None else r'(?:v|.*@)?([0-9]+\.[0-9]+\.[0-9]+)'
            match = re.fullmatch(pattern, identity['tag'])
            if not match or match.group(1) != value['version']:
                raise ValueError('Component version differs from its immutable source tag')
    validate_snapshot(components['workspace']['identity'])
    return components


def components_snapshot(api, config):
    result = {key: component_snapshot(api, spec) for key, spec in component_specs(config).items()}
    return validate_components(result, config)


def components_fingerprint(components):
    validate_components(components)
    identities = {key: {'identity': value['identity'], 'version': value['version']} for key, value in components.items()}
    raw = json.dumps(identities, sort_keys=True, separators=(',', ':'), ensure_ascii=True).encode('utf-8')
    return hashlib.sha256(raw).hexdigest()


def validate_wecom_sdk(value):
    fields = {'name', 'version', 'license', 'tarball', 'integrity', 'sha256', 'sha384', 'documentation', 'share_api'}
    if (not isinstance(value, dict) or set(value) != fields or value.get('name') != '@wecom/jssdk'
            or value.get('license') != 'MIT' or not isinstance(value.get('version'), str)
            or not VERSION.fullmatch(value['version'])
            or value.get('tarball') != f'https://registry.npmjs.org/@wecom/jssdk/-/jssdk-{value["version"]}.tgz'
            or not isinstance(value.get('sha256'), str) or not SHA256.fullmatch(value['sha256'])
            or value.get('documentation') != 'https://developer.work.weixin.qq.com/document/path/90547'
            or value.get('share_api') != 'https://developer.work.weixin.qq.com/document/path/100505'):
        raise ValueError('Invalid official WeCom SDK identity')
    try:
        integrity = value['integrity']
        if not isinstance(integrity, str) or not integrity.startswith('sha512-'):
            raise ValueError()
        archive = base64.b64decode(integrity[7:], validate=True)
        script = base64.b64decode(value['sha384'], validate=True)
        if (len(archive) != 64 or len(script) != 48
                or base64.b64encode(archive).decode() != integrity[7:]
                or base64.b64encode(script).decode() != value['sha384']):
            raise ValueError()
    except (ValueError, TypeError):
        raise ValueError('Invalid WeCom archive integrity or script SRI') from None
    return value


def validate_receipt(record):
    if (not isinstance(record, dict) or type(record.get('schema_version')) is not int
            or record['schema_version'] not in (1, 2) or record.get('status') != 'complete'):
        raise ValueError('Unsupported complete publication receipt')
    validate_snapshot(record.get('upstream')); checked_sha(record.get('maintenance_sha'))
    validate_components(record.get('components'))
    if 'wecom_sdk' in record:
        validate_wecom_sdk(record['wecom_sdk'])
    if (record['components']['workspace']['identity'] != record['upstream']
            or record.get('fingerprint') != components_fingerprint(record['components'])):
        raise ValueError('Publication receipt differs from its component identities/fingerprint')
    positive(record.get('run_id')); positive(record.get('run_number'))
    if (not isinstance(record.get('image_digest'), str) or not re.fullmatch(r'sha256:[0-9a-f]{64}', record['image_digest'])
            or not isinstance(record.get('archive_sha256'), str) or not SHA256.fullmatch(record['archive_sha256'])):
        raise ValueError('Publication receipt lacks exact image/archive hashes')
    if record['schema_version'] == 2:
        tag = receipt_publication_tag(record)
        if 'offline_image' in record:
            if (record.get('image_tag') != record['publication_version']
                    or record['offline_image'] != 'univer-community:' + record['publication_version']):
                raise ValueError('Publication receipt has a mismatched short offline image identity')
        elif record.get('image_tag') not in (tag, publication_tag(record['upstream'], record['run_number'])):
            raise ValueError('Publication receipt has an unrecognized clean or migrated image tag')
    return record


def parse_receipt(body):
    if body is None:
        return None
    if not isinstance(body, str):
        raise ValueError('Invalid release notes')
    if RECEIPT_PREFIX not in body:
        return None
    if body.count(RECEIPT_PREFIX) != 1:
        raise ValueError('Ambiguous publication receipt')
    tail = body.split(RECEIPT_PREFIX, 1)[1]
    if '-->' not in tail:
        raise ValueError('Incomplete publication receipt marker')
    try:
        record = json.loads(tail.split('-->', 1)[0])
    except (ValueError, UnicodeError):
        raise ValueError('Malformed publication receipt') from None
    return validate_receipt(record)


def publication_tag(upstream, run_number):
    return 'workspace-' + checked_tag(upstream['tag']) + '-build.' + str(positive(run_number))


def community_tag(version):
    return 'univer-community-' + checked_publication_version(version)


def receipt_publication_tag(receipt):
    """Read a canonical public tag, retaining the original v1 history contract."""
    if not isinstance(receipt, dict) or type(receipt.get('schema_version')) is not int:
        raise ValueError('Unsupported publication receipt tag schema')
    if receipt['schema_version'] == 1:
        return publication_tag(receipt['upstream'], receipt['run_number'])
    if receipt['schema_version'] == 2:
        tag = community_tag(receipt.get('publication_version'))
        if receipt.get('release_tag') != tag:
            raise ValueError('Publication receipt public tag differs from its canonical version')
        return tag
    raise ValueError('Unsupported publication receipt tag schema')


def next_publication_version(api, repository, now=None):
    """Propose the current Beijing minute; the caller serializes the workflow.

    Published releases, pending drafts and bare clean Git tags reserve minutes.
    Same-minute collisions and backward clocks stop instead of inventing a
    suffix or a future timestamp. Original v1 build tags remain readable.
    """
    if not isinstance(repository, str) or not REPOSITORY.fullmatch(repository):
        raise ValueError('Invalid publication repository')
    beijing = timezone(timedelta(hours=8))
    now = datetime.now(beijing) if now is None else now
    if not isinstance(now, datetime) or now.tzinfo is None or now.utcoffset() is None:
        raise ValueError('Publication time must be a timezone-aware datetime')
    candidate = checked_publication_version(now.astimezone(beijing).strftime('%Y%m%d-%H%M'))
    versions = []

    def record_tag(tag):
        if not isinstance(tag, str):
            raise ValueError('Invalid publication tag listing')
        if tag.startswith('univer-community-'):
            versions.append(checked_publication_version(tag.removeprefix('univer-community-')))

    for collection in ('releases', 'tags'):
        for page in range(1, 6):
            status, values = api.request('GET', f'/repos/{repository}/{collection}?per_page=100&page={page}')
            if status != 200 or not isinstance(values, list) or len(values) > 100:
                raise RuntimeError('Could not inspect reserved community publication versions')
            for value in values:
                if not isinstance(value, dict):
                    raise ValueError('Invalid community publication listing')
                if collection == 'releases':
                    tag = value.get('tag_name')
                    receipt = parse_receipt(value.get('body'))
                    if receipt is not None:
                        positive(value.get('id'))
                        if receipt_publication_tag(receipt) != tag:
                            raise ValueError('Published receipt and public tag identify different community versions')
                    record_tag(tag)
                else:
                    record_tag(value.get('name'))
            if len(values) < 100:
                break
        else:
            raise ValueError('Reserved publication version history exceeded its bounded window')
    if versions and candidate <= max(versions):
        raise ValueError('The current Beijing publication minute is already reserved or precedes a reserved version')
    return candidate
