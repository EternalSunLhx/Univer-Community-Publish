"""Publish the exact tested Docker archive and a component-by-component receipt."""
from __future__ import annotations

import argparse
import hashlib
import http.client
import json
import os
from pathlib import Path
import re
import subprocess
import urllib.request
from urllib.parse import quote, urlencode

try:
    from .release_common import (Api, RECEIPT_PREFIX, _release_snapshot, checked_sha,
                                components_fingerprint, components_snapshot, load_config, parse_receipt,
                                publication_tag, receipt_publication_tag, require_json, validate_components, validate_receipt, validate_wecom_sdk,
                                verify_component_source)
except ImportError:
    from release_common import (Api, RECEIPT_PREFIX, _release_snapshot, checked_sha,
                                components_fingerprint, components_snapshot, load_config, parse_receipt,
                                publication_tag, receipt_publication_tag, require_json, validate_components, validate_receipt, validate_wecom_sdk,
                                verify_component_source)

PENDING_PREFIX = '<!-- univer-community-pending:'


def sha256(path):
    digest = hashlib.sha256()
    with Path(path).open('rb') as stream:
        for block in iter(lambda: stream.read(1024 * 1024), b''):
            digest.update(block)
    return digest.hexdigest()


def run(*args, input=None):
    result = subprocess.run(args, input=input, text=True, capture_output=True)
    if result.returncode:
        raise RuntimeError('Publication command failed: ' + args[0] + ' ' + args[1])
    return result.stdout.strip()


def verify_sources(api, components):
    for value in components.values():
        expected = value['identity']
        if verify_component_source(api, expected) != expected:
            raise ValueError('An official release changed after verification: ' + expected['repository'])


def verify_wecom_registry(sdk):
    validate_wecom_sdk(sdk)
    url = 'https://registry.npmjs.org/' + quote('@wecom/jssdk', safe='') + '/' + sdk['version']
    try:
        request = urllib.request.Request(url, headers={'User-Agent': 'Univer-Community-Publish'})
        with urllib.request.urlopen(request, timeout=30) as response:
            raw = response.read(1024 * 1024 + 1)
        if len(raw) > 1024 * 1024:
            raise ValueError()
        current = json.loads(raw)
        if (current.get('name') != '@wecom/jssdk' or current.get('version') != sdk['version']
                or current.get('license') != 'MIT' or current.get('dist', {}).get('tarball') != sdk['tarball']
                or current.get('dist', {}).get('integrity') != sdk['integrity']):
            raise ValueError()
    except Exception:
        raise ValueError('Official WeCom SDK metadata differs from the verified pinned artifact') from None


def verify_result(repo, directory, result):
    config = load_config(repo)
    validate_components(result['components'], config)
    wecom_pin = repo / 'overlay/experiments/oss-office/public/vendor/wecom/provenance.json'
    if wecom_pin.exists() or 'wecom_sdk' in result:
        sdk = validate_wecom_sdk(result.get('wecom_sdk'))
        if not wecom_pin.is_file() or sdk != json.loads(wecom_pin.read_text(encoding='utf-8')):
            raise ValueError('Bundled WeCom SDK differs from the pinned maintenance source')
        script = wecom_pin.parent / sdk['version'] / 'wecom.global.prod.js'
        if sha256(script) != sdk['sha256']:
            raise ValueError('Pinned WeCom SDK bytes differ from the tested build')
    tag = receipt_publication_tag(result)
    short_image = 'offline_image' in result
    if short_image:
        if (result['schema_version'] != 2 or result.get('image_tag') != result['publication_version']
                or result['offline_image'] != 'univer-community:' + result['publication_version']):
            raise ValueError('Offline image name and registry tag differ from the date publication identity')
    elif result['schema_version'] == 2 and result.get('image_tag') != tag:
        # The already-published migration keeps its verified legacy archive.
        # Such a receipt may confirm an existing release, never create a build.
        validate_receipt(result)
    elif result.get('image_tag') != tag:
        raise ValueError('Build image tag differs from the publication identity')
    if (result['fingerprint'] != components_fingerprint(result['components'])
            or result['upstream'] != result['components']['workspace']['identity']
            or result['repository'] != config['repository'] or result['image'] != config['image']
            or result['platform'] != 'linux/amd64'
            or result['maintenance_sha'] != run('git', '-C', str(repo), 'rev-parse', 'HEAD')
            or result['release_tag'] != tag):
        raise ValueError('Build result differs from the checked-out publication identity')
    for key, environment in [('run_id', 'GITHUB_RUN_ID'), ('run_number', 'GITHUB_RUN_NUMBER')]:
        if type(result.get(key)) is not int or result[key] < 1 or (os.environ.get(environment) and str(result[key]) != os.environ[environment]):
            raise ValueError('Build result belongs to another workflow run')
    for key, local in [('patch_sha256', 'patches/workspace-community.patch'),
                       ('product_manifest_sha256', 'ci/product-files.json')]:
        if result[key] != sha256(repo / local):
            raise ValueError('Maintenance inputs differ from the tested build')
    archive = directory / result['archive_filename']
    if (archive.parent.resolve() != directory.resolve() or not archive.name.endswith('-linux-amd64.tar')
            or (result['schema_version'] == 2 and (short_image or result['image_tag'] == tag)
                and archive.name != 'univer-community-' + result['publication_version'] + '-linux-amd64.tar')
            or sha256(archive) != result['archive_sha256']
            or sha256(directory / 'pnpm-lock.yaml') != result['lockfile_sha256']
            or not re.fullmatch(r'sha256:[a-f0-9]{64}', result['image_id'])):
        raise ValueError('Verified archive or lockfile checksum differs')
    verification = json.loads((directory / 'verification.json').read_text())
    smoke = json.loads((directory / 'smoke-image.json').read_text())
    gates = ['typecheck', 'tests', 'production_build', 'production_dependencies', 'image_smoke']
    if (verification.get('status') != 'PASS' or any(verification.get(key) != 'PASS' for key in gates)
            or verification.get('image_id') != result['image_id'] or smoke.get('status') != 'PASS'
            or smoke.get('image_id') != result['image_id'] or smoke.get('platform') != 'linux/amd64'
            or smoke.get('user') != '1026:100' or smoke.get('persistentMounts') != 0):
        raise ValueError('Full build and runtime checks must pass before publication')
    if short_image:
        try:
            audit = json.loads((directory / 'offline-archive-audit.json').read_text(encoding='utf-8'))
        except (OSError, ValueError):
            raise ValueError('Offline archive audit is missing or invalid') from None
        if (result.get('offline_archive_audit') != 'PASS' or not isinstance(audit, dict) or audit.get('status') != 'PASS'
                or audit.get('image_id') != result['image_id'] or audit.get('repo_tags') != [result['offline_image']]
                or audit.get('archive_filename') != result['archive_filename']):
            raise ValueError('Offline archive audit differs from the exact verified short image archive')
    return archive


def previous_receipt(api, repository, exclude):
    for page in range(1, 6):
        status, releases = api.request('GET', f'/repos/{repository}/releases?per_page=100&page={page}')
        if status != 200 or not isinstance(releases, list) or len(releases) > 100:
            raise RuntimeError('Could not read previous publication history')
        for release in releases:
            if release.get('draft') is False and release.get('tag_name') != exclude:
                receipt = parse_receipt(release.get('body'))
                if receipt:
                    return receipt
        if len(releases) < 100:
            return None
    raise ValueError('Publication history exceeded the bounded changelog window')


def component_label(value):
    identity = value['identity']
    if identity.get('kind') == 'branch':
        return value['version'] + ' @ ' + identity['commit'][:12]
    return identity['tag']


def release_notes(result, previous, config):
    registry_image = result['image'] + ':' + result['image_tag']
    deployment_image = result.get('offline_image', registry_image)
    introduction = ('社区版本 **' + result['publication_version'] + '**；官方 Workspace 稳定源码基线 **'
                    + result['upstream']['tag'] + '**；目标平台：**Synology Linux/amd64**。'
                    if result['schema_version'] == 2 else '基于官方稳定版的社区适配构建，目标平台：**Synology Linux/amd64**。')
    lines = [introduction, '',
             '### 本次上游更新', '', '| 组件 | 上一版 → 本次 | 官方更新 |', '| --- | --- | --- |']
    changed = 0
    for spec in config['components']:
        key = spec['id']; current = result['components'][key]
        old = previous['components'].get(key) if previous else None
        if old and old['identity'] == current['identity']:
            continue
        changed += 1
        before = component_label(old) if old else '首次打包'
        identity = current['identity']
        summary = current['summary'].replace('|', '/').replace('\n', ' ').replace('<!--', '')
        link_text = '提交说明' if identity.get('kind') == 'branch' else '标签源码' if identity.get('kind') == 'tag' else '发布说明'
        link = '[' + link_text + '](' + identity['html_url'] + ')'
        if old and old['identity']['repository'] == identity['repository']:
            left = old['identity']['commit'] if identity.get('kind') == 'branch' or old['identity'].get('kind') == 'branch' else old['identity']['tag']
            right = identity['commit'] if identity.get('kind') == 'branch' or old['identity'].get('kind') == 'branch' else identity['tag']
            link += ' · [全部差异](https://github.com/' + identity['repository'] + '/compare/' + left + '...' + right + ')'
        lines.append('| ' + spec.get('name', key) + ' | ' + before + ' → ' + component_label(current) + ' | ' + summary + ' ' + link + ' |')
    wecom = result.get('wecom_sdk')
    if wecom:
        validate_wecom_sdk(wecom)
        old = previous.get('wecom_sdk') if previous else None
        if old and old['version'] == wecom['version'] and old != wecom:
            raise ValueError('An immutable WeCom SDK version changed identity')
        if old != wecom:
            changed += 1
            before = old['version'] if old else '首次打包'
            lines.append('| 企业微信 JS-SDK | ' + before + ' → ' + wecom['version']
                         + ' | 官方 npm 发布包；版本、资源完整性与接口契约已校验。[官方包](https://www.npmjs.com/package/@wecom/jssdk/v/' + wecom['version'] + ') |')
    if not changed:
        detail = ('改用北京时间日期版本，统一 Release、Docker 标签和离线包命名；附件保留镜像与 SHA256SUMS。'
                  if result['schema_version'] == 2 and previous and previous['schema_version'] == 1
                  else '维护代码或构建流程更新，见本次维护提交。')
        lines.append('| 维护重打包 | 上游版本不变 | ' + detail + ' |')
    lines += ['', '### 本次组件版本', '', '| 组件 | 官方版本 |', '| --- | --- |']
    for spec in config['components']:
        current = result['components'][spec['id']]
        identity = current['identity']
        lines.append('| ' + spec.get('name', spec['id']) + ' | [' + component_label(current) + '](' + identity['html_url'] + ') |')
    if wecom:
        lines.append('| 企业微信 JS-SDK | [' + wecom['version'] + '](https://www.npmjs.com/package/@wecom/jssdk/v/' + wecom['version'] + ') |')
    lines += ['', '### 社区适配与验证', '',
              '- 开源 Univer Sheets / Docs 与 PPTist 演示编辑器；支持 XLSX、DOCX、PPTX 导入导出，共用 GitLab、账号、空间和文件权限。单元格图片菜单仅在 Excel 中显示。',
              '- 同目录新建或导入文件重名时自动追加 (2)、(3) 等序号，新建弹窗也直接预填可用名称；手动重命名撞名会明确提示冲突，原文件内容与权限保持。现有历史重名文件不会自动改名。',
              '- 保存与删除、移动、权限变更统一排序；已打开的旧页面不能在删除或撤权成功后继续提交。网页前台约每 3 秒复核目录和访问权限，失权后保留本地草稿并停止编辑。',
              '- 可选企业微信原生会话分享：配置自建应用后显示“分享到企业微信”，由用户选择联系人或群。随包提供固定版本官方 SDK 和校验记录；真实企微后台配置与客户端联调步骤见 Wiki。',
              '- 企业微信初始化失败时区分请求页面签名、页面鉴权、接口检测和转发阶段，显示安全的错误码与原因；不再把 SDK 普通对象错误统一显示为“操作失败”，不会回显原始 token、ticket、签名或请求地址。',
              '- 企业微信确认分享成功后自动关闭对应的分享窗口；取消或失败时保留窗口，旧操作的迟到回调不会关闭后来打开的其他文档分享窗口。配置及客户端诊断步骤见 Wiki。',
              '- 回收站增加单项永久删除、清空当前空间及按天保留设置；仅空间所有者可管理，自动清理默认关闭，启用时建议 30 天。永久删除回收文档和图片附件，受保护引用保留，磁盘清理失败可重试；覆盖并发保存、恢复及旧连接迟到请求。',
              '- 文件和文件夹可多选批量移入回收站，回收站可多选永久删除。全选限定当前显示文件或已加载回收记录，每次最多 500 项；服务端逐项复核权限并协调父子目录，部分失败明确保留结果与可重试项。',
              '- 文档分享支持仅保留已有权限、登录后持链接访问、指定用户和指定群组，分别设置只读或可编辑。团队文档也可单独分享给空间外账号，不自动授予整个团队或目录权限；保存新策略后服务端复核读写、导出与旧连接权限。',
              '- 配置 OFFICE_IDENTITY_PROVIDER 在 GitLab 与企业微信登录／群组来源之间二选一。GitLab 使用 read_user + read_api、加密授权凭据与稳定数字群组 ID；企微使用自建应用官方登录与可见通讯录部门／标签。成员资格最多缓存 5 分钟，过期验证失败不继续授予群组权限；不按姓名或邮箱自动合并身份。真实企业授权仍需按 Wiki 填写凭据并联调。',
              '- 企微首次登录创建了新空账号时，可在个人设置中“关联原 GitLab 账号”：验证旧身份并明确确认后，企微登录关联到原有 OfficeLab 账号，保留旧账号文件、团队与授权。源账号非空、身份冲突或校验过期时拒绝操作；确认时重验状态并封锁退休账号的旧会话和排队写入。全站仍使用所选登录方式。',
              '- Excel 继续使用 Yjs 协同；Word/PPT 使用版本比较保存，冲突时保留草稿并提示重新读取，不提供逐字实时合并。PPT 本地导出前后均重新校验文档访问权限。复杂 Office 格式不保证无损往返。PPTist 的 AGPL 许可和对应源码随镜像提供。',
              '- 兼容补丁包含选定服务代码的前移植与 SQLite schema V37；不加载商业 SDK。后续官方版本需补丁、类型检查、测试、构建和容器实测全部通过。',
              '- 本次通过：类型检查、应用测试、生产构建、依赖边界审计，以及真实容器的健康检查、注册登录、三类文件创建、Word/PPT 保存、DOCX/XLSX 导出及 PPT 编辑器资源检查。',
              '- 维护提交：[' + result['maintenance_sha'][:12] + '](https://github.com/' + config['repository'] + '/commit/' + result['maintenance_sha'] + ')；来源与组件清单记录在本页，验证日志见[构建记录](https://github.com/' + config['repository'] + '/actions/runs/' + str(result['run_id']) + ')。', '',
              '### 部署', '',
              '下载本页镜像与 `SHA256SUMS`，执行 `sha256sum -c SHA256SUMS` 和 `docker load -i ' + result['archive_filename'] + '`；再按 [Wiki 的 YAML 示例和群晖部署流程](https://github.com/' + config['repository'] + '/wiki/群晖部署) 填写访问地址。GitLab 和企业微信配置也在 Wiki；[README](https://github.com/' + config['repository'] + '#readme) 保留功能与支持范围。',
              '离线导入后部署：`image: ' + deployment_image + '`']
    if 'offline_image' in result:
        lines.append('GHCR 在线镜像：`' + registry_image + '`')
    lines += [
              '镜像摘要：`' + result['image_digest'] + '`；离线包 SHA256：`' + result['archive_sha256'] + '`。', '',
              RECEIPT_PREFIX + json.dumps(result, separators=(',', ':'), ensure_ascii=True) + ' -->']
    return '\n'.join(lines) + '\n'


def upload_asset(api, repository, release_id, path):
    status, existing = api.request('GET', f'/repos/{repository}/releases/{release_id}/assets?per_page=100')
    if status != 200 or not isinstance(existing, list):
        raise RuntimeError('Could not inspect draft release assets')
    expected = 'sha256:' + sha256(path)
    for item in existing:
        if item.get('name') == path.name:
            if item.get('size') != path.stat().st_size or item.get('digest') != expected:
                raise ValueError('A draft asset with different bytes already exists: ' + path.name)
            return
    connection = http.client.HTTPSConnection('uploads.github.com', timeout=180)
    url = f'/repos/{repository}/releases/{release_id}/assets?' + urlencode({'name': path.name})
    try:
        connection.putrequest('POST', url)
        connection.putheader('Authorization', 'Bearer ' + api.token)
        connection.putheader('Accept', 'application/vnd.github+json')
        connection.putheader('X-GitHub-Api-Version', '2022-11-28')
        connection.putheader('User-Agent', 'Univer-Community-Publish')
        connection.putheader('Content-Type', 'application/octet-stream')
        connection.putheader('Content-Length', str(path.stat().st_size))
        connection.endheaders()
        with path.open('rb') as stream:
            for block in iter(lambda: stream.read(1024 * 1024), b''):
                connection.send(block)
        response = connection.getresponse()
        raw = response.read(1024 * 1024)
        if response.status != 201:
            raise RuntimeError('Release asset upload failed (HTTP ' + str(response.status) + ')')
        value = json.loads(raw)
        if value.get('name') != path.name or value.get('size') != path.stat().st_size or value.get('digest') != expected:
            raise ValueError('GitHub did not confirm the uploaded asset checksum')
    finally:
        connection.close()


def validate_release_identity(release, tag):
    if (not isinstance(release, dict) or type(release.get('id')) is not int or release['id'] < 1
            or release.get('tag_name') != tag or type(release.get('draft')) is not bool
            or type(release.get('prerelease')) is not bool):
        raise ValueError('Release lookup returned an unexpected publication identity')
    return release


def discover_release(api, repository, tag):
    status, release = api.request('GET', f'/repos/{repository}/releases/tags/{tag}')
    if status == 200:
        return validate_release_identity(release, tag)
    if status != 404:
        raise RuntimeError('Could not inspect the publication tag')
    # The by-tag endpoint promises published releases. Authenticated listings
    # also expose drafts, including an interrupted publication's reservation.
    matches = []
    for page in range(1, 6):
        status, releases = api.request('GET', f'/repos/{repository}/releases?per_page=100&page={page}')
        if status != 200 or not isinstance(releases, list) or len(releases) > 100:
            raise RuntimeError('Could not inspect pending publication drafts')
        for candidate in releases:
            if not isinstance(candidate, dict):
                raise ValueError('Invalid publication release listing')
            if candidate.get('tag_name') == tag:
                matches.append(validate_release_identity(candidate, tag))
                if len(matches) > 1:
                    raise ValueError('Multiple releases reserve the same publication tag')
        if len(releases) < 100:
            break
    else:
        raise ValueError('Publication draft listing exceeded its bounded window')
    if not matches:
        return None
    release_id = matches[0]['id']
    release = require_json(api, f'/repos/{repository}/releases/{release_id}')
    if release.get('id') != release_id:
        raise ValueError('Pending release identity changed after discovery')
    return validate_release_identity(release, tag)


def allows_latest(api, repository, result):
    status, release = api.request('GET', f'/repos/{repository}/releases/latest')
    if status == 404:
        return True
    if status != 200 or not isinstance(release, dict):
        raise RuntimeError('Could not inspect the current latest publication')
    receipt = parse_receipt(release.get('body'))
    if receipt is None:
        # Preserve an unrelated manually managed latest release.
        return False
    tag = receipt_publication_tag(receipt)
    validate_release_identity(release, tag)
    if (release['draft'] is not False or release['prerelease'] is not False
            or release.get('html_url') != f'https://github.com/{repository}/releases/tag/{tag}'):
        raise ValueError('Latest release is not a completed stable publication')
    if result['schema_version'] != receipt['schema_version']:
        return result['schema_version'] == 2
    if receipt['schema_version'] == 2:
        receipt_publication_tag(result)
        return receipt['publication_version'] <= result['publication_version']
    return receipt['run_number'] <= result['run_number']


def publish(repo, directory, api):
    config = load_config(repo)
    result = json.loads((directory / 'build-result.json').read_text(encoding='utf-8'))
    archive = verify_result(repo, directory, result)
    verify_sources(api, result['components'])
    if 'wecom_sdk' in result:
        verify_wecom_registry(result['wecom_sdk'])
    target = config['repository']; tag = result['release_tag']
    display_name = ('Univer Community ' + result['publication_version']
                    if result['schema_version'] == 2 else 'workspace-' + result['upstream']['tag'])
    legacy_migration = result['schema_version'] == 2 and 'offline_image' not in result and result['image_tag'] != tag
    seal = {'archive_sha256': result['archive_sha256'], 'maintenance_sha': result['maintenance_sha'],
            'fingerprint': result['fingerprint'], 'image_id': result['image_id'], 'run_id': result['run_id']}
    pending = PENDING_PREFIX + json.dumps(seal, sort_keys=True, separators=(',', ':')) + ' -->'
    existing = discover_release(api, target, tag)
    if existing is not None:
        complete = parse_receipt(existing.get('body'))
        if complete:
            if (receipt_publication_tag(complete) != tag or existing['draft'] is not False or existing['prerelease'] is not False
                    or existing.get('html_url') != f'https://github.com/{target}/releases/tag/{tag}'
                    or complete['archive_sha256'] != result['archive_sha256'] or complete['maintenance_sha'] != result['maintenance_sha']
                    or complete.get('image_id', result['image_id']) != result['image_id']
                    or complete['fingerprint'] != result['fingerprint']):
                raise ValueError('This immutable release already contains another build')
            print('Already published: ' + existing['html_url']); return
        if existing.get('draft') is not True:
            raise ValueError('An unverified public release already uses this tag')
        if existing.get('body') != pending:
            raise ValueError('An existing draft reserves this tag for different verified bytes')
    if legacy_migration:
        raise ValueError('A legacy image receipt may only confirm its existing migrated complete release')
    ref_status, reference = api.request('GET', f'/repos/{target}/git/ref/tags/{tag}')
    if ref_status == 200:
        if reference.get('object', {}).get('sha') != result['maintenance_sha'] or reference['object'].get('type') != 'commit':
            raise ValueError('Publication tag points at another source')
    elif ref_status != 404:
        raise RuntimeError('Could not inspect immutable publication ref')
    # Reserve the unique build identity before the first registry mutation. A
    # rerun may resume these bytes, but may never replace them with another image.
    if existing is None:
        code, existing = api.request('POST', f'/repos/{target}/releases', {'tag_name': tag,
            'target_commitish': checked_sha(result['maintenance_sha']), 'name': display_name, 'draft': True,
            'prerelease': False, 'body': pending})
        if code != 201 or not isinstance(existing, dict):
            raise RuntimeError('Could not reserve the draft publication (HTTP ' + str(code) + ')')
        validate_release_identity(existing, tag)
    run('docker', 'load', '-i', str(archive))
    image = result['image'] + ':' + result['image_tag']
    loaded_image = result.get('offline_image', image)
    info = json.loads(run('docker', 'image', 'inspect', loaded_image))[0]
    if info['Id'] != result['image_id'] or info['Architecture'] != 'amd64' or info['Os'] != 'linux':
        raise ValueError('Loaded image differs from the tested image identity/platform')
    if 'offline_image' in result:
        run('docker', 'tag', result['image_id'], image)
    run('docker', 'login', 'ghcr.io', '-u', target.split('/')[0], '--password-stdin', input=api.token)
    run('docker', 'push', image)
    info = json.loads(run('docker', 'image', 'inspect', image))[0]
    if info['Id'] != result['image_id'] or info['Architecture'] != 'amd64' or info['Os'] != 'linux':
        raise ValueError('Pushed image differs from the tested image identity/platform')
    digests = [item.split('@', 1)[1] for item in info.get('RepoDigests', []) if item.startswith(result['image'] + '@')]
    if len(digests) != 1 or not re.fullmatch(r'sha256:[a-f0-9]{64}', digests[0]):
        raise ValueError('Registry did not return one exact image digest')
    result.update(status='complete', image_digest=digests[0])
    validate_receipt(result)
    notes = release_notes(result, previous_receipt(api, target, tag), config)
    (directory / 'release-manifest.json').write_text(json.dumps(result, indent=2, ensure_ascii=False) + '\n', encoding='utf-8')
    (directory / 'release-notes.md').write_text(notes, encoding='utf-8')
    release_id = existing['id']
    # Public downloads contain the deployable image and its one-entry checksum.
    # Verification evidence stays in Actions and immutable identities in the receipt.
    checksums = directory / 'SHA256SUMS'
    checksums.write_text(result['archive_sha256'] + '  ' + archive.name + '\n', encoding='utf-8')
    upload_asset(api, target, release_id, archive)
    upload_asset(api, target, release_id, checksums)
    main = require_json(api, f'/repos/{target}/git/ref/heads/main')
    latest = (main.get('object', {}).get('sha') == result['maintenance_sha']
              and components_fingerprint(components_snapshot(api, config)) == result['fingerprint']
              and allows_latest(api, target, result))
    code, release = api.request('PATCH', f'/repos/{target}/releases/{release_id}',
        {'name': display_name, 'draft': False, 'prerelease': False, 'body': notes, 'make_latest': 'true' if latest else 'false'})
    if code != 200 or release.get('draft') is not False:
        raise RuntimeError('Could not complete the verified publication')
    print('Published: ' + release['html_url'])
    if summary := os.environ.get('GITHUB_STEP_SUMMARY'):
        with open(summary, 'a', encoding='utf-8') as stream:
            stream.write(notes.split(RECEIPT_PREFIX)[0] + '\n' + release['html_url'] + '\n')


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--repo', type=Path, default=Path.cwd())
    parser.add_argument('--directory', type=Path, required=True)
    args = parser.parse_args()
    if (os.environ.get('GITHUB_ACTIONS') != 'true' or os.environ.get('GITHUB_REPOSITORY') != load_config(args.repo)['repository']
            or os.environ.get('GITHUB_REF') != 'refs/heads/main' or not os.environ.get('GH_TOKEN')):
        parser.error('Publication is allowed only from the configured main workflow with its job token')
    publish(args.repo.resolve(), args.directory.resolve(), Api())


if __name__ == '__main__':
    main()
