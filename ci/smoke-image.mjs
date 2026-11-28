import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { createHash, randomBytes } from 'node:crypto';
import { writeFile } from 'node:fs/promises';
import { resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { setTimeout as delay } from 'node:timers/promises';

function docker(args, timeout = 30_000) {
  try { return execFileSync('docker', args, { encoding: 'utf8', timeout, stdio: ['ignore', 'pipe', 'pipe'] }).trim(); }
  catch { throw new Error(`Docker ${args[0]} failed during isolated image smoke verification.`); }
}

export function mappedPort(value) {
  const match = /^127\.0\.0\.1:(\d+)$/.exec(value.trim());
  if (!match || Number(match[1]) < 1 || Number(match[1]) > 65535) throw new Error('Smoke port must be an ephemeral IPv4 loopback binding.');
  return Number(match[1]);
}

export async function smokeImage(image, receipt) {
  if (!/^sha256:[0-9a-f]{64}$/.test(image)) throw new Error('Smoke verification requires an immutable local Docker image ID.');
  const started = Date.now();
  const nonce = randomBytes(12).toString('hex');
  const name = `univer-community-smoke-${nonce}`;
  const ownershipLabel = 'io.univer-community.smoke-owner';
  const cookieName = 'office_workspace_session';
  const origin = 'http://localhost';
  const checks = [];
  let container;
  let interrupted = false;
  const onSignal = () => { interrupted = true; };
  process.once('SIGINT', onSignal); process.once('SIGTERM', onSignal);
  let result;
  try {
    container = docker(['run', '--detach', '--name', name, '--label', `${ownershipLabel}=${nonce}`, '--platform', 'linux/amd64', '--user', '1026:100',
      '--tmpfs', '/data:rw,nosuid,nodev,size=256m,uid=1026,gid=100,mode=0700', '--publish', '127.0.0.1::18084',
      '--env', 'POC_PUBLIC_ORIGIN=http://localhost', '--env', 'PASSWORD_AUTH_ENABLED=true', '--env', 'REGISTRATION_ENABLED=true',
      '--env', `OFFICE_SESSION_COOKIE_NAME=${cookieName}`, '--env', 'GITLAB_CLIENT_ID=', '--env', 'GITLAB_CLIENT_SECRET=', image], 60_000);
    if (!/^[0-9a-f]{64}$/.test(container)) throw new Error('Docker did not identify the newly created smoke container.');
    const port = mappedPort(docker(['port', container, '18084/tcp']));
    const base = `http://127.0.0.1:${port}`;
    const request = async (path, init = {}, cookie) => {
      if (interrupted) throw new Error('Image smoke verification interrupted.');
      return fetch(base + path, { ...init, redirect: 'manual', signal: AbortSignal.timeout(5000),
        headers: { origin, ...(cookie ? { cookie } : {}), ...init.headers } });
    };
    const deadline = Date.now() + 90_000;
    let healthy = false;
    while (Date.now() < deadline && !interrupted) {
      try {
        const response = await request('/poc/health');
        if (response.ok && (await response.json()).ok === true) { healthy = true; break; }
      } catch { /* The new process may still be initializing its disposable database. */ }
      if (docker(['inspect', '--format', '{{.State.Running}}', container]) !== 'true') throw new Error('The image exited before becoming healthy.');
      await delay(500);
    }
    if (!healthy) throw new Error('The isolated image did not become healthy within 90 seconds.');
    checks.push('health');
    const runtime = JSON.parse(docker(['exec', container, 'node', '-e', 'console.log(JSON.stringify({uid:process.getuid(),gid:process.getgid(),arch:process.arch,platform:process.platform}))']));
    assert.deepEqual(runtime, { uid: 1026, gid: 100, arch: 'x64', platform: 'linux' }, 'Image must run as Synology UID1026:GID100 on linux/amd64.');
    checks.push('runtime-user-and-platform');

    const page = await request('/');
    assert.equal(page.status, 200, 'The production entry page must be served.');
    const html = await page.text();
    assert.match(page.headers.get('content-type') ?? '', /text\/html/i);
    const scriptPaths = [...html.matchAll(/<script\b[^>]*\bsrc=["']([^"']+)["']/gi)].map(match => match[1]);
    assert.ok(scriptPaths.length > 0 && scriptPaths.length <= 20, 'Production HTML must reference its JavaScript assets.');
    for (const path of scriptPaths) {
      const url = new URL(path, base);
      assert.equal(url.origin, base, 'JavaScript assets must be served by the tested image.');
      assert.ok(url.pathname.startsWith('/assets/') && url.pathname.endsWith('.js'), 'Unexpected production JavaScript asset path.');
      const response = await request(url.pathname + url.search);
      assert.equal(response.status, 200, 'A production JavaScript asset was not served.');
      assert.match(response.headers.get('content-type') ?? '', /(?:java|ecma)script/i);
      assert.ok((await response.arrayBuffer()).byteLength > 0, 'Production JavaScript must not be empty.');
    }
    checks.push('production-html-and-javascript');
    const sdkIdentityResponse = await request('/vendor/wecom/provenance.json');
    assert.equal(sdkIdentityResponse.status, 200);
    const sdkIdentity = await sdkIdentityResponse.json();
    assert.equal(sdkIdentity.name, '@wecom/jssdk'); assert.equal(sdkIdentity.license, 'MIT');
    assert.match(sdkIdentity.version, /^(0|[1-9]\d*)\.(0|[1-9]\d*)\.(0|[1-9]\d*)$/u);
    assert.match(sdkIdentity.sha256, /^[0-9a-f]{64}$/u);
    const sdk = await request(`/vendor/wecom/${sdkIdentity.version}/wecom.global.prod.js`);
    assert.equal(sdk.status, 200, 'The pinned optional WeCom SDK must be served by the image.');
    assert.equal(createHash('sha256').update(new Uint8Array(await sdk.arrayBuffer())).digest('hex'),
      sdkIdentity.sha256);
    const sdkNotice = await request(`/vendor/wecom/${sdkIdentity.version}/LICENSE.txt`);
    assert.equal(sdkNotice.status, 200); assert.match(await sdkNotice.text(), /MIT/u);
    const icon = await request('/share-icon.png');
    assert.equal(icon.status, 200); assert.match(icon.headers.get('content-type') ?? '', /image\/png/u);
    checks.push('wecom-vendor-integrity-and-notice');

    const username = `smoke-${randomBytes(8).toString('hex')}`;
    const password = `Smoke-${randomBytes(24).toString('base64url')}!`;
    const registration = await request('/api/auth/password/register', { method: 'POST', headers: { 'content-type': 'application/json' },
      body: JSON.stringify({ username, password, displayName: 'Image smoke test' }) });
    assert.equal(registration.status, 201, 'Public password registration failed.');
    const sessionHeader = registration.headers.getSetCookie().find(value => value.startsWith(`${cookieName}=`));
    assert.ok(sessionHeader && /HttpOnly/i.test(sessionHeader) && /SameSite=Lax/i.test(sessionHeader), 'Registration must issue a protected session cookie.');
    const cookie = sessionHeader.split(';')[0];
    assert.equal((await registration.json()).authenticated, true, 'Registration did not create an authenticated account.');
    const session = await request('/api/session', {}, cookie);
    assert.equal(session.status, 200);
    assert.equal((await session.json()).authenticated, true);
    checks.push('password-registration-and-session');
    const wecom = await request('/api/integrations/wecom', {}, cookie);
    assert.equal(wecom.status, 200); assert.deepEqual(await wecom.json(), { enabled: false });
    checks.push('wecom-disabled-by-default');
    const spacesResponse = await request('/api/spaces', {}, cookie);
    assert.equal(spacesResponse.status, 200);
    const space = (await spacesResponse.json()).spaces.find(value => value.type === 'personal' && value.canCreate);
    assert.ok(space, 'A new account must receive a writable personal space.');
    const creation = await request('/api/documents', { method: 'POST', headers: { 'content-type': 'application/json' },
      body: JSON.stringify({ spaceId: space.id, parentId: null, name: 'Disposable image smoke sheet' }) }, cookie);
    assert.equal(creation.status, 201, 'Creating a sheet through the public API failed.');
    const document = await creation.json();
    assert.match(document.id ?? '', /^[0-9a-f-]{36}$/i, 'Created document identity is invalid.');
    const bootstrap = await request(`/poc/api/documents/${document.id}`, {}, cookie);
    assert.equal(bootstrap.status, 200);
    assert.equal((await bootstrap.json()).id, document.id);
    checks.push('personal-space-and-sheet-creation');
    const exported = await request(`/poc/api/documents/${document.id}/export`, {}, cookie);
    assert.equal(exported.status, 200, 'Public XLSX export failed.');
    assert.match(exported.headers.get('content-type') ?? '', /application\/vnd\.openxmlformats-officedocument\.spreadsheetml\.sheet/i);
    const bytes = new Uint8Array(await exported.arrayBuffer());
    assert.ok(bytes.length > 100 && bytes[0] === 0x50 && bytes[1] === 0x4b && bytes[2] === 3 && bytes[3] === 4, 'Export must contain an XLSX ZIP archive.');
    checks.push('xlsx-export');
    for (const kind of ['doc', 'slide']) {
      const creation = await request('/api/documents', { method: 'POST', headers: { 'content-type': 'application/json' },
        body: JSON.stringify({ spaceId: space.id, parentId: null, name: `Disposable ${kind}`, kind }) }, cookie);
      assert.equal(creation.status, 201, `Creating ${kind} failed.`);
      const file = await creation.json();
      const opened = await request(`/poc/api/documents/${file.id}/content`, {}, cookie);
      assert.equal(opened.status, 200); const content = await opened.json();
      assert.equal(content.kind, kind);
      if (kind === 'doc') {
        const body = content.model.snapshot.body;
        body.dataStream = 'Word durable smoke\r\n';
        body.paragraphs = [{ startIndex: body.dataStream.length - 2 }];
        body.sectionBreaks = [{ startIndex: body.dataStream.length - 1 }];
      }
      else content.model.snapshot.slides[0].elements.push({ id: 'smoke-text', type: 'text', left: 10, top: 10, width: 200, height: 60,
        rotate: 0, content: '<p>PPT durable smoke</p>', defaultFontName: 'Arial', defaultColor: '#333333' });
      const saved = await request(`/poc/api/documents/${file.id}/content`, { method: 'PUT', headers: { 'content-type': 'application/json' },
        body: JSON.stringify({ baseVersion: content.version, operationId: `smoke-${kind}`, model: content.model }) }, cookie);
      assert.equal(saved.status, 200, `${kind} save failed.`); const acknowledged = await saved.json();
      const reopened = await request(`/poc/api/documents/${file.id}/content`, {}, cookie);
      assert.equal(reopened.status, 200); assert.deepEqual((await reopened.json()).model, acknowledged.model);
      checks.push(`${kind}-creation-and-durable-content`);
      if (kind === 'doc') {
        const exported = await request(`/poc/api/documents/${file.id}/export`, {}, cookie);
        assert.equal(exported.status, 200, 'DOCX export failed.');
        assert.match(exported.headers.get('content-type') ?? '', /wordprocessingml\.document/u);
        const zip = new Uint8Array(await exported.arrayBuffer());
        assert.ok(zip.length > 100 && zip[0] === 0x50 && zip[1] === 0x4b);
        checks.push('docx-export');
      }
    }
    const presentation = await request('/presentation/index.html');
    assert.equal(presentation.status, 200); const pptHtml = await presentation.text();
    assert.match(pptHtml, /Content-Security-Policy/u);
    const pptScripts = [...pptHtml.matchAll(/<script\b[^>]*\bsrc=["']([^"']+)["']/giu)].map(match => match[1]);
    assert.ok(pptScripts.length > 0);
    for (const script of pptScripts) {
      const url = new URL(script, `${base}/presentation/index.html`); assert.equal(url.origin, base);
      const asset = await request(url.pathname); assert.equal(asset.status, 200);
      assert.ok((await asset.arrayBuffer()).byteLength > 100);
    }
    const component = await request('/presentation/component.json'); assert.equal(component.status, 200);
    const identity = await component.json(); assert.equal(identity.license, 'AGPL-3.0-only');
    assert.match(identity.commit, /^[a-f0-9]{40}$/u); assert.equal(identity.nativeEditablePptx, true);
    const license = await request('/presentation/LICENSE.txt'); assert.equal(license.status, 200);
    assert.match(await license.text(), /GNU AFFERO GENERAL PUBLIC LICENSE/u);
    const source = await request('/presentation/source.tar.gz'); assert.equal(source.status, 200);
    assert.ok((await source.arrayBuffer()).byteLength > 1000);
    checks.push('presentation-editor-and-corresponding-source');
    if (interrupted) throw new Error('Image smoke verification interrupted.');
    result = { status: 'PASS', image_id: image, platform: 'linux/amd64', user: '1026:100', persistentMounts: 0,
      checks, completed_at: new Date().toISOString(), elapsed_ms: Date.now() - started };
  } finally {
    process.removeListener('SIGINT', onSignal); process.removeListener('SIGTERM', onSignal);
    // A Docker run failure can occur after creation but before it returns the ID.
    // The exact generated name and ownership label also cover that cleanup path.
    if (!container || !/^[0-9a-f]{64}$/.test(container)) {
      try {
        const candidate = JSON.parse(execFileSync('docker', ['inspect', name], { encoding: 'utf8', timeout: 10_000, stdio: ['ignore', 'pipe', 'pipe'] }))[0];
        if (candidate.Config?.Labels?.[ownershipLabel] === nonce) container = candidate.Id;
      } catch { /* No container was created under this unique name. */ }
    }
    if (container && /^[0-9a-f]{64}$/.test(container)) docker(['rm', '--force', container]);
  }
  await writeFile(receipt, JSON.stringify(result, null, 2) + '\n', { flag: 'wx' });
  return result;
}

if (process.argv[1] && import.meta.url === pathToFileURL(resolve(process.argv[1])).href) {
  try {
    if (process.argv.length !== 4) throw new Error('usage: node ci/smoke-image.mjs IMAGE_ID RECEIPT');
    const result = await smokeImage(process.argv[2], resolve(process.argv[3]));
    console.log(`Isolated image smoke PASS: ${result.checks.length} checks; disposable container removed.`);
  } catch (error) { console.error(`Image smoke failed: ${error.message}`); process.exitCode = 1; }
}
