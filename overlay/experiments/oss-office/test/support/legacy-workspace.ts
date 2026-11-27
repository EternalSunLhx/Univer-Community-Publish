import { randomUUID } from 'node:crypto';
import { HttpError, identifier, invalid, unavailable } from '../../src/server/errors.js';
import { origin } from '../../src/server/config.js';
import type { OfficeAuthority } from '../../src/server/authority.js';

export interface WorkspaceUser { id: string; displayName: string; username: string }
export interface DocumentAccess { user: WorkspaceUser; role: 'editor' | 'viewer'; title: string; nodeId: string }
export const MANIFEST_FORMAT = 'univer-oss-office-poc';

/** Forward only the Workspace session to one configured, trusted service. */
export function workspaceCookie(header: string | undefined): string {
  const cookies = (header ?? '').split(';').map((part) => part.trim()).filter((part) => part.startsWith('workspace_session='));
  if (cookies.length !== 1 || cookies[0]!.length > 8192 || !/^workspace_session=[A-Za-z0-9._%-]+$/.test(cookies[0]!)) {
    throw new HttpError(401, 'AUTHENTICATION_REQUIRED', 'Sign in to Workspace first.');
  }
  return cookies[0]!;
}

export class LegacyWorkspaceAuthority implements OfficeAuthority {
  readonly cookieName = 'workspace_session';
  private readonly base: string;
  constructor(workspaceOrigin: string) { this.base = origin(workspaceOrigin); }

  private async request(path: string, cookie: string, init: RequestInit = {}): Promise<Record<string, any>> {
    let response: Response;
    try {
      response = await fetch(`${this.base}${path}`, {
        ...init, headers: { accept: 'application/json', ...init.headers, cookie },
        redirect: 'error', signal: AbortSignal.timeout(5_000),
      });
    } catch { throw unavailable(); }
    if (!response.ok) {
      if (response.status === 401) throw new HttpError(401, 'AUTHENTICATION_REQUIRED', 'Sign in to Workspace first.');
      if (response.status === 403 || response.status === 404) throw new HttpError(403, 'FORBIDDEN', 'This document is not available to this account.');
      throw unavailable();
    }
    if (response.status === 204) return {};
    try {
      const body: unknown = await response.json();
      if (!body || typeof body !== 'object' || Array.isArray(body)) throw new Error();
      return body as Record<string, any>;
    } catch { throw unavailable(); }
  }

  async session(cookie: string): Promise<WorkspaceUser> {
    const session = await this.request('/api/session', cookie);
    const user = session.user;
    if (session.authenticated !== true || !user || user.kind !== 'human' || typeof user.id !== 'string'
      || typeof user.displayName !== 'string' || typeof user.username !== 'string') {
      throw new HttpError(401, 'AUTHENTICATION_REQUIRED', 'Sign in to Workspace with a human account first.');
    }
    return { id: user.id, displayName: user.displayName, username: user.username };
  }

  async access(documentId: string, cookie: string, write = false): Promise<DocumentAccess> {
    const user = await this.session(cookie);
    const body = await this.request(`/api/resources/${identifier(documentId)}`, cookie);
    const { resource, node } = body;
    if (!resource || resource.id !== documentId || resource.kind !== 'blob' || !node || node.resource?.id !== documentId
      || resource.capabilities?.openContent !== true || !['owner', 'admin', 'editor', 'viewer'].includes(node.accessRole)) {
      throw new HttpError(403, 'FORBIDDEN', 'Only an authorized standalone POC document can be opened.');
    }
    const role = resource.capabilities.editContent === true && node.accessRole !== 'viewer' ? 'editor' : 'viewer';
    if (write && role !== 'editor') throw new HttpError(403, 'FORBIDDEN', 'This document is read only.');
    return { user, role, title: String(node.name), nodeId: identifier(node.id) };
  }

  async spaces(cookie: string): Promise<{ id: string; name: string; fullName: string | null }[]> {
    await this.session(cookie);
    const body = await this.request('/api/spaces', cookie);
    if (!Array.isArray(body.spaces)) throw unavailable();
    return body.spaces.filter((space: any) => space?.capabilities?.createAtRoot === true).map((space: any) => ({
      id: identifier(space.id), name: String(space.name), fullName: typeof space.fullName === 'string' ? space.fullName : null,
    }));
  }

  async create(cookie: string, input: unknown): Promise<{ id: string; nodeId: string; title: string }> {
    await this.session(cookie);
    if (!input || typeof input !== 'object' || Array.isArray(input)) throw invalid();
    const record = input as Record<string, unknown>;
    if (Object.keys(record).some((key) => !['spaceId', 'parentNodeId', 'name'].includes(key))) throw invalid('Only spaceId, parentNodeId and name may be supplied.');
    const spaceId = identifier(record.spaceId);
    const parentNodeId = record.parentNodeId == null ? null : identifier(record.parentNodeId);
    if (typeof record.name !== 'string' || !record.name.trim() || record.name.length > 180 || /[\u0000-\u001f\u007f]/u.test(record.name)) throw invalid('A document name is required.');
    const title = record.name.trim();
    const bytes = Buffer.from(JSON.stringify({ format: MANIFEST_FORMAT, schemaVersion: 1, documentKey: randomUUID() }));
    const reserved = await this.request('/api/blob-upload-sessions', cookie, {
      method: 'POST', headers: { 'content-type': 'application/json', 'idempotency-key': randomUUID() },
      body: JSON.stringify({ spaceId, parentNodeId, name: title, originalFilename: `${title}.oss-sheet.json`, byteSize: bytes.length, declaredMediaType: 'application/json' }),
    });
    const uploadId = identifier(reserved.upload?.id);
    await this.request(`/api/blob-upload-sessions/${uploadId}/content`, cookie, {
      method: 'PUT', headers: { 'content-type': 'application/octet-stream', 'content-length': String(bytes.length) }, body: new Uint8Array(bytes),
    });
    const completed = await this.request(`/api/blob-upload-sessions/${uploadId}/complete`, cookie, { method: 'POST' });
    if (completed.node?.resource?.kind !== 'blob') throw unavailable();
    return { id: identifier(completed.node.resource.id), nodeId: identifier(completed.node.id), title };
  }
}
