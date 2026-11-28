import { HttpError } from './errors.js';
import type { OfficeKind } from '../shared/office-model.js';
import type { DocumentStore } from './store.js';

export const COMMUNITY_COOKIE = 'office_workspace_session';
export const MANIFEST_FORMAT = 'univer-oss-office-poc';
export interface OfficeUser { id: string; displayName: string; username: string }
export interface DocumentAccess {
  user: OfficeUser;
  role: 'editor' | 'viewer';
  title: string;
  nodeId: string;
  spaceId?: string;
  parentId?: string | null;
  canManage?: boolean;
  canRename?: boolean;
}
export interface OfficeAuthority {
  readonly cookieName: string;
  withMutation?<T>(operation: () => Promise<T>): Promise<T>;
  documentExists?(documentId: string): boolean | Promise<boolean>;
  session(cookie: string): Promise<OfficeUser>;
  access(documentId: string, cookie: string, write?: boolean): Promise<DocumentAccess>;
  spaces(cookie: string): Promise<{ id: string; name: string; fullName: string | null }[]>;
  create(cookie: string, input: unknown): Promise<{ id: string; nodeId: string; title: string; kind?: OfficeKind }>;
}
export async function authorizeDocument(store: DocumentStore, authority: OfficeAuthority, id: string, cookie: string, write = false) {
  const access = await authority.access(id, cookie, write);
  const record = await store.record(id);
  if (record.nodeId !== access.nodeId) throw new HttpError(403, 'FORBIDDEN', 'The document binding is invalid.');
  return { access, record };
}
export function sessionCookie(header: string | undefined, name: string): string {
  const cookies = (header ?? '').split(';').map((part) => part.trim()).filter((part) => part.startsWith(`${name}=`));
  if (cookies.length !== 1 || cookies[0]!.length > 8192 || !new RegExp(`^${name}=[A-Za-z0-9._%-]+$`).test(cookies[0]!)) {
    throw new HttpError(401, 'AUTHENTICATION_REQUIRED', 'Sign in to the community workspace first.');
  }
  return cookies[0]!;
}
