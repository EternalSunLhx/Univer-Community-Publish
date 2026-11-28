export interface WorkspaceUser { id: string; username: string; displayName: string; avatarUrl?: string | null }
export interface WorkspaceSession {
  authenticated: boolean;
  user?: WorkspaceUser;
  passwordAuthEnabled: boolean;
  gitlabOAuthEnabled: boolean;
  githubOAuthEnabled?: boolean;
  googleOAuthEnabled?: boolean;
  discordOAuthEnabled?: boolean;
  emailAuthEnabled?: boolean;
  authenticationMethods?: { password: boolean; email: string | null; externalIdentities: { provider: string; providerUsername: string }[] };
}
export interface SpaceItem { id: string; name: string; type?: 'personal' | 'team'; role?: string; canCreate: boolean }
export type OfficeKind = 'sheet' | 'doc' | 'slide';
export const OFFICE_FORMATS = {
  sheet: { label: 'Excel 表格', defaultName: '未命名表格', extension: 'xlsx', mime: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' },
  doc: { label: 'Word 文档', defaultName: '未命名文档', extension: 'docx', mime: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' },
  slide: { label: 'PPT 演示', defaultName: '未命名演示', extension: 'pptx', mime: 'application/vnd.openxmlformats-officedocument.presentationml.presentation' },
} as const;

/** File names select the import UI; the server/converter must validate actual OOXML content. */
export function officeKindFromFilename(name: string): OfficeKind | null {
  const dot = name.lastIndexOf('.');
  if (dot < 0) return null;
  const extension = name.slice(dot + 1).toLowerCase();
  return (Object.keys(OFFICE_FORMATS) as OfficeKind[]).find(kind => OFFICE_FORMATS[kind].extension === extension) ?? null;
}

export interface NodeItem {
  id: string; name: string; kind: 'folder' | OfficeKind; documentId?: string; spaceId: string; parentId: string | null;
  updatedAt: string; role: string; canRename?: boolean; canDelete?: boolean; canManage?: boolean;
}
export interface NodePage { items: NodeItem[]; breadcrumbs: { id: string; name: string }[]; canCreate: boolean }
export interface Sharing {
  ownerId: string; role: string; canManage: boolean;
  grants: { userId: string; username: string; displayName: string; role: 'viewer' | 'editor' }[];
}
export interface DocumentBootstrap {
  id: string; title: string; role: 'viewer' | 'editor'; user: WorkspaceUser; schemaVersion: 1; websocketUrl?: string;
  /** Older sheet bootstraps omit kind and transport. */
  kind?: OfficeKind; transport?: 'yjs' | 'snapshot';
  nodeId?: string; spaceId?: string; parentId?: string | null; canManage?: boolean; canRename?: boolean; node?: NodeItem;
  version?: string; epoch?: number;
}

export class WorkspaceError extends Error {
  constructor(readonly status: number, readonly code: string, message: string, readonly field?: string) { super(message); }
}

export async function requestJson<T>(path: string, init: RequestInit = {}, fetcher: typeof fetch = fetch): Promise<T> {
  const response = await fetcher(path, { ...init, credentials: 'same-origin' });
  if (!response.ok) {
    const body = await response.json().catch(() => ({})) as { error?: { code?: string; message?: string; field?: string } };
    const code = body.error?.code ?? 'REQUEST_FAILED';
    const message = response.status === 401 ? '登录已失效，请重新登录。'
      : response.status === 403 ? '你没有执行此操作的权限。'
        : body.error?.message ?? `请求失败（${response.status}）`;
    throw new WorkspaceError(response.status, code, message, body.error?.field);
  }
  if (response.status === 204) return undefined as T;
  return await response.json() as T;
}

export function jsonBody(body: unknown): RequestInit { return { headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(body) }; }
export function escapeHtml(value: unknown): string {
  return String(value ?? '').replace(/[&<>"']/gu, (character) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[character]!));
}
export function roleLabel(role: string): string { return role === 'owner' ? '所有者' : role === 'admin' ? '管理员' : role === 'editor' ? '可编辑' : '只读'; }
export function documentUrl(id: string, base = location.href): string {
  const url = new URL(base); url.search = ''; url.hash = ''; url.searchParams.set('document', id); return url.href;
}

export function canUnlinkGitLab(session: WorkspaceSession): boolean {
  const methods = session.authenticationMethods;
  if (!methods) return false;
  const enabled: Record<string, boolean | undefined> = {
    gitlab: session.gitlabOAuthEnabled, github: session.githubOAuthEnabled,
    google: session.googleOAuthEnabled, discord: session.discordOAuthEnabled,
  };
  return Boolean((session.passwordAuthEnabled && methods.password) || (session.emailAuthEnabled && methods.email)
    || methods.externalIdentities.filter((identity) => enabled[identity.provider]).length > 1);
}
