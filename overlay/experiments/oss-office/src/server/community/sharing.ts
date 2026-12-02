import type { DatabaseSync } from 'node:sqlite';
import type { AccessRole, ResourceAccess } from '../../../../../apps/workspace/server/src/modules/access/index.js';
import { HttpError, identifier, invalid } from '../errors.js';
import type { MutationGate } from './mutation-gate.js';
import { assertActiveAccount } from './account-status.js';

export type DocumentShareMode = 'restricted' | 'link' | 'users' | 'groups';
export type DocumentShareRole = 'viewer' | 'editor';
export interface ShareGroup { id: string; fullPath: string }
export interface DocumentShareGroups { readonly issuer: string; groupsForUser(userId: string): Promise<ShareGroup[]> }
export interface DocumentSharePolicy { mode: DocumentShareMode; role: DocumentShareRole; userIds: string[]; groupIds: string[] }
interface PolicyRow { mode: DocumentShareMode; role: DocumentShareRole; revision: number; space_id: string; group_issuer: string | null }
interface DocumentRow {
  id: string; node_id: string; name: string; parent_id: string | null; space_id: string; space_type: 'personal' | 'team';
  owner_user_id: string; original_filename: string; media_type: string; availability: string; updated_at: number;
}
export interface SharedDocumentAccess {
  id: string; nodeId: string; title: string; role: AccessRole; baseRole: AccessRole | null; spaceId?: string; parentId: string | null;
  canManage: boolean; canRename: boolean; canDelete: boolean;
}
const MAX_TARGETS = 100;
const ranks: Record<AccessRole, number> = { viewer: 1, editor: 2, admin: 3, owner: 4 };
const highest = (base: AccessRole | null, extra: DocumentShareRole | null): AccessRole | null => !extra || base && ranks[base] >= ranks[extra] ? base : extra;
const notFound = () => new HttpError(404, 'NOT_FOUND', '文档不存在或无权访问。');

/** Additional access to one managed Office document. This never changes Space membership or directory visibility. */
export class CommunityDocumentSharing {
  private groups?: DocumentShareGroups;
  private groupProvider: 'gitlab' | 'wecom' = 'gitlab';

  constructor(private readonly options: { database: DatabaseSync; mutations: MutationGate; now: () => number;
    resolveBase(userId: string, resourceId: string): ResourceAccess | null }) {
    options.database.exec(`CREATE TABLE IF NOT EXISTS community_document_share_policies (
      node_id TEXT PRIMARY KEY REFERENCES nodes(id) ON DELETE CASCADE,
      space_id TEXT NOT NULL REFERENCES spaces(id) ON DELETE CASCADE,
      mode TEXT NOT NULL CHECK (mode IN ('restricted', 'link', 'users', 'groups')),
      role TEXT NOT NULL CHECK (role IN ('viewer', 'editor')),
      group_issuer TEXT, revision INTEGER NOT NULL DEFAULT 1,
      updated_by TEXT NOT NULL REFERENCES users(id) ON DELETE RESTRICT, updated_at INTEGER NOT NULL
    );
    CREATE TABLE IF NOT EXISTS community_document_share_users (
      node_id TEXT NOT NULL REFERENCES community_document_share_policies(node_id) ON DELETE CASCADE,
      user_id TEXT NOT NULL REFERENCES users(id) ON DELETE CASCADE, PRIMARY KEY (node_id, user_id)
    );
    CREATE INDEX IF NOT EXISTS community_document_share_users_user ON community_document_share_users(user_id, node_id);
    CREATE TABLE IF NOT EXISTS community_document_share_groups (
      node_id TEXT NOT NULL REFERENCES community_document_share_policies(node_id) ON DELETE CASCADE,
      group_id TEXT NOT NULL, full_path TEXT NOT NULL, PRIMARY KEY (node_id, group_id)
    );
    CREATE INDEX IF NOT EXISTS community_document_share_groups_group ON community_document_share_groups(group_id, node_id);
    CREATE TABLE IF NOT EXISTS community_document_share_opened (
      node_id TEXT NOT NULL REFERENCES nodes(id) ON DELETE CASCADE,
      user_id TEXT NOT NULL REFERENCES users(id) ON DELETE CASCADE, opened_at INTEGER NOT NULL,
      PRIMARY KEY (node_id, user_id)
    );`);
  }

  setGroups(provider: DocumentShareGroups | null | undefined, kind: 'gitlab' | 'wecom' = 'gitlab') { this.groups = provider ?? undefined; this.groupProvider = kind; }
  private async memberships(provider: DocumentShareGroups, userId: string) {
    try { return await provider.groupsForUser(userId); }
    catch (error) {
      // A missing provider credential does not invalidate the existing OfficeLab login session.
      if (error instanceof HttpError && [401, 403].includes(error.status)) throw new HttpError(409, error.code, error.message);
      throw error;
    }
  }
  async searchGroups(userId: string, query: unknown = '') {
    assertActiveAccount(this.options.database, userId);
    if (typeof query !== 'string' || query.length > 100) throw invalid('群组搜索文字不能超过 100 个字符。');
    const provider = this.groups, kind = this.groupProvider;
    if (!provider) throw new HttpError(503, 'GROUPS_UNAVAILABLE', '尚未启用群组授权，请先配置并重新登录。');
    const issuer = provider.issuer, needle = query.trim().toLowerCase();
    const candidates = await this.memberships(provider, userId);
    assertActiveAccount(this.options.database, userId);
    if (this.groups !== provider || this.groups.issuer !== issuer || this.groupProvider !== kind) throw new HttpError(409, 'SHARING_CONTEXT_CHANGED', '群组来源已变化，请刷新后重试。');
    const groups = [...new Map(candidates.filter(group => !needle || group.id.toLowerCase().includes(needle) || group.fullPath.toLowerCase().includes(needle))
      .map(group => [group.id, { id: group.id, fullPath: group.fullPath }])).values()].slice(0, MAX_TARGETS);
    return { groups, provider: kind, enabled: true as const };
  }
  hasPolicy(nodeId: string) { return Boolean(this.policy(identifier(nodeId))); }
  private policy(nodeId: string) {
    return this.options.database.prepare('SELECT mode, role, revision, space_id, group_issuer FROM community_document_share_policies WHERE node_id = ?').get(nodeId) as PolicyRow | undefined;
  }

  private document(id: string, byResource = false): DocumentRow | undefined {
    const row = this.options.database.prepare(`SELECT resource.id, node.id AS node_id, node.name, node.parent_id, node.space_id,
      node.updated_at, space.type AS space_type, space.owner_user_id, blob.original_filename, blob.media_type, blob.availability
      FROM nodes AS node JOIN spaces AS space ON space.id = node.space_id
      JOIN resources AS resource ON resource.node_id = node.id AND resource.kind = 'blob'
      JOIN blob_resources AS blob ON blob.resource_id = resource.id
      WHERE ${byResource ? 'resource.id' : 'node.id'} = ? AND node.trash_batch_id IS NULL`).get(id) as DocumentRow | undefined;
    // The upstream byte sniffer classifies these JSON manifests as UTF-8 text.
    // Their reserved name is created only by OfficeAuthority; content APIs also verify the DocumentStore binding.
    if (!row || row.availability !== 'ready' || !/\.oss-(sheet|doc|slide)\.json$/u.test(row.original_filename)) return;
    const trashed = this.options.database.prepare(`WITH RECURSIVE ancestry(id, parent_id, trash_batch_id) AS (
      SELECT id, parent_id, trash_batch_id FROM nodes WHERE id = ?
      UNION SELECT parent.id, parent.parent_id, parent.trash_batch_id FROM nodes AS parent JOIN ancestry ON parent.id = ancestry.parent_id
    ) SELECT 1 FROM ancestry WHERE trash_batch_id IS NOT NULL LIMIT 1`).get(row.node_id);
    return trashed ? undefined : row;
  }

  private base(userId: string, document: DocumentRow) {
    const resource = this.options.resolveBase(userId, document.id);
    return resource?.kind === 'blob' && resource.node.id === document.node_id && resource.capabilities.openContent ? resource : null;
  }
  private manages(document: DocumentRow, role: AccessRole | null) {
    return role === 'owner' || document.space_type === 'team' && role === 'admin';
  }
  private async extra(userId: string, document: DocumentRow, policy: PolicyRow | undefined): Promise<DocumentShareRole | null> {
    if (!policy || policy.space_id !== document.space_id) return null;
    if (policy.mode === 'link') return policy.role;
    if (policy.mode === 'users') return this.options.database.prepare('SELECT 1 FROM community_document_share_users WHERE node_id = ? AND user_id = ?').get(document.node_id, userId) ? policy.role : null;
    if (policy.mode !== 'groups' || !this.groups || policy.group_issuer !== this.groups.issuer) return null;
    const memberships = await this.memberships(this.groups, userId);
    const authorized = new Set(memberships.map(group => group.id));
    return (this.options.database.prepare('SELECT group_id FROM community_document_share_groups WHERE node_id = ?').all(document.node_id) as { group_id: string }[])
      .some(row => authorized.has(row.group_id)) ? policy.role : null;
  }

  async resolveResource(userId: string, resourceId: string, remember = true): Promise<SharedDocumentAccess | null> {
    assertActiveAccount(this.options.database, userId);
    resourceId = identifier(resourceId);
    const document = this.document(resourceId, true); if (!document) return null;
    const policy = this.policy(document.node_id);
    const provider = this.groups, issuer = provider?.issuer, providerKind = this.groupProvider;
    let extra: DocumentShareRole | null = null, groupFailure: unknown;
    const initialBase = this.base(userId, document);
    if (policy?.mode !== 'groups' || !initialBase || ranks[initialBase.node.role] < ranks[policy.role]) {
      try { extra = await this.extra(userId, document, policy); } catch (error) { groupFailure = error; }
    }
    // Group lookup may await I/O. Re-read both the document and policy after it; no stale share
    // decision may survive a completed local revoke, move to another Space, or trash operation.
    const base = this.base(userId, document);
    assertActiveAccount(this.options.database, userId);
    const current = this.document(resourceId, true), currentPolicy = current && this.policy(current.node_id);
    if (!current) return null;
    if (policy?.revision !== currentPolicy?.revision || policy?.space_id !== currentPolicy?.space_id
      || current.space_id !== document.space_id) extra = null;
    if (policy?.mode === 'groups' && (provider !== this.groups || issuer !== this.groups?.issuer || providerKind !== this.groupProvider)) {
      extra = null; groupFailure = undefined;
    }
    const baseRole = base?.node.role ?? null;
    if (groupFailure && !baseRole) throw groupFailure;
    const role = highest(baseRole, extra); if (!role) return null;
    if (remember && extra && currentPolicy?.mode === 'link') this.options.database.prepare(`INSERT OR IGNORE INTO community_document_share_opened
      (node_id, user_id, opened_at) VALUES (?, ?, ?)`).run(current.node_id, userId, this.options.now());
    return { id: current.id, nodeId: current.node_id, title: current.name, role, baseRole,
      ...(base ? { spaceId: base.node.spaceId } : {}), parentId: base?.node.parentNodeId ?? null,
      canManage: this.manages(current, baseRole), canRename: base?.node.capabilities.rename ?? false, canDelete: base?.node.capabilities.trash ?? false };
  }

  async get(userId: string, nodeId: string) {
    nodeId = identifier(nodeId);
    const document = this.document(nodeId); if (!document) throw notFound();
    const access = await this.resolveResource(userId, document.id, false); if (!access) throw notFound();
    const row = this.policy(document.node_id);
    const active = row?.space_id === document.space_id ? row : undefined;
    const users = access.canManage ? this.options.database.prepare(`SELECT users.id, users.username, users.display_name AS displayName
      FROM community_document_share_users AS selected JOIN users ON users.id = selected.user_id WHERE selected.node_id = ? ORDER BY users.username, users.id`).all(nodeId) as { id: string; username: string; displayName: string }[] : [];
    const groups = access.canManage ? this.options.database.prepare('SELECT group_id AS id, full_path AS fullPath FROM community_document_share_groups WHERE node_id = ? ORDER BY full_path, group_id').all(nodeId) as unknown as ShareGroup[] : [];
    const grants = access.canManage ? this.options.database.prepare(`SELECT users.id AS userId, users.username, users.display_name AS displayName, grants.role
      FROM node_grants AS grants JOIN users ON users.id = grants.user_id WHERE grants.node_id = ? ORDER BY users.username, users.id`).all(nodeId) : [];
    const policy: DocumentSharePolicy = { mode: active?.mode ?? 'restricted', role: active?.role ?? 'viewer', userIds: users.map(user => user.id), groupIds: groups.map(group => group.id) };
    const hasLegacySharing = access.canManage && !active && (grants.length > 0 || Boolean(this.options.database.prepare('SELECT 1 FROM node_link_sharing WHERE node_id = ? AND enabled = 1').get(nodeId)));
    return { ownerId: document.owner_user_id, role: access.role, canManage: access.canManage, scope: document.space_type === 'team' ? 'team' : 'node', grants,
      policy, users, groups, hasLegacySharing, groupsEnabled: Boolean(this.groups), groupProvider: this.groups ? this.groupProvider : null,
      gitlabGroupsEnabled: Boolean(this.groups) && this.groupProvider === 'gitlab', baseRole: access.baseRole, effectiveRole: access.role,
      baseAccessNote: '空间成员及祖先目录的基础权限保留；本次保存会替换此文档原有直接分享授权。' };
  }

  async set(userId: string, nodeId: string, input: unknown) {
    assertActiveAccount(this.options.database, userId);
    nodeId = identifier(nodeId);
    if (!input || typeof input !== 'object' || Array.isArray(input)) throw invalid();
    const value = input as Record<string, unknown>;
    if (Object.keys(value).some(key => !['mode', 'role', 'userIds', 'groupIds'].includes(key)) || typeof value.mode !== 'string' || typeof value.role !== 'string'
      || !['restricted', 'link', 'users', 'groups'].includes(String(value.mode)) || !['viewer', 'editor'].includes(String(value.role))) throw invalid();
    const parse = (field: 'userIds' | 'groupIds') => {
      const ids = value[field] ?? [];
      if (!Array.isArray(ids) || ids.length > MAX_TARGETS || ids.some(id => typeof id !== 'string')) throw invalid(`每次最多选择 ${MAX_TARGETS} 个分享对象。`);
      return [...new Set((ids as string[]).map(id => field === 'userIds' ? identifier(id) : /^(?:(?:department:|tag:)?[1-9][0-9]{0,18})$/u.test(id) ? id : (() => { throw invalid('群组 ID 无效。'); })()))];
    };
    const userIds = parse('userIds'), groupIds = parse('groupIds');
    if ((value.mode === 'users' ? !userIds.length : userIds.length > 0) || (value.mode === 'groups' ? !groupIds.length : groupIds.length > 0)) throw invalid('请选择当前分享范围所需的对象。');
    // Authorize before remote lookup, but do not hold the global content-write gate while GitLab/WeCom is contacted.
    const original = this.document(nodeId); if (!original) throw notFound();
    if (!this.manages(original, this.base(userId, original)?.node.role ?? null)) throw new HttpError(403, 'FORBIDDEN', '只有文档所属空间的所有者或团队管理员可修改分享。');
    const provider = this.groups, issuer = provider?.issuer, providerKind = this.groupProvider;
    let groups: ShareGroup[] = [];
    if (value.mode === 'groups') {
      if (!provider) throw new HttpError(503, 'GROUPS_UNAVAILABLE', '尚未启用群组授权，请先配置并重新登录。');
      const candidates = new Map((await this.memberships(provider, userId)).map(group => [group.id, group]));
      groups = groupIds.map(id => { const group = candidates.get(id); if (!group) throw invalid('只能选择当前账号可验证的群组。'); return group; });
    }
    return this.options.mutations.run(async () => {
      assertActiveAccount(this.options.database, userId);
      const document = this.document(nodeId); if (!document) throw notFound();
      const base = this.base(userId, document);
      if (!this.manages(document, base?.node.role ?? null)) throw new HttpError(403, 'FORBIDDEN', '只有文档所属空间的所有者或团队管理员可修改分享。');
      if (document.id !== original.id || document.space_id !== original.space_id
        || value.mode === 'groups' && (this.groups !== provider || this.groups?.issuer !== issuer || this.groupProvider !== providerKind)) {
        throw new HttpError(409, 'SHARING_CONTEXT_CHANGED', '文档或群组来源已变化，请刷新分享设置后重试。');
      }
      for (const target of userIds) {
        assertActiveAccount(this.options.database, target, true);
        if (!this.options.database.prepare("SELECT 1 FROM users WHERE id = ? AND kind = 'human'").get(target)) throw invalid('分享账号不存在。');
      }
      const db = this.options.database;
      db.exec('BEGIN IMMEDIATE');
      try {
        db.prepare(`INSERT INTO community_document_share_policies (node_id, space_id, mode, role, group_issuer, updated_by, updated_at)
          VALUES (?, ?, ?, ?, ?, ?, ?) ON CONFLICT(node_id) DO UPDATE SET space_id = excluded.space_id, mode = excluded.mode,
          role = excluded.role, group_issuer = excluded.group_issuer, revision = revision + 1, updated_by = excluded.updated_by, updated_at = excluded.updated_at`)
          .run(nodeId, document.space_id, value.mode as string, value.role as string, value.mode === 'groups' ? issuer! : null, userId, this.options.now());
        db.prepare('DELETE FROM community_document_share_users WHERE node_id = ?').run(nodeId);
        db.prepare('DELETE FROM community_document_share_groups WHERE node_id = ?').run(nodeId);
        for (const target of userIds) db.prepare('INSERT INTO community_document_share_users (node_id, user_id) VALUES (?, ?)').run(nodeId, target);
        for (const group of groups) db.prepare('INSERT INTO community_document_share_groups (node_id, group_id, full_path) VALUES (?, ?, ?)').run(nodeId, group.id, group.fullPath);
        db.prepare('DELETE FROM node_grants WHERE node_id = ?').run(nodeId);
        db.prepare('DELETE FROM node_link_sharing WHERE node_id = ?').run(nodeId);
        db.exec('COMMIT');
      } catch (error) { db.exec('ROLLBACK'); throw error; }
      return this.get(userId, nodeId);
    });
  }

  async listShared(userId: string) {
    assertActiveAccount(this.options.database, userId);
    let memberships: ShareGroup[] = [];
    if (this.groups) { try { memberships = await this.memberships(this.groups, userId); } catch { /* Group failure never grants cached document access. */ } }
    const groupIds = [...new Set(memberships.map(group => group.id))];
    const rows = this.options.database.prepare(`SELECT DISTINCT policy.node_id FROM community_document_share_policies AS policy
      WHERE (policy.mode = 'users' AND EXISTS (SELECT 1 FROM community_document_share_users AS selected WHERE selected.node_id = policy.node_id AND selected.user_id = $userId))
      OR (policy.mode = 'link' AND EXISTS (SELECT 1 FROM community_document_share_opened AS opened WHERE opened.node_id = policy.node_id AND opened.user_id = $userId))
      ${groupIds.length ? `OR (policy.mode = 'groups' AND policy.group_issuer = $issuer AND EXISTS (SELECT 1 FROM community_document_share_groups AS selected WHERE selected.node_id = policy.node_id AND selected.group_id IN (${groupIds.map((_, index) => `$g${index}`).join(',')})))` : ''}
      ORDER BY policy.node_id LIMIT 500`).all({ userId, ...(groupIds.length ? { issuer: this.groups!.issuer, ...Object.fromEntries(groupIds.map((id, index) => [`g${index}`, id])) } : {}) }) as { node_id: string }[];
    const items = [];
    for (const row of rows) {
      const document = this.document(row.node_id); if (!document || document.owner_user_id === userId) continue;
      let access: SharedDocumentAccess | null;
      try { access = await this.resolveResource(userId, document.id, false); } catch { continue; }
      if (!access) continue;
      const kind = /\.oss-(sheet|doc|slide)\.json$/u.exec(document.original_filename)![1] as 'sheet' | 'doc' | 'slide';
      items.push({ id: document.node_id, name: access.title, kind, documentId: document.id, spaceId: access.spaceId ?? '', parentId: access.parentId,
        updatedAt: new Date(document.updated_at).toISOString(), role: access.role, canRename: access.canRename, canDelete: access.canDelete, canManage: access.canManage });
    }
    return items;
  }
}
