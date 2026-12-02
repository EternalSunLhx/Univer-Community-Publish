import { randomUUID } from 'node:crypto';
import { existsSync } from 'node:fs';
import { mkdir, open, readFile, writeFile } from 'node:fs/promises';
import { dirname, join } from 'node:path';
import { DatabaseSync } from 'node:sqlite';
import { Readable } from 'node:stream';
import { SqliteDatabase } from '../../../../../apps/workspace/server/src/db/sqlite/connection.js';
import { SqliteIdentityRepository } from '../../../../../apps/workspace/server/src/db/sqlite/identity/identity.repository.js';
import { SqliteAccessRepository } from '../../../../../apps/workspace/server/src/db/sqlite/access/access.repository.js';
import { SqliteSpacesRepository } from '../../../../../apps/workspace/server/src/db/sqlite/spaces/spaces.repository.js';
import { SqliteSpacePinsRepository } from '../../../../../apps/workspace/server/src/db/sqlite/spaces/space-pins.repository.js';
import { SqliteNodesRepository } from '../../../../../apps/workspace/server/src/db/sqlite/nodes/nodes.repository.js';
import { SqlitePermissionsRepository } from '../../../../../apps/workspace/server/src/db/sqlite/permissions/permissions.repository.js';
import { SqliteBlobsRepository } from '../../../../../apps/workspace/server/src/db/sqlite/blobs/blobs.repository.js';
import { SqliteTrashRepository } from '../../../../../apps/workspace/server/src/db/sqlite/trash/trash.repository.js';
import { createAccessResolver } from '../../../../../apps/workspace/server/src/modules/access/access.service.js';
import { createSpacesModule } from '../../../../../apps/workspace/server/src/modules/spaces/spaces.service.js';
import { createNodesModule } from '../../../../../apps/workspace/server/src/modules/nodes/nodes.service.js';
import { createPermissionsModule } from '../../../../../apps/workspace/server/src/modules/permissions/permissions.service.js';
import { createBlobsModule } from '../../../../../apps/workspace/server/src/modules/blobs/blobs.service.js';
import { createTrashModule } from '../../../../../apps/workspace/server/src/modules/trash/trash.service.js';
import { LocalBlobStore } from '../../../../../apps/workspace/server/src/integrations/blob/blob-store.js';
import { personInBrowser } from '../../../../../apps/workspace/server/src/modules/identity/principal-category.js';
import { ApplicationError } from '../../../../../apps/workspace/server/src/middleware/errors.js';
import type { IdentityModule } from '../../../../../apps/workspace/server/src/modules/identity/identity.service.js';
import { HttpError, identifier, invalid } from '../errors.js';
import { MANIFEST_FORMAT, type OfficeAuthority } from '../authority.js';
import { officeKind } from '../../shared/office-model.js';
import { CatalogNames, validNodeName } from './document-names.js';
import { MutationGate } from './mutation-gate.js';
import { CommunityTrashManagement } from './trash-management.js';
import { CommunityDocumentSharing } from './sharing.js';
import { assertActiveAccount, assertOperationActor } from './account-status.js';

/** Only a new, explicitly owned community database may be opened for writes. No legacy upgrade is attempted. */
export async function openCommunityCatalog(directory: string, now: () => number = Date.now) {
  await mkdir(directory, { recursive: true, mode: 0o700 });
  const filename = join(directory, 'community-product.sqlite');
  const marker = join(directory, 'community-install.json');
  if (existsSync(filename)) {
    if (!existsSync(marker)) throw new Error('Refusing an existing database without community installation ownership. Use a new data directory.');
    const owner = JSON.parse(await readFile(marker, 'utf8')) as Record<string, unknown>;
    if (owner.format !== 'office-community-v1' || owner.database !== 'community-product.sqlite') throw new Error('This data directory is not owned by the community application.');
    const check = new DatabaseSync(filename, { readOnly: true });
    try {
      if (check.prepare('PRAGMA user_version').get()?.user_version !== 37) throw new Error('Unsupported community product database. No automatic migration is performed.');
    } finally { check.close(); }
  } else {
    if (existsSync(marker)) throw new Error('An owned community database is missing. Restore its backup instead of initializing over it.');
    await writeFile(marker, JSON.stringify({ format: 'office-community-v1', database: 'community-product.sqlite', installationId: randomUUID() }), { flag: 'wx', mode: 0o600 });
    for (const path of [marker, directory, dirname(directory)]) {
      const handle = await open(path, path === marker ? 'r+' : 'r');
      try { await handle.sync(); } finally { await handle.close(); }
    }
  }
  const database = new SqliteDatabase(filename);
  const mutations = new MutationGate();
  const admitActor = (_key: unknown, args: readonly unknown[]) => assertOperationActor(database.connection, args[0]);
  const names = new CatalogNames(database.connection);
  const identityRepository = new SqliteIdentityRepository(database);
  const accessRepository = new SqliteAccessRepository(database);
  const access = createAccessResolver(accessRepository);
  const sharing = new CommunityDocumentSharing({ database: database.connection, mutations, now,
    resolveBase: (userId, resourceId) => accessRepository.readResourceAccess(userId, resourceId) });
  const spaces = mutations.methods(createSpacesModule({ repository: new SqliteSpacesRepository(database), pins: new SqliteSpacePinsRepository(database), access, now }),
    ['setPins', 'resetPins', 'createTeamSpace', 'setStar', 'update'], admitActor);
  const nodes = mutations.methods(createNodesModule({ repository: new SqliteNodesRepository(database, accessRepository), access, sourceRates: identityRepository, now }), ['create', 'update'], admitActor);
  const permissionsRepository = new SqlitePermissionsRepository(database, accessRepository);
  const originalPermissions = createPermissionsModule({ repository: permissionsRepository, access, now });
  const requireLegacySharing = (actorId: string, nodeId: string) => {
    if (sharing.hasPolicy(nodeId) && accessRepository.readNodeAccess(actorId, nodeId)?.capabilities.share) {
      throw new HttpError(409, 'SHARING_POLICY_REQUIRED', '此文档已使用新的分享范围设置，请在分享窗口中保存。');
    }
  };
  const permissions = mutations.methods({ ...originalPermissions,
    upsertNodeGrant: async (...args: Parameters<typeof originalPermissions.upsertNodeGrant>) => { requireLegacySharing(args[0], args[1]); return originalPermissions.upsertNodeGrant(...args); },
    updateNodeLinkSharing: async (...args: Parameters<typeof originalPermissions.updateNodeLinkSharing>) => { requireLegacySharing(args[0], args[1]); return originalPermissions.updateNodeLinkSharing(...args); },
  },
    ['upsertTeamMember', 'removeTeamMember', 'upsertNodeGrant', 'removeNodeGrant', 'updateNodeLinkSharing'], (key, args) => {
      admitActor(key, args);
      if ((key === 'upsertTeamMember' || key === 'upsertNodeGrant') && typeof args[2] === 'string') assertActiveAccount(database.connection, args[2], true);
    });
  const blobStore = new LocalBlobStore(join(directory, 'manifest-blobs'));
  const blobRepository = new SqliteBlobsRepository(database, accessRepository);
  const blobs = mutations.methods(createBlobsModule({ repository: blobRepository, access, store: blobStore, now }), ['createUpload', 'upload', 'complete'], admitActor);
  const upstreamTrash = mutations.methods(createTrashModule({ repository: new SqliteTrashRepository(database, accessRepository), access, now }),
    ['trashNode', 'trashNodeOnce', 'restore', 'removePermanently'], admitActor);
  const trashManagement = new CommunityTrashManagement({ database: database.connection, access, trash: upstreamTrash, mutations, blobs: blobStore, now,
    expireUploads: (at, limit) => blobRepository.expireDue(at, limit) });
  const trash = { ...upstreamTrash,
    list: trashManagement.list.bind(trashManagement), removePermanently: trashManagement.removePermanently.bind(trashManagement) };
  return { database, identityRepository, access, spaces, nodes, permissions, blobs, trash, trashManagement, sharing, names, mutations,
    close: async () => { await trashManagement.close(); await mutations.close(); await names.close(); database.close(); } };
}
export type CommunityCatalog = Awaited<ReturnType<typeof openCommunityCatalog>>;

export class LocalOfficeAuthority implements OfficeAuthority {
  constructor(readonly catalog: CommunityCatalog, readonly identity: IdentityModule) {}
  get cookieName() { return this.identity.cookieName; }
  withMutation<T>(operation: () => Promise<T>): Promise<T> { return this.catalog.mutations.run(operation); }
  documentExists(id: string): boolean {
    return Boolean(this.catalog.database.connection.prepare('SELECT 1 FROM resources WHERE id = ?').get(identifier(id)));
  }

  async principal(cookie: string | undefined) {
    try {
      const principal = await this.identity.requireInteractiveSession(cookie);
      if (!personInBrowser(principal)) throw new HttpError(403, 'FORBIDDEN', 'Use an interactive human account.');
      assertActiveAccount(this.catalog.database.connection, principal.user.id);
      return principal;
    } catch (error) {
      if (error instanceof ApplicationError && [401, 403].includes(error.status)) throw new HttpError(error.status, error.code, error.status === 401 ? 'Sign in to the community workspace first.' : 'Use an interactive human account.');
      throw error;
    }
  }
  async session(cookie: string) {
    const { user } = await this.principal(cookie);
    return { id: user.id, username: user.username, displayName: user.displayName };
  }
  async access(id: string, cookie: string, write = false) {
    const user = await this.session(cookie);
    const resource = await this.catalog.sharing.resolveResource(user.id, identifier(id));
    if (!resource || (write && resource.role === 'viewer')) {
      throw new HttpError(403, 'FORBIDDEN', write ? 'This document is read only or unavailable.' : 'This document is unavailable.');
    }
    return {
      user, role: resource.role !== 'viewer' ? 'editor' as const : 'viewer' as const,
      title: resource.title, nodeId: resource.nodeId, spaceId: resource.spaceId, parentId: resource.parentId,
      canManage: resource.canManage, canRename: resource.canRename,
    };
  }
  async spaces(cookie: string) {
    const user = await this.session(cookie);
    const { spaces } = await this.catalog.spaces.list(user.id);
    return spaces.filter((space) => space.capabilities.createAtRoot).map((space) => ({ id: space.id, name: space.name, fullName: space.fullName }));
  }
  async create(cookie: string, input: unknown) {
    const principal = await this.principal(cookie);
    if (!input || typeof input !== 'object' || Array.isArray(input)) throw invalid();
    const record = input as Record<string, unknown>;
    if (Object.keys(record).some((key) => !['spaceId', 'parentNodeId', 'name', 'kind'].includes(key))) throw invalid();
    let kind;
    try { kind = officeKind(record.kind ?? 'sheet'); } catch { throw invalid('Unsupported Office document kind.'); }
    const spaceId = identifier(record.spaceId);
    const parentNodeId = record.parentNodeId == null ? null : identifier(record.parentNodeId);
    const requestedTitle = validNodeName(record.name);
    return this.withMutation(() => this.catalog.names.run(async () => {
      const title = this.catalog.names.uniqueName(spaceId, parentNodeId, requestedTitle);
      const bytes = Buffer.from(JSON.stringify({ format: MANIFEST_FORMAT, schemaVersion: 1, documentKey: randomUUID(), ...(kind === 'sheet' ? {} : { kind }) }));
      const reserved = await this.catalog.blobs.createUpload(principal, randomUUID(), {
        spaceId, parentNodeId, name: title, originalFilename: `${title}.oss-${kind}.json`, byteSize: bytes.length, declaredMediaType: 'application/json',
      });
      await this.catalog.blobs.upload(principal.user.id, reserved.body.upload.id, String(bytes.length), Readable.from([bytes]));
      const completed = await this.catalog.blobs.complete(principal, reserved.body.upload.id);
      if (completed.body.node.resource?.kind !== 'blob') throw new Error('Community document creation failed.');
      return { id: completed.body.node.resource.id, nodeId: completed.body.node.id, title: completed.body.node.name, kind };
    }));
  }
}
