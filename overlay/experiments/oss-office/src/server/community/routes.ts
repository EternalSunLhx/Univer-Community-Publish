import { Router, json } from 'express';
import { createSpacesRouter } from '../../../../../apps/workspace/server/src/modules/spaces/spaces.router.js';
import { createPermissionsRouter } from '../../../../../apps/workspace/server/src/modules/permissions/permissions.router.js';
import { createTrashRouter } from '../../../../../apps/workspace/server/src/modules/trash/trash.router.js';
import type { NodeSummary } from '../../../../../apps/workspace/server/src/modules/nodes/nodes.types.js';
import { identifier, HttpError, invalid } from '../errors.js';
import type { Rooms } from '../rooms.js';
import type { NativeOfficeRooms } from '../native-rooms.js';
import type { DocumentStore } from '../store.js';
import { officeKind, type OfficeKind } from '../../shared/office-model.js';
import type { createCommunityAuth } from './auth.js';
import type { CommunityCatalog, LocalOfficeAuthority } from './catalog.js';
import { validNodeName } from './document-names.js';
import type { WecomSharing } from './wecom-sharing.js';
import { batchIds, trashSelectedNodes } from './batch-deletion.js';
import { isRetiredAccount } from './account-status.js';

export function nodeItem(node: NodeSummary, kind: OfficeKind = 'sheet') {
  return {
    id: node.id, spaceId: node.spaceId, name: node.name, kind: node.resource ? kind : 'folder' as const,
    ...(node.resource ? { documentId: node.resource.id } : {}), parentId: node.parentNodeId,
    updatedAt: node.updatedAt, role: node.accessRole,
    canRename: node.capabilities.rename, canDelete: node.capabilities.trash, canManage: node.capabilities.share,
  };
}

export function createCommunityRoutes(options: {
  catalog: CommunityCatalog;
  authority: LocalOfficeAuthority;
  auth: Awaited<ReturnType<typeof createCommunityAuth>>;
  publicOrigin: string;
  rooms: () => Rooms;
  nativeRooms: () => NativeOfficeRooms;
  store: DocumentStore;
  wecom?: WecomSharing;
}) {
  const { catalog, authority, auth } = options;
  async function item(node: NodeSummary) {
    if (!node.resource) return nodeItem(node);
    try { return nodeItem(node, (await options.store.record(node.resource.id)).kind ?? 'sheet'); }
    catch (error) {
      if (error instanceof HttpError && error.status === 404) return nodeItem(node);
      throw error;
    }
  }
  const router = Router();
  router.use((_request, response, next) => { response.setHeader('Cache-Control', 'private, no-store'); next(); });
  router.use(json({ limit: '64kb' }));
  router.use((request, _response, next) => {
    if (['POST', 'PUT', 'PATCH', 'DELETE'].includes(request.method) && request.headers.origin !== options.publicOrigin) {
      next(new HttpError(403, 'ORIGIN_REJECTED', 'Use the same-origin community workspace page.')); return;
    }
    next();
  });
  router.use(auth.router);
  router.use(async (request, _response, next) => { await authority.principal(request.headers.cookie); next(); });

  router.get('/integrations/wecom', (_request, response) => response.json(options.wecom?.publicConfig() ?? { enabled: false }));
  router.get('/integrations/groups', async (request, response) => {
    const { user } = await authority.principal(request.headers.cookie);
    response.json(await catalog.sharing.searchGroups(user.id, request.query.query));
  });
  router.post('/integrations/wecom/signature', async (request, response) => {
    if (!options.wecom) throw new HttpError(503, 'WECOM_SHARE_DISABLED', '尚未启用企业微信分享。');
    if (!request.body || typeof request.body !== 'object' || Array.isArray(request.body)
      || Object.keys(request.body).some(key => key !== 'url')) throw invalid();
    response.json(await options.wecom.signature(request.body.url));
  });

  router.get('/spaces', async (request, response) => {
    const { user } = await authority.principal(request.headers.cookie);
    const result = await catalog.spaces.list(user.id);
    response.json({ spaces: result.spaces.map((space) => ({ ...space, role: space.accessRole, canCreate: space.capabilities.createAtRoot })) });
  });
  router.get('/spaces/:id/trash-policy', async (request, response) => {
    const { user } = await authority.principal(request.headers.cookie);
    response.json(await catalog.trashManagement.policy(user.id, identifier(request.params.id)));
  });
  router.put('/spaces/:id/trash-policy', async (request, response) => {
    const { user } = await authority.principal(request.headers.cookie);
    if (!request.body || typeof request.body !== 'object' || Array.isArray(request.body)
      || Object.keys(request.body).length !== 1 || !Object.hasOwn(request.body, 'retentionDays')) throw invalid();
    response.json(await catalog.trashManagement.setPolicy(user.id, identifier(request.params.id), request.body.retentionDays));
  });
  router.delete('/spaces/:id/trash', async (request, response) => {
    const { user } = await authority.principal(request.headers.cookie);
    response.json(await catalog.trashManagement.empty(user.id, identifier(request.params.id)));
  });
  router.post('/spaces/:id/trash/batch-delete', async (request, response) => {
    const { user } = await authority.principal(request.headers.cookie);
    const spaceId = identifier(request.params.id), ids = batchIds(request.body, 'batchIds');
    response.json(await catalog.trashManagement.removeSelected(user.id, spaceId, ids));
  });
  router.post('/nodes/batch-trash', async (request, response) => {
    const { user } = await authority.principal(request.headers.cookie);
    response.json(await trashSelectedNodes(catalog, user.id, batchIds(request.body, 'nodeIds')));
  });
  router.get('/nodes', async (request, response) => {
    const { user } = await authority.principal(request.headers.cookie);
    const spaceId = identifier(request.query.spaceId);
    const parentId = request.query.parentId == null || request.query.parentId === '' ? null : identifier(request.query.parentId);
    const page = { cursor: request.query.cursor, limit: request.query.limit ?? 100 };
    const result = parentId ? await catalog.nodes.listChildren(user.id, parentId, page) : await catalog.nodes.listSpaceRoot(user.id, spaceId, page);
    if (result.space.id !== spaceId) throw new HttpError(404, 'NOT_FOUND', 'The folder was not found.');
    const space = await catalog.access.resolveSpace(user.id, spaceId);
    response.json({
      items: await Promise.all(result.nodes.map(item)), breadcrumbs: result.breadcrumbs, nextCursor: result.nextCursor,
      canCreate: parentId ? result.parentNode?.capabilities.createChildren === true : space?.capabilities.createAtRoot === true,
    });
  });
  router.get('/shared', async (request, response) => {
    const { user } = await authority.principal(request.headers.cookie);
    const grants = catalog.database.connection.prepare(`SELECT DISTINCT nodes.id FROM node_grants
      JOIN nodes ON nodes.id = node_grants.node_id JOIN spaces ON spaces.id = nodes.space_id
      WHERE node_grants.user_id = ? AND spaces.owner_user_id <> ? AND nodes.trash_batch_id IS NULL
      ORDER BY nodes.name, nodes.id LIMIT 500`).all(user.id, user.id) as { id: string }[];
    const items = [];
    for (const grant of grants) {
      if (!await catalog.access.resolveNode(user.id, grant.id)) continue;
      const result = await catalog.nodes.get(user.id, grant.id);
      items.push(await item(result.node));
    }
    const shared = new Map(items.map(value => [value.id, value]));
    for (const value of await catalog.sharing.listShared(user.id)) shared.set(value.id, value);
    response.json({ items: [...shared.values()] });
  });
  router.post('/nodes/suggest-name', async (request, response) => {
    const { user } = await authority.principal(request.headers.cookie);
    const input = request.body;
    if (!input || typeof input !== 'object' || Array.isArray(input)
      || Object.keys(input).some(key => !['spaceId', 'parentId', 'name', 'kind'].includes(key))
      || !['sheet', 'doc', 'slide', 'folder'].includes(input.kind)) throw invalid();
    const spaceId = identifier(input.spaceId), parentId = input.parentId == null ? null : identifier(input.parentId);
    const maximum = input.kind === 'folder' ? 255 : 180, requested = validNodeName(input.name, maximum);
    // A suggestion reserves nothing. The final creation still allocates atomically.
    const name = await catalog.mutations.run(async () => {
      if (parentId === null) {
        const space = await catalog.access.resolveSpace(user.id, spaceId);
        if (!space) throw new HttpError(404, 'NOT_FOUND', 'The space was not found.');
        if (!space.capabilities.createAtRoot) throw new HttpError(403, 'FORBIDDEN', '你没有在此目录创建文件的权限。');
      } else {
        const parent = await catalog.access.resolveNode(user.id, parentId);
        if (!parent || parent.spaceId !== spaceId) throw new HttpError(404, 'NOT_FOUND', 'The folder was not found.');
        if (!parent.capabilities.createChildren) throw new HttpError(403, 'FORBIDDEN', '你没有在此目录创建文件的权限。');
      }
      return catalog.names.uniqueName(spaceId, parentId, requested, maximum);
    });
    response.json({ name });
  });
  router.post('/folders', async (request, response) => {
    const { user } = await authority.principal(request.headers.cookie);
    const spaceId = identifier(request.body?.spaceId), parentNodeId = request.body?.parentId == null ? null : identifier(request.body.parentId);
    const requestedName = validNodeName(request.body?.name, 255);
    const node = await catalog.mutations.run(() => catalog.names.run(async () => catalog.nodes.create(user.id, { spaceId, parentNodeId,
      name: catalog.names.uniqueName(spaceId, parentNodeId, requestedName, 255) })));
    response.status(201).json(nodeItem(node));
  });
  router.post('/documents', async (request, response) => {
    const cookie = request.headers.cookie!;
    if (!request.body || typeof request.body !== 'object' || Array.isArray(request.body)
      || Object.keys(request.body).some(key => !['spaceId', 'parentId', 'name', 'kind'].includes(key))) throw invalid();
    let kind;
    try { kind = officeKind(request.body.kind ?? 'sheet'); } catch { throw invalid('Unsupported Office document kind.'); }
    const input = { spaceId: request.body.spaceId, parentNodeId: request.body.parentId ?? null, name: request.body.name };
    const result = kind === 'sheet' ? await options.rooms().create(cookie, input)
      : await options.nativeRooms().create(cookie, { ...input, kind });
    response.status(201).json({ ...result, documentId: result.id });
  });
  router.patch('/nodes/:id', async (request, response) => {
    const principal = await authority.principal(request.headers.cookie);
    if (!request.body || Object.keys(request.body).some((key) => !['name', 'parentId'].includes(key))) throw invalid();
    const id = identifier(request.params.id);
    const name = request.body.name === undefined ? undefined : validNodeName(request.body.name);
    const parentNodeId = request.body.parentId === undefined ? undefined : request.body.parentId === null ? null : identifier(request.body.parentId);
    const node = await catalog.mutations.run(() => catalog.names.run(async () => {
      const source = await catalog.access.resolveNode(principal.user.id, id);
      if (!source) throw new HttpError(404, 'NOT_FOUND', 'The node was not found.');
      if ((name !== undefined && !source.capabilities.rename) || (parentNodeId !== undefined && !source.capabilities.move)) throw new HttpError(403, 'FORBIDDEN', '你没有修改此文件名称或位置的权限。');
      if (parentNodeId !== undefined) {
        if (parentNodeId === null) {
          const space = await catalog.access.resolveSpace(principal.user.id, source.spaceId);
          if (!space) throw new HttpError(404, 'NOT_FOUND', 'The space was not found.');
          if (!space.capabilities.createAtRoot) throw new HttpError(403, 'FORBIDDEN', '你没有在目标目录创建文件的权限。');
        } else {
          const target = await catalog.access.resolveNode(principal.user.id, parentNodeId);
          if (!target || target.spaceId !== source.spaceId) throw new HttpError(404, 'NOT_FOUND', 'The folder was not found.');
          if (!target.capabilities.createChildren) throw new HttpError(403, 'FORBIDDEN', '你没有在目标目录创建文件的权限。');
        }
      }
      const targetParent = parentNodeId === undefined ? source.parentNodeId : parentNodeId;
      // Keep exact no-op updates working for legacy duplicate names; do not rename existing files on upgrade.
      if ((name ?? source.name) !== source.name || targetParent !== source.parentNodeId) catalog.names.assertAvailable(source.spaceId, targetParent, name ?? source.name, id);
      const updated = await catalog.nodes.update(principal, id, {
        ...(name === undefined ? {} : { name }), ...(parentNodeId === undefined ? {} : { parentNodeId }),
      });
      if (updated.resource && name !== undefined && updated.name !== source.name) {
        const record = await options.store.record(updated.resource.id);
        if (record.kind === 'sheet') await options.rooms().rename(updated.resource.id, request.headers.cookie!, updated.name);
        else await options.nativeRooms().rename(updated.resource.id, request.headers.cookie!, updated.name);
      }
      return updated;
    }));
    response.json(await item(node));
  });
  router.delete('/nodes/:id', async (request, response) => {
    const { user } = await authority.principal(request.headers.cookie);
    response.json(await catalog.trash.trashNode(user.id, identifier(request.params.id)));
  });
  router.get('/users', async (request, response) => {
    const { user } = await authority.principal(request.headers.cookie);
    const result = await catalog.permissions.searchUsers(user.id, request.query.query);
    response.json({ ...result, users: result.users.filter(candidate => !isRetiredAccount(catalog.database.connection, candidate.id)) });
  });

  async function managedDocument(nodeId: string) {
    const resource = catalog.database.connection.prepare('SELECT id FROM resources WHERE node_id = ?').get(nodeId) as { id: string } | undefined;
    if (!resource) throw new HttpError(404, 'NOT_FOUND', '只能设置 Office 文档的分享范围。');
    const record = await options.store.record(resource.id);
    if (record.nodeId !== nodeId) throw new HttpError(404, 'NOT_FOUND', '文档不存在或无权访问。');
  }
  async function sharing(userId: string, nodeId: string) {
    if (catalog.database.connection.prepare('SELECT 1 FROM resources WHERE node_id = ?').get(nodeId)) {
      await managedDocument(nodeId); return catalog.sharing.get(userId, nodeId);
    }
    const node = await catalog.access.resolveNode(userId, nodeId);
    if (!node) throw new HttpError(404, 'NOT_FOUND', 'The node was not found.');
    const row = catalog.database.connection.prepare('SELECT owner_user_id FROM spaces WHERE id = ?').get(node.spaceId) as { owner_user_id: string };
    const canManage = node.capabilities.share;
    const result = canManage ? await catalog.permissions.listNodeGrants(userId, nodeId) : { grants: [] };
    return {
      ownerId: row.owner_user_id, role: node.role, canManage, scope: node.spaceType === 'team' ? 'team' : 'node',
      grants: result.grants.map((grant) => ({ userId: grant.user.id, username: grant.user.username, displayName: grant.user.displayName, role: grant.role })),
    };
  }
  router.get('/nodes/:id/sharing', async (request, response) => {
    const { user } = await authority.principal(request.headers.cookie);
    response.json(await sharing(user.id, identifier(request.params.id)));
  });
  router.put('/nodes/:id/sharing', async (request, response) => {
    const { user } = await authority.principal(request.headers.cookie);
    const id = identifier(request.params.id);
    if (request.body && typeof request.body === 'object' && Object.hasOwn(request.body, 'mode')) {
      await managedDocument(id);
      response.json(await catalog.sharing.set(user.id, id, request.body)); return;
    }
    const target = identifier(request.body?.userId);
    if (!request.body || Object.keys(request.body).some((key) => !['userId', 'role'].includes(key))) throw invalid();
    if (request.body.role === null) await catalog.permissions.removeNodeGrant(user.id, id, target);
    else await catalog.permissions.upsertNodeGrant(user.id, id, target, { role: request.body.role });
    response.json(await sharing(user.id, id));
  });
  router.use(createSpacesRouter({ identity: auth.identity, spaces: catalog.spaces }));
  router.use(createPermissionsRouter({ identity: auth.identity, permissions: catalog.permissions }));
  router.use(createTrashRouter({ identity: auth.identity, trash: catalog.trash }));
  return router;
}
