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

  router.get('/spaces', async (request, response) => {
    const { user } = await authority.principal(request.headers.cookie);
    const result = await catalog.spaces.list(user.id);
    response.json({ spaces: result.spaces.map((space) => ({ ...space, role: space.accessRole, canCreate: space.capabilities.createAtRoot })) });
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
    response.json({ items });
  });
  router.post('/folders', async (request, response) => {
    const { user } = await authority.principal(request.headers.cookie);
    const node = await catalog.nodes.create(user.id, { spaceId: request.body?.spaceId, parentNodeId: request.body?.parentId ?? null, name: request.body?.name });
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
    if (request.body.name !== undefined && (typeof request.body.name !== 'string' || request.body.name.length > 180)) throw invalid('The name is too long.');
    const node = await catalog.nodes.update(principal, identifier(request.params.id), {
      ...(request.body.name !== undefined ? { name: request.body.name } : {}),
      ...(request.body.parentId !== undefined ? { parentNodeId: request.body.parentId } : {}),
    });
    if (node.resource && request.body.name !== undefined) {
      const record = await options.store.record(node.resource.id);
      if (record.kind === 'sheet') await options.rooms().rename(node.resource.id, request.headers.cookie!, node.name);
      else await options.nativeRooms().rename(node.resource.id, request.headers.cookie!, node.name);
    }
    response.json(await item(node));
  });
  router.delete('/nodes/:id', async (request, response) => {
    const { user } = await authority.principal(request.headers.cookie);
    response.json(await catalog.trash.trashNode(user.id, identifier(request.params.id)));
  });
  router.get('/users', async (request, response) => {
    const { user } = await authority.principal(request.headers.cookie);
    response.json(await catalog.permissions.searchUsers(user.id, request.query.query));
  });

  async function sharing(userId: string, nodeId: string) {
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
