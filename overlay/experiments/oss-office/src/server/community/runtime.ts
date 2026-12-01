import { join } from 'node:path';
import type { ErrorRequestHandler } from 'express';
import { ApplicationError } from '../../../../../apps/workspace/server/src/middleware/errors.js';
import { createPocServer } from '../app.js';
import type { ServerConfig } from '../config.js';
import { DocumentStore } from '../store.js';
import { createCommunityAuth, type AuthTestDependencies } from './auth.js';
import { LocalOfficeAuthority, openCommunityCatalog } from './catalog.js';
import { createCommunityRoutes } from './routes.js';
import { WecomSharing } from './wecom-sharing.js';

export async function createCommunityServer(config: ServerConfig, dependencies: AuthTestDependencies & { wecomFetch?: typeof fetch; trashSweepIntervalMs?: number } = {}) {
  const store = new DocumentStore(config.dataDirectory);
  await store.initialize();
  let catalog: Awaited<ReturnType<typeof openCommunityCatalog>> | undefined;
  try {
    catalog = await openCommunityCatalog(join(config.dataDirectory, 'catalog'), dependencies.now);
    const auth = await createCommunityAuth(catalog, config, dependencies);
    catalog.sharing.setGroups(auth.wecomIdentity ?? auth.gitlabGroups, config.identityProvider ?? 'gitlab');
    const authority = new LocalOfficeAuthority(catalog, auth.identity);
    let application: Awaited<ReturnType<typeof createPocServer>>;
    const wecom = config.wecomShare ? new WecomSharing(config.wecomShare, config.publicOrigin, dependencies.wecomFetch, dependencies.now) : undefined;
    const apiRouter = createCommunityRoutes({ catalog, authority, auth, publicOrigin: config.publicOrigin, store, wecom,
      rooms: () => application.services.rooms, nativeRooms: () => application.services.nativeRooms });
    const errorHandler: ErrorRequestHandler = (error: unknown, _request, response, next) => {
      if (error instanceof ApplicationError) { response.status(error.status).json({ error: { code: error.code, message: error.message, ...(error.field ? { field: error.field } : {}) } }); return; }
      next(error);
    };
    application = await createPocServer(config, { authority, store, apiRouter, errorHandler, onClose: catalog.close });
    await catalog.trashManagement.start(async ids => {
      for (const id of ids) {
        // The manager invokes this only after metadata commit and under the catalog gate.
        if (catalog!.database.connection.prepare('SELECT 1 FROM resources WHERE id = ?').get(id)) continue;
        await application.services.rooms.evictDocument(id);
        await application.services.nativeRooms.evictDocument(id);
        await store.removeDocument(id);
      }
    }, dependencies.trashSweepIntervalMs);
    let closing: Promise<void> | undefined;
    return { ...application, services: { ...application.services, catalog, identity: auth.identity, trashManagement: catalog.trashManagement },
      close: () => closing ??= (async () => { try { await catalog!.trashManagement.close(); } finally { await application.close(); } })() };
  } catch (error) { await catalog?.close(); await store.close(); throw error; }
}
