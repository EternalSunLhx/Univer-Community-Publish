import { createServer } from 'node:http';
import { existsSync } from 'node:fs';
import { resolve } from 'node:path';
import express, { type ErrorRequestHandler, type Request, type Router } from 'express';
import { WebSocketServer, type RawData } from 'ws';
import { MAX_ASSET_BYTES, MAX_UPDATE_BYTES, origin, type ServerConfig } from './config.js';
import { HttpError, identifier, invalid } from './errors.js';
import { Rooms, type Peer } from './rooms.js';
import { NativeOfficeRooms } from './native-rooms.js';
import { DocumentStore } from './store.js';
import { authorizeDocument, sessionCookie, type OfficeAuthority } from './authority.js';
import { importXlsx, exportXlsx, XlsxConversionError } from '../converter/index.js';
import { importDocx, exportDocx } from '../converter/docx.js';
import { OfficeConversionError, validatePptx } from '../converter/office-package.js';
import { MAX_NATIVE_DOCUMENT_BYTES, officeKind } from '../shared/office-model.js';

const XLSX_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
const DOCX_TYPE = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
const PPTX_TYPE = 'application/vnd.openxmlformats-officedocument.presentationml.presentation';

export async function createPocServer(config: ServerConfig, options: {
  authority: OfficeAuthority;
  store?: DocumentStore;
  apiRouter?: Router;
  errorHandler?: ErrorRequestHandler;
  onClose?: () => Promise<void>;
  loginUrl?: string;
}) {
  const publicOrigin = origin(config.publicOrigin);
  const login = new URL('/login', publicOrigin);
  login.searchParams.set('returnTo', '/home');
  const workspaceLoginUrl = options.loginUrl ?? login.toString();
  const workspace = options.authority;
  const mutate = <T>(operation: () => Promise<T>): Promise<T> => workspace.withMutation ? workspace.withMutation(operation) : operation();
  const store = options.store ?? new DocumentStore(config.dataDirectory);
  if (!options.store) await store.initialize();
  const rooms = new Rooms(store, workspace);
  const nativeRooms = new NativeOfficeRooms(store, workspace, publicOrigin);
  const app = express();
  app.disable('x-powered-by');
  const server = createServer(app);
  const sockets = new WebSocketServer({ noServer: true, maxPayload: Math.ceil(MAX_UPDATE_BYTES / 3) * 4 + 64 * 1024 });
  const heartbeat = new Map<import('ws').WebSocket, boolean>();
  const heartbeatTimer = setInterval(() => {
    for (const connection of sockets.clients) {
      if (heartbeat.get(connection) === false) { connection.terminate(); continue; }
      heartbeat.set(connection, false);
      connection.ping();
    }
  }, 30_000);
  heartbeatTimer.unref();
  let stopping = false;

  function cookie(request: Request): string { return sessionCookie(request.headers.cookie, workspace.cookieName); }
  function requireWriteOrigin(request: Request): void {
    if (request.headers.origin !== publicOrigin) throw new HttpError(403, 'ORIGIN_REJECTED', 'Use the configured same-origin POC page.');
  }
  async function kind(id: string, session: string, write = false) {
    return (await authorizeDocument(store, workspace, id, session, write)).record.kind ?? 'sheet';
  }
  async function createDocument(session: string, value: unknown) {
    if (!value || typeof value !== 'object' || Array.isArray(value)) throw invalid();
    const input = value as Record<string, unknown>;
    let documentKind;
    try { documentKind = officeKind(input.kind ?? 'sheet'); } catch { throw invalid('Unsupported Office document kind.'); }
    const { kind: _kind, ...fields } = input;
    return documentKind === 'sheet' ? rooms.create(session, fields) : nativeRooms.create(session, { ...fields, kind: documentKind });
  }

  app.use((_request, _response, next) => {
    if (stopping) { next(new HttpError(503, 'STOPPING', 'The community workspace is stopping.')); return; }
    next();
  });
  app.use('/poc', (request, response, next) => {
    response.setHeader('Cache-Control', 'private, no-store');
    response.setHeader('X-Content-Type-Options', 'nosniff');
    if (stopping) return next(new HttpError(503, 'STOPPING', 'The POC is stopping.'));
    next();
  });
  app.get('/poc/health', (_request, response) => response.json({ ok: true, prototype: true, singleProcess: true }));
  app.get('/poc/api/config', (_request, response) => response.json({ workspaceLoginUrl, schemaVersion: 1, prototype: true }));
  app.get('/poc/api/session', async (request, response) => response.json({ authenticated: true, user: await workspace.session(cookie(request)), workspaceLoginUrl }));
  app.get('/poc/api/spaces', async (request, response) => response.json({ spaces: await workspace.spaces(cookie(request)) }));
  app.post('/poc/api/documents', express.json({ limit: '8kb', strict: true }), async (request, response) => {
    requireWriteOrigin(request);
    response.status(201).json(await createDocument(cookie(request), request.body));
  });
  app.get('/poc/api/documents/:id', async (request, response) => {
    const id = identifier(request.params.id), session = cookie(request);
    const documentKind = await kind(id, session);
    const bootstrap = documentKind === 'sheet' ? await rooms.bootstrap(id, session) : await nativeRooms.bootstrap(id, session);
    response.json({ ...bootstrap, workspaceLoginUrl });
  });
  app.get('/poc/api/documents/:id/content', async (request, response) => {
    response.json(await nativeRooms.snapshot(identifier(request.params.id), cookie(request)));
  });
  app.put('/poc/api/documents/:id/content', express.json({ limit: MAX_NATIVE_DOCUMENT_BYTES + 16_384, strict: true }), async (request, response) => {
    requireWriteOrigin(request);
    response.json(await nativeRooms.save(identifier(request.params.id), cookie(request), request.body));
  });
  app.post('/poc/api/documents/:id/commit', express.json({ limit: '3mb', strict: true }), async (request, response) => {
    requireWriteOrigin(request);
    const id = identifier(request.params.id), session = cookie(request);
    if (await kind(id, session, true) !== 'sheet') throw new HttpError(415, 'DOCUMENT_KIND_MISMATCH', 'This file uses the native Office snapshot API.');
    response.json(await rooms.commit(id, session, request.body));
  });

  app.post('/poc/api/documents/:id/assets', express.raw({ type: () => true, limit: MAX_ASSET_BYTES }), async (request, response) => {
    requireWriteOrigin(request);
    const id = identifier(request.params.id);
    const asset = await mutate(async () => {
      await rooms.authorize(id, cookie(request), true);
      if (!Buffer.isBuffer(request.body)) throw invalid('An image file is required.');
      const asset = await store.writeAsset(id, request.body, request.get('content-type') ?? '');
      await rooms.authorize(id, cookie(request), true);
      return asset;
    });
    response.status(201).json(asset);
  });
  app.get('/poc/api/documents/:id/assets/:assetId', async (request, response) => {
    const id = identifier(request.params.id);
    await rooms.authorize(id, cookie(request));
    const { record, bytes } = await store.asset(id, identifier(request.params.assetId));
    await rooms.authorize(id, cookie(request));
    response.setHeader('Content-Type', record.mimeType);
    response.setHeader('Content-Length', bytes.byteLength);
    response.send(Buffer.from(bytes));
  });

  app.post('/poc/api/documents/:id/validate-pptx', express.raw({ type: () => true, limit: '25mb' }), async (request, response) => {
    requireWriteOrigin(request);
    const id = identifier(request.params.id), session = cookie(request);
    if (await kind(id, session, true) !== 'slide') throw new HttpError(415, 'DOCUMENT_KIND_MISMATCH', 'PPTX validation belongs to a presentation file.');
    if (!Buffer.isBuffer(request.body) || request.get('content-type')?.split(';')[0] !== PPTX_TYPE) throw invalid('A PPTX file is required.');
    await validatePptx(request.body);
    await nativeRooms.authorize(id, session, true);
    response.json({ ok: true });
  });

  app.post('/poc/api/documents/:id/import', express.raw({ type: () => true, limit: '25mb' }), async (request, response) => {
    requireWriteOrigin(request);
    await mutate(async () => {
      const id = identifier(request.params.id);
      const sessionCookie = cookie(request);
      const documentKind = await kind(id, sessionCookie, true);
      if (documentKind === 'slide') throw new HttpError(422, 'CLIENT_CONVERSION_REQUIRED', '请在演示文稿编辑器中导入 PPTX，浏览器会先进行文件校验。');
      if (documentKind === 'doc') {
        if (!Buffer.isBuffer(request.body) || request.get('content-type')?.split(';')[0] !== DOCX_TYPE) throw invalid('A DOCX file is required.');
        const baseVersion = request.get('x-office-base-version');
        if (!baseVersion || !/^[a-f0-9]{64}$/u.test(baseVersion)) throw invalid('X-Office-Base-Version must identify the saved document being replaced.');
        const current = await nativeRooms.snapshot(id, sessionCookie);
        if (current.version !== baseVersion) throw new HttpError(409, 'DOCUMENT_CHANGED', '文件已被其他成员修改，请保留当前内容并重新确认导入。');
        const access = await nativeRooms.authorize(id, sessionCookie, true);
        const model = await importDocx(request.body, { documentId: id, title: access.title,
          writeAsset: async (bytes, metadata) => {
            await nativeRooms.authorize(id, sessionCookie, true);
            const asset = await store.writeAsset(id, bytes, metadata.mimeType);
            await nativeRooms.authorize(id, sessionCookie, true);
            return { assetId: asset.id, url: asset.url };
          },
        });
        const saved = await nativeRooms.replace(id, sessionCookie, model, baseVersion);
        response.json({ ...saved, warnings: [] });
        return;
      }
      if (!Buffer.isBuffer(request.body) || request.get('content-type')?.split(';')[0] !== XLSX_TYPE) throw invalid('An XLSX file is required.');
      if (request.body.byteLength > 20 * 1024 * 1024) throw new HttpError(413, 'INVALID_BODY', 'XLSX imports are limited to 20 MiB.');
      const { version } = await rooms.snapshot(id, sessionCookie);
      const model = await importXlsx(request.body, {
        writeAsset: async (bytes, metadata) => {
          await rooms.authorize(id, sessionCookie, true);
          const asset = await store.writeAsset(id, bytes, metadata.mimeType);
          return { assetId: asset.id, url: asset.url };
        },
      });
      const committedVersion = await rooms.replace(id, sessionCookie, model, version);
      response.json({ version: committedVersion, warnings: [] });
    });
  });
  app.get('/poc/api/documents/:id/export', async (request, response) => {
    const id = identifier(request.params.id);
    const sessionCookie = cookie(request);
    const documentKind = await kind(id, sessionCookie);
    if (documentKind === 'slide') throw new HttpError(422, 'CLIENT_CONVERSION_REQUIRED', '请在演示文稿编辑器中导出 PPTX。');
    if (documentKind === 'doc') {
      const saved = await nativeRooms.snapshot(id, sessionCookie);
      const bytes = await exportDocx(saved.model, { readAsset: async assetId => {
        await nativeRooms.authorize(id, sessionCookie);
        const asset = await store.asset(id, assetId);
        await nativeRooms.authorize(id, sessionCookie);
        return asset.bytes;
      } });
      const access = await nativeRooms.authorize(id, sessionCookie);
      response.attachment(`${access.title}.docx`);
      response.setHeader('Content-Type', DOCX_TYPE);
      response.setHeader('ETag', `"${saved.version}"`);
      response.send(Buffer.from(bytes));
      return;
    }
    const { model, version } = await rooms.snapshot(id, sessionCookie);
    const bytes = await exportXlsx(model, {
      readAsset: async (assetId) => {
        await rooms.authorize(id, sessionCookie);
        return (await store.asset(id, assetId)).bytes;
      },
    });
    await rooms.authorize(id, sessionCookie);
    response.setHeader('Content-Type', XLSX_TYPE);
    response.setHeader('Content-Disposition', 'attachment; filename="workbook.xlsx"');
    response.setHeader('ETag', `"${version}"`);
    response.send(Buffer.from(bytes));
  });
  app.use('/poc/api', (_request, response) => response.status(404).json({ error: { code: 'NOT_FOUND', message: 'The POC endpoint was not found.' } }));

  server.on('upgrade', (request, socket, head) => {
    socket.on('error', () => {});
    void (async () => {
      if (stopping || request.headers.origin !== publicOrigin) throw new HttpError(403, 'ORIGIN_REJECTED', 'Origin rejected.');
      const url = new URL(request.url ?? '/', publicOrigin);
      const match = /^\/poc\/ws\/([0-9a-f-]+)$/i.exec(url.pathname);
      if (!match || url.search) throw invalid('Invalid room URL.');
      const documentId = identifier(match[1]);
      const sessionCookie = sessionCookieHeader(request.headers.cookie);
      await rooms.authorize(documentId, sessionCookie);
      if (await kind(documentId, sessionCookie) !== 'sheet') throw new HttpError(415, 'DOCUMENT_KIND_MISMATCH', 'Native Office files do not use the spreadsheet WebSocket.');
      sockets.handleUpgrade(request, socket, head, (connection) => {
        const peer: Peer = { socket: connection, documentId, cookie: sessionCookie };
        let queued = 0;
        heartbeat.set(connection, true);
        connection.on('pong', () => heartbeat.set(connection, true));
        connection.on('close', () => { rooms.disconnect(peer); heartbeat.delete(connection); });
        connection.on('error', () => rooms.disconnect(peer));
        connection.on('message', (data: RawData, isBinary: boolean) => {
          if (stopping || isBinary) { connection.close(1003, 'A JSON text message is required.'); return; }
          if (queued >= 32) { connection.close(1013, 'The POC update queue is full.'); return; }
          queued += 1;
          void (async () => {
            const bytes = Array.isArray(data) ? Buffer.concat(data) : Buffer.from(data as ArrayBuffer);
            let value: unknown;
            try { value = JSON.parse(bytes.toString('utf8')); }
            catch { throw invalid('A JSON text message is required.'); }
            await rooms.message(peer, value);
          })().catch((error: unknown) => failPeer(peer, error)).finally(() => { queued -= 1; });
        });
        void rooms.connect(peer).catch((error: unknown) => failPeer(peer, error));
      });
    })().catch((error: unknown) => {
      const status = error instanceof HttpError ? error.status : 503;
      if (!socket.destroyed) socket.end(`HTTP/1.1 ${status} Rejected\r\nConnection: close\r\nContent-Length: 0\r\n\r\n`);
    });
  });

  const directory = config.staticDirectory;
  if (options.apiRouter) app.use('/api', options.apiRouter);
  if (directory && existsSync(resolve(directory, 'index.html'))) {
    app.use(express.static(directory));
    for (const path of ['/', '/poc', '/poc/', '/login', '/home']) app.get(path, (_request, response) => response.sendFile(resolve(directory, 'index.html')));
  }
  app.use((_request, response) => response.status(404).json({ error: { code: 'NOT_FOUND', message: 'The endpoint was not found.' } }));
  const errors: ErrorRequestHandler = (error: unknown, _request, response, _next) => {
    if (error instanceof HttpError) { response.status(error.status).json({ error: { code: error.code, message: error.message }, ...(error.status === 401 ? { workspaceLoginUrl } : {}) }); return; }
    if (error instanceof OfficeConversionError) { response.status(error.status).json({ error: { code: error.code, message: error.message } }); return; }
    if (error instanceof XlsxConversionError) {
      const status = error.code === 'XLSX_LIMIT' ? 413 : ['INVALID_XLSX', 'INVALID_DOCUMENT'].includes(error.code) ? 400 : 422;
      response.status(status).json({ error: { code: error.code, message: error.message } }); return;
    }
    const type = (error as { type?: unknown } | null)?.type;
    if (type === 'entity.too.large' || type === 'entity.parse.failed') {
      response.status(type === 'entity.too.large' ? 413 : 400).json({ error: { code: 'INVALID_BODY', message: 'The request body is invalid or too large.' } });
      return;
    }
    response.status(500).json({ error: { code: 'INTERNAL_ERROR', message: 'The POC could not complete this request.' } });
  };
  if (options.errorHandler) app.use(options.errorHandler);
  app.use(errors);

  function sessionCookieHeader(header: string | undefined) { return sessionCookie(header, workspace.cookieName); }

  let closePromise: Promise<void> | undefined;
  return {
    app, server, services: { rooms, nativeRooms, store, workspace },
    close(): Promise<void> {
      return closePromise ??= (async () => {
        stopping = true;
        clearInterval(heartbeatTimer);
        for (const connection of sockets.clients) connection.close(1001, 'Server is stopping.');
        for (const connection of sockets.clients) connection.terminate();
        // Drain active HTTP imports/uploads before releasing the data-directory lock.
        if (server.listening) await new Promise<void>((done, reject) => server.close((error) => error ? reject(error) : done()));
        await rooms.close();
        await nativeRooms.close();
        for (const connection of sockets.clients) connection.terminate();
        await new Promise<void>((done) => sockets.close(() => done()));
        await options.onClose?.();
        await store.close();
      })();
    },
  };
}

function failPeer(peer: Peer, error: unknown): void {
  const known = error instanceof HttpError;
  if (peer.socket.readyState === 1) peer.socket.send(JSON.stringify({ type: 'error', code: known ? error.code : 'UPDATE_REJECTED', message: known ? error.message : 'The update was not saved.' }));
  peer.socket.close(known && error.status < 500 ? 1008 : 1011, 'The update was not accepted.');
}
