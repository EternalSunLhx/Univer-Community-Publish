import { fileURLToPath } from 'node:url';
import { createCommunityServer } from './community/runtime.js';
import { loadServerConfig } from './config.js';

const config = loadServerConfig();
config.staticDirectory ??= fileURLToPath(new URL('../client/', import.meta.url));
const application = await createCommunityServer(config);
await new Promise<void>((done, reject) => {
  application.server.once('error', reject);
  application.server.listen(config.port, config.host, () => {
    application.server.off('error', reject);
    done();
  });
});
console.info(`Community Office POC listening on ${config.host}:${config.port}; one process per data directory.`);
let stopping = false;
async function stop() {
  if (stopping) return;
  stopping = true;
  try { await application.close(); }
  catch { process.exitCode = 1; }
}
process.on('SIGTERM', () => { void stop(); });
process.on('SIGINT', () => { void stop(); });
