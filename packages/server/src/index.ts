import { existsSync } from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { createApp } from './app.js';
import { withStateDb } from './db/database.js';
import { loadSettings } from './services/settings.js';

const REPO_ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '../../..');
const DOTENV_PATH = path.join(REPO_ROOT, '.env');
if (existsSync(DOTENV_PATH) && typeof process.loadEnvFile === 'function') {
  try {
    process.loadEnvFile(DOTENV_PATH);
  } catch {
    /* Ignore unreadable optional .env file. */
  }
}

const HOST = process.env.WATCHTOWER_HOST || '127.0.0.1';
const PORT = Number(process.env.WATCHTOWER_PORT || process.env.PORT || 8765);

async function main() {
  const server = await createApp({ enableWatcher: true });
  await server.startWatcher();

  const address = await server.app.listen({ host: HOST, port: PORT });
  const settings = withStateDb(server.stateDbPath, loadSettings, true);
  const enabledSources = settings.driveSources.filter((s) => s.enabled);
  const perf = server.hub.getPerfMetrics();

  console.log('');
  console.log('┌──────────────────────────────────────────────────────────────┐');
  console.log('│  Watchtower · Enterprise Cloud Drive Intelligence (Node 24)  │');
  console.log('├──────────────────────────────────────────────────────────────┤');
  console.log(`│  Web UI & API : ${address}`);
  console.log(`│  Data Dir     : ${server.dataDir}`);
  console.log(`│  Indexed Nodes: ${perf.indexed_nodes.toLocaleString()}`);
  console.log(
    `│  Live Sources : ${enabledSources.map((s) => `${s.label} (${s.adapter})`).join(', ') || 'None (configure in Settings)'}`,
  );
  console.log('└──────────────────────────────────────────────────────────────┘');
  console.log('');

  let closing = false;
  const shutdown = (signal: string) => {
    if (closing) return;
    closing = true;
    console.log(`\n[watchtower] Received ${signal}, shutting down cleanly...`);
    void server.close().finally(() => process.exit(0));
  };

  process.once('SIGINT', () => shutdown('SIGINT'));
  process.once('SIGTERM', () => shutdown('SIGTERM'));
}

main().catch((error: unknown) => {
  console.error('[watchtower] Fatal startup error:', error);
  process.exit(1);
});
