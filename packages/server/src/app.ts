import { existsSync } from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import cors from '@fastify/cors';
import fastifyStatic from '@fastify/static';
import Fastify, { type FastifyInstance } from 'fastify';
import { ensureMetaSchema, initStateDb, resolveDataDir, withMetaDb, withStateDb } from './db/database.js';
import { getScopesAndMeta } from './db/queries.js';
import { registerApiRoutes } from './routes/api.js';
import { AutoIntelligenceService } from './services/automation.js';
import { SharePointAuthMonitor } from './services/sharepoint-monitor.js';
import { SseHub } from './services/sse-hub.js';
import { LiveWatcherService } from './services/watcher.js';

const REPO_ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '../../..');

export interface CreateAppOptions {
  dataDir?: string;
  metaDbPath?: string;
  stateDbPath?: string;
  staticDir?: string | null;
  enableWatcher?: boolean;
  logger?: boolean;
}

export interface WatchtowerApp {
  app: FastifyInstance;
  hub: SseHub;
  watcher?: LiveWatcherService;
  autoIntel: AutoIntelligenceService;
  spMonitor: SharePointAuthMonitor;
  dataDir: string;
  metaDbPath: string;
  stateDbPath: string;
  startWatcher: () => Promise<void>;
  close: () => Promise<void>;
}

export async function createApp(options: CreateAppOptions = {}): Promise<WatchtowerApp> {
  const dataDir = resolveDataDir(options.dataDir);
  const metaDbPath = options.metaDbPath ?? path.join(dataDir, 'onedrive_virtual_meta.db');
  const stateDbPath = options.stateDbPath ?? path.join(dataDir, 'watchlist_state.db');

  initStateDb(stateDbPath);
  ensureMetaSchema(metaDbPath);

  const hub = new SseHub();
  const initialNodes = withMetaDb(metaDbPath, (metaDb) =>
    withStateDb(
      stateDbPath,
      (stateDb) => {
        const { meta } = getScopesAndMeta(metaDb, stateDb);
        const parsed = Number(meta.total_nodes);
        if (Number.isFinite(parsed) && parsed >= 0) return parsed;
        return Number(metaDb.prepare('SELECT count(*) n FROM items').get()?.n ?? 0);
      },
      true,
    ),
  );
  hub.setIndexedNodes(initialNodes);

  const autoIntel = new AutoIntelligenceService(stateDbPath, metaDbPath, hub);
  const spMonitor = new SharePointAuthMonitor(stateDbPath, metaDbPath, hub);
  const watcher =
    options.enableWatcher !== false
      ? new LiveWatcherService(stateDbPath, metaDbPath, hub, autoIntel, spMonitor)
      : undefined;

  const app = Fastify({ logger: options.logger ?? false });
  await app.register(cors, { origin: true });

  const timings = new WeakMap<object, number>();
  app.addHook('onRequest', (req, _reply, done) => {
    if (req.url.startsWith('/api/') && !req.url.startsWith('/api/events')) {
      timings.set(req, performance.now());
    }
    done();
  });
  app.addHook('onResponse', (req, _reply, done) => {
    const start = timings.get(req);
    if (start !== undefined) {
      hub.recordRequest(performance.now() - start);
    }
    done();
  });

  registerApiRoutes(app, { stateDbPath, metaDbPath, hub, watcher, autoIntel, spMonitor });

  const resolvedStaticDir =
    options.staticDir === null
      ? null
      : (options.staticDir ?? path.join(REPO_ROOT, 'packages/web/dist'));

  if (resolvedStaticDir && existsSync(path.join(resolvedStaticDir, 'index.html'))) {
    await app.register(fastifyStatic, {
      root: resolvedStaticDir,
      prefix: '/',
      wildcard: true,
    });
    app.setNotFoundHandler((req, reply) => {
      if (req.url.startsWith('/api/')) {
        return reply.code(404).send({ message: 'API 接口不存在' });
      }
      if (req.url.startsWith('/assets/')) {
        return reply.code(404).send({ message: '静态资源不存在' });
      }
      return reply.sendFile('index.html');
    });
  } else {
    app.setNotFoundHandler((req, reply) => {
      if (req.url.startsWith('/api/')) {
        return reply.code(404).send({ message: 'API 接口不存在' });
      }
      return reply
        .code(200)
        .type('text/plain; charset=utf-8')
        .send('Watchtower API 运行中。请执行 pnpm build 构建前端或使用 pnpm dev 启动开发模式。');
    });
  }

  return {
    app,
    hub,
    watcher,
    autoIntel,
    spMonitor,
    dataDir,
    metaDbPath,
    stateDbPath,
    async startWatcher() {
      if (watcher) await watcher.start();
    },
    async close() {
      watcher?.stop();
      autoIntel.stop();
      spMonitor.stop();
      await app.close();
    },
  };
}
