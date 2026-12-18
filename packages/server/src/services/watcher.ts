import { existsSync, lstatSync, readdirSync, readFileSync, renameSync, statSync, writeFileSync } from 'node:fs';
import path from 'node:path';
import type { DatabaseSync } from 'node:sqlite';
import type { AppSettings, DriveSourceConfig, WatcherStatus } from '@watchtower/shared';
import { enabledSources } from '../adapters/common.js';
import { getAdapter, type DriveAdapter } from '../adapters/index.js';
import { pruneStateDb, withMetaDb, withStateDb } from '../db/database.js';
import { getScopesAndMeta, lineage } from '../db/queries.js';
import { loadSettings } from './settings.js';
import type { AutoIntelligenceService } from './automation.js';
import type { SharePointAuthMonitor } from './sharepoint-monitor.js';
import type { SseHub } from './sse-hub.js';
import { discoverLocalTeamsIndexedDbPath } from './teams-idb.js';
import { scanAndStoreTeamsMeetings } from './teams-meetings.js';
import { ingestPushEvents } from './tree-sync.js';

export function resolveLocalFilePath(
  settings: AppSettings,
  meta: DatabaseSync,
  itemId: number,
): string | null {
  const chain = lineage(meta, itemId);
  const root = chain[0];
  if (!root || root.parent_id !== 0 || chain.at(-1)?.is_folder) return null;
  const sourceId = meta
    .prepare('SELECT value FROM meta_info WHERE key=?')
    .get('source:' + root.scope_key)?.value;
  const candidates = settings.driveSources.filter(
    (s) =>
      s.enabled &&
      s.mountRootPath &&
      (sourceId
        ? s.id === sourceId
        : !s.includeRootFolders?.length || s.includeRootFolders.includes(root.name)),
  );
  const source = candidates[0];
  if (!source?.mountRootPath || candidates.length !== 1 || !path.isAbsolute(source.mountRootPath))
    return null;
  let result = path.resolve(source.mountRootPath);
  if (source.adapter === 'generic-filesystem' && !source.includeRootFolders?.length) chain.shift();
  for (const { name } of chain) {
    if (!name || name === '.' || name === '..' || /[\\/:\0]/.test(name)) return null;
    result = path.join(result, name);
    try {
      if (lstatSync(result).isSymbolicLink()) return null;
    } catch (error) {
      if ((error as NodeJS.ErrnoException).code !== 'ENOENT') return null;
    }
  }
  return result;
}
function fingerprint(source: DriveSourceConfig) {
  const file = source.adapter === 'macos-onedrive-dbfs' ? source.dbfsPath : source.syncDbPath;
  if (!file || source.adapter === 'generic-filesystem') return null;
  return [file, file + '-wal']
    .map((p) => {
      const stat = statSync(p, { bigint: true, throwIfNoEntry: false });
      return stat ? [stat.ino, stat.size, stat.mtimeNs].join(':') : 'missing';
    })
    .join('|');
}
function teamsFingerprint(dir: string): string | null {
  try {
    const current = statSync(path.join(dir, 'CURRENT'), { bigint: true, throwIfNoEntry: false });
    if (!current) return null;
    const parts = [`CURRENT:${current.size}:${current.mtimeNs}`];
    for (const name of readdirSync(dir)) {
      if (!name.endsWith('.log') && !name.startsWith('MANIFEST-')) continue;
      const st = statSync(path.join(dir, name), { bigint: true, throwIfNoEntry: false });
      if (st) parts.push(`${name}:${st.size}:${st.mtimeNs}`);
    }
    return parts.sort().join('|');
  } catch {
    return null;
  }
}

interface Task {
  source: DriveSourceConfig;
  adapter: DriveAdapter;
  cursor: number | null;
  stamp?: string | null;
  timer?: NodeJS.Timeout;
  online: boolean;
  lastPollAt: number;
  lastError?: string;
}
export class LiveWatcherService {
  private readonly cursorFile: string;
  private tasks = new Map<string, Task>();
  private cursors: Record<string, number> = {};
  private generation = 0;
  private teamsTimer?: NodeJS.Timeout;
  private teamsStamp: string | null = null;
  private lastTeamsScanMs = 0;
  private pruneTimer?: NodeJS.Timeout;
  constructor(
    private readonly stateDbPath: string,
    private readonly metaDbPath: string,
    private readonly hub: SseHub,
    private readonly autoIntel?: AutoIntelligenceService,
    private readonly spMonitor?: SharePointAuthMonitor,
  ) {
    this.cursorFile = path.join(path.dirname(stateDbPath), '.watcher_cursor.json');
  }
  async start(settings = withStateDb(this.stateDbPath, loadSettings, true)) {
    this.stop();
    const generation = this.generation;
    try {
      this.cursors = JSON.parse(readFileSync(this.cursorFile, 'utf8')) ?? {};
    } catch {
      this.cursors = {};
    }
    const meta = existsSync(this.metaDbPath)
      ? withMetaDb(this.metaDbPath, (db) =>
          Object.fromEntries(
            db
              .prepare(
                "SELECT key,value FROM meta_info WHERE key LIKE 'cursor:%' OR key='total_nodes'",
              )
              .all()
              .map((r) => [String(r.key), Number(r.value)]),
          ),
        )
      : {};
    let activeNodes = meta.total_nodes ?? 0;
    if (existsSync(this.metaDbPath)) {
      try {
        activeNodes = withMetaDb(this.metaDbPath, (metaDb) =>
          withStateDb(
            this.stateDbPath,
            (stateDb) => Number(getScopesAndMeta(metaDb, stateDb).meta.total_nodes) || 0,
            true,
          ),
        );
      } catch {
        /* Fallback to meta.total_nodes if state DB is unavailable. */
      }
    }
    this.hub.setIndexedNodes(activeNodes);
    for (const source of enabledSources(settings.driveSources)) {
      const saved = this.cursors[source.id] ?? meta['cursor:' + source.id];
      this.tasks.set(source.id, {
        source,
        adapter: getAdapter(source.adapter),
        cursor: Number.isSafeInteger(saved) ? (saved ?? null) : null,
        online: false,
        lastPollAt: 0,
      });
    }
    await Promise.all([...this.tasks.values()].map((task) => this.tick(task, generation)));
    try {
      withStateDb(this.stateDbPath, (db) => pruneStateDb(db));
    } catch {
      /* Best-effort startup retention pruning. */
    }
    this.startTeamsWatch(settings, generation);
    this.autoIntel?.startScheduler();
    this.spMonitor?.start();
    this.pruneTimer = setInterval(
      () => {
        if (generation !== this.generation) return;
        try {
          withStateDb(this.stateDbPath, (db) => pruneStateDb(db));
        } catch {
          /* Best-effort periodic retention pruning. */
        }
      },
      6 * 3600 * 1000,
    );
    this.pruneTimer.unref();
  }
  stop() {
    this.generation++;
    for (const task of this.tasks.values()) clearTimeout(task.timer);
    this.tasks.clear();
    if (this.teamsTimer) clearInterval(this.teamsTimer);
    this.teamsTimer = undefined;
    this.teamsStamp = null;
    if (this.pruneTimer) clearInterval(this.pruneTimer);
    this.pruneTimer = undefined;
    this.autoIntel?.stop();
    this.spMonitor?.stop();
    this.hub.updateWatcherStatus({
      connected: false,
      online: false,
      pid: null,
      mode: null,
      active_adapters: [],
    });
  }
  private startTeamsWatch(settings: AppSettings, generation: number) {
    if (settings.teams?.enabled === false) return;
    const teamsDir = settings.teams?.indexedDbPath?.trim() || discoverLocalTeamsIndexedDbPath();
    if (!teamsDir) return;
    this.teamsStamp = teamsFingerprint(teamsDir);
    this.lastTeamsScanMs = Date.now();
    this.teamsTimer = setInterval(() => {
      if (generation !== this.generation) return;
      const nextStamp = teamsFingerprint(teamsDir);
      if (!nextStamp || nextStamp === this.teamsStamp) return;
      // Debounce active Teams chat writes: scan at most once every 2 minutes when changed.
      if (Date.now() - this.lastTeamsScanMs < 120_000) return;
      this.teamsStamp = nextStamp;
      this.lastTeamsScanMs = Date.now();
      try {
        const res = withStateDb(this.stateDbPath, (stateDb) =>
          scanAndStoreTeamsMeetings(stateDb, loadSettings(stateDb), teamsDir),
        );
        this.hub.broadcast('teams_updated', {
          total: res.total,
          last_scanned_at: res.last_scanned_at,
        });
      } catch {
        /* Ignore transient lock/compaction errors; retry on next change. */
      }
    }, 30_000);
    this.teamsTimer.unref();
  }
  async restart(settings?: AppSettings) {
    await this.start(settings);
  }
  private async tick(task: Task, generation: number) {
    const { source } = task;
    try {
      const stamp = fingerprint(source);
      if (stamp === null || task.stamp !== stamp) {
        const { events, maxAnchor } =
          task.cursor === null
            ? { events: [], maxAnchor: await task.adapter.getLatestCursor(source) }
            : await task.adapter.pollChanges(source, task.cursor, { metaDbPath: this.metaDbPath });
        if (generation !== this.generation) return;
        if (events.length) {
          const pushed = ingestPushEvents(this.stateDbPath, this.metaDbPath, this.hub, {
            source: source.adapter,
            sourceId: source.id,
            events,
            anchor: maxAnchor,
            pid: process.pid,
          });
          if (pushed.watched_alerts.length) {
            this.autoIntel?.enqueueWatchedEvents(pushed.watched_alerts);
          }
        }
        if (
          source.adapter !== 'generic-filesystem' ||
          events.length ||
          this.cursors[source.id] === undefined
        ) {
          this.cursors[source.id] = maxAnchor;
          const tmp = this.cursorFile + '.tmp';
          writeFileSync(tmp, JSON.stringify(this.cursors), { mode: 0o600 });
          renameSync(tmp, this.cursorFile);
        }
        task.cursor = maxAnchor;
        task.stamp = stamp;
      }
      task.online = true;
      task.lastPollAt = Math.floor(Date.now() / 1000);
      task.lastError = undefined;
    } catch (error) {
      if (generation !== this.generation) return;
      task.online = false;
      task.lastPollAt = Math.floor(Date.now() / 1000);
      task.lastError = error instanceof Error ? error.message : String(error);
      task.adapter = getAdapter(source.adapter);
      console.warn(
        'Drive polling failed',
        source.id,
        (error as NodeJS.ErrnoException).code ?? 'unavailable',
      );
    }
    if (generation !== this.generation) return;
    const active_adapters = [...this.tasks.values()]
      .filter((t) => t.online)
      .map((t) => t.source.adapter);
    const sources: NonNullable<WatcherStatus['sources']> = {};
    for (const [id, t] of this.tasks) {
      sources[id] = {
        online: t.online,
        last_poll_at: t.lastPollAt,
        ...(t.lastError ? { last_error: t.lastError } : {}),
      };
    }
    this.hub.heartbeat({
      connected: !!active_adapters.length,
      online: !!active_adapters.length,
      anchor: task.cursor,
      pid: process.pid,
      mode: 'local',
      active_adapters,
      sources,
    });
    task.timer = setTimeout(
      () => void this.tick(task, generation),
      Math.max(50, source.pollIntervalMs ?? 2000),
    );
    task.timer.unref();
  }
}
