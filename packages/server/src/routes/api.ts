import { statSync } from 'node:fs';
import type { FastifyInstance } from 'fastify';
import type {
  AppSettings,
  CloudVersionsResponse,
  DigestRequest,
  DriveSourceConfig,
  LlmConfig,
  SharePointAuthConfig,
  WatchItem,
  WebhookConfig,
} from '@watchtower/shared';
import { removeSourceFromMeta } from '../adapters/common.js';
import {
  browseLocalPath,
  discoverLocalDriveSources,
  inspectDriveSourceRoots,
  pickNativeLocalPath,
} from '../adapters/discovery.js';
import { now, openMetaDb, openStateDb, withMetaDb, withStateDb } from '../db/database.js';
import {
  deleteWatchItem,
  getDisabledScopeKeys,
  getDriveSourceStatuses,
  getScopesAndMeta,
  listWatchlist,
  markUpdatesRead,
  queryChildren,
  queryInfiniteUpdates,
  queryItemByPath,
  queryItemDetail,
  queryLargeItems,
  queryRecentItems,
  queryUpdateFilterOptions,
  searchItems,
  upsertWatchItem,
} from '../db/queries.js';
import { computeTagPulse, computeTeamFocusMatrix } from '../services/analytics.js';
import {
  loadDigestScheduleState,
  runScheduledDigestNow,
  type AutoIntelligenceService,
} from '../services/automation.js';
import {
  analyzeDocumentDiff,
  analyzeSharePointVersionDiff,
  compareTwoDocuments,
  getCachedDiffResult,
  isDiffSupported,
  previewDocument,
  testLlmConnection,
} from '../services/diff-engine.js';
import { enrichDigestDiffs, generateTagDigest, sendDigestWebhook } from '../services/digest.js';
import { loadSettings, saveSettings } from '../services/settings.js';
import {
  extractSharePointGuid,
  listSharePointVersions,
  testSharePointConnection,
} from '../services/sharepoint.js';
import {
  computeSharePointAuthStatus,
  loadSharePointAuthState,
  type SharePointAuthMonitor,
} from '../services/sharepoint-monitor.js';
import {
  rebuildSingleSourceSnapshot,
  rebuildSnapshotFromSettings,
} from '../services/snapshot.js';
import type { SseHub } from '../services/sse-hub.js';
import {
  fetchTeamsTranscriptFromSharePointApi,
  getStoredTeamsMeeting,
  getStoredTeamsTranscript,
  listStoredTeamsMeetings,
  saveAndInterpretTeamsTranscript,
  scanAndStoreTeamsMeetings,
  searchStoredTeamsMeetings,
  updateTeamsMeetingTags,
} from '../services/teams-meetings.js';
import { ingestPushEvents, type PushEvent } from '../services/tree-sync.js';
import { resolveLocalFilePath, type LiveWatcherService } from '../services/watcher.js';

export interface ApiContext {
  stateDbPath: string;
  metaDbPath: string;
  hub: SseHub;
  watcher?: LiveWatcherService;
  autoIntel?: AutoIntelligenceService;
  spMonitor?: SharePointAuthMonitor;
}

function intParam(raw: unknown, fallback: number, min: number, max: number): number {
  const parsed = Number(raw);
  if (!Number.isFinite(parsed)) return fallback;
  return Math.min(max, Math.max(min, Math.trunc(parsed)));
}

function positiveInt(raw: unknown): number | null {
  const parsed = Number(raw);
  if (!Number.isSafeInteger(parsed) || parsed <= 0) return null;
  return parsed;
}

function boolParam(raw: unknown): boolean {
  if (typeof raw === 'boolean') return raw;
  if (typeof raw === 'number') return raw !== 0;
  if (typeof raw === 'string') return ['1', 'true', 'yes'].includes(raw.toLowerCase());
  return false;
}

function stringParam(raw: unknown): string {
  return typeof raw === 'string' ? raw.trim() : '';
}

function errorMessage(error: unknown, fallback: string): string {
  return error instanceof Error && error.message ? error.message : fallback;
}

export function registerApiRoutes(app: FastifyInstance, ctx: ApiContext) {
  const { stateDbPath, metaDbPath, hub } = ctx;
  let rebuilding = false;
  const rebuildingSources = new Set<string>();

  const fileSizeMb = (p: string): number => {
    let bytes = 0;
    for (const candidate of [p, `${p}-wal`, `${p}-shm`]) {
      const st = statSync(candidate, { throwIfNoEntry: false });
      if (st) bytes += st.size;
    }
    return Math.round((bytes / (1024 * 1024)) * 100) / 100;
  };

  const getPerfWithStorage = (indexedNodes?: number) => {
    const base = hub.getPerfMetrics(indexedNodes);
    try {
      const meta_db_mb = fileSizeMb(metaDbPath);
      const state_db_mb = fileSizeMb(stateDbPath);
      const counts = withStateDb(
        stateDbPath,
        (stateDb) => ({
          update_events_rows: Number(
            stateDb.prepare('SELECT count(*) n FROM update_events').get()?.n ?? 0,
          ),
          diff_cache_rows: Number(
            stateDb.prepare('SELECT count(*) n FROM doc_diff_cache').get()?.n ?? 0,
          ),
          teams_meetings_rows: Number(
            stateDb.prepare('SELECT count(*) n FROM teams_meetings').get()?.n ?? 0,
          ),
        }),
        true,
      );
      return {
        ...base,
        storage: {
          meta_db_mb,
          state_db_mb,
          total_db_mb: Math.round((meta_db_mb + state_db_mb) * 100) / 100,
          ...counts,
        },
      };
    } catch {
      return base;
    }
  };

  app.get('/api/health', () => ({
    ok: true,
    uptime_sec: Math.floor(process.uptime()),
    watcher: hub.getWatcherStatus(),
  }));

  app.get('/api/roots', () => {
    const watcher = hub.getWatcherStatus();
    const { data, source_statuses, sharepoint_status } = withMetaDb(metaDbPath, (metaDb) =>
      withStateDb(
        stateDbPath,
        (stateDb) => ({
          data: getScopesAndMeta(metaDb, stateDb),
          source_statuses: getDriveSourceStatuses(metaDb, stateDb, watcher),
          sharepoint_status: ctx.spMonitor
            ? ctx.spMonitor.getStatus(stateDb)
            : computeSharePointAuthStatus(loadSettings(stateDb), loadSharePointAuthState(stateDb)),
        }),
        true,
      ),
    );
    const totalNodes = Number(data.meta.total_nodes);
    if (Number.isFinite(totalNodes) && totalNodes >= 0) hub.setIndexedNodes(totalNodes);
    return {
      ...data,
      watcher,
      perf: getPerfWithStorage(Number.isFinite(totalNodes) ? totalNodes : undefined),
      source_statuses,
      sharepoint_status,
    };
  });

  app.get<{
    Querystring: {
      parent_id?: string;
      source_id?: string;
      tag?: string;
      sort?: string;
      order?: string;
      filter?: string;
      offset?: string;
      limit?: string;
    };
  }>('/api/children', (req) => {
    const parentId = intParam(req.query.parent_id, 0, 0, Number.MAX_SAFE_INTEGER);
    const offset = intParam(req.query.offset, 0, 0, 1_000_000);
    const limit = intParam(req.query.limit, 300, 1, 1000);
    return withMetaDb(metaDbPath, (metaDb) =>
      withStateDb(
        stateDbPath,
        (stateDb) =>
          queryChildren(metaDb, stateDb, {
            parentId,
            sourceId: stringParam(req.query.source_id) || undefined,
            tag: stringParam(req.query.tag) || undefined,
            sort: stringParam(req.query.sort) || undefined,
            order: stringParam(req.query.order) || undefined,
            filter: stringParam(req.query.filter) || undefined,
            offset,
            limit,
          }),
        true,
      ),
    );
  });

  app.get<{ Querystring: { id?: string } }>('/api/item', (req, reply) => {
    const id = positiveInt(req.query.id);
    if (!id) return reply.code(400).send({ message: '无效的节点 ID' });
    const detail = withMetaDb(metaDbPath, (metaDb) =>
      withStateDb(stateDbPath, (stateDb) => queryItemDetail(metaDb, stateDb, id), true),
    );
    if (!detail) return reply.code(404).send({ message: '未找到指定节点' });
    return detail;
  });

  app.get<{ Querystring: { path?: string; fallback_parent?: string } }>(
    '/api/item/by-path',
    (req, reply) => {
      const targetPath = stringParam(req.query.path);
      if (!targetPath) return reply.code(400).send({ message: '缺少有效的路径参数 path' });
      const fallbackParent = boolParam(req.query.fallback_parent);
      const detail = withMetaDb(metaDbPath, (metaDb) =>
        withStateDb(
          stateDbPath,
          (stateDb) => queryItemByPath(metaDb, stateDb, targetPath, { fallbackParent }),
          true,
        ),
      );
      if (!detail) return reply.code(404).send({ message: `未在当前云盘索引中找到路径：${targetPath}` });
      return detail;
    },
  );

  app.get<{ Querystring: { q?: string; limit?: string } }>('/api/search', (req) => {
    const q = stringParam(req.query.q);
    if (!q) return { items: [], truncated: false, elapsed_ms: 0 };
    const limit = intParam(req.query.limit, 120, 1, 500);
    return withMetaDb(metaDbPath, (metaDb) =>
      withStateDb(
        stateDbPath,
        (stateDb) => searchItems(metaDb, q, limit, getDisabledScopeKeys(metaDb, stateDb)),
        true,
      ),
    );
  });

  app.get<{ Querystring: { hours?: string; limit?: string } }>('/api/recent', (req) => {
    const hours = intParam(req.query.hours, 72, 1, 8760);
    const limit = intParam(req.query.limit, 120, 1, 500);
    return {
      items: withMetaDb(metaDbPath, (metaDb) =>
        withStateDb(
          stateDbPath,
          (stateDb) => queryRecentItems(metaDb, hours, limit, getDisabledScopeKeys(metaDb, stateDb)),
          true,
        ),
      ),
    };
  });

  app.get<{ Querystring: { min_mb?: string; limit?: string } }>('/api/large', (req) => {
    const minMb = intParam(req.query.min_mb, 50, 0, 100_000);
    const limit = intParam(req.query.limit, 120, 1, 500);
    return {
      items: withMetaDb(metaDbPath, (metaDb) =>
        withStateDb(
          stateDbPath,
          (stateDb) => queryLargeItems(metaDb, minMb, limit, getDisabledScopeKeys(metaDb, stateDb)),
          true,
        ),
      ),
    };
  });

  app.get('/api/watchlist', () => {
    const items = withMetaDb(metaDbPath, (metaDb) =>
      withStateDb(stateDbPath, (stateDb) => listWatchlist(stateDb, metaDb), true),
    );
    return { items, total: items.length };
  });

  app.post<{
    Body: {
      item_id?: number;
      tags?: unknown;
      description?: string;
      include_subfolders?: boolean;
      silent_days?: number;
    };
  }>('/api/watchlist', (req, reply) => {
    const itemId = positiveInt(req.body?.item_id);
    if (!itemId) return reply.code(400).send({ message: '缺少有效的 item_id' });
    const silentDays =
      req.body?.silent_days !== undefined ? intParam(req.body.silent_days, 0, 0, 365) : undefined;
    try {
      const result = withMetaDb(metaDbPath, (metaDb) =>
        withStateDb(stateDbPath, (stateDb) => {
          const watch: WatchItem = upsertWatchItem(stateDb, metaDb, {
            item_id: itemId,
            tags: req.body?.tags,
            description: req.body?.description,
            include_subfolders: req.body?.include_subfolders,
            silent_days: silentDays,
          });
          const count = listWatchlist(stateDb).length;
          return { watch, count };
        }),
      );
      hub.broadcast('watchlist_changed', {
        item_id: itemId,
        watch_count: result.count,
        changed_at: now(),
      });
      return { ok: true, watch: result.watch };
    } catch (error) {
      return reply.code(404).send({ message: errorMessage(error, '保存关注项失败') });
    }
  });

  app.delete<{ Querystring: { id?: string; item_id?: string } }>('/api/watchlist', (req, reply) => {
    const id = positiveInt(req.query.id);
    const itemId = positiveInt(req.query.item_id);
    if (!id && !itemId) return reply.code(400).send({ message: '缺少 id 或 item_id 参数' });
    const result = withStateDb(stateDbPath, (stateDb) => {
      const deleted = deleteWatchItem(stateDb, {
        id: id ?? undefined,
        item_id: itemId ?? undefined,
      });
      const count = listWatchlist(stateDb).length;
      return { deleted, count };
    });
    hub.broadcast('watchlist_changed', {
      item_id: itemId ?? undefined,
      watch_count: result.count,
      changed_at: now(),
    });
    return { ok: true, deleted: result.deleted };
  });

  app.get<{
    Querystring: {
      offset?: string;
      limit?: string;
      watched_only?: string;
      modified_by?: string;
      action?: string;
      tag?: string;
    };
  }>('/api/updates', (req) => {
    const offset = intParam(req.query.offset, 0, 0, 10_000_000);
    const limit = intParam(req.query.limit, 100, 1, 500);
    const watchedOnly = boolParam(req.query.watched_only);
    const modifiedBy = stringParam(req.query.modified_by) || undefined;
    const action = stringParam(req.query.action) || undefined;
    const tag = stringParam(req.query.tag) || undefined;
    return withMetaDb(metaDbPath, (metaDb) =>
      withStateDb(
        stateDbPath,
        (stateDb) =>
          queryInfiniteUpdates(stateDb, metaDb, {
            offset,
            limit,
            watchedOnly,
            modifiedBy,
            action,
            tag,
            watcher: hub.getWatcherStatus(),
          }),
        true,
      ),
    );
  });

  app.get('/api/updates/filters', () =>
    withMetaDb(metaDbPath, (metaDb) =>
      withStateDb(stateDbPath, (stateDb) => queryUpdateFilterOptions(stateDb, metaDb), true),
    ),
  );

  app.post<{
    Body: {
      source?: string;
      sourceId?: string;
      anchor?: number;
      pid?: number;
      events?: PushEvent[];
    };
  }>('/api/updates/push', (req, reply) => {
    const events = req.body?.events;
    if (!Array.isArray(events)) {
      return reply.code(400).send({ message: 'events 必须是数组' });
    }
    const source = stringParam(req.body?.source) || 'push';
    const result = ingestPushEvents(stateDbPath, metaDbPath, hub, {
      source,
      sourceId: stringParam(req.body?.sourceId) || undefined,
      anchor: typeof req.body?.anchor === 'number' ? req.body.anchor : undefined,
      pid: typeof req.body?.pid === 'number' ? req.body.pid : undefined,
      events,
    });
    if (source !== 'simulate' && ctx.watcher && result.watched_alerts.length) {
      ctx.autoIntel?.enqueueWatchedEvents(result.watched_alerts);
    }
    return {
      ...result,
      watched_matches: result.watched,
    };
  });

  app.post<{ Body: { ids?: number[]; all?: boolean } }>('/api/updates/read', (req) => {
    const ids = Array.isArray(req.body?.ids)
      ? req.body.ids.filter((n): n is number => Number.isSafeInteger(n))
      : undefined;
    const all = Boolean(req.body?.all);
    const unread_watched = withStateDb(stateDbPath, (stateDb) =>
      markUpdatesRead(stateDb, { ids, all }),
    );
    hub.broadcast('unread_changed', { unread_watched });
    return { ok: true, unread_watched };
  });

  app.get('/api/watcher/status', () => hub.getWatcherStatus());

  app.get('/api/perf', () => getPerfWithStorage());

  app.get('/api/events', (req, reply) => {
    reply.hijack();
    const res = reply.raw;
    const origin = req.headers.origin;
    res.writeHead(200, {
      'Content-Type': 'text/event-stream; charset=utf-8',
      'Cache-Control': 'no-cache, no-transform',
      Connection: 'keep-alive',
      'X-Accel-Buffering': 'no',
      ...(origin ? { 'Access-Control-Allow-Origin': origin } : {}),
    });
    const remove = hub.addClient(res);
    const keepalive = setInterval(() => {
      if (res.destroyed || res.writableEnded) {
        clearInterval(keepalive);
        remove();
        return;
      }
      try {
        res.write(': keepalive\n\n');
      } catch {
        clearInterval(keepalive);
        remove();
      }
    }, 25_000);
    keepalive.unref();
    res.once('close', () => {
      clearInterval(keepalive);
      remove();
    });
  });

  app.get<{ Querystring: { window_days?: string; tags?: string; hotspot_scope?: string } }>(
    '/api/analytics/tag-pulse',
    (req) => {
      const windowDays = intParam(req.query.window_days, 7, 1, 365);
      const rawTags = stringParam(req.query.tags);
      const tags = rawTags
        ? rawTags
            .split(',')
            .map((t) => t.trim())
            .filter(Boolean)
        : undefined;
      const rawScope = stringParam(req.query.hotspot_scope);
      const hotspotScope =
        rawScope === 'all' || rawScope === 'watched' ? rawScope : undefined;
      return withMetaDb(metaDbPath, (metaDb) =>
        withStateDb(
          stateDbPath,
          (stateDb) => {
            const settings = loadSettings(stateDb);
            return computeTagPulse(stateDb, metaDb, {
              windowDays,
              tags,
              hotspotScope,
              settings,
              perf: hub.getPerfMetrics(),
            });
          },
          true,
        ),
      );
    },
  );

  app.get<{ Querystring: { window_days?: string } }>('/api/analytics/team-matrix', (req) => {
    const windowDays = intParam(req.query.window_days, 7, 1, 365);
    return withMetaDb(metaDbPath, (metaDb) =>
      withStateDb(
        stateDbPath,
        (stateDb) => computeTeamFocusMatrix(stateDb, metaDb, { windowDays }),
        true,
      ),
    );
  });

  app.get<{ Params: { itemId: string } }>('/api/diff/:itemId', (req, reply) => {
    const itemId = positiveInt(req.params.itemId);
    if (!itemId) return reply.code(400).send({ message: '无效的文件 ID' });
    const data = withMetaDb(metaDbPath, (metaDb) =>
      withStateDb(
        stateDbPath,
        (stateDb) => {
          const detail = queryItemDetail(metaDb, stateDb, itemId);
          if (!detail) return null;
          const settings = loadSettings(stateDb);
          const support = detail.item.is_folder
            ? { supported: false, reason: '文件夹不支持正文内容对比' }
            : isDiffSupported(detail.item.ext, detail.item.size, settings.maxDiffFileSizeMb);
          const result = getCachedDiffResult(stateDb, itemId);
          const snap = stateDb
            .prepare('SELECT updated_at, modified_by FROM doc_snapshots WHERE item_id=?')
            .get(itemId);
          const scopeRow = metaDb
            .prepare('SELECT web_url FROM scopes WHERE scope_key=?')
            .get(detail.item.scope_key);
          const siteUrl = typeof scopeRow?.web_url === 'string' ? scopeRow.web_url : '';
          const fileGuid = extractSharePointGuid(detail.item.etag);
          const spReady = Boolean(
            settings.sharepoint?.enabled &&
              settings.sharepoint.credential.trim() &&
              siteUrl &&
              fileGuid,
          );
          const siblings = detail.item.parent_id
            ? (
                metaDb
                  .prepare(
                    `SELECT id, name, ext, size, modified_by, mtime
                     FROM items
                     WHERE parent_id=? AND is_folder=0 AND id<>?
                     ORDER BY (lower(ext)=lower(?)) DESC, mtime DESC, name COLLATE NOCASE
                     LIMIT 40`,
                  )
                  .all(detail.item.parent_id, itemId, detail.item.ext) as Array<{
                  id: number;
                  name: string;
                  ext: string;
                  size: number;
                  modified_by: string;
                  mtime: number;
                }>
              )
                .filter((s) => isDiffSupported(s.ext, s.size, settings.maxDiffFileSizeMb).supported)
                .slice(0, 20)
            : [];
          return {
            result,
            supported: support.supported,
            reason: support.reason,
            item: {
              id: detail.item.id,
              name: detail.item.name,
              path: detail.item.path ?? '/' + detail.item.name,
              ext: detail.item.ext,
              size: detail.item.size,
              modified_by: detail.item.modified_by,
              materialized: Boolean(detail.item.materialized),
              mtime: detail.item.mtime,
            },
            has_snapshot: Boolean(snap),
            snapshot_updated_at: typeof snap?.updated_at === 'number' ? snap.updated_at : null,
            sharepoint_ready: spReady,
            sharepoint_site_url: siteUrl || undefined,
            siblings,
          };
        },
        true,
      ),
    );
    if (!data) return reply.code(404).send({ message: '未找到指定文件' });
    return data;
  });

  app.get<{ Params: { itemId: string } }>('/api/diff/:itemId/versions', async (req, reply) => {
    const itemId = positiveInt(req.params.itemId);
    if (!itemId) return reply.code(400).send({ message: '无效的文件 ID' });
    const prepared = withMetaDb(metaDbPath, (metaDb) =>
      withStateDb(
        stateDbPath,
        (stateDb) => {
          const detail = queryItemDetail(metaDb, stateDb, itemId);
          if (!detail) return null;
          const settings = loadSettings(stateDb);
          const scopeRow = metaDb
            .prepare('SELECT web_url FROM scopes WHERE scope_key=?')
            .get(detail.item.scope_key);
          const siteUrl = typeof scopeRow?.web_url === 'string' ? scopeRow.web_url : '';
          const guid = extractSharePointGuid(detail.item.etag) ?? '';
          return { item: detail.item, settings, siteUrl, guid };
        },
        true,
      ),
    );
    if (!prepared) return reply.code(404).send({ message: '未找到指定文件' });
    const configured = Boolean(
      prepared.settings.sharepoint?.enabled && prepared.settings.sharepoint.credential.trim(),
    );
    const supported = Boolean(!prepared.item.is_folder && prepared.siteUrl && prepared.guid);
    if (!supported || !configured || !prepared.settings.sharepoint) {
      const empty: CloudVersionsResponse = {
        supported,
        configured,
        site_url: prepared.siteUrl,
        file_guid: prepared.guid,
        versions: [],
      };
      return empty;
    }
    try {
      const versions = await listSharePointVersions(
        prepared.siteUrl,
        prepared.guid,
        prepared.settings.sharepoint,
      );
      const response: CloudVersionsResponse = {
        supported: true,
        configured: true,
        site_url: prepared.siteUrl,
        file_guid: prepared.guid,
        versions,
      };
      return response;
    } catch (error) {
      const response: CloudVersionsResponse = {
        supported: true,
        configured: true,
        site_url: prepared.siteUrl,
        file_guid: prepared.guid,
        versions: [],
        error: errorMessage(error, '拉取 SharePoint 历史版本失败'),
      };
      return response;
    }
  });

  app.post<{ Params: { itemId: string } }>('/api/preview/:itemId', async (req, reply) => {
    const itemId = positiveInt(req.params.itemId);
    if (!itemId) return reply.code(400).send({ message: '无效的文件 ID' });
    const prepared = withMetaDb(metaDbPath, (metaDb) =>
      withStateDb(
        stateDbPath,
        (stateDb) => {
          const detail = queryItemDetail(metaDb, stateDb, itemId);
          if (!detail) return null;
          const settings = loadSettings(stateDb);
          const localFilePath = resolveLocalFilePath(settings, metaDb, itemId);
          const scopeRow = metaDb
            .prepare('SELECT web_url FROM scopes WHERE scope_key=?')
            .get(detail.item.scope_key);
          const siteUrl = typeof scopeRow?.web_url === 'string' ? scopeRow.web_url : '';
          const guid = extractSharePointGuid(detail.item.etag);
          return { item: detail.item, settings, localFilePath, siteUrl, guid };
        },
        true,
      ),
    );
    if (!prepared) return reply.code(404).send({ message: '未找到指定文件' });
    if (prepared.item.is_folder) {
      return reply.code(400).send({ message: '文件夹不支持页面内容预览' });
    }
    const stateDb = openStateDb(stateDbPath, true);
    try {
      return await previewDocument({
        stateDb,
        item: {
          id: prepared.item.id,
          name: prepared.item.name,
          path: prepared.item.path ?? '/' + prepared.item.name,
          ext: prepared.item.ext,
          size: prepared.item.size,
          modified_by: prepared.item.modified_by,
          content_hash: prepared.item.content_hash,
        },
        localFilePath: prepared.localFilePath,
        siteUrl: prepared.siteUrl,
        guid: prepared.guid,
        settings: prepared.settings,
      });
    } catch (error) {
      return reply.code(400).send({ message: errorMessage(error, '文件内容预览失败') });
    } finally {
      stateDb.close();
    }
  });

  app.post<{
    Params: { itemId: string };
    Body?: {
      mode?: 'auto' | 'sharepoint' | 'local';
      base_version_id?: string;
      target_version_id?: string;
      compare_item_id?: number;
    };
  }>('/api/diff/:itemId/analyze', async (req, reply) => {
    const itemId = positiveInt(req.params.itemId);
    if (!itemId) return reply.code(400).send({ message: '无效的文件 ID' });
    const compareItemId = positiveInt(req.body?.compare_item_id);
    const prepared = withMetaDb(metaDbPath, (metaDb) =>
      withStateDb(
        stateDbPath,
        (stateDb) => {
          const detail = queryItemDetail(metaDb, stateDb, itemId);
          if (!detail) return null;
          const settings = loadSettings(stateDb);
          const localFilePath = resolveLocalFilePath(settings, metaDb, itemId);
          const scopeRow = metaDb
            .prepare('SELECT web_url FROM scopes WHERE scope_key=?')
            .get(detail.item.scope_key);
          const siteUrl = typeof scopeRow?.web_url === 'string' ? scopeRow.web_url : '';
          const guid = extractSharePointGuid(detail.item.etag);

          let compare: {
            item: typeof detail.item;
            localFilePath: string | null;
            siteUrl: string;
            guid: string | null;
          } | null = null;
          if (compareItemId) {
            const cmpDetail = queryItemDetail(metaDb, stateDb, compareItemId);
            if (cmpDetail && !cmpDetail.item.is_folder) {
              const cmpScope = metaDb
                .prepare('SELECT web_url FROM scopes WHERE scope_key=?')
                .get(cmpDetail.item.scope_key);
              compare = {
                item: cmpDetail.item,
                localFilePath: resolveLocalFilePath(settings, metaDb, compareItemId),
                siteUrl: typeof cmpScope?.web_url === 'string' ? cmpScope.web_url : '',
                guid: extractSharePointGuid(cmpDetail.item.etag),
              };
            }
          }
          return { item: detail.item, settings, localFilePath, siteUrl, guid, compare };
        },
        true,
      ),
    );
    if (!prepared) return reply.code(404).send({ message: '未找到指定文件' });
    if (prepared.item.is_folder) {
      return reply.code(400).send({ message: '文件夹不支持正文内容对比' });
    }
    const diffItem = {
      id: prepared.item.id,
      name: prepared.item.name,
      path: prepared.item.path ?? '/' + prepared.item.name,
      ext: prepared.item.ext,
      size: prepared.item.size,
      modified_by: prepared.item.modified_by,
      content_hash: prepared.item.content_hash,
    };

    if (compareItemId) {
      if (!prepared.compare) {
        return reply.code(404).send({ message: '未找到要对比的参考文件' });
      }
      try {
        return await compareTwoDocuments({
          baseItem: {
            id: prepared.compare.item.id,
            name: prepared.compare.item.name,
            path: prepared.compare.item.path ?? '/' + prepared.compare.item.name,
            ext: prepared.compare.item.ext,
            size: prepared.compare.item.size,
            modified_by: prepared.compare.item.modified_by,
            content_hash: prepared.compare.item.content_hash,
          },
          targetItem: diffItem,
          baseSiteUrl: prepared.compare.siteUrl,
          baseGuid: prepared.compare.guid,
          targetSiteUrl: prepared.siteUrl,
          targetGuid: prepared.guid,
          baseLocalPath: prepared.compare.localFilePath,
          targetLocalPath: prepared.localFilePath,
          settings: prepared.settings,
        });
      } catch (error) {
        return reply.code(400).send({ message: errorMessage(error, '跨文件对比失败') });
      }
    }

    const mode = req.body?.mode ?? 'auto';
    const baseVersionId = stringParam(req.body?.base_version_id) || undefined;
    const targetVersionId = stringParam(req.body?.target_version_id) || undefined;
    const canSharePoint = Boolean(
      prepared.settings.sharepoint?.enabled &&
        prepared.settings.sharepoint.credential.trim() &&
        prepared.siteUrl &&
        prepared.guid,
    );
    const useSharePoint =
      mode === 'sharepoint' ||
      Boolean(baseVersionId || targetVersionId) ||
      (mode === 'auto' && canSharePoint);

    const stateDb = openStateDb(stateDbPath, false);
    try {
      if (useSharePoint) {
        if (!prepared.siteUrl || !prepared.guid) {
          return reply.code(400).send({ message: '当前文件缺少 SharePoint 站点地址或唯一 ID' });
        }
        return await analyzeSharePointVersionDiff({
          stateDb,
          item: diffItem,
          siteUrl: prepared.siteUrl,
          guid: prepared.guid,
          settings: prepared.settings,
          baseVersionId,
          targetVersionId,
        });
      }
      return await analyzeDocumentDiff({
        stateDb,
        item: diffItem,
        localFilePath: prepared.localFilePath,
        settings: prepared.settings,
      });
    } catch (error) {
      return reply.code(400).send({ message: errorMessage(error, '正文内容分析失败') });
    } finally {
      stateDb.close();
    }
  });

  app.post<{ Body: DigestRequest }>('/api/digest/generate', async (req) => {
    const body = req.body ?? {};
    const request: DigestRequest = {
      window_days: intParam(body.window_days, 7, 1, 365),
      tags: Array.isArray(body.tags)
        ? body.tags.filter((t): t is string => typeof t === 'string' && t.trim().length > 0)
        : undefined,
      include_silent: body.include_silent !== false,
      include_diffs: body.include_diffs !== false,
      include_meetings: body.include_meetings !== false,
      auto_analyze: Boolean(body.auto_analyze),
    };
    const needWrite = Boolean(request.auto_analyze && request.include_diffs !== false);
    const metaDb = openMetaDb(metaDbPath, true);
    const stateDb = openStateDb(stateDbPath, !needWrite);
    try {
      const settings = loadSettings(stateDb);
      const analyzedDiffs = needWrite
        ? await enrichDigestDiffs(stateDb, metaDb, request, settings)
        : 0;
      const digest = generateTagDigest(stateDb, metaDb, request, settings);
      return {
        ...digest,
        stats: {
          ...digest.stats,
          ...(analyzedDiffs > 0 ? { analyzed_diffs: analyzedDiffs } : {}),
        },
      };
    } finally {
      stateDb.close();
      metaDb.close();
    }
  });

  app.post<{ Body: { title?: string; markdown?: string } }>(
    '/api/digest/send-webhook',
    async (req, reply) => {
      const title = stringParam(req.body?.title) || 'Watchtower 业务脉搏简报';
      const markdown = typeof req.body?.markdown === 'string' ? req.body.markdown : '';
      if (!markdown.trim()) return reply.code(400).send({ message: '简报正文不能为空' });
      const settings = withStateDb(stateDbPath, loadSettings, true);
      return sendDigestWebhook(settings.webhook, title, markdown);
    },
  );

  const readAutomationStatus = () =>
    withStateDb(
      stateDbPath,
      (db) =>
        ctx.autoIntel
          ? ctx.autoIntel.getStatus(db)
          : {
              ...loadDigestScheduleState(db),
              auto_diff_queue_size: 0,
              auto_diff_completed: 0,
              auto_diff_failed: 0,
            },
      true,
    );

  app.get('/api/automation/status', () => readAutomationStatus());

  app.post('/api/automation/run-digest-now', async () => {
    const result = await runScheduledDigestNow(stateDbPath, metaDbPath);
    return {
      ...result,
      automation_status: readAutomationStatus(),
    };
  });

  app.get('/api/settings', () => withStateDb(stateDbPath, loadSettings, true));

  app.put<{ Body: Partial<AppSettings> }>('/api/settings', async (req) => {
    const patch = req.body ?? {};
    const { previous, updated } = withStateDb(stateDbPath, (stateDb) => {
      const prev = loadSettings(stateDb);
      const next = saveSettings(stateDb, patch);
      return { previous: prev, updated: next };
    });
    if (patch.driveSources !== undefined) {
      const nextIds = new Set(updated.driveSources.map((s) => s.id));
      for (const old of previous.driveSources) {
        if (!nextIds.has(old.id)) {
          try {
            removeSourceFromMeta(metaDbPath, old.id);
          } catch {
            /* Best-effort cleanup of deleted drive source rows. */
          }
        }
      }
      const rootsData = withMetaDb(metaDbPath, (metaDb) =>
        withStateDb(stateDbPath, (stateDb) => getScopesAndMeta(metaDb, stateDb), true),
      );
      const activeNodes = Number(rootsData.meta.total_nodes) || 0;
      hub.setIndexedNodes(activeNodes);
      hub.broadcast('snapshot_rebuilt', {
        total_nodes: activeNodes,
        duration_ms: 0,
        scopes: rootsData.scopes,
      });
    }
    if (ctx.watcher && (patch.driveSources !== undefined || patch.teams !== undefined)) {
      await ctx.watcher.restart(updated);
    }
    if (patch.sharepoint !== undefined) {
      ctx.spMonitor?.onSettingsUpdated(updated);
    }
    return updated;
  });

  app.get('/api/settings/discover', () => ({
    sources: discoverLocalDriveSources(),
  }));

  app.post<{ Body?: Partial<DriveSourceConfig> }>('/api/settings/inspect-source', (req) =>
    inspectDriveSourceRoots(req.body ?? {}),
  );

  app.get<{ Querystring: { path?: string; mode?: string; exts?: string } }>(
    '/api/settings/browse',
    (req) => {
      const mode = req.query.mode === 'file' ? 'file' : 'dir';
      const exts = stringParam(req.query.exts)
        ? stringParam(req.query.exts)
            .split(',')
            .map((e) => e.trim())
            .filter(Boolean)
        : undefined;
      return browseLocalPath(stringParam(req.query.path) || undefined, { mode, exts });
    },
  );

  app.post<{ Body?: { mode?: 'dir' | 'file'; defaultPath?: string; prompt?: string } }>(
    '/api/settings/pick-native',
    async (req) =>
      pickNativeLocalPath({
        mode: req.body?.mode === 'file' ? 'file' : 'dir',
        defaultPath: stringParam(req.body?.defaultPath) || undefined,
        prompt: stringParam(req.body?.prompt) || undefined,
      }),
  );

  app.post<{ Body?: { siteUrl?: string; sharepoint?: Partial<SharePointAuthConfig> } }>(
    '/api/settings/sharepoint/test',
    async (req, reply) => {
      const saved = withStateDb(stateDbPath, loadSettings, true);
      const sp: SharePointAuthConfig = {
        enabled: true,
        authMode: req.body?.sharepoint?.authMode ?? saved.sharepoint?.authMode ?? 'cookie',
        credential: req.body?.sharepoint?.credential ?? saved.sharepoint?.credential ?? '',
      };
      let siteUrl = stringParam(req.body?.siteUrl);
      if (!siteUrl) {
        siteUrl = withMetaDb(metaDbPath, (metaDb) => {
          const row = metaDb
            .prepare("SELECT web_url FROM scopes WHERE web_url LIKE 'https://%' LIMIT 1")
            .get();
          return typeof row?.web_url === 'string' ? row.web_url : '';
        });
      }
      if (!siteUrl) {
        return reply
          .code(400)
          .send({ ok: false, message: '未检测到 SharePoint 站点地址，请先构建 OneDrive 目录快照' });
      }
      const result = await testSharePointConnection(siteUrl, sp);
      ctx.spMonitor?.recordProbeResult(sp, result);
      return result;
    },
  );

  app.get('/api/settings/sharepoint/status', () =>
    ctx.spMonitor
      ? ctx.spMonitor.getStatus()
      : withStateDb(
          stateDbPath,
          (db) => computeSharePointAuthStatus(loadSettings(db), loadSharePointAuthState(db)),
          true,
        ),
  );

  app.post('/api/settings/sharepoint/check', async () => {
    if (ctx.spMonitor) {
      return ctx.spMonitor.checkNow({ notifyWebhook: false });
    }
    return withStateDb(
      stateDbPath,
      (db) => computeSharePointAuthStatus(loadSettings(db), loadSharePointAuthState(db)),
      true,
    );
  });

  app.post<{ Body?: { llm?: Partial<LlmConfig> } }>('/api/settings/llm/test', async (req) => {
    const saved = withStateDb(stateDbPath, loadSettings, true);
    const llm: LlmConfig = {
      ...saved.llm,
      ...req.body?.llm,
      enabled: true,
    };
    return testLlmConnection(llm);
  });

  app.post<{ Body?: { webhook?: Partial<WebhookConfig> } }>(
    '/api/settings/webhook/test',
    async (req) => {
      const saved = withStateDb(stateDbPath, loadSettings, true);
      const webhook: WebhookConfig = {
        ...saved.webhook,
        ...req.body?.webhook,
        enabled: true,
      };
      return sendDigestWebhook(
        webhook,
        'Watchtower · Webhook 连接测试',
        '这是一条来自 **Watchtower** 的测试消息，说明 Webhook 推送通道已正常打通。',
      );
    },
  );

  app.get('/api/settings/sources/status', () => ({
    sources: withMetaDb(metaDbPath, (metaDb) =>
      withStateDb(
        stateDbPath,
        (stateDb) => getDriveSourceStatuses(metaDb, stateDb, hub.getWatcherStatus()),
        true,
      ),
    ),
  }));

  app.post('/api/snapshot/rebuild', async (_req, reply) => {
    if (rebuilding || rebuildingSources.size > 0) {
      return reply.code(409).send({ message: '云盘目录正在同步中，请稍候' });
    }
    rebuilding = true;
    try {
      const result = await rebuildSnapshotFromSettings(stateDbPath, metaDbPath, hub);
      if (ctx.watcher) {
        const settings = withStateDb(stateDbPath, loadSettings, true);
        await ctx.watcher.restart(settings);
      }
      return result;
    } catch (error) {
      return reply.code(400).send({ message: errorMessage(error, '同步云盘目录失败') });
    } finally {
      rebuilding = false;
    }
  });

  app.post<{ Params: { sourceId: string } }>('/api/snapshot/rebuild/:sourceId', async (req, reply) => {
    const sourceId = stringParam(req.params.sourceId);
    if (!sourceId) return reply.code(400).send({ message: '缺少有效的数据源 ID' });
    if (rebuilding || rebuildingSources.has(sourceId)) {
      return reply.code(409).send({ message: '该云盘正在同步中，请稍候' });
    }
    rebuildingSources.add(sourceId);
    try {
      const result = await rebuildSingleSourceSnapshot(stateDbPath, metaDbPath, hub, sourceId);
      if (ctx.watcher) {
        const settings = withStateDb(stateDbPath, loadSettings, true);
        await ctx.watcher.restart(settings);
      }
      return result;
    } catch (error) {
      return reply.code(400).send({ message: errorMessage(error, '同步该云盘失败') });
    } finally {
      rebuildingSources.delete(sourceId);
    }
  });

  app.get('/api/teams/meetings', () => {
    const initial = withStateDb(
      stateDbPath,
      (stateDb) => {
        const settings = loadSettings(stateDb);
        return { settings, data: listStoredTeamsMeetings(stateDb, settings) };
      },
      true,
    );
    if (
      initial.data.total === 0 &&
      initial.data.last_scanned_at === null &&
      initial.settings.teams?.enabled !== false &&
      initial.data.indexed_db_path
    ) {
      try {
        return withStateDb(stateDbPath, (stateDb) =>
          scanAndStoreTeamsMeetings(stateDb, initial.settings),
        );
      } catch {
        return initial.data;
      }
    }
    return initial.data;
  });

  app.get<{ Querystring: { q?: string; limit?: string } }>('/api/teams/search', (req) => {
    const q = stringParam(req.query.q);
    if (!q) return { items: [], elapsed_ms: 0 };
    const limit = intParam(req.query.limit, 30, 1, 100);
    return withStateDb(stateDbPath, (stateDb) => searchStoredTeamsMeetings(stateDb, q, limit), true);
  });

  app.post<{ Body?: { indexedDbPath?: string } }>('/api/teams/scan', (req, reply) => {
    try {
      return withStateDb(stateDbPath, (stateDb) => {
        const settings = loadSettings(stateDb);
        return scanAndStoreTeamsMeetings(stateDb, settings, stringParam(req.body?.indexedDbPath));
      });
    } catch (error) {
      return reply.code(400).send({ message: errorMessage(error, '扫描本地 Teams 缓存失败') });
    }
  });

  app.put<{
    Params: { id: string };
    Body?: { tags?: unknown; apply_to_series?: boolean };
  }>('/api/teams/meetings/:id/tags', (req, reply) => {
    const id = stringParam(req.params.id);
    if (!id) return reply.code(400).send({ message: '无效的会议 ID' });
    try {
      const result = withStateDb(stateDbPath, (stateDb) =>
        updateTeamsMeetingTags(stateDb, id, {
          tags: req.body?.tags ?? [],
          apply_to_series: req.body?.apply_to_series,
        }),
      );
      hub.broadcast('teams_updated', { total: result.affected_count, last_scanned_at: now() });
      return { ok: true, ...result };
    } catch (error) {
      return reply.code(404).send({ message: errorMessage(error, '保存会议 Tag 失败') });
    }
  });

  app.get<{ Params: { id: string } }>('/api/teams/meetings/:id/transcript', (req, reply) => {
    const id = stringParam(req.params.id);
    if (!id) return reply.code(400).send({ message: '无效的会议 ID' });
    const data = withStateDb(
      stateDbPath,
      (stateDb) => {
        const meeting = getStoredTeamsMeeting(stateDb, id);
        if (!meeting) return null;
        const transcript = getStoredTeamsTranscript(stateDb, id);
        return { meeting, transcript };
      },
      true,
    );
    if (!data) return reply.code(404).send({ message: '未找到指定会议记录' });
    return data;
  });

  app.post<{
    Params: { id: string };
    Body?: { content?: string; format?: 'vtt' | 'text'; source?: 'import' | 'paste' };
  }>('/api/teams/meetings/:id/transcript', async (req, reply) => {
    const id = stringParam(req.params.id);
    const content = typeof req.body?.content === 'string' ? req.body.content : '';
    if (!id || !content.trim()) {
      return reply.code(400).send({ message: '请提供有效的逐字稿正文内容' });
    }
    const stateDb = openStateDb(stateDbPath, false);
    try {
      const meeting = getStoredTeamsMeeting(stateDb, id);
      if (!meeting) return reply.code(404).send({ message: '未找到指定会议记录' });
      const settings = loadSettings(stateDb);
      const transcript = await saveAndInterpretTeamsTranscript(
        stateDb,
        meeting,
        {
          content,
          format: req.body?.format,
          source: req.body?.source === 'paste' ? 'paste' : 'import',
        },
        settings,
      );
      return { ok: true, transcript };
    } catch (error) {
      return reply.code(400).send({ message: errorMessage(error, '解析逐字稿失败') });
    } finally {
      stateDb.close();
    }
  });

  app.post<{ Params: { id: string } }>(
    '/api/teams/meetings/:id/transcript/fetch',
    async (req, reply) => {
      const id = stringParam(req.params.id);
      if (!id) return reply.code(400).send({ message: '无效的会议 ID' });
      const stateDb = openStateDb(stateDbPath, false);
      try {
        const meeting = getStoredTeamsMeeting(stateDb, id);
        if (!meeting) return reply.code(404).send({ message: '未找到指定会议记录' });
        const settings = loadSettings(stateDb);
        const transcript = await fetchTeamsTranscriptFromSharePointApi(stateDb, meeting, settings);
        return { ok: true, transcript };
      } catch (error) {
        return reply.code(400).send({ message: errorMessage(error, '在线拉取逐字稿失败') });
      } finally {
        stateDb.close();
      }
    },
  );

  app.post<{ Params: { id: string } }>(
    '/api/teams/meetings/:id/transcript/summarize',
    async (req, reply) => {
      const id = stringParam(req.params.id);
      if (!id) return reply.code(400).send({ message: '无效的会议 ID' });
      const stateDb = openStateDb(stateDbPath, false);
      try {
        const meeting = getStoredTeamsMeeting(stateDb, id);
        if (!meeting) return reply.code(404).send({ message: '未找到指定会议记录' });
        const existing = getStoredTeamsTranscript(stateDb, id);
        if (!existing) return reply.code(404).send({ message: '尚未保存该会议的逐字稿' });
        const settings = loadSettings(stateDb);
        const transcript = await saveAndInterpretTeamsTranscript(
          stateDb,
          meeting,
          { content: existing.raw_content, format: existing.format, source: existing.source },
          settings,
        );
        return { ok: true, transcript };
      } catch (error) {
        return reply.code(400).send({ message: errorMessage(error, '重新生成会议解读失败') });
      } finally {
        stateDb.close();
      }
    },
  );
}
