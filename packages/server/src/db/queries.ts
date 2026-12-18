import type { DatabaseSync as Db, SQLInputValue } from 'node:sqlite';
import {
  getPrimaryAction,
  PRIMARY_ACTION_ORDER,
  UNTAGGED_LABEL,
  type ChildrenResponse,
  type DriveSourceSyncStatus,
  type ItemDetailResponse,
  type MatchedWatch,
  type PrimaryAction,
  type RootsResponse,
  type ScopeSummary,
  type SearchResponse,
  type TreeItem,
  type UpdateEvent,
  type UpdateFilterOptionsResponse,
  type UpdatesPageResponse,
  type WatchItem,
  type WatcherStatus,
} from '@watchtower/shared';
import { count, now, one, rows } from './database.js';
import { loadSettings } from '../services/settings.js';
import { offlineStatus } from '../services/sse-hub.js';

const CANONICAL_ACTIONS = new Set<string>(PRIMARY_ACTION_ORDER);

const LIVE_PRIMARY_ACTION_SQL = `CASE
  WHEN EXISTS(SELECT 1 FROM json_each(actions_json) WHERE value='删除') THEN '删除'
  WHEN EXISTS(SELECT 1 FROM json_each(actions_json) WHERE value='移动') THEN '移动'
  WHEN EXISTS(SELECT 1 FROM json_each(actions_json) WHERE value='重命名') THEN '重命名'
  WHEN EXISTS(SELECT 1 FROM json_each(actions_json) WHERE value='新建') THEN '新建'
  WHEN EXISTS(SELECT 1 FROM json_each(actions_json) WHERE value='内容变更') THEN '内容变更'
  ELSE '云端同步'
END`;

const HIST_PRIMARY_ACTION_SQL = `CASE
  WHEN instr('+'||last_action||'+','+删除+')>0 THEN '删除'
  WHEN instr('+'||last_action||'+','+移动+')>0 THEN '移动'
  WHEN instr('+'||last_action||'+','+重命名+')>0 THEN '重命名'
  WHEN instr('+'||last_action||'+','+新建+')>0 THEN '新建'
  WHEN instr('+'||last_action||'+','+内容变更+')>0 THEN '内容变更'
  ELSE '云端同步'
END`;

export function unreadWatched(db: Db) {
  return count(db, 'SELECT count(*) n FROM update_events WHERE is_watched=1 AND is_read=0');
}
function inferSourceId(scopeKey: string, meta: Record<string, string>): string {
  const mapped = meta['source:' + scopeKey];
  if (mapped) return mapped;
  if (scopeKey === 'ai_hub' || scopeKey === 'sj_ai_studio') return 'Business1';
  const colon = scopeKey.indexOf(':');
  if (colon > 0) return scopeKey.slice(0, colon);
  return 'default';
}

function readSavedDriveSources(state: Db) {
  try {
    const saved = state.prepare("SELECT value_json FROM app_settings WHERE key='settings'").get();
    if (!saved || typeof saved.value_json !== 'string') return null;
    const parsed = JSON.parse(saved.value_json) as { driveSources?: ReturnType<typeof loadSettings>['driveSources'] };
    return Array.isArray(parsed.driveSources) ? parsed.driveSources : null;
  } catch {
    return null;
  }
}

export function getDisabledScopeKeys(meta: Db, state: Db): string[] {
  const driveSources = readSavedDriveSources(state);
  if (!driveSources?.length) return [];
  const disabled = new Set(driveSources.filter((s) => !s.enabled).map((s) => s.id));
  if (!disabled.size) return [];
  const metaMap = Object.fromEntries(
    rows<{ key: string; value: string }>(meta, "SELECT key,value FROM meta_info WHERE key LIKE 'source:%'").map(
      (r) => [r.key, r.value],
    ),
  );
  return rows<{ scope_key: string }>(meta, 'SELECT scope_key FROM scopes')
    .map((r) => r.scope_key)
    .filter((sk) => disabled.has(inferSourceId(sk, metaMap)));
}

function readAllScopesWithSources(meta: Db, state: Db) {
  const metaMap = Object.fromEntries(
    rows<{ key: string; value: string }>(meta, 'SELECT * FROM meta_info').map((r) => [
      r.key,
      r.value,
    ]),
  );
  const savedSources = readSavedDriveSources(state);
  const effectiveSources = savedSources ?? (() => {
    try {
      return loadSettings(state).driveSources;
    } catch {
      return [];
    }
  })();
  const labelBySource = new Map(effectiveSources.map((s) => [s.id, s.label]));
  const orderBySource = new Map(effectiveSources.map((s, idx) => [s.id, idx]));
  const disabledSources = new Set(
    (savedSources ?? []).filter((s) => !s.enabled).map((s) => s.id),
  );

  const scopes = rows<ScopeSummary>(meta, 'SELECT * FROM scopes ORDER BY display_name COLLATE NOCASE')
    .map((s) => {
      const source_id = inferSourceId(s.scope_key, metaMap);
      const source_label =
        labelBySource.get(source_id) ??
        metaMap['source_label:' + source_id] ??
        (source_id === 'default' ? '云盘目录' : source_id);
      return { ...s, source_id, source_label };
    })
    .sort((a, b) => {
      const oa = orderBySource.get(a.source_id ?? '') ?? 9999;
      const ob = orderBySource.get(b.source_id ?? '') ?? 9999;
      return oa - ob || a.display_name.localeCompare(b.display_name);
    });

  return { scopes, metaMap, disabledSources };
}

export function getScopesAndMeta(meta: Db, state: Db): Omit<RootsResponse, 'watcher' | 'perf'> {
  const { scopes: allScopes, metaMap, disabledSources } = readAllScopesWithSources(meta, state);
  const scopes = disabledSources.size
    ? allScopes.filter((s) => !disabledSources.has(s.source_id ?? ''))
    : allScopes;
  const metaOut = { ...metaMap };
  if (disabledSources.size) {
    const activeScopeKeys = scopes.map((s) => s.scope_key);
    const activeNodes = activeScopeKeys.length
      ? count(
          meta,
          'SELECT count(*) n FROM items WHERE scope_key IN (SELECT value FROM json_each(?))',
          JSON.stringify(activeScopeKeys),
        )
      : 0;
    metaOut.total_nodes = String(activeNodes);
  }
  return {
    scopes,
    meta: metaOut,
    watch_count: count(state, 'SELECT count(*) n FROM watchlist'),
    unread_watched: unreadWatched(state),
    total_updates: count(state, 'SELECT count(*) n FROM update_events'),
  };
}

export function getDriveSourceStatuses(
  meta: Db,
  state: Db,
  watcherStatus?: WatcherStatus,
): DriveSourceSyncStatus[] {
  const { scopes, metaMap } = readAllScopesWithSources(meta, state);
  const settings = loadSettings(state);
  const generatedAt = Number(metaMap.generated_at) || null;

  const bySource = new Map<string, ScopeSummary[]>();
  for (const s of scopes) {
    const sid = s.source_id ?? 'default';
    const arr = bySource.get(sid) ?? [];
    arr.push(s);
    bySource.set(sid, arr);
  }

  return settings.driveSources.map((src) => {
    const owned = bySource.get(src.id) ?? [];
    const savedSynced = Number(metaMap['synced_at:' + src.id]);
    const savedNodes = Number(metaMap['nodes:' + src.id]);
    const scopeFiles = owned.reduce((n, s) => n + s.total_files, 0);
    const scopeFolders = owned.reduce((n, s) => n + s.total_folders + 1, 0);
    const scopeSize = owned.reduce((n, s) => n + s.total_size, 0);
    const runtime = watcherStatus?.sources?.[src.id];
    const hasData = owned.length > 0 || (Number.isFinite(savedNodes) && savedNodes > 0);
    const lastSynced =
      Number.isFinite(savedSynced) && savedSynced > 0
        ? savedSynced
        : hasData
          ? generatedAt
          : null;

    return {
      source_id: src.id,
      label: src.label,
      enabled: src.enabled,
      online: Boolean(src.enabled && runtime?.online),
      last_synced_at: lastSynced,
      indexed_nodes:
        Number.isFinite(savedNodes) && savedNodes > 0 ? savedNodes : hasData ? scopeFiles + scopeFolders : 0,
      scope_count: owned.length,
      total_files: scopeFiles,
      total_size: scopeSize,
      ...(runtime?.last_error ? { last_error: runtime.last_error } : {}),
    };
  });
}
export function normalizeTags(raw: unknown): string[] {
  const tags = Array.isArray(raw) ? raw : typeof raw === 'string' ? raw.split(/[,，;；\n]/) : [];
  return [
    ...new Set(
      tags
        .filter((t): t is string => typeof t === 'string')
        .map((t) => t.trim())
        .filter(Boolean),
    ),
  ];
}
type WatchRow = Omit<WatchItem, 'tags' | 'include_subfolders' | 'is_folder'> & {
  tags_json: string;
  include_subfolders: number;
  is_folder: number;
};
function watchFromRow({ tags_json, is_folder, include_subfolders, ...r }: WatchRow): WatchItem {
  return {
    ...r,
    is_folder: !!is_folder,
    include_subfolders: !!include_subfolders,
    tags: normalizeTags(JSON.parse(tags_json)),
  };
}
export function watches(db: Db) {
  return rows<WatchRow>(db, 'SELECT * FROM watchlist ORDER BY updated_at DESC,id DESC').map(
    watchFromRow,
  );
}
function attach(items: TreeItem[], list: WatchItem[]) {
  const refs = new Map(
    list.map(({ item_id, id, tags, description, silent_days }) => [
      item_id,
      { id, tags, description, silent_days },
    ]),
  );
  for (const item of items) item.watch = refs.get(item.id) ?? null;
}
export function lineage(meta: Db, id: number): TreeItem[] {
  const chain = rows<TreeItem>(
    meta,
    `WITH RECURSIVE ancestors AS (
    SELECT * FROM items WHERE id=? UNION SELECT i.* FROM items i JOIN ancestors a ON a.parent_id=i.id WHERE a.parent_id<>0
  ) SELECT * FROM ancestors`,
    id,
  ).reverse();
  let path = '';
  for (const item of chain) {
    item.parent_path = path;
    path += '/' + item.name;
    item.path = path;
  }
  return chain;
}
function paths(meta: Db, items: TreeItem[]) {
  const cache = new Map<number, string>([[0, '']]);
  for (const i of items) {
    if (!cache.has(i.parent_id))
      cache.set(i.parent_id, lineage(meta, i.parent_id).at(-1)?.path ?? '');
    i.parent_path = cache.get(i.parent_id) ?? '';
    i.path = i.parent_path + '/' + i.name;
  }
  return items;
}
interface ChildrenOptions {
  parentId: number;
  sourceId?: string;
  tag?: string;
  sort?: string;
  order?: string;
  filter?: string;
  offset?: number;
  limit?: number;
}
export function queryChildren(
  meta: Db,
  state: Db,
  { parentId, sourceId, tag, sort, order, filter, offset = 0, limit = 100 }: ChildrenOptions,
): ChildrenResponse {
  const column =
    sort && ['size', 'mtime', 'ctime', 'last_change', 'ext', 'modified_by'].includes(sort)
      ? sort
      : 'name COLLATE NOCASE';
  const dir = order?.toLowerCase() === 'desc' ? 'DESC' : 'ASC';

  const disabledScopes = getDisabledScopeKeys(meta, state);

  // Virtual macOS-style Tag Drive: list all watched folders/files carrying the specified Tag
  if (tag) {
    const list = watches(state);
    const matchedIds = list
      .filter((w) => (tag === UNTAGGED_LABEL ? w.tags.length === 0 : w.tags.includes(tag)))
      .map((w) => w.item_id);
    if (!matchedIds.length) {
      return { parent_id: -1, total: 0, offset, has_more: false, items: [] };
    }
    let where = 'id IN (SELECT value FROM json_each(?))';
    const args: SQLInputValue[] = [JSON.stringify(matchedIds)];
    if (disabledScopes.length) {
      where += ' AND scope_key NOT IN (SELECT value FROM json_each(?))';
      args.push(JSON.stringify(disabledScopes));
    }
    if (filter === 'cloud' || filter === 'cloud_only') where += ' AND is_folder=0 AND materialized=0';
    else if (filter === 'local' || filter === 'downloaded')
      where += ' AND is_folder=0 AND materialized=1';
    const total = count(meta, 'SELECT count(*) n FROM items WHERE ' + where, ...args);
    const items = rows<TreeItem>(
      meta,
      `SELECT * FROM items WHERE ${where} ORDER BY is_folder DESC,${column} ${dir},id LIMIT ? OFFSET ?`,
      ...args,
      limit,
      offset,
    );
    attach(items, list);
    return {
      parent_id: -1,
      total,
      offset,
      has_more: offset + items.length < total,
      items: paths(meta, items),
    };
  }

  let where = 'parent_id=?';
  const args: SQLInputValue[] = [parentId];
  if (parentId === 0 && disabledScopes.length) {
    where += ' AND scope_key NOT IN (SELECT value FROM json_each(?))';
    args.push(JSON.stringify(disabledScopes));
  }
  if (parentId === 0 && sourceId) {
    const metaMap = Object.fromEntries(
      rows<{ key: string; value: string }>(meta, "SELECT key,value FROM meta_info WHERE key LIKE 'source:%'").map(
        (r) => [r.key, r.value],
      ),
    );
    const disabledSet = new Set(disabledScopes);
    const ownedScopes = rows<{ scope_key: string }>(meta, 'SELECT scope_key FROM scopes')
      .map((r) => r.scope_key)
      .filter((sk) => !disabledSet.has(sk) && inferSourceId(sk, metaMap) === sourceId);
    if (!ownedScopes.length) {
      return { parent_id: 0, total: 0, offset, has_more: false, items: [] };
    }
    where += ' AND scope_key IN (SELECT value FROM json_each(?))';
    args.push(JSON.stringify(ownedScopes));
  }
  switch (filter) {
    case 'files':
    case 'file':
      where += ' AND is_folder=0';
      break;
    case 'folders':
    case 'folder':
      where += ' AND is_folder=1';
      break;
    case 'cloud':
    case 'cloud_only':
      where += ' AND is_folder=0 AND materialized=0';
      break;
    case 'local':
    case 'downloaded':
      where += ' AND is_folder=0 AND materialized=1';
      break;
    case 'watched':
      where += ' AND id IN (SELECT value FROM json_each(?))';
      args.push(JSON.stringify(watches(state).map((w) => w.item_id)));
      break;
    default:
      if (filter && filter !== 'all') {
        where += ' AND instr(lower(name),lower(?))>0';
        args.push(filter);
      }
  }
  const total = count(meta, 'SELECT count(*) n FROM items WHERE ' + where, ...args);
  const items = rows<TreeItem>(
    meta,
    `SELECT * FROM items WHERE ${where} ORDER BY is_folder DESC,${column} ${dir},id LIMIT ? OFFSET ?`,
    ...args,
    limit,
    offset,
  );
  attach(items, watches(state));
  return {
    parent_id: parentId,
    total,
    offset,
    has_more: offset + items.length < total,
    items: paths(meta, items),
  };
}
export function queryItemDetail(meta: Db, state: Db, id: number): ItemDetailResponse | null {
  const ancestors = lineage(meta, id);
  const list = watches(state);
  attach(ancestors, list);
  const item = ancestors.pop();
  if (!item) return null;
  return {
    item,
    ancestors,
    inherited_watches: list.filter(
      (w) => w.is_folder && w.include_subfolders && ancestors.some((a) => a.id === w.item_id),
    ),
  };
}
export function queryItemByPath(
  meta: Db,
  state: Db,
  rawPath: string,
  options?: { fallbackParent?: boolean },
): (ItemDetailResponse & { exact: boolean }) | null {
  const segments = rawPath
    .replace(/\\/g, '/')
    .split('/')
    .map((s) => s.trim())
    .filter(Boolean);
  if (!segments.length) return null;

  let parentId = 0;
  let lastMatchedId: number | null = null;
  let exact = true;

  for (let i = 0; i < segments.length; i += 1) {
    const seg = segments[i]!;
    let hit =
      one<{ id: number }>(meta, 'SELECT id FROM items WHERE parent_id=? AND name=? LIMIT 1', parentId, seg) ??
      one<{ id: number }>(
        meta,
        'SELECT id FROM items WHERE parent_id=? AND name COLLATE NOCASE=? LIMIT 1',
        parentId,
        seg,
      );

    // Handle macOS NFD vs browser NFC Unicode normalization transparently
    if (!hit) {
      const targetNorm = seg.normalize('NFC').toLowerCase();
      const siblings = rows<{ id: number; name: string }>(
        meta,
        'SELECT id, name FROM items WHERE parent_id=?',
        parentId,
      );
      const normHit = siblings.find((s) => s.name.normalize('NFC').toLowerCase() === targetNorm);
      if (normHit) hit = { id: normHit.id };
    }

    // Root segment may match scopes.display_name or scopes.scope_key
    if (!hit && i === 0) {
      const scopeRow = one<{ root_id: number }>(
        meta,
        'SELECT root_id FROM scopes WHERE display_name COLLATE NOCASE=? OR scope_key COLLATE NOCASE=? LIMIT 1',
        seg,
        seg,
      );
      if (scopeRow) hit = { id: scopeRow.root_id };
    }

    if (!hit) {
      exact = false;
      break;
    }
    parentId = hit.id;
    lastMatchedId = hit.id;
  }

  if (lastMatchedId === null) return null;
  if (!exact && !options?.fallbackParent) return null;
  const detail = queryItemDetail(meta, state, lastMatchedId);
  if (!detail) return null;
  return { ...detail, exact };
}
export function searchItems(
  meta: Db,
  q: string,
  limit = 100,
  disabledScopes: string[] = [],
): SearchResponse {
  const start = performance.now();
  const scopeFilter = disabledScopes.length
    ? ' AND scope_key NOT IN (SELECT value FROM json_each(?))'
    : '';
  const args: SQLInputValue[] = disabledScopes.length
    ? [q.trim(), JSON.stringify(disabledScopes), limit + 1]
    : [q.trim(), limit + 1];
  const items = rows<TreeItem>(
    meta,
    `SELECT * FROM items WHERE instr(lower(name),lower(?))>0${scopeFilter} ORDER BY name COLLATE NOCASE,id LIMIT ?`,
    ...args,
  );
  return {
    items: paths(meta, items.slice(0, limit)),
    truncated: items.length > limit,
    elapsed_ms: performance.now() - start,
  };
}
export function queryRecentItems(
  meta: Db,
  hours: number,
  limit = 100,
  disabledScopes: string[] = [],
) {
  const scopeFilter = disabledScopes.length
    ? ' AND scope_key NOT IN (SELECT value FROM json_each(?))'
    : '';
  const args: SQLInputValue[] = disabledScopes.length
    ? [now() - hours * 3600, JSON.stringify(disabledScopes), limit]
    : [now() - hours * 3600, limit];
  return paths(
    meta,
    rows<TreeItem>(
      meta,
      `SELECT * FROM items WHERE is_folder=0 AND max(mtime,last_change)>=?${scopeFilter} ORDER BY last_change DESC,mtime DESC,id DESC LIMIT ?`,
      ...args,
    ),
  );
}
export function queryLargeItems(
  meta: Db,
  minMb: number,
  limit = 100,
  disabledScopes: string[] = [],
) {
  const scopeFilter = disabledScopes.length
    ? ' AND scope_key NOT IN (SELECT value FROM json_each(?))'
    : '';
  const args: SQLInputValue[] = disabledScopes.length
    ? [minMb * 1048576, JSON.stringify(disabledScopes), limit]
    : [minMb * 1048576, limit];
  return paths(
    meta,
    rows<TreeItem>(
      meta,
      `SELECT * FROM items WHERE is_folder=0 AND size>=?${scopeFilter} ORDER BY size DESC,id DESC LIMIT ?`,
      ...args,
    ),
  );
}
export function listWatchlist(state: Db, meta?: Db): WatchItem[] {
  const list = rows<WatchRow>(
    state,
    `WITH stats AS (
    SELECT json_extract(m.value,'$.watch_id') wid,count(*) update_count,sum(1-e.is_read) unread_count,max(e.synced_at) latest_update_at
    FROM update_events e,json_each(e.matched_watches_json) m WHERE e.is_watched=1 GROUP BY wid
  ) SELECT w.*,coalesce(update_count,0) update_count,coalesce(unread_count,0) unread_count,coalesce(latest_update_at,0) latest_update_at
    FROM watchlist w LEFT JOIN stats ON wid=w.id ORDER BY updated_at DESC,w.id DESC`,
  ).map(watchFromRow);
  if (meta && list.length) {
    const query = meta.prepare(
      'SELECT size,total_files,total_folders,cloud_only_files,materialized,mtime,modified_by,ext FROM items WHERE id=?',
    );
    for (const w of list) {
      const item = query.get(w.item_id);
      if (item) Object.assign(w, item, { materialized: !!item.materialized });
    }
    const since = now() - 7 * 86400;
    const liveCountByWatch = new Map<number, number>();
    const liveItemsByWatch = new Map<number, Set<number>>();
    for (const ev of rows<{
      item_id: number;
      scope_key: string;
      path: string;
      old_path: string;
      ts: number;
    }>(
      state,
      `SELECT item_id,scope_key,path,old_path,coalesce(nullif(synced_at,0),nullif(mtime,0),received_at) AS ts
       FROM update_events WHERE synced_at>=? OR synced_at=0`,
      since,
    )) {
      if (ev.ts < since) continue;
      for (const m of matchEventToWatches(
        ev.item_id,
        ev.path,
        ev.old_path,
        list.filter((w) => !ev.scope_key || !w.scope_key || w.scope_key === ev.scope_key),
      )) {
        liveCountByWatch.set(m.watch_id, (liveCountByWatch.get(m.watch_id) ?? 0) + 1);
        let seen = liveItemsByWatch.get(m.watch_id);
        if (!seen) {
          seen = new Set();
          liveItemsByWatch.set(m.watch_id, seen);
        }
        seen.add(ev.item_id);
      }
    }
    const roots = list.map((w) => ({
      id: w.id,
      item_id: w.item_id,
      recursive: Number(w.is_folder && w.include_subfolders),
    }));
    const indexedByWatch = new Map<number, number>();
    for (const r of rows<{ watch_id: number; id: number }>(
      meta,
      `WITH RECURSIVE tree(watch_id,id,recurse,depth) AS (
         SELECT value->>'$.id', value->>'$.item_id', value->>'$.recursive', 0
         FROM json_each(?)
         UNION ALL
         SELECT t.watch_id, i.id, i.is_folder, t.depth+1
         FROM tree t JOIN items i ON i.parent_id=t.id
         WHERE t.recurse=1 AND i.id<>t.id AND t.depth<512
       )
       SELECT DISTINCT t.watch_id, i.id
       FROM tree t JOIN items i ON i.id=t.id
       WHERE i.is_folder=0 AND i.last_change>=?`,
      JSON.stringify(roots),
      since,
    )) {
      if (liveItemsByWatch.get(r.watch_id)?.has(r.id)) continue;
      indexedByWatch.set(r.watch_id, (indexedByWatch.get(r.watch_id) ?? 0) + 1);
    }
    for (const w of list) {
      w.recent_7d_count = (liveCountByWatch.get(w.id) ?? 0) + (indexedByWatch.get(w.id) ?? 0);
    }
  }
  return list;
}
interface WatchInput {
  item_id: number;
  tags?: unknown;
  description?: string;
  include_subfolders?: boolean;
  silent_days?: number;
}
export function upsertWatchItem(state: Db, meta: Db, input: WatchInput): WatchItem {
  const item = lineage(meta, input.item_id).at(-1);
  if (!item) throw new Error('Item not found');
  const old = one<WatchRow>(state, 'SELECT * FROM watchlist WHERE item_id=?', item.id);
  const row = one<WatchRow>(
    state,
    `INSERT INTO watchlist(item_id,scope_key,is_folder,name,path,tags_json,description,include_subfolders,silent_days,created_at,updated_at)
    VALUES(?,?,?,?,?,?,?,?,?,?,?) ON CONFLICT(item_id) DO UPDATE SET scope_key=excluded.scope_key,is_folder=excluded.is_folder,
    name=excluded.name,path=excluded.path,tags_json=excluded.tags_json,description=excluded.description,
    include_subfolders=excluded.include_subfolders,silent_days=excluded.silent_days,updated_at=excluded.updated_at RETURNING *`,
    item.id,
    item.scope_key,
    item.is_folder,
    item.name,
    item.path ?? '',
    input.tags === undefined ? (old?.tags_json ?? '[]') : JSON.stringify(normalizeTags(input.tags)),
    input.description?.trim() ?? old?.description ?? '',
    Number(input.include_subfolders ?? old?.include_subfolders ?? true),
    input.silent_days ?? old?.silent_days ?? 0,
    now(),
    now(),
  );
  if (!row) throw new Error('Watch save failed');
  return watchFromRow(row);
}
export function deleteWatchItem(db: Db, { id, item_id }: { id?: number; item_id?: number }) {
  return (
    db
      .prepare('DELETE FROM watchlist WHERE ' + (id != null ? 'id=?' : 'item_id=?'))
      .run(id ?? item_id ?? null).changes > 0
  );
}
export function matchEventToWatches(
  itemId: number,
  path: string,
  oldPath: string,
  list: WatchItem[],
): MatchedWatch[] {
  return list
    .filter(
      (w) =>
        w.item_id === itemId ||
        (w.is_folder &&
          w.include_subfolders &&
          [path, oldPath].some((p) => p?.startsWith(w.path.replace(/\/+$/, '') + '/'))),
    )
    .map(({ id, item_id, name, path, is_folder, tags, description }) => ({
      watch_id: id,
      item_id,
      name,
      path,
      is_folder,
      tags,
      description,
    }));
}
export function markUpdatesRead(db: Db, { ids, all }: { ids?: number[]; all?: boolean }) {
  if (all) db.exec('UPDATE update_events SET is_read=1 WHERE is_read=0');
  else if (ids?.length)
    db.prepare(
      'UPDATE update_events SET is_read=1 WHERE id IN (SELECT value FROM json_each(?))',
    ).run(JSON.stringify(ids));
  return unreadWatched(db);
}
export function queryUpdateFilterOptions(state: Db, meta: Db): UpdateFilterOptionsResponse {
  const mods = rows<UpdateFilterOptionsResponse['modifiers'][number]>(
    meta,
    `SELECT modified_by name,count(*) count,max(last_change) latest,0 live_hits FROM items
    WHERE is_folder=0 AND modified_by<>'' GROUP BY modified_by`,
  );
  const byName = new Map(mods.map((m) => [m.name, m]));
  for (const m of rows<(typeof mods)[number]>(
    state,
    "SELECT modified_by name,count(*) live_hits,max(synced_at) latest,0 count FROM update_events WHERE modified_by<>'' GROUP BY modified_by",
  )) {
    const prev = byName.get(m.name);
    if (prev) {
      prev.live_hits = m.live_hits;
      prev.latest = Math.max(prev.latest, m.latest);
    } else mods.push(m);
  }
  const actions = new Map<string, number>();
  for (const { last_action } of rows<{ last_action: string }>(
    meta,
    'SELECT DISTINCT last_action FROM items WHERE is_folder=0',
  )) {
    const primary = getPrimaryAction(last_action ? last_action.split('+') : []);
    if (!actions.has(primary)) actions.set(primary, 0);
  }
  for (const { primary_action, n } of rows<{ primary_action: string; n: number }>(
    state,
    `SELECT (${LIVE_PRIMARY_ACTION_SQL}) AS primary_action, count(*) n FROM update_events GROUP BY primary_action`,
  ))
    actions.set(primary_action, n);
  const rank = (name: string) => {
    const idx = PRIMARY_ACTION_ORDER.indexOf(name as PrimaryAction);
    return idx >= 0 ? idx : PRIMARY_ACTION_ORDER.length;
  };
  return {
    modifiers: mods.sort((a, b) => b.latest - a.latest),
    actions: Array.from(actions, ([name, live_count]) => ({ name, live_count })).sort(
      (a, b) => rank(a.name) - rank(b.name) || a.name.localeCompare(b.name),
    ),
  };
}
type LiveRow = Omit<
  UpdateEvent,
  | 'actions'
  | 'matched_watches'
  | 'is_read'
  | 'is_watched'
  | 'materialized'
  | 'is_folder'
  | 'diff_summary'
  | 'diff_risk'
  | 'diff_mode'
> & {
  event_key: string;
  actions_json: string;
  matched_watches_json: string;
  is_read: number;
  is_watched: number;
  materialized: number;
  is_folder: number;
  diff_summary?: string;
  diff_risk?: string;
  diff_mode?: string;
};
export function liveEvent({
  event_key: _key,
  actions_json,
  matched_watches_json,
  is_read,
  is_watched,
  materialized,
  is_folder,
  diff_summary,
  diff_risk,
  diff_mode,
  ...row
}: LiveRow): UpdateEvent {
  return {
    ...row,
    actions: JSON.parse(actions_json),
    matched_watches: JSON.parse(matched_watches_json),
    is_read: !!is_read,
    is_watched: !!is_watched,
    materialized: !!materialized,
    is_folder: !!is_folder,
    ...(diff_summary ? { diff_summary } : {}),
    ...(diff_risk ? { diff_risk } : {}),
    ...(diff_mode === 'llm' || diff_mode === 'heuristic' ? { diff_mode } : {}),
  };
}
interface UpdatesOptions {
  offset?: number;
  limit?: number;
  watchedOnly?: boolean;
  modifiedBy?: string;
  action?: string;
  tag?: string;
  watcher?: WatcherStatus;
}
export function queryInfiniteUpdates(
  state: Db,
  meta: Db,
  { offset = 0, limit = 50, watchedOnly, modifiedBy, action, tag, watcher }: UpdatesOptions,
): UpdatesPageResponse {
  const live = ['1'],
    hist = ['is_folder=0'];
  const largs: SQLInputValue[] = [],
    hargs: SQLInputValue[] = [];
  const disabledScopes = getDisabledScopeKeys(meta, state);
  if (disabledScopes.length) {
    const jsonDisabled = JSON.stringify(disabledScopes);
    live.push('scope_key NOT IN (SELECT value FROM json_each(?))');
    hist.push('scope_key NOT IN (SELECT value FROM json_each(?))');
    largs.push(jsonDisabled);
    hargs.push(jsonDisabled);
  }
  const list = watches(state);
  let cte = '';
  if (watchedOnly || tag) {
    live.push('is_watched=1');
    const untagged = tag === UNTAGGED_LABEL;
    if (tag) {
      if (untagged) {
        live.push(
          "EXISTS(SELECT 1 FROM json_each(matched_watches_json) m WHERE json_array_length(m.value,'$.tags')=0)",
        );
      } else {
        live.push(
          "EXISTS(SELECT 1 FROM json_each(matched_watches_json) m,json_each(m.value,'$.tags') t WHERE t.value=?)",
        );
        largs.push(tag);
      }
    }
    const roots = list
      .filter((w) => !tag || (untagged ? w.tags.length === 0 : w.tags.includes(tag)))
      .map((w) => [w.item_id, Number(w.is_folder && w.include_subfolders)]);
    cte = `WITH RECURSIVE watched(id,expand) AS (
      SELECT json_extract(value,'$[0]'),json_extract(value,'$[1]') FROM json_each(?)
      UNION SELECT i.id,i.is_folder FROM items i JOIN watched w ON i.parent_id=w.id WHERE w.expand=1
    ) `;
    hargs.push(JSON.stringify(roots));
    hist.push('id IN (SELECT id FROM watched)');
  }
  if (modifiedBy) {
    live.push('modified_by=?');
    hist.push('modified_by=?');
    largs.push(modifiedBy);
    hargs.push(modifiedBy);
  }
  if (action) {
    if (CANONICAL_ACTIONS.has(action)) {
      live.push(`(${LIVE_PRIMARY_ACTION_SQL})=?`);
      hist.push(`(${HIST_PRIMARY_ACTION_SQL})=?`);
    } else {
      live.push('EXISTS(SELECT 1 FROM json_each(actions_json) WHERE value=?)');
      hist.push("instr('+'||last_action||'+','+'||?||'+')>0");
    }
    largs.push(action);
    hargs.push(action);
  }
  const liveFrom = ' FROM update_events WHERE ' + live.join(' AND ');
  const live_count = count(state, 'SELECT count(*) n' + liveFrom, ...largs);
  const items = rows<LiveRow>(
    state,
    'SELECT *' + liveFrom + ' ORDER BY synced_at DESC,id DESC LIMIT ? OFFSET ?',
    ...largs,
    limit,
    offset,
  ).map(liveEvent);
  // Keep separate DB handles read-only. Pass one bound ID set, even for long histories.
  if (live_count) {
    hist.push('id NOT IN (SELECT value FROM json_each(?))');
    hargs.push(
      String(
        state.prepare('SELECT json_group_array(DISTINCT item_id) ids' + liveFrom).get(...largs)
          ?.ids,
      ),
    );
  }
  const from = ' FROM items WHERE ' + hist.join(' AND ');
  const total = live_count + count(meta, cte + 'SELECT count(*) n' + from, ...hargs);
  if (items.length < limit) {
    const history = rows<TreeItem>(
      meta,
      cte + 'SELECT *' + from + ' ORDER BY last_change DESC,mtime DESC,id DESC LIMIT ? OFFSET ?',
      ...hargs,
      limit - items.length,
      Math.max(0, offset - live_count),
    );
    for (const i of paths(meta, history)) {
      const path = i.path ?? '';
      const matched_watches = matchEventToWatches(
        i.id,
        path,
        '',
        list.filter((w) => w.scope_key === i.scope_key),
      );
      items.push({
        id: -i.id,
        item_id: i.id,
        parent_id: i.parent_id,
        anchor: 0,
        name: i.name,
        path,
        old_path: '',
        scope_key: i.scope_key,
        is_folder: false,
        ext: i.ext,
        size: i.size,
        mtime: i.mtime,
        materialized: !!i.materialized,
        modified_by: i.modified_by,
        created_by: i.created_by,
        content_hash: i.content_hash,
        actions: i.last_action?.trim() ? i.last_action.split('+').filter(Boolean) : ['云端同步'],
        matched_watches,
        is_watched: matched_watches.length > 0,
        is_read: true,
        source: 'snapshot',
        synced_at: i.last_change || i.mtime,
        received_at: i.last_change || i.mtime,
      });
    }
  }
  return {
    items,
    total,
    offset,
    limit,
    live_count,
    has_more: offset + items.length < total,
    unread_watched: unreadWatched(state),
    watcher: watcher ?? offlineStatus(),
  };
}
