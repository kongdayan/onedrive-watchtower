import { EventEmitter } from 'node:events';
import type { ServerResponse } from 'node:http';
import { DatabaseSync } from 'node:sqlite';
import { afterEach, beforeEach, expect, it, vi } from 'vitest';
import { mkdtempSync, mkdirSync, rmSync, symlinkSync, writeFileSync, readFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import type { DriveSourceConfig, WatchItem } from '@watchtower/shared';
import {
  ensureMetaSchema,
  initStateDb,
  pruneStateDb,
  type openMetaDb,
  withMetaDb,
  withStateDb,
} from '../src/db/database.js';
import {
  deleteWatchItem,
  getDisabledScopeKeys,
  getDriveSourceStatuses,
  getScopesAndMeta,
  listWatchlist,
  markUpdatesRead,
  matchEventToWatches,
  queryChildren,
  queryInfiniteUpdates,
  queryItemByPath,
  queryItemDetail,
  queryUpdateFilterOptions,
  searchItems,
  upsertWatchItem,
} from '../src/db/queries.js';
import { GenericFilesystemAdapter } from '../src/adapters/filesystem-generic.js';
import {
  decodeChangeActions,
  MacosOneDriveDbfsAdapter,
  stripDbfsName,
} from '../src/adapters/macos-onedrive-dbfs.js';
import { SyncEngineOnlyAdapter } from '../src/adapters/sync-engine-only.js';
import {
  browseLocalPath,
  discoverLocalDriveSources,
  inspectDriveSourceRoots,
} from '../src/adapters/discovery.js';
import { applyEventToMetaDb, ingestPushEvents, type PushEvent } from '../src/services/tree-sync.js';
import { SseHub } from '../src/services/sse-hub.js';
import { getDefaultSettings, loadSettings, saveSettings } from '../src/services/settings.js';
import {
  rebuildSingleSourceSnapshot,
  rebuildSnapshotFromSettings,
} from '../src/services/snapshot.js';
import { LiveWatcherService, resolveLocalFilePath } from '../src/services/watcher.js';

let dir: string, meta: string, state: string, hub: SseHub, watcher: LiveWatcherService;
beforeEach(() => {
  dir = mkdtempSync(join(tmpdir(), 'watchtower-'));
  meta = join(dir, 'meta.db');
  state = join(dir, 'state.db');
  hub = new SseHub();
  watcher = new LiveWatcherService(state, meta, hub);
  initStateDb(state);
  ensureMetaSchema(meta);
});
afterEach(() => {
  watcher.stop();
  vi.restoreAllMocks();
  vi.unstubAllEnvs();
  vi.useRealTimers();
  rmSync(dir, { recursive: true, force: true });
});
const read = <T>(fn: (m: ReturnType<typeof openMetaDb>, s: ReturnType<typeof openMetaDb>) => T) =>
  withMetaDb(meta, (m) => withStateDb(state, (s) => fn(m, s)));
function roots() {
  for (const [item_id, name] of [
    [10, 'A'],
    [20, 'B'],
  ] as const)
    applyEventToMetaDb(meta, {
      item_id,
      parent_id: 0,
      scope_key: name,
      name,
      is_folder: true,
      mtime: 1,
    });
}
function add(e: PushEvent) {
  return applyEventToMetaDb(meta, { actions: ['新建'], mtime: 42, ...e });
}
it('migrates existing state without losing watch or event rows and closes on throw', () => {
  withStateDb(state, (s) =>
    s.exec(`ALTER TABLE watchlist DROP COLUMN silent_days;
    INSERT INTO watchlist(item_id,scope_key,name,path,created_at,updated_at) VALUES(7,'a','old','/old',1,1);
    INSERT INTO update_events(event_key,name,path,received_at) VALUES('a:1:7','old','/old',1)`),
  );
  initStateDb(state);
  initStateDb(state);
  let handle: ReturnType<typeof openMetaDb> | undefined;
  expect(() =>
    withStateDb(state, (s) => {
      handle = s;
      expect(listWatchlist(s)[0]).toMatchObject({ silent_days: 7, item_id: 7 });
      expect(s.prepare('SELECT event_key FROM update_events').get()?.event_key).toBe('a:1:7');
      throw new Error('callback');
    }),
  ).toThrow('callback');
  expect(handle?.isOpen).toBe(false);
});
it('decodes DBFS actions and versioned names', () => {
  expect(stripDbfsName('//v12/<45>//A.docx')).toBe('A.docx');
  expect(stripDbfsName('a//v0/<0>//b')).toBe('a//v0/<0>//b');
  expect(decodeChangeActions(0x63)).toEqual(['新建', '重命名', '移动', '内容变更']);
  expect(decodeChangeActions(0)).toEqual(['云端同步']);
  expect(decodeChangeActions(1, true)).toEqual(['删除']);
  expect(decodeChangeActions(0, false, 9223372036854775708n)).toEqual(['删除']);
});
it('matches file identity, recursive folders and move-out paths at component boundaries', () => {
  const watch: WatchItem = {
    id: 1,
    item_id: 10,
    is_folder: true,
    name: 'A',
    path: '/A',
    scope_key: 'A',
    tags: ['red'],
    description: '',
    include_subfolders: true,
    created_at: 1,
    updated_at: 1,
    silent_days: 7,
  };
  expect(matchEventToWatches(10, '/B', '', [{ ...watch, is_folder: false }])).toHaveLength(1);
  expect(matchEventToWatches(11, '/A/b/c', '', [watch])).toHaveLength(1);
  expect(matchEventToWatches(11, '/AA/b', '', [watch])).toHaveLength(0);
  expect(matchEventToWatches(11, '/B/c', '/A/c', [watch])).toHaveLength(1);
  expect(
    matchEventToWatches(11, '/A/b/c', '', [{ ...watch, include_subfolders: false }]),
  ).toHaveLength(0);
});
it('updates exact ancestor and scope totals on nested edits, moves, rename and recursive delete', () => {
  roots();
  const scopes = () => read((m, s) => getScopesAndMeta(m, s).scopes);
  const initial = scopes();
  add({ item_id: 11, parent_id: 10, name: 'first', is_folder: true });
  add({ item_id: 12, parent_id: 11, name: 'nested', is_folder: true });
  add({ item_id: 13, parent_id: 12, name: 'note.md', size: 100 });
  expect(scopes()[0]).toMatchObject({
    total_size: 100,
    total_files: 1,
    total_folders: 2,
    cloud_only_files: 1,
    latest_mtime: 42,
  });
  read((m, s) => {
    upsertWatchItem(s, m, { item_id: 11, tags: ['red', 'red'] });
    expect(queryChildren(m, s, { parentId: 10 }).items[0]).toMatchObject({
      watch: { tags: ['red'] },
      size: 100,
      direct_children: 1,
    });
    expect(queryItemDetail(m, s, 13)?.inherited_watches).toHaveLength(1);
    expect(searchItems(m, 'NOTE', 3).items[0]?.path).toBe('/A/first/nested/note.md');
  });
  expect(() => add({ item_id: 11, parent_id: 12 })).toThrow('Cyclic');
  add({ item_id: 13, materialized: true, size: 21 });
  add({ item_id: 11, parent_id: 20, name: 'moved', actions: ['移动', '重命名'] });
  expect(scopes()[0]).toEqual(initial[0]);
  expect(scopes()[1]).toMatchObject({
    total_folders: 2,
    total_files: 1,
    total_size: 21,
    cloud_only_files: 0,
    downloaded_files: 1,
  });
  expect(read((m, s) => queryItemDetail(m, s, 13)?.item)).toMatchObject({
    scope_key: 'B',
    path: '/B/moved/nested/note.md',
  });
  expect(add({ item_id: 11, tombstoned: true }).deleted_ids.sort()).toEqual([11, 12, 13]);
  expect(scopes()).toEqual(initial);
});
it('combines deduplicated live and historical pages with all filters, counts, and read state', () => {
  roots();
  add({ item_id: 11, parent_id: 10, name: 'folder', is_folder: true });
  for (const item_id of [12, 13, 14, 21])
    add({
      item_id,
      parent_id: item_id === 21 ? 20 : 11,
      name: item_id + '.txt',
      modified_by: item_id === 14 ? 'Ben' : 'Amy',
      actions: ['新建', '内容变更'],
    });
  read((m, s) => upsertWatchItem(s, m, { item_id: 10, tags: 'red, green', silent_days: 4 }));
  const push = {
    source: 'watcher',
    events: [
      {
        item_id: 12,
        anchor: 7,
        parent_id: 11,
        actions: ['内容变更'],
        mtime: 99,
        size: 4,
        modified_by: 'Amy',
      },
    ],
  };
  expect(ingestPushEvents(state, meta, hub, push)).toMatchObject({
    inserted: 1,
    watched: 1,
    unread_watched: 1,
  });
  expect(ingestPushEvents(state, meta, hub, push).duplicates).toBe(1);
  read((m, s) => {
    const first = queryInfiniteUpdates(s, m, { limit: 2 });
    expect(first).toMatchObject({ total: 4, live_count: 1, has_more: true });
    expect(first.items[0]?.item_id).toBe(12);
    const second = queryInfiniteUpdates(s, m, { limit: 2, offset: 2 });
    expect(second.has_more).toBe(false);
    expect([...first.items, ...second.items].map((i) => i.item_id).sort()).toEqual([
      12, 13, 14, 21,
    ]);
    expect(queryInfiniteUpdates(s, m, { watchedOnly: true }).total).toBe(3);
    expect(
      queryInfiniteUpdates(s, m, { modifiedBy: 'Amy', tag: 'green', action: '内容变更' }).items.map(
        (i) => i.item_id,
      ),
    ).toEqual([12]);
    expect(queryInfiniteUpdates(s, m, { tag: 'unknown' }).total).toBe(0);
    expect(queryInfiniteUpdates(s, m, { action: '新建' }).total).toBe(3);
    expect(queryUpdateFilterOptions(s, m).modifiers).toContainEqual(
      expect.objectContaining({ name: 'Amy', live_hits: 1 }),
    );
    expect(listWatchlist(s, m)[0]).toMatchObject({
      size: 4,
      update_count: 1,
      unread_count: 1,
      silent_days: 4,
    });
    expect(markUpdatesRead(s, { ids: [first.items[0]?.id ?? 0] })).toBe(0);
    expect(deleteWatchItem(s, { item_id: 10 })).toBe(true);
  });
});
it('rolls back the event batch on invalid moves and leaves simulated items out of the tree', () => {
  roots();
  add({ item_id: 11, parent_id: 10, is_folder: true, name: 'folder' });
  expect(() =>
    ingestPushEvents(state, meta, hub, {
      source: 'watcher',
      events: [
        { item_id: 12, parent_id: 10, name: 'new' },
        { item_id: 10, parent_id: 11 },
      ],
    }),
  ).toThrow('Cyclic');
  expect(read((m, s) => getScopesAndMeta(m, s).total_updates)).toBe(0);
  expect(
    ingestPushEvents(state, meta, hub, {
      source: 'simulate',
      events: [{ item_id: 12, name: 'new', parent_id: 10 }],
    }).tree_changed,
  ).toBe(false);
  expect(read((m, s) => queryItemDetail(m, s, 12))).toBeNull();
});
function local(id = 'drive'): DriveSourceConfig {
  const mountRootPath = join(dir, id);
  mkdirSync(mountRootPath);
  return {
    id,
    label: id,
    adapter: 'generic-filesystem',
    enabled: true,
    mountRootPath,
    pollIntervalMs: 100,
  };
}
it('takes a metadata-only generic snapshot and detects edits, additions and deletions', async () => {
  const source = local();
  const mount = source.mountRootPath!;
  const adapter = new GenericFilesystemAdapter();
  writeFileSync(join(mount, 'a.txt'), 'a');
  symlinkSync(dir, join(mount, 'loop'), 'dir');
  expect((await adapter.buildSnapshot(source, meta)).total_nodes).toBe(2);
  const cursor = await adapter.getLatestCursor(source);
  writeFileSync(join(mount, 'a.txt'), 'changed');
  writeFileSync(join(mount, 'b.txt'), 'new');
  const result = await adapter.pollChanges(source, cursor);
  expect(result.events.map((e) => [e.name, e.actions])).toEqual([
    ['a.txt', ['内容变更']],
    ['b.txt', ['新建']],
  ]);
  rmSync(join(mount, 'a.txt'));
  expect((await adapter.pollChanges(source, result.maxAnchor)).events[0]?.tombstoned).toBe(true);
});
it('publishes multiple sources, maps paths safely and retains the last snapshot on failure', async () => {
  const a = local('a'),
    b = local('b');
  writeFileSync(join(a.mountRootPath!, 'x'), 'x');
  const settings = withStateDb(state, (s) => {
    saveSettings(s, { driveSources: [a, b], llm: { model: 'x' } });
    saveSettings(s, { llm: { enabled: true } });
    return loadSettings(s);
  });
  expect(settings.llm.model).toBe('x');
  expect((await rebuildSnapshotFromSettings(state, meta, hub)).scopes).toHaveLength(2);
  expect(hub.getPerfMetrics().indexed_nodes).toBe(3);
  withMetaDb(
    meta,
    (m) => {
      const id = searchItems(m, 'x').items[0]!.id;
      expect(resolveLocalFilePath(settings, m, id)).toBe(join(a.mountRootPath!, 'x'));
      m.exec("UPDATE items SET name='../bad' WHERE is_folder=0");
      expect(resolveLocalFilePath(settings, m, id)).toBeNull();
    },
    false,
  );
  rmSync(b.mountRootPath!, { recursive: true });
  await expect(rebuildSnapshotFromSettings(state, meta, hub)).rejects.toThrow();
  expect(read((m, s) => getScopesAndMeta(m, s).scopes)).toHaveLength(2);
});
function fixture(): DriveSourceConfig {
  const group = join(
    dir,
    'Library/Group Containers/UBF8T346G9.OneDriveStandaloneSuite/.Dbfs.Dbfs_Business1.noindex',
  );
  const settings = join(dir, 'Library/Application Support/OneDrive/settings/Business1');
  const mountRootPath = join(dir, 'Library/CloudStorage/OneDrive-Business');
  for (const d of [group, settings, mountRootPath]) mkdirSync(d, { recursive: true });
  const dbfsPath = join(group, 'dbfs.db'),
    syncDbPath = join(settings, 'SyncEngineDatabase.db');
  withMetaDb(
    dbfsPath,
    (db) =>
      db.exec(`
    CREATE TABLE dbfs_mftrecord(itemid INTEGER PRIMARY KEY,parentid INTEGER,itemtype INTEGER,name TEXT,tombstoned INTEGER,mtime INTEGER,size INTEGER,uti TEXT,ctime INTEGER,materialized INTEGER);
    CREATE TABLE dbfs_changerecord(anchor INTEGER PRIMARY KEY,itemid INTEGER,parentid INTEGER,change_type INTEGER,old_name TEXT,old_parentid TEXT);
    INSERT INTO dbfs_mftrecord VALUES(10,1,2,'//v0/<0>//A',0,1,0,'',1,0),(11,10,1,'doc.txt',0,2,5,'text',1,0),(20,1,2,'B',0,1,0,'',1,0);
    INSERT INTO dbfs_changerecord VALUES(3,11,10,3,NULL,NULL);
  `),
    false,
  );
  withMetaDb(
    syncDbPath,
    (db) =>
      db.exec(`
    CREATE TABLE od_ClientFolder_Records(resourceID TEXT,parentResourceID TEXT,folderName TEXT,itemIndex INTEGER);
    CREATE TABLE od_ClientFile_Records(resourceID TEXT,parentResourceID TEXT,fileName TEXT,itemIndex INTEGER,eTag TEXT,lastChange INTEGER,size INTEGER,sharedItem INTEGER,irmEncrypted INTEGER);
    CREATE TABLE od_GraphMetadata_Records(resourceID TEXT,modifiedBy TEXT,createdBy TEXT);
    CREATE TABLE od_ScopeInfo_Records(scopeID TEXT,webURL TEXT);
    INSERT INTO od_ClientFolder_Records VALUES('root','','A',10);
    INSERT INTO od_ClientFile_Records VALUES('doc','root','doc.txt',11,'tag',2,5,1,1);
    INSERT INTO od_GraphMetadata_Records VALUES('doc','Amy','Ben');
    INSERT INTO od_ScopeInfo_Records VALUES('root','https://example.org');
  `),
    false,
  );
  return {
    id: 'Business1',
    label: 'test',
    enabled: true,
    adapter: 'macos-onedrive-dbfs',
    dbfsPath,
    syncDbPath,
    mountRootPath,
    includeRootFolders: ['A'],
    pollIntervalMs: 100,
  };
}
it('discovers and joins DBFS metadata, filters roots and polls ordered changes including temporary-parent deletes', async () => {
  const source = fixture();
  expect(discoverLocalDriveSources(dir)[0]).toMatchObject({
    status: 'ready',
    detectedRootFolders: ['A', 'B'],
    itemCountEstimate: 3,
  });
  const adapter = new MacosOneDriveDbfsAdapter();
  expect(await adapter.buildSnapshot(source, meta)).toMatchObject({
    total_nodes: 2,
    scopes: [{ web_url: 'https://example.org', total_files: 1, total_size: 5 }],
  });
  expect(read((m, s) => queryItemDetail(m, s, 11)?.item)).toMatchObject({
    last_action: '新建+内容变更',
    etag: 'tag',
    modified_by: 'Amy',
    shared_item: 1,
    irm_encrypted: 1,
  });
  withMetaDb(
    source.dbfsPath!,
    (db) =>
      db.exec(
        `INSERT INTO dbfs_changerecord VALUES(4,11,10,32,'old.txt','10'),(5,11,9223372036854775708,0,NULL,'10')`,
      ),
    false,
  );
  const result = await adapter.pollChanges(source, 3);
  expect(result.maxAnchor).toBe(5);
  expect(result.events[0]).toMatchObject({
    anchor: 4,
    old_path: '/A/old.txt',
    path: '/A/doc.txt',
    created_by: 'Ben',
    modified_by: 'Amy',
    uti: 'text',
    ctime: 1,
  });
  expect(result.events[1]?.actions).toEqual(['删除']);
});
it('uses SyncEngine records alone and detects version changes', async () => {
  const source = { ...fixture(), adapter: 'sync-engine-only' as const };
  const adapter = new SyncEngineOnlyAdapter();
  expect((await adapter.buildSnapshot(source, meta)).scopes[0]?.total_files).toBe(1);
  withMetaDb(
    source.syncDbPath!,
    (db) => db.exec("UPDATE od_ClientFile_Records SET eTag='changed'"),
    false,
  );
  expect((await adapter.pollChanges(source, 0)).events[0]).toMatchObject({
    item_id: 11,
    actions: ['内容变更'],
    modified_by: 'Amy',
  });
});
it('skips idle database polls and resumes using the persisted cursor', async () => {
  const source = fixture();
  withStateDb(state, (s) => saveSettings(s, { driveSources: [source] }));
  await rebuildSnapshotFromSettings(state, meta, hub);
  vi.useFakeTimers();
  const broadcast = vi.spyOn(hub, 'broadcast');
  await watcher.start();
  expect(hub.getWatcherStatus().online).toBe(true);
  const cursor = join(dir, '.watcher_cursor.json');
  expect(JSON.parse(readFileSync(cursor, 'utf8')).Business1).toBe(3);
  const prepare = vi.spyOn(DatabaseSync.prototype, 'prepare');
  await vi.advanceTimersByTimeAsync(300);
  expect(prepare).not.toHaveBeenCalled();
  prepare.mockRestore();
  expect(broadcast.mock.calls.filter(([k]) => k === 'watcher_status').length).toBeGreaterThan(2);
  watcher.stop();
  withMetaDb(
    source.dbfsPath!,
    (db) =>
      db.exec(
        'UPDATE dbfs_mftrecord SET size=8 WHERE itemid=11;INSERT INTO dbfs_changerecord VALUES(4,11,10,1,NULL,NULL)',
      ),
    false,
  );
  await watcher.start();
  expect(JSON.parse(readFileSync(cursor, 'utf8')).Business1).toBe(4);
  expect(read((m, s) => queryItemDetail(m, s, 11)?.item.size)).toBe(8);
  expect(broadcast.mock.calls.filter(([k]) => k === 'update')).toHaveLength(1);
});
it('tracks nearest-rank percentiles over the latest 500 observations', () => {
  expect(hub.getPerfMetrics().avg_query_ms).toBe(0);
  for (let i = 0; i < 100; i++) hub.recordRequest(9999);
  for (let i = 1; i <= 500; i++) hub.recordQuery(i);
  expect(hub.getPerfMetrics()).toMatchObject({
    total_requests: 600,
    query_p50_ms: 250,
    query_p95_ms: 475,
    avg_query_ms: 250.5,
  });
});
it('recovers a purged DBFS deletion from the last published path', async () => {
  const source = fixture();
  const adapter = new MacosOneDriveDbfsAdapter();
  await adapter.buildSnapshot(source, meta);
  withMetaDb(
    source.dbfsPath!,
    (db) =>
      db.exec(`DELETE FROM dbfs_mftrecord WHERE itemid=11;
    INSERT INTO dbfs_changerecord VALUES(4,11,9223372036854775708,0,NULL,NULL)`),
    false,
  );
  const { events } = await adapter.pollChanges(source, 3, { metaDbPath: meta });
  expect(events[0]).toMatchObject({ tombstoned: true, item_id: 11, path: '/A/doc.txt' });
  ingestPushEvents(state, meta, hub, { source: 'watcher', events });
  expect(read((m, s) => queryItemDetail(m, s, 11))).toBeNull();
  expect(hub.getPerfMetrics().indexed_nodes).toBe(1);
});
it('keeps watch paths current after move-out and a partial rename', () => {
  roots();
  add({ item_id: 11, parent_id: 10, is_folder: true, name: 'folder' });
  add({ item_id: 12, parent_id: 11, name: 'child.txt' });
  read((m, s) => {
    upsertWatchItem(s, m, { item_id: 10 });
    upsertWatchItem(s, m, { item_id: 12 });
  });
  const result = ingestPushEvents(state, meta, hub, {
    source: 'watcher',
    events: [
      { item_id: 11, parent_id: 20, actions: ['移动'], anchor: 100 },
      { item_id: 12, name: 'renamed.md', actions: ['重命名'], anchor: 101 },
    ],
  });
  expect(result.watched).toBe(2);
  expect(read((m, s) => listWatchlist(s, m).find((w) => w.item_id === 12))).toMatchObject({
    path: '/B/folder/renamed.md',
    scope_key: 'B',
    ext: 'md',
  });
});
it('streams typed SSE frames and removes disconnected clients', () => {
  const res = Object.assign(new EventEmitter(), {
    writeHead: vi.fn(),
    write: vi.fn(() => true),
    writableLength: 0,
  });
  hub.addClient(res as unknown as ServerResponse);
  expect(hub.getWatcherStatus().sse_clients).toBe(1);
  hub.broadcast('unread_changed', { unread_watched: 3 });
  expect(res.write).toHaveBeenLastCalledWith(
    'event: unread_changed\ndata: {"unread_watched":3}\n\n',
  );
  res.emit('close');
  expect(hub.getPerfMetrics().sse_clients).toBe(0);
});
it('reconciles generic filesystem changes made while the watcher was offline', async () => {
  const source = local();
  const file = join(source.mountRootPath!, 'file.md');
  writeFileSync(file, 'old');
  withStateDb(state, (s) => saveSettings(s, { driveSources: [source] }));
  await rebuildSnapshotFromSettings(state, meta, hub);
  writeFileSync(file, 'new revision');
  await watcher.start();
  const page = read((m, s) => queryInfiniteUpdates(s, m, {}));
  expect(page.live_count).toBe(1);
  expect(page.items[0]).toMatchObject({ actions: ['内容变更'], size: 12 });
  await watcher.restart();
  expect(read((m, s) => queryInfiniteUpdates(s, m, {}).live_count)).toBe(1);
});

it('discovers Windows-style SyncEngine sources and tolerates unavailable databases', () => {
  const home = join(dir, 'profile');
  const localApp = join(home, 'AppData/Local');
  vi.stubEnv('LOCALAPPDATA', localApp);
  vi.stubEnv('USERPROFILE', home);
  expect(discoverLocalDriveSources(home)).toEqual([]);
  const settings = join(localApp, 'Microsoft/OneDrive/settings/Business1');
  const mount = join(home, 'OneDrive - Company');
  mkdirSync(settings, { recursive: true });
  mkdirSync(join(mount, 'Work'), { recursive: true });
  withMetaDb(
    join(settings, 'SyncEngineDatabase.db'),
    (db) =>
      db.exec(`
    CREATE TABLE od_ClientFolder_Records(resourceID TEXT,parentResourceID TEXT,folderName TEXT);
    INSERT INTO od_ClientFolder_Records VALUES('a','','Work'),('b','a','Nested');
    CREATE TABLE od_ClientFile_Records(resourceID TEXT);
  `),
    false,
  );
  const locked = join(localApp, 'Microsoft/OneDrive/settings/Personal');
  mkdirSync(locked);
  writeFileSync(join(locked, 'SyncEngineDatabase.db'), 'invalid database');
  expect(discoverLocalDriveSources(home)).toEqual([
    expect.objectContaining({
      adapter: 'sync-engine-only',
      mountRootPath: mount,
      detectedRootFolders: ['Work'],
      itemCountEstimate: 2,
      status: 'ready',
    }),
    expect.objectContaining({ status: 'locked' }),
  ]);
});
it('adds last_action to a legacy tree before recreating its index', () => {
  roots();
  withMetaDb(
    meta,
    (m) =>
      m.exec('DROP INDEX idx_items_action_timeline; ALTER TABLE items DROP COLUMN last_action'),
    false,
  );
  ensureMetaSchema(meta);
  expect(read((m, s) => queryItemDetail(m, s, 10)?.item.last_action)).toBe('云端同步');
});

it('suppresses hydration/eviction metadata noise (0x104/0x004) while silently syncing materialized state and coalescing duplicate edits', async () => {
  const source = fixture();
  const adapter = new MacosOneDriveDbfsAdapter();
  await adapter.buildSnapshot(source, meta);
  read((m, s) => upsertWatchItem(s, m, { item_id: 10, tags: ['高优跟踪'] }), false);
  const hub = new SseHub();

  // Simulate downloading a cloud-only file for Diff (materialized 0 -> 1) with 0x104 + 0x004 noise records
  withMetaDb(
    source.dbfsPath!,
    (db) =>
      db.exec(`
        UPDATE dbfs_mftrecord SET materialized=1 WHERE itemid=11;
        INSERT INTO dbfs_changerecord VALUES
          (4, 11, 10, 260, '', '10'),
          (5, 11, 10, 260, '', '10'),
          (6, 11, 10, 4, '', '10');
      `),
    false,
  );
  const hydrated = await adapter.pollChanges(source, 3, { metaDbPath: meta });
  expect(hydrated.maxAnchor).toBe(6);
  const res1 = ingestPushEvents(state, meta, hub, {
    source: 'macos-onedrive-dbfs',
    events: hydrated.events,
    anchor: hydrated.maxAnchor,
  });
  expect(res1.inserted).toBe(0);
  expect(res1.watched).toBe(0);
  expect(res1.tree_changed).toBe(true);
  expect(read((m, s) => queryItemDetail(m, s, 11)?.item.materialized)).toBe(1);

  // Simulate eviction back to cloud-only (materialized 1 -> 0) with 0x104 + 0x004 noise records
  withMetaDb(
    source.dbfsPath!,
    (db) =>
      db.exec(`
        UPDATE dbfs_mftrecord SET materialized=0 WHERE itemid=11;
        INSERT INTO dbfs_changerecord VALUES
          (7, 11, 10, 260, '', '10'),
          (8, 11, 10, 4, '', '10');
      `),
    false,
  );
  const evicted = await adapter.pollChanges(source, 6, { metaDbPath: meta });
  const res2 = ingestPushEvents(state, meta, hub, {
    source: 'macos-onedrive-dbfs',
    events: evicted.events,
    anchor: evicted.maxAnchor,
  });
  expect(res2.inserted).toBe(0);
  expect(res2.watched).toBe(0);
  expect(read((m, s) => queryItemDetail(m, s, 11)?.item.materialized)).toBe(0);

  // Real content change (0x15) emitted twice in burst must coalesce to 1 clean event
  withMetaDb(
    source.dbfsPath!,
    (db) =>
      db.exec(`
        UPDATE dbfs_mftrecord SET size=99, mtime=500 WHERE itemid=11;
        INSERT INTO dbfs_changerecord VALUES
          (9, 11, 10, 21, '', '10'),
          (10, 11, 10, 21, '', '10'),
          (11, 11, 10, 4, '', '10');
      `),
    false,
  );
  const realEdit = await adapter.pollChanges(source, 8, { metaDbPath: meta });
  expect(realEdit.events).toHaveLength(1);
  expect(realEdit.events[0]?.actions).toEqual(['内容变更']);
  const res3 = ingestPushEvents(state, meta, hub, {
    source: 'macos-onedrive-dbfs',
    events: realEdit.events,
    anchor: realEdit.maxAnchor,
  });
  expect(res3.inserted).toBe(1);
  expect(res3.watched).toBe(1);

  // Full snapshot rebuild must preserve last substantive action (内容变更) despite trailing 0x004/0x104 rows
  await adapter.buildSnapshot(source, meta);
  expect(read((m, s) => queryItemDetail(m, s, 11)?.item.last_action)).toBe('内容变更');
});

it('prunes aged update_events and caps LRU doc_diff_cache without touching unread watched alerts', () => {
  const nowSec = Math.floor(Date.now() / 1000);
  withStateDb(state, (s) => {
    // 1 old unwatched event (should be pruned), 1 old unread watched alert (must be kept), 1 fresh event (must be kept)
    s.prepare(
      `INSERT INTO update_events(event_key,name,path,is_watched,is_read,synced_at,received_at) VALUES
       ('old-unwatched','a.txt','/a.txt',0,0,?,?),
       ('old-unread','b.txt','/b.txt',1,0,?,?),
       ('fresh','c.txt','/c.txt',0,0,?,?)`,
    ).run(
      nowSec - 120 * 86400,
      nowSec - 120 * 86400,
      nowSec - 120 * 86400,
      nowSec - 120 * 86400,
      nowSec - 60,
      nowSec - 60,
    );
    for (let i = 1; i <= 5; i++) {
      s.prepare('INSERT INTO doc_diff_cache VALUES (?, ?, ?)').run(i, '{}', nowSec + i);
    }
    const res = pruneStateDb(s, { maxEventAgeDays: 90, maxEventRows: 100, maxDiffCacheRows: 2 });
    expect(res).toEqual({ prunedEvents: 1, prunedDiffs: 3 });
    expect(s.prepare('SELECT event_key FROM update_events ORDER BY id').all()).toEqual([
      { event_key: 'old-unread' },
      { event_key: 'fresh' },
    ]);
    expect(s.prepare('SELECT item_id FROM doc_diff_cache ORDER BY item_id').all()).toEqual([
      { item_id: 4 },
      { item_id: 5 },
    ]);
  });
});

it('inspects source root folders and browses local paths cleanly without hardcoding org folders', () => {
  const driveRoot = join(dir, 'OneDrive-Acme');
  mkdirSync(join(driveRoot, 'Project Alpha'), { recursive: true });
  mkdirSync(join(driveRoot, 'Team Docs'), { recursive: true });
  mkdirSync(join(driveRoot, '.hidden'), { recursive: true });
  writeFileSync(join(driveRoot, 'dbfs.db'), '');
  writeFileSync(join(driveRoot, 'notes.txt'), 'hello');

  const fsInspect = inspectDriveSourceRoots({
    adapter: 'generic-filesystem',
    mountRootPath: driveRoot,
  });
  expect(fsInspect.sourceUsed).toBe('filesystem');
  expect(fsInspect.rootFolders).toEqual(['Project Alpha', 'Team Docs']);

  const dirBrowse = browseLocalPath(join(driveRoot, 'dbfs.db'), { mode: 'dir', home: dir });
  expect(dirBrowse.current).toBe(driveRoot);
  expect(dirBrowse.entries.map((e) => e.name)).toEqual(['Project Alpha', 'Team Docs', '.hidden']);
  expect(dirBrowse.entries.find((e) => e.name === '.hidden')?.is_hidden).toBe(true);

  const fileBrowse = browseLocalPath(driveRoot, {
    mode: 'file',
    exts: ['.db'],
    home: dir,
  });
  expect(fileBrowse.entries.filter((e) => !e.is_dir).map((e) => e.name)).toEqual(['dbfs.db']);

  const defaults = getDefaultSettings();
  for (const s of defaults.driveSources) {
    expect(s.includeRootFolders ?? []).toEqual([]);
  }
});

it('resolves OneDrive items by full path with Unicode normalization and optional parent fallback', () => {
  roots();
  add({ item_id: 11, parent_id: 10, name: '20 Projects', is_folder: true });
  add({ item_id: 12, parent_id: 11, name: 'Café Plan.docx', size: 120 });

  read((m, s) => {
    const exact = queryItemByPath(m, s, '/A/20 Projects/Café Plan.docx');
    expect(exact?.exact).toBe(true);
    expect(exact?.item.id).toBe(12);
    expect(exact?.ancestors.map((a) => a.name)).toEqual(['A', '20 Projects']);

    // NFD decomposed path from macOS matches NFC stored name
    const nfdPath = '/A/20 Projects/Cafe\u0301 Plan.docx';
    expect(queryItemByPath(m, s, nfdPath)?.item.id).toBe(12);

    // Missing leaf returns null by default, or deepest existing parent when fallbackParent=true
    expect(queryItemByPath(m, s, '/A/20 Projects/deleted.docx')).toBeNull();
    const fallback = queryItemByPath(m, s, '/A/20 Projects/deleted.docx', { fallbackParent: true });
    expect(fallback?.exact).toBe(false);
    expect(fallback?.item.id).toBe(11);
  });
});

it('syncs individual cloud drives independently, queries drive roots, and serves cross-drive Tag drives', async () => {
  const driveA = join(dir, 'drive-a');
  const driveB = join(dir, 'drive-b');
  mkdirSync(join(driveA, 'Alpha'), { recursive: true });
  mkdirSync(join(driveA, 'Beta'), { recursive: true });
  writeFileSync(join(driveA, 'Alpha', 'a.md'), 'alpha');
  mkdirSync(join(driveB, 'Obsidian'), { recursive: true });
  writeFileSync(join(driveB, 'Obsidian', 'note.md'), 'personal');

  const srcA: DriveSourceConfig = {
    id: 'driveA',
    label: 'OneDrive Business',
    adapter: 'generic-filesystem',
    mountRootPath: driveA,
    includeRootFolders: ['Alpha', 'Beta'],
    enabled: true,
  };
  const srcB: DriveSourceConfig = {
    id: 'driveB',
    label: 'OneDrive Personal',
    adapter: 'generic-filesystem',
    mountRootPath: driveB,
    includeRootFolders: ['Obsidian'],
    enabled: true,
  };
  withStateDb(state, (s) => saveSettings(s, { driveSources: [srcA, srcB] }));

  // Sync only Drive A first
  const resA = await rebuildSingleSourceSnapshot(state, meta, hub, 'driveA');
  expect(resA.source_id).toBe('driveA');
  expect(resA.scopes.map((sc) => sc.display_name).sort()).toEqual(['Alpha', 'Beta']);

  // Now sync only Drive B — Drive A scopes must remain intact!
  const resB = await rebuildSingleSourceSnapshot(state, meta, hub, 'driveB');
  expect(resB.source_id).toBe('driveB');
  expect(resB.scopes.map((sc) => sc.display_name).sort()).toEqual(['Alpha', 'Beta', 'Obsidian']);

  read((m, s) => {
    const statuses = getDriveSourceStatuses(m, s);
    expect(statuses.find((st) => st.source_id === 'driveA')?.scope_count).toBe(2);
    expect(statuses.find((st) => st.source_id === 'driveB')?.scope_count).toBe(1);
    expect(statuses.find((st) => st.source_id === 'driveB')?.last_synced_at).toBeGreaterThan(0);

    // Drive-scoped parent_id=0 returns ONLY that drive's top-level folders
    const driveARoots = queryChildren(m, s, { parentId: 0, sourceId: 'driveA' });
    expect(driveARoots.items.map((i) => i.name).sort()).toEqual(['Alpha', 'Beta']);
    const driveBRoots = queryChildren(m, s, { parentId: 0, sourceId: 'driveB' });
    expect(driveBRoots.items.map((i) => i.name)).toEqual(['Obsidian']);

    // Tag one folder on Drive A and one folder on Drive B with the same Tag
    const alphaId = driveARoots.items.find((i) => i.name === 'Alpha')!.id;
    const obsId = driveBRoots.items[0]!.id;
    upsertWatchItem(s, m, { item_id: alphaId, tags: ['研究'] });
    upsertWatchItem(s, m, { item_id: obsId, tags: ['研究'] });

    // Cross-drive Tag virtual drive returns BOTH folders together
    const tagDrive = queryChildren(m, s, { parentId: -1, tag: '研究' });
    expect(tagDrive.items.map((i) => i.name).sort()).toEqual(['Alpha', 'Obsidian']);

    // Temporarily disabling Drive B hides it from active scopes, children, search, and tag drive
    saveSettings(s, { driveSources: [srcA, { ...srcB, enabled: false }] });
    expect(getScopesAndMeta(m, s).scopes.map((sc) => sc.display_name).sort()).toEqual([
      'Alpha',
      'Beta',
    ]);
    expect(queryChildren(m, s, { parentId: 0, sourceId: 'driveB' }).items).toEqual([]);
    expect(queryChildren(m, s, { parentId: -1, tag: '研究' }).items.map((i) => i.name)).toEqual([
      'Alpha',
    ]);
    const disabledScopes = getDisabledScopeKeys(m, s);
    expect(searchItems(m, 'note.md', 20, disabledScopes).items).toEqual([]);
    // Settings status card still remembers Drive B's cached counts so re-enabling is instant
    expect(getDriveSourceStatuses(m, s).find((st) => st.source_id === 'driveB')).toMatchObject({
      enabled: false,
      scope_count: 1,
    });
  });
});
