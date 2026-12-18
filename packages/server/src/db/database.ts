import { DatabaseSync, type SQLInputValue } from 'node:sqlite';
import { homedir } from 'node:os';
import { mkdirSync, realpathSync, existsSync } from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const DEFAULT_DATA_DIR = path.resolve(
  path.dirname(fileURLToPath(import.meta.url)),
  '../../../..',
  'data',
);

export function resolveDataDir(dir?: string) {
  if (dir) return path.resolve(dir);
  if (process.env.WATCHTOWER_DATA_DIR) return path.resolve(process.env.WATCHTOWER_DATA_DIR);
  return DEFAULT_DATA_DIR;
}
export const DATA_DIR = resolveDataDir();
function open(file: string, readOnly: boolean) {
  // A misconfigured database path must never hydrate a File Provider document.
  if (process.platform === 'darwin' && file !== ':memory:') {
    const cloud = path.join(homedir(), 'Library/CloudStorage').toLowerCase();
    const underCloud = (p: string) =>
      p.toLowerCase() === cloud || p.toLowerCase().startsWith(cloud + path.sep);
    const absolute = path.resolve(file);
    if (underCloud(absolute)) throw new Error('Database path is inside CloudStorage');
    let existing = absolute;
    while (!existsSync(existing) && path.dirname(existing) !== existing)
      existing = path.dirname(existing);
    if (underCloud(realpathSync(existing)))
      throw new Error('Database path resolves inside CloudStorage');
  }
  if (!readOnly) mkdirSync(path.dirname(file), { recursive: true });
  const db = new DatabaseSync(file, { readOnly });
  try {
    db.exec('PRAGMA busy_timeout=5000');
    return db;
  } catch (error) {
    db.close();
    throw error;
  }
}
export const openMetaDb = (file: string, readonly = true) => open(file, readonly);
export const openStateDb = (file: string, readonly = false) => open(file, readonly);

function usingDb<T>(db: DatabaseSync, fn: (db: DatabaseSync) => T): T {
  try {
    return fn(db);
  } finally {
    db.close();
  }
}
export function withMetaDb<T>(file: string, fn: (db: DatabaseSync) => T, readonly = true): T {
  return usingDb(openMetaDb(file, readonly), fn);
}
export function withStateDb<T>(file: string, fn: (db: DatabaseSync) => T, readonly = false): T {
  return usingDb(openStateDb(file, readonly), fn);
}
export function transaction<T>(db: DatabaseSync, fn: () => T): T {
  db.exec('BEGIN IMMEDIATE');
  try {
    const result = fn();
    db.exec('COMMIT');
    return result;
  } catch (error) {
    db.exec('ROLLBACK');
    throw error;
  }
}
export function rows<T>(db: DatabaseSync, sql: string, ...args: SQLInputValue[]): T[] {
  return db.prepare(sql).all(...args) as T[];
}
export function one<T>(db: DatabaseSync, sql: string, ...args: SQLInputValue[]): T | undefined {
  return db.prepare(sql).get(...args) as T | undefined;
}
export function count(db: DatabaseSync, sql: string, ...args: SQLInputValue[]) {
  return Number(db.prepare(sql).get(...args)?.n ?? 0);
}
export const now = () => Math.floor(Date.now() / 1000);

function addMissing(db: DatabaseSync, table: string, column: string, declaration: string) {
  if (!db.prepare('SELECT 1 FROM pragma_table_info(?) WHERE name=?').get(table, column))
    db.exec(`ALTER TABLE ${table} ADD COLUMN ${column} ${declaration}`);
}
export function initStateDb(file: string) {
  withStateDb(file, (db) =>
    transaction(db, () => {
      db.exec(`
      CREATE TABLE IF NOT EXISTS watchlist (
        id INTEGER PRIMARY KEY AUTOINCREMENT, item_id INTEGER NOT NULL UNIQUE,
        scope_key TEXT NOT NULL, is_folder INTEGER NOT NULL DEFAULT 1,
        name TEXT NOT NULL, path TEXT NOT NULL, tags_json TEXT NOT NULL DEFAULT '[]',
        description TEXT NOT NULL DEFAULT '', include_subfolders INTEGER NOT NULL DEFAULT 1,
        created_at INTEGER NOT NULL, updated_at INTEGER NOT NULL, silent_days INTEGER NOT NULL DEFAULT 7
      );
      CREATE INDEX IF NOT EXISTS idx_watchlist_path ON watchlist(path);
      CREATE INDEX IF NOT EXISTS idx_watchlist_item ON watchlist(item_id);
      CREATE TABLE IF NOT EXISTS update_events (
        id INTEGER PRIMARY KEY AUTOINCREMENT, event_key TEXT NOT NULL UNIQUE,
        anchor INTEGER NOT NULL DEFAULT 0, item_id INTEGER NOT NULL DEFAULT 0,
        scope_key TEXT NOT NULL DEFAULT '', is_folder INTEGER NOT NULL DEFAULT 0,
        name TEXT NOT NULL, ext TEXT NOT NULL DEFAULT '', path TEXT NOT NULL,
        old_path TEXT NOT NULL DEFAULT '', actions_json TEXT NOT NULL DEFAULT '[]',
        size INTEGER NOT NULL DEFAULT 0, materialized INTEGER NOT NULL DEFAULT 0,
        modified_by TEXT NOT NULL DEFAULT '', mtime INTEGER NOT NULL DEFAULT 0,
        synced_at INTEGER NOT NULL DEFAULT 0, content_hash TEXT NOT NULL DEFAULT '',
        matched_watches_json TEXT NOT NULL DEFAULT '[]', is_watched INTEGER NOT NULL DEFAULT 0,
        is_read INTEGER NOT NULL DEFAULT 0, source TEXT NOT NULL DEFAULT 'watcher',
        received_at INTEGER NOT NULL
      );
      CREATE INDEX IF NOT EXISTS idx_updates_received ON update_events(received_at DESC,id DESC);
      CREATE INDEX IF NOT EXISTS idx_updates_watched ON update_events(is_watched,is_read,id DESC);
      CREATE INDEX IF NOT EXISTS idx_updates_path ON update_events(path);
      CREATE INDEX IF NOT EXISTS idx_updates_timeline ON update_events(synced_at DESC,id DESC);
      CREATE INDEX IF NOT EXISTS idx_updates_item ON update_events(item_id);
      CREATE TABLE IF NOT EXISTS app_settings (key TEXT PRIMARY KEY,value_json TEXT NOT NULL,updated_at INTEGER NOT NULL);
      CREATE TABLE IF NOT EXISTS doc_snapshots (item_id INTEGER PRIMARY KEY,path TEXT NOT NULL,
        content_hash TEXT NOT NULL DEFAULT '',text_content TEXT NOT NULL,updated_at INTEGER NOT NULL,modified_by TEXT NOT NULL DEFAULT '');
      CREATE TABLE IF NOT EXISTS doc_diff_cache (item_id INTEGER PRIMARY KEY,result_json TEXT NOT NULL,analyzed_at INTEGER NOT NULL);
      CREATE TABLE IF NOT EXISTS teams_meetings (
        id TEXT PRIMARY KEY,
        timestamp_ms INTEGER NOT NULL DEFAULT 0,
        record_json TEXT NOT NULL,
        scanned_at INTEGER NOT NULL
      );
      CREATE INDEX IF NOT EXISTS idx_teams_meetings_ts ON teams_meetings(timestamp_ms DESC);
      CREATE TABLE IF NOT EXISTS teams_transcripts (
        meeting_id TEXT PRIMARY KEY,
        format TEXT NOT NULL DEFAULT 'vtt',
        raw_content TEXT NOT NULL,
        cues_json TEXT NOT NULL,
        summary_json TEXT NOT NULL,
        source TEXT NOT NULL DEFAULT 'import',
        updated_at INTEGER NOT NULL
      );
      CREATE TABLE IF NOT EXISTS teams_meeting_tags (
        target_key TEXT PRIMARY KEY,
        target_type TEXT NOT NULL,
        display_title TEXT NOT NULL DEFAULT '',
        tags_json TEXT NOT NULL DEFAULT '[]',
        updated_at INTEGER NOT NULL
      );
    `);
      addMissing(db, 'watchlist', 'silent_days', 'INTEGER NOT NULL DEFAULT 7');
      addMissing(db, 'update_events', 'diff_summary', "TEXT NOT NULL DEFAULT ''");
      addMissing(db, 'update_events', 'diff_risk', "TEXT NOT NULL DEFAULT ''");
      addMissing(db, 'update_events', 'diff_mode', "TEXT NOT NULL DEFAULT ''");
      addMissing(db, 'doc_snapshots', 'structure_json', "TEXT NOT NULL DEFAULT ''");
    }),
  );
}

/**
 * Keeps local state DB bounded over long-term use by pruning old event history
 * (>90 days or >50,000 rows) and capping LRU document diff cache to 200 entries.
 */
export function pruneStateDb(
  db: DatabaseSync,
  options: { maxEventAgeDays?: number; maxEventRows?: number; maxDiffCacheRows?: number } = {},
): { prunedEvents: number; prunedDiffs: number } {
  const maxAgeDays = options.maxEventAgeDays ?? 90;
  const maxRows = options.maxEventRows ?? 50_000;
  const maxDiffs = options.maxDiffCacheRows ?? 200;
  const cutoff = now() - maxAgeDays * 86400;

  let prunedEvents = Number(
    db
      .prepare(
        `DELETE FROM update_events
         WHERE (is_watched = 0 OR is_read = 1)
           AND received_at > 0
           AND received_at < ?`,
      )
      .run(cutoff).changes,
  );

  const totalEvents = count(db, 'SELECT count(*) n FROM update_events');
  if (totalEvents > maxRows) {
    prunedEvents += Number(
      db
        .prepare(
          `DELETE FROM update_events
           WHERE id NOT IN (
             SELECT id FROM update_events ORDER BY synced_at DESC, id DESC LIMIT ?
           )`,
        )
        .run(maxRows).changes,
    );
  }

  const prunedDiffs = Number(
    db
      .prepare(
        `DELETE FROM doc_diff_cache
         WHERE item_id NOT IN (
           SELECT item_id FROM doc_diff_cache ORDER BY analyzed_at DESC LIMIT ?
         )`,
      )
      .run(maxDiffs).changes,
  );

  return { prunedEvents, prunedDiffs };
}
export function ensureMetaSchema(file: string) {
  withMetaDb(
    file,
    (db) =>
      transaction(db, () => {
        db.exec(`
      CREATE TABLE IF NOT EXISTS meta_info (key TEXT PRIMARY KEY,value TEXT NOT NULL);
      CREATE TABLE IF NOT EXISTS scopes (
        scope_key TEXT PRIMARY KEY,root_id INTEGER NOT NULL,display_name TEXT NOT NULL,
        web_url TEXT NOT NULL DEFAULT '',total_files INTEGER NOT NULL DEFAULT 0,
        total_folders INTEGER NOT NULL DEFAULT 0,total_size INTEGER NOT NULL DEFAULT 0,
        cloud_only_files INTEGER NOT NULL DEFAULT 0,downloaded_files INTEGER NOT NULL DEFAULT 0,
        latest_mtime INTEGER NOT NULL DEFAULT 0
      );
      CREATE TABLE IF NOT EXISTS items (
        id INTEGER PRIMARY KEY,parent_id INTEGER NOT NULL,scope_key TEXT NOT NULL,is_folder INTEGER NOT NULL,
        name TEXT NOT NULL, ext TEXT NOT NULL DEFAULT '',size INTEGER NOT NULL DEFAULT 0,
        direct_children INTEGER NOT NULL DEFAULT 0,total_files INTEGER NOT NULL DEFAULT 0,
        total_folders INTEGER NOT NULL DEFAULT 0,cloud_only_files INTEGER NOT NULL DEFAULT 0,
        materialized INTEGER NOT NULL DEFAULT 0,ctime INTEGER NOT NULL DEFAULT 0,
        mtime INTEGER NOT NULL DEFAULT 0,last_change INTEGER NOT NULL DEFAULT 0,
        last_action TEXT NOT NULL DEFAULT '云端同步',uti TEXT NOT NULL DEFAULT '',
        content_hash TEXT NOT NULL DEFAULT '',etag TEXT NOT NULL DEFAULT '',
        modified_by TEXT NOT NULL DEFAULT '',created_by TEXT NOT NULL DEFAULT '',
        shared_item INTEGER NOT NULL DEFAULT 0,irm_encrypted INTEGER NOT NULL DEFAULT 0,
        media_width INTEGER,media_height INTEGER,media_duration INTEGER
      );`);
        addMissing(db, 'items', 'last_action', "TEXT NOT NULL DEFAULT '云端同步'");
        db.exec(`
      CREATE INDEX IF NOT EXISTS idx_items_parent_name ON items(parent_id,is_folder DESC,name COLLATE NOCASE);
      CREATE INDEX IF NOT EXISTS idx_items_parent_mtime ON items(parent_id,is_folder DESC,mtime DESC);
      CREATE INDEX IF NOT EXISTS idx_items_parent_size ON items(parent_id,is_folder DESC,size DESC);
      CREATE INDEX IF NOT EXISTS idx_items_scope_change ON items(scope_key,is_folder,last_change DESC);
      CREATE INDEX IF NOT EXISTS idx_items_scope_mtime ON items(scope_key,mtime DESC);
      CREATE INDEX IF NOT EXISTS idx_items_files_timeline ON items(is_folder,last_change DESC,mtime DESC,id DESC);
      CREATE INDEX IF NOT EXISTS idx_items_modifier_timeline ON items(is_folder,modified_by,last_change DESC,mtime DESC,id DESC);
      CREATE INDEX IF NOT EXISTS idx_items_action_timeline ON items(is_folder,last_action,last_change DESC,mtime DESC,id DESC);
      CREATE INDEX IF NOT EXISTS idx_items_scope_size ON items(scope_key,is_folder,size DESC);
      CREATE INDEX IF NOT EXISTS idx_items_name ON items(name COLLATE NOCASE);
    `);
      }),
    false,
  );
}
