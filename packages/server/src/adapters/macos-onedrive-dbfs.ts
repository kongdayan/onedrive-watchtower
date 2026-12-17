import type { DatabaseSync } from 'node:sqlite';
import type { DriveSourceConfig, TreeItem } from '@watchtower/shared';
import { count, rows, withMetaDb } from '../db/database.js';
import { makeItem } from '../db/tree.js';
import { lineage } from '../db/queries.js';
import type { PollOptions } from './types.js';
import type { PushEvent } from '../services/tree-sync.js';
import { assemble, nativeId, scopeKey, selected, SnapshotAdapter, toEvent } from './common.js';
import { columns, enrich, projection } from './sync-engine-only.js';

const TEMP = '9223372036854775708';
export function stripDbfsName(raw: string) {
  return raw.replace(/^\/\/v\d+\/<\d+>\/\//, '');
}
export function decodeChangeActions(
  mask: number,
  tombstoned: boolean | number = false,
  parentId?: number | string | bigint,
) {
  if (tombstoned || String(parentId) === TEMP || Number(parentId) === Number(TEMP)) return ['删除'];
  const actions: string[] = [];
  if (mask & 2) actions.push('新建');
  if (mask & 32) actions.push('重命名');
  if (mask & 64) actions.push('移动');
  if (mask & 1) actions.push('内容变更');
  return actions.length ? actions : ['云端同步'];
}
interface Mft {
  itemid: number;
  parentid: string;
  itemtype: number;
  name: string;
  tombstoned: number;
  materialized: number;
  size: number;
  ctime: number;
  mtime: number;
  last_change: number;
  uti: string;
  content_hash: string;
  media_width: number | null;
  media_height: number | null;
  media_duration: number | null;
}
interface Change {
  itemid: number;
  anchor: number;
  parentid: string;
  change_type: number;
  old_name: string;
  old_parentid: string;
}
function database(source: DriveSourceConfig) {
  if (!source.dbfsPath) throw new Error('Missing dbfsPath');
  return source.dbfsPath;
}
function latest(db: DatabaseSync) {
  return count(db, 'SELECT max(anchor) n FROM dbfs_changerecord');
}
function mftQuery(db: DatabaseSync) {
  const fields = columns(db, 'dbfs_mftrecord');
  return `SELECT itemid,CAST(parentid AS TEXT) parentid,itemtype,name,
    ${projection(fields, ['tombstoned', 'materialized', 'size', 'ctime', 'mtime', 'last_change', 'uti', 'media_width', 'media_height', 'media_duration'])},
    ${fields.has('content_hash') ? 'substr(hex(content_hash),1,24)' : "''"} AS content_hash FROM dbfs_mftrecord`;
}
function parent(value: string) {
  return value === TEMP || Number(value) === 1 ? 0 : Number(value) || 0;
}
function item(r: Mft, mask: number) {
  const folder = r.itemtype === 2;
  return makeItem({
    id: r.itemid,
    parent_id: parent(r.parentid),
    name: stripDbfsName(r.name),
    is_folder: Number(folder),
    materialized: Number(!!r.materialized),
    size: folder ? 0 : (r.size ?? 0),
    ctime: r.ctime ?? 0,
    mtime: r.mtime ?? 0,
    last_change: r.last_change || r.mtime || 0,
    uti: r.uti ?? '',
    content_hash: r.content_hash ?? '',
    media_width: r.media_width,
    media_height: r.media_height,
    media_duration: r.media_duration,
    last_action: decodeChangeActions(mask).join('+'),
  });
}
export class MacosOneDriveDbfsAdapter extends SnapshotAdapter {
  readonly type = 'macos-onedrive-dbfs';
  async getLatestCursor(source: DriveSourceConfig) {
    return withMetaDb(database(source), latest);
  }
  async scan(source: DriveSourceConfig) {
    return withMetaDb(database(source), (db) => {
      db.exec('BEGIN');
      const cursor = latest(db);
      const changes = new Map<number, number>();
      for (const c of rows<Change>(
        db,
        'SELECT itemid,change_type FROM dbfs_changerecord ORDER BY anchor',
      ))
        changes.set(c.itemid, c.change_type);
      const items: TreeItem[] = [];
      for (const r of db
        .prepare(mftQuery(db) + ' WHERE itemid>1 AND itemid<9007199254740992')
        .iterate()) {
        if (!r.tombstoned && r.parentid !== TEMP)
          items.push(item(r as unknown as Mft, changes.get(Number(r.itemid)) ?? 0));
      }
      const scan = assemble(source, items, cursor);
      const urls = enrich(source, scan.items);
      scan.urls = new Map([...urls].map(([id, url]) => [nativeId(source, id), url]));
      for (const i of scan.items) {
        i.id = nativeId(source, i.id);
        i.parent_id = nativeId(source, i.parent_id);
      }
      return scan;
    });
  }
  pollChanges = async (source: DriveSourceConfig, cursor: number | null, options?: PollOptions) => {
    return withMetaDb(database(source), (db) => {
      db.exec('BEGIN');
      const maxAnchor = latest(db);
      const events: PushEvent[] = [];
      if (cursor === null || cursor >= maxAnchor) return { maxAnchor, events };
      const changes = rows<Change>(
        db,
        `SELECT anchor,itemid,CAST(parentid AS TEXT) parentid,change_type,old_name,CAST(old_parentid AS TEXT) old_parentid
        FROM dbfs_changerecord WHERE anchor>? AND itemid>1 AND itemid<9007199254740992 ORDER BY anchor`,
        cursor,
      );
      const find = db.prepare(mftQuery(db) + ' WHERE itemid=?');
      const cache = new Map<number, Mft>();
      function lookup(id: number) {
        if (!cache.has(id)) {
          const r = find.get(id) as unknown as Mft | undefined;
          if (r) cache.set(id, r);
        }
        return cache.get(id);
      }
      function location(id: number, name: string, pid: number, folder: boolean) {
        const parts = [name];
        const seen = new Set([id]);
        let root = id;
        while (pid) {
          if (seen.has(pid)) return;
          seen.add(pid);
          const p = lookup(pid);
          if (!p) return;
          parts.push(stripDbfsName(p.name));
          root = pid;
          pid = parent(p.parentid);
        }
        const top = parts.at(-1) ?? '';
        if ((parts.length === 1 && !folder) || !selected(source, top)) return;
        return { scope_key: scopeKey(source, root, top), path: '/' + parts.reverse().join('/') };
      }
      const batch = new Map<number, TreeItem>();
      for (const c of changes) {
        const r = lookup(c.itemid);
        if (r) batch.set(c.itemid, item(r, c.change_type));
      }
      enrich(source, [...batch.values()], true);
      for (const c of changes) {
        const r = lookup(c.itemid);
        const node =
          batch.get(c.itemid) ??
          makeItem({
            id: c.itemid,
            parent_id: parent(c.parentid),
            is_folder: 0,
            name: stripDbfsName(c.old_name ?? ''),
          });
        const actions = decodeChangeActions(
          c.change_type,
          !r || !!r.tombstoned,
          r?.parentid === TEMP ? TEMP : c.parentid,
        );
        const old_parent_id = parent(c.old_parentid || c.parentid);
        const oldName = stripDbfsName(c.old_name || node.name);
        const old = location(node.id, oldName, old_parent_id, !!node.is_folder);
        const current = location(node.id, node.name, node.parent_id, !!node.is_folder);
        const deleted = actions.includes('删除');
        const dest = deleted ? (old ?? current) : (current ?? old);
        // A purged row can leave only its anchor and the temporary parent.
        // Recover its former scope and path from the last published snapshot.
        if (!dest || (!r && !node.name)) {
          if (deleted && options?.metaDbPath) {
            const prior = withMetaDb(options.metaDbPath, (meta) =>
              lineage(meta, nativeId(source, c.itemid)).at(-1),
            );
            if (prior?.path)
              events.push({
                ...toEvent(prior, prior.path, c.anchor, actions),
                old_parent_id: prior.parent_id,
                tombstoned: true,
                synced_at: Math.floor(Date.now() / 1000),
              });
          }
          continue;
        }
        const event = toEvent(node, dest.path, c.anchor, actions);
        events.push({
          ...event,
          item_id: nativeId(source, node.id),
          scope_key: dest.scope_key,
          old_parent_id: nativeId(source, old_parent_id),
          old_path: old?.path !== dest.path ? (old?.path ?? '') : '',
          tombstoned: deleted || !current,
          parent_id: nativeId(source, deleted ? old_parent_id : node.parent_id),
        });
      }
      events.sort(
        (a, b) => (a.anchor ?? 0) - (b.anchor ?? 0) || Number(b.is_folder) - Number(a.is_folder),
      );
      return { maxAnchor, events };
    });
  };
}
