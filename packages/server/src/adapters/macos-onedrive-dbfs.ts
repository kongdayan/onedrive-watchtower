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
export const SUBSTANTIVE_CHANGE_MASK = 1 | 2 | 32 | 64;
export function stripDbfsName(raw: string) {
  return raw.replace(/^\/\/v\d+\/<\d+>\/\//, '');
}
export function isSubstantiveDbfsChange(
  mask: number,
  tombstoned: boolean | number = false,
  parentId?: number | string | bigint,
) {
  return (
    Boolean(tombstoned) ||
    String(parentId) === TEMP ||
    Number(parentId) === Number(TEMP) ||
    (mask & SUBSTANTIVE_CHANGE_MASK) !== 0
  );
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
      )) {
        if ((c.change_type & SUBSTANTIVE_CHANGE_MASK) !== 0 || !changes.has(c.itemid)) {
          changes.set(c.itemid, c.change_type);
        }
      }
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
      const priorMap = new Map<number, TreeItem | undefined>();
      function getPrior(mappedId: number) {
        if (!options?.metaDbPath) return undefined;
        if (!priorMap.has(mappedId)) {
          priorMap.set(
            mappedId,
            withMetaDb(options.metaDbPath, (meta) => lineage(meta, mappedId).at(-1)),
          );
        }
        return priorMap.get(mappedId);
      }

      const batch = new Map<number, TreeItem>();
      for (const c of changes) {
        const r = lookup(c.itemid);
        if (r) batch.set(c.itemid, item(r, c.change_type));
      }
      enrich(source, [...batch.values()], true);
      const coalesced = new Map<string, PushEvent>();
      const silentEvents: PushEvent[] = [];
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
        const effectiveParent = r?.parentid === TEMP ? TEMP : c.parentid;
        const isDeletedFlag = !r || !!r.tombstoned;
        let actions = decodeChangeActions(c.change_type, isDeletedFlag, effectiveParent);
        const old_parent_id = parent(c.old_parentid || c.parentid);
        const oldName = stripDbfsName(c.old_name || node.name);
        const old = location(node.id, oldName, old_parent_id, !!node.is_folder);
        const current = location(node.id, node.name, node.parent_id, !!node.is_folder);
        const deleted = actions.includes('删除');
        const dest = deleted ? (old ?? current) : (current ?? old);
        const mappedId = nativeId(source, node.id);
        // A purged row can leave only its anchor and the temporary parent.
        // Recover its former scope and path from the last published snapshot.
        if (!dest || (!r && !node.name)) {
          if (deleted && options?.metaDbPath) {
            const prior = getPrior(mappedId);
            if (prior?.path) {
              const delEvent: PushEvent = {
                ...toEvent(prior, prior.path, c.anchor, actions),
                old_parent_id: prior.parent_id,
                tombstoned: true,
                synced_at: Math.floor(Date.now() / 1000),
              };
              coalesced.set(`del:${mappedId}`, delEvent);
            }
          }
          continue;
        }
        const oldPath = old?.path !== dest.path ? (old?.path ?? '') : '';
        const substantive =
          isSubstantiveDbfsChange(c.change_type, isDeletedFlag, effectiveParent) ||
          Boolean(oldPath) ||
          !current;

        // Filter pure local cache hydration/eviction (0x100/0x104) & metadata-only flushes (0x004).
        if (!substantive) {
          const prior = getPrior(mappedId);
          const mappedParentId = nativeId(source, node.parent_id);
          const businessChanged =
            !prior ||
            prior.name !== node.name ||
            prior.parent_id !== mappedParentId ||
            (!node.is_folder &&
              (prior.size !== node.size ||
                prior.mtime !== node.mtime ||
                (Boolean(node.content_hash) &&
                  Boolean(prior.content_hash) &&
                  prior.content_hash !== node.content_hash)));
          if (!businessChanged) {
            if (prior && !node.is_folder && prior.materialized !== node.materialized) {
              silentEvents.push({
                ...toEvent(node, dest.path, c.anchor, actions),
                item_id: mappedId,
                scope_key: dest.scope_key,
                parent_id: mappedParentId,
                silent_only: true,
              });
            }
            continue;
          }
          actions = prior ? ['内容变更'] : ['新建'];
        }

        const event = toEvent(node, dest.path, c.anchor, actions);
        const pushEvent: PushEvent = {
          ...event,
          item_id: mappedId,
          scope_key: dest.scope_key,
          old_parent_id: nativeId(source, old_parent_id),
          old_path: oldPath,
          tombstoned: deleted || !current,
          parent_id: nativeId(source, deleted ? old_parent_id : node.parent_id),
        };
        // Coalesce burst anchors for the exact same file state in a single poll window.
        const dedupKey = `${mappedId}|${dest.path}|${oldPath}|${Number(pushEvent.tombstoned)}|${node.size}|${node.mtime}|${node.content_hash}`;
        const existing = coalesced.get(dedupKey);
        if (existing) {
          existing.anchor = Math.max(existing.anchor ?? 0, pushEvent.anchor ?? 0);
          existing.actions = [...new Set([...(existing.actions ?? []), ...(pushEvent.actions ?? [])])];
          existing.materialized = pushEvent.materialized;
          existing.synced_at = Math.max(existing.synced_at ?? 0, pushEvent.synced_at ?? 0);
        } else {
          coalesced.set(dedupKey, pushEvent);
        }
      }
      events.push(...coalesced.values(), ...silentEvents);
      events.sort(
        (a, b) => (a.anchor ?? 0) - (b.anchor ?? 0) || Number(b.is_folder) - Number(a.is_folder),
      );
      return { maxAnchor, events };
    });
  };
}
