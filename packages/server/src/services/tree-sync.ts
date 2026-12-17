import type { DatabaseSync as Db } from 'node:sqlite';
import type { SseUpdatePayload, TreeItem, UpdateEvent } from '@watchtower/shared';
import { now, one, rows, transaction, withMetaDb, withStateDb } from '../db/database.js';
import { lineage, matchEventToWatches, unreadWatched, watches } from '../db/queries.js';
import { extension, itemWriter, makeItem, saveScope } from '../db/tree.js';
import type { SseHub } from './sse-hub.js';

export type PushEvent = Pick<UpdateEvent, 'item_id'> &
  Partial<Omit<UpdateEvent, 'item_id'>> &
  Partial<
    Pick<
      TreeItem,
      'etag' | 'shared_item' | 'irm_encrypted' | 'media_width' | 'media_height' | 'media_duration'
    >
  > & {
    /** When true, silently syncs local cache state (materialized) to the tree without logging an update event or notification. */
    silent_only?: boolean;
  };
const subtree = `WITH RECURSIVE branch(id) AS (
  SELECT ? UNION SELECT i.id FROM items i JOIN branch b ON i.parent_id=b.id
) `;
function refresh(db: Db, id: number) {
  // Recompute only the affected ancestor chain, bottom-up, to avoid drift on replay.
  for (const ancestor of lineage(db, id).reverse()) {
    const updated = one<TreeItem>(
      db,
      `UPDATE items SET (direct_children,total_files,total_folders,size,cloud_only_files)=(
      SELECT count(*),coalesce(sum(CASE WHEN is_folder THEN total_files ELSE 1 END),0),
        coalesce(sum(is_folder+total_folders),0),coalesce(sum(size),0),
        coalesce(sum(CASE WHEN is_folder THEN cloud_only_files ELSE 1-materialized END),0)
        FROM items WHERE parent_id=?
    ) WHERE id=? RETURNING *`,
      ancestor.id,
      ancestor.id,
    );
    if (updated?.parent_id === 0) saveScope(db, updated);
  }
}
function changeTree(db: Db, e: PushEvent) {
  const before = lineage(db, e.item_id).at(-1);
  const parentId = e.parent_id ?? before?.parent_id ?? 0;
  const parents = new Set<number>();
  const deleted_ids: number[] = [];
  const result = () => ({
    tree_changed: parents.size > 0,
    affected_parent_ids: [...parents],
    deleted_ids,
  });
  const parent = parentId
    ? one<TreeItem>(db, 'SELECT * FROM items WHERE id=?', parentId)
    : undefined;
  const remove =
    e.tombstoned ||
    e.actions?.includes('删除') ||
    Number(parentId) === Number('9223372036854775708');
  if (remove || (parentId && !parent)) {
    if (!before || (!remove && !e.actions?.includes('移动'))) return result();
    for (const row of rows<{ id: number }>(
      db,
      subtree + 'DELETE FROM items WHERE id IN (SELECT id FROM branch) RETURNING id',
      before.id,
    ))
      deleted_ids.push(row.id);
    if (!before.parent_id) db.prepare('DELETE FROM scopes WHERE root_id=?').run(before.id);
    parents.add(before.parent_id);
  } else {
    if (parent && !parent.is_folder) throw new Error('Invalid parent');
    if (
      parentId === e.item_id ||
      (before?.is_folder &&
        parentId !== before.parent_id &&
        lineage(db, parentId).some((a) => a.id === e.item_id))
    )
      throw new Error('Cyclic move');
    const scope = parent?.scope_key ?? e.scope_key ?? before?.scope_key;
    const folder = Number(e.is_folder ?? before?.is_folder ?? false);
    const name = e.name ?? before?.name;
    if (!scope || !name || (!parent && !folder)) return result();
    if (before && folder !== before.is_folder) throw new Error('Conflicting item type');
    if (
      !parent &&
      db.prepare('SELECT 1 FROM scopes WHERE scope_key=? AND root_id<>?').get(scope, e.item_id)
    )
      throw new Error('Conflicting root');
    if (before && before.scope_key !== scope) {
      db.prepare(subtree + 'UPDATE items SET scope_key=? WHERE id IN (SELECT id FROM branch)').run(
        e.item_id,
        scope,
      );
      if (!before.parent_id) db.prepare('DELETE FROM scopes WHERE root_id=?').run(before.id);
    }
    const materialized = Number(e.materialized ?? before?.materialized ?? false);
    const item = makeItem({
      ...before,
      id: e.item_id,
      parent_id: parentId,
      scope_key: scope,
      name,
      is_folder: folder,
      materialized,
      size: folder ? (before?.size ?? 0) : (e.size ?? before?.size ?? 0),
      ext: folder ? '' : extension(name),
      total_files: folder ? (before?.total_files ?? 0) : 1,
      cloud_only_files: folder ? (before?.cloud_only_files ?? 0) : 1 - materialized,
      mtime: e.mtime ?? before?.mtime ?? 0,
      ctime: e.ctime ?? before?.ctime ?? 0,
      last_action: e.actions?.join('+') || before?.last_action || '云端同步',
      last_change: e.synced_at ?? e.mtime ?? before?.last_change ?? now(),
      modified_by: e.modified_by ?? before?.modified_by ?? '',
      created_by: e.created_by ?? before?.created_by ?? '',
      content_hash: e.content_hash ?? before?.content_hash ?? '',
      uti: e.uti ?? before?.uti ?? '',
      etag: e.etag ?? before?.etag ?? '',
      shared_item: e.shared_item ?? before?.shared_item ?? 0,
      irm_encrypted: e.irm_encrypted ?? before?.irm_encrypted ?? 0,
      media_width: e.media_width ?? before?.media_width ?? null,
      media_height: e.media_height ?? before?.media_height ?? null,
      media_duration: e.media_duration ?? before?.media_duration ?? null,
    });
    itemWriter(db, true)(item);
    if (!parent) saveScope(db, item);
    if (before) parents.add(before.parent_id);
    parents.add(parentId);
  }
  for (const p of parents) if (p) refresh(db, p);
  const delta = deleted_ids.length ? -deleted_ids.length : before ? 0 : 1;
  if (delta) {
    const updated = db
      .prepare("UPDATE meta_info SET value=CAST(value AS INTEGER)+? WHERE key='total_nodes'")
      .run(delta);
    if (!updated.changes) db.exec("INSERT INTO meta_info SELECT 'total_nodes',count(*) FROM items");
  }
  return result();
}
export function applyEventToMetaDb(file: string, event: PushEvent) {
  return withMetaDb(file, (db) => transaction(db, () => changeTree(db, event)), false);
}
interface Push {
  events: PushEvent[];
  source: string;
  sourceId?: string;
  anchor?: number;
  pid?: number;
}
export function ingestPushEvents(statePath: string, metaPath: string, hub: SseHub, push: Push) {
  let indexedNodes: number | undefined;
  const payload = withStateDb(statePath, (db) => {
    const simulate = push.source === 'simulate';
    if (!simulate) db.prepare('ATTACH DATABASE ? AS snapshot').run(metaPath);
    return transaction(db, () => {
      const list = watches(db);
      const events: UpdateEvent[] = [];
      const parents = new Set<number>(),
        deleted = new Set<number>();
      const insert =
        db.prepare(`INSERT INTO update_events(event_key,anchor,item_id,scope_key,is_folder,name,ext,path,old_path,actions_json,size,
        materialized,modified_by,mtime,synced_at,content_hash,matched_watches_json,is_watched,is_read,source,received_at)
        VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?) ON CONFLICT(event_key) DO NOTHING`);
      for (const e of push.events) {
        const before = simulate ? undefined : lineage(db, e.item_id).at(-1);
        const target = !simulate && e.parent_id ? lineage(db, e.parent_id).at(-1) : undefined;
        const name = e.name ?? before?.name ?? '';
        const path =
          e.path ??
          (target?.path ?? (e.parent_id === 0 ? '' : before?.parent_path) ?? '') + '/' + name;
        const old_path = e.old_path || (before?.path && before.path !== path ? before.path : '');
        const scope_key = target?.scope_key || e.scope_key || before?.scope_key || '';
        const matched_watches = matchEventToWatches(
          e.item_id,
          path,
          old_path,
          list.filter(
            (w) =>
              !scope_key ||
              w.scope_key === scope_key ||
              w.scope_key === before?.scope_key ||
              w.item_id === e.item_id,
          ),
        );
        const anchor = e.anchor ?? push.anchor ?? 0;
        const actions = e.actions ?? ['云端同步'];
        const nextMaterialized = e.materialized ?? !!before?.materialized;
        const nextSize = e.size ?? before?.size ?? 0;
        const nextMtime = e.mtime ?? before?.mtime ?? 0;
        const nextHash = e.content_hash ?? before?.content_hash ?? '';
        const isPureStatusNoise =
          !simulate &&
          (Boolean(e.silent_only) ||
            (actions.length === 1 &&
              actions[0] === '云端同步' &&
              Boolean(before) &&
              !e.tombstoned &&
              before?.path === path &&
              (Boolean(before?.is_folder) ||
                (before?.size === nextSize &&
                  before?.mtime === nextMtime &&
                  (!nextHash || !before?.content_hash || before.content_hash === nextHash)))));
        if (isPureStatusNoise) {
          if (before && !before.is_folder && before.materialized !== Number(nextMaterialized)) {
            db.prepare('UPDATE items SET materialized=? WHERE id=?').run(
              Number(nextMaterialized),
              before.id,
            );
            if (before.parent_id) {
              refresh(db, before.parent_id);
              parents.add(before.parent_id);
            }
          }
          continue;
        }
        // Suppress identical back-to-back burst records for the same file state within 15 seconds.
        if (!simulate) {
          const recent = one<{
            path: string;
            old_path: string;
            actions_json: string;
            size: number;
            mtime: number;
            content_hash: string;
            received_at: number;
          }>(
            db,
            `SELECT path, old_path, actions_json, size, mtime, content_hash, received_at
             FROM update_events WHERE item_id=? ORDER BY id DESC LIMIT 1`,
            e.item_id,
          );
          if (
            recent &&
            now() - recent.received_at <= 15 &&
            recent.path === path &&
            recent.old_path === old_path &&
            recent.actions_json === JSON.stringify(actions) &&
            recent.size === nextSize &&
            recent.mtime === nextMtime &&
            recent.content_hash === nextHash
          ) {
            continue;
          }
        }
        const key =
          scope_key +
          ':' +
          (anchor || JSON.stringify([path, e.synced_at, e.mtime, actions, e.content_hash])) +
          ':' +
          e.item_id;
        const event: UpdateEvent = {
          ...e,
          id: 0,
          anchor,
          scope_key,
          name,
          path,
          old_path,
          actions,
          matched_watches,
          is_folder: e.is_folder ?? !!before?.is_folder,
          ext: e.ext ?? extension(name),
          size: nextSize,
          materialized: nextMaterialized,
          modified_by: e.modified_by ?? before?.modified_by ?? '',
          mtime: nextMtime,
          synced_at: e.synced_at ?? now(),
          content_hash: nextHash,
          is_watched: matched_watches.length > 0,
          is_read: false,
          source: push.source,
          received_at: now(),
        };
        const saved = insert.run(
          simulate ? 'simulate:' + key : key,
          anchor,
          e.item_id,
          scope_key,
          Number(event.is_folder),
          name,
          event.ext,
          path,
          old_path,
          JSON.stringify(actions),
          event.size,
          Number(event.materialized),
          event.modified_by,
          event.mtime,
          event.synced_at,
          event.content_hash,
          JSON.stringify(matched_watches),
          Number(event.is_watched),
          0,
          push.source,
          event.received_at,
        );
        if (!saved.changes) continue;
        event.id = Number(saved.lastInsertRowid);
        events.push(event);
        if (!simulate) {
          const change = changeTree(db, { ...e, scope_key, synced_at: event.synced_at });
          if (
            push.sourceId &&
            e.parent_id === 0 &&
            change.tree_changed &&
            !change.deleted_ids.length
          )
            db.prepare('INSERT OR REPLACE INTO meta_info(key,value) VALUES (?,?)').run(
              'source:' + scope_key,
              push.sourceId,
            );
          for (const p of change.affected_parent_ids) parents.add(p);
          for (const id of change.deleted_ids) deleted.add(id);
          if (before?.path && before.path !== path && !change.deleted_ids.length) {
            for (const w of list) {
              if (
                w.scope_key !== before.scope_key ||
                (w.item_id !== e.item_id && !w.path.startsWith(before.path + '/'))
              )
                continue;
              w.path = path + w.path.slice(before.path.length);
              w.scope_key = scope_key;
              if (w.item_id === e.item_id) w.name = name;
              db.prepare('UPDATE watchlist SET name=?,path=?,scope_key=? WHERE id=?').run(
                w.name,
                w.path,
                scope_key,
                w.id,
              );
            }
          }
        }
      }
      if (parents.size) {
        const total = db
          .prepare("SELECT value FROM meta_info WHERE key='total_nodes'")
          .get()?.value;
        if (total != null) indexedNodes = Number(total);
      }
      return {
        events,
        watched_alerts: events.filter((e) => e.is_watched),
        unread_watched: unreadWatched(db),
        tree_changed: parents.size > 0,
        affected_parent_ids: [...parents],
        deleted_ids: [...deleted],
        pushed_at: now(),
      } satisfies SseUpdatePayload;
    });
  });
  if (indexedNodes !== undefined) hub.setIndexedNodes(indexedNodes);
  if (payload.events.length || payload.tree_changed) hub.broadcast('update', payload);
  if (push.source !== 'simulate')
    hub.heartbeat({
      anchor: push.anchor ?? payload.events.at(-1)?.anchor ?? null,
      pid: push.pid ?? process.pid,
      mode: push.source,
    });
  return {
    ok: true,
    inserted: payload.events.length,
    duplicates: push.events.length - payload.events.length,
    watched: payload.watched_alerts.length,
    ...payload,
  };
}
