import { createHash, randomUUID } from 'node:crypto';
import { existsSync, renameSync, rmSync } from 'node:fs';
import type { DriveSourceConfig, ScopeSummary, TreeItem } from '@watchtower/shared';
import { count, ensureMetaSchema, now, rows, transaction, withMetaDb } from '../db/database.js';
import { itemWriter, saveScope } from '../db/tree.js';
import type { PushEvent } from '../services/tree-sync.js';
import type { DriveAdapter, PollOptions, Scan } from './types.js';

export function stableId(source: DriveSourceConfig, key: string) {
  return (
    createHash('sha256')
      .update(source.id + '\0' + key)
      .digest()
      .readUIntBE(0, 6) +
    2 ** 48
  );
}
export function selected(source: DriveSourceConfig, name: string) {
  return !source.includeRootFolders?.length || source.includeRootFolders.includes(name);
}
export function scopeKey(source: DriveSourceConfig, id: number, name: string) {
  if (source.adapter === 'macos-onedrive-dbfs' && /business1$/i.test(source.id)) {
    if (name === 'AI Hub - 文档') return 'ai_hub';
    if (name === 'SJ AI Studio (SH) - 文档') return 'sj_ai_studio';
  }
  return source.id + ':' + id;
}
export function itemPath(item: TreeItem, index: Map<number, TreeItem>) {
  const parts = [item.name];
  const seen = new Set([item.id]);
  let parent = index.get(item.parent_id);
  while (parent && !seen.has(parent.id)) {
    parts.push(parent.name);
    seen.add(parent.id);
    parent = index.get(parent.parent_id);
  }
  return '/' + parts.reverse().join('/');
}
export function toEvent(
  item: TreeItem,
  path: string,
  anchor: number,
  actions: string[],
): PushEvent {
  const { id, is_folder, materialized, ...rest } = item;
  return {
    ...rest,
    item_id: id,
    is_folder: !!is_folder,
    materialized: !!materialized,
    path,
    anchor,
    actions,
    synced_at: item.last_change || now(),
  };
}

// The traversal order guarantees that every child has been aggregated before its parent.
export function assemble(
  source: DriveSourceConfig,
  input: TreeItem[],
  cursor: number,
  urls?: Map<number, string>,
): Scan {
  const children = new Map<number, TreeItem[]>();
  for (const i of input) {
    if (!children.has(i.parent_id)) children.set(i.parent_id, []);
    children.get(i.parent_id)?.push(i);
  }
  const items: TreeItem[] = [];
  const seen = new Set<number>();
  const queue = (children.get(0) ?? []).filter((i) => i.is_folder && selected(source, i.name));
  for (const root of queue) root.scope_key = scopeKey(source, root.id, root.name);
  for (const item of queue) {
    if (seen.has(item.id)) throw new Error('Duplicate drive item ID');
    seen.add(item.id);
    items.push(item);
    for (const child of children.get(item.id) ?? []) {
      child.scope_key = item.scope_key;
      queue.push(child);
    }
  }
  for (let n = items.length - 1; n >= 0; n--) {
    const folder = items[n];
    if (!folder?.is_folder) continue;
    for (const child of children.get(folder.id) ?? []) {
      folder.direct_children++;
      folder.total_files += child.total_files;
      folder.total_folders += child.total_folders + child.is_folder;
      folder.size += child.size;
      folder.cloud_only_files += child.cloud_only_files;
    }
  }
  return { items, urls, cursor };
}
export function publish(file: string, scans: { source: DriveSourceConfig; scan: Scan }[]) {
  const temp = file + '.' + randomUUID() + '.tmp';
  try {
    ensureMetaSchema(temp);
    const result = withMetaDb(
      temp,
      (db) =>
        transaction(db, () => {
          const write = itemWriter(db);
          const info = db.prepare('INSERT OR REPLACE INTO meta_info(key,value) VALUES (?,?)');
          const syncedAt = now();
          let total_nodes = 0;
          for (const { source, scan } of scans) {
            info.run('cursor:' + source.id, String(scan.cursor));
            info.run('synced_at:' + source.id, String(syncedAt));
            info.run('nodes:' + source.id, String(scan.items.length));
            info.run('source_label:' + source.id, source.label);
            for (const i of scan.items) write(i);
            total_nodes += scan.items.length;
            for (const root of scan.items) {
              if (root.parent_id) continue;
              saveScope(db, root, scan.urls?.get(root.id));
              info.run('source:' + root.scope_key, source.id);
            }
          }
          info.run('generated_at', String(syncedAt));
          info.run('total_nodes', String(total_nodes));
          db.exec('ANALYZE');
          return { total_nodes, scopes: rows<ScopeSummary>(db, 'SELECT * FROM scopes') };
        }),
      false,
    );
    renameSync(temp, file);
    return result;
  } finally {
    rmSync(temp, { force: true });
  }
}

/**
 * Atomically replaces only a single drive source's scopes and items inside metaDb
 * without touching or re-scanning any other configured cloud drive.
 */
export function publishSingleSource(file: string, source: DriveSourceConfig, scan: Scan) {
  ensureMetaSchema(file);
  return withMetaDb(
    file,
    (db) =>
      transaction(db, () => {
        const syncedAt = now();
        // Preserve legacy generated_at for other sources that were indexed before per-source timestamps existed.
        const prevGenerated = db.prepare("SELECT value FROM meta_info WHERE key='generated_at'").get()?.value;
        if (typeof prevGenerated === 'string' && prevGenerated) {
          const otherSources = rows<{ sid: string }>(
            db,
            "SELECT DISTINCT value AS sid FROM meta_info WHERE key LIKE 'source:%' AND value<>?",
            source.id,
          );
          const preserve = db.prepare('INSERT OR IGNORE INTO meta_info(key,value) VALUES (?,?)');
          for (const { sid } of otherSources) {
            preserve.run('synced_at:' + sid, prevGenerated);
          }
        }

        const oldScopeKeys = new Set<string>(
          rows<{ sk: string }>(
            db,
            "SELECT substr(key, 8) AS sk FROM meta_info WHERE key LIKE 'source:%' AND value=?",
            source.id,
          ).map((r) => r.sk),
        );
        for (const root of scan.items) {
          if (!root.parent_id && root.scope_key) oldScopeKeys.add(root.scope_key);
        }

        const delItems = db.prepare('DELETE FROM items WHERE scope_key=?');
        const delScope = db.prepare('DELETE FROM scopes WHERE scope_key=?');
        const delInfo = db.prepare('DELETE FROM meta_info WHERE key=?');
        for (const sk of oldScopeKeys) {
          delItems.run(sk);
          delScope.run(sk);
          delInfo.run('source:' + sk);
        }

        const write = itemWriter(db);
        const info = db.prepare('INSERT OR REPLACE INTO meta_info(key,value) VALUES (?,?)');
        for (const item of scan.items) write(item);
        for (const root of scan.items) {
          if (root.parent_id) continue;
          saveScope(db, root, scan.urls?.get(root.id));
          info.run('source:' + root.scope_key, source.id);
        }

        const total_nodes = count(db, 'SELECT count(*) n FROM items');
        info.run('cursor:' + source.id, String(scan.cursor));
        info.run('synced_at:' + source.id, String(syncedAt));
        info.run('nodes:' + source.id, String(scan.items.length));
        info.run('source_label:' + source.id, source.label);
        info.run('generated_at', String(syncedAt));
        info.run('total_nodes', String(total_nodes));
        db.exec('ANALYZE');

        return {
          total_nodes,
          source_nodes: scan.items.length,
          synced_at: syncedAt,
          scopes: rows<ScopeSummary>(db, 'SELECT * FROM scopes'),
        };
      }),
    false,
  );
}

/**
 * Removes all scopes, items, and metadata owned by a deleted drive source from metaDb.
 */
export function removeSourceFromMeta(file: string, sourceId: string) {
  if (!existsSync(file)) return;
  withMetaDb(
    file,
    (db) =>
      transaction(db, () => {
        const owned = rows<{ sk: string }>(
          db,
          "SELECT substr(key, 8) AS sk FROM meta_info WHERE key LIKE 'source:%' AND value=?",
          sourceId,
        ).map((r) => r.sk);
        const delItems = db.prepare('DELETE FROM items WHERE scope_key=?');
        const delScope = db.prepare('DELETE FROM scopes WHERE scope_key=?');
        const delInfo = db.prepare('DELETE FROM meta_info WHERE key=?');
        for (const sk of owned) {
          delItems.run(sk);
          delScope.run(sk);
          delInfo.run('source:' + sk);
        }
        delInfo.run('cursor:' + sourceId);
        delInfo.run('synced_at:' + sourceId);
        delInfo.run('nodes:' + sourceId);
        delInfo.run('source_label:' + sourceId);
        const total_nodes = count(db, 'SELECT count(*) n FROM items');
        db.prepare('INSERT OR REPLACE INTO meta_info(key,value) VALUES (?,?)').run(
          'total_nodes',
          String(total_nodes),
        );
      }),
    false,
  );
}
export abstract class SnapshotAdapter implements DriveAdapter {
  abstract readonly type: DriveAdapter['type'];
  abstract scan(source: DriveSourceConfig): Promise<Scan>;
  abstract pollChanges: DriveAdapter['pollChanges'];
  abstract getLatestCursor(source: DriveSourceConfig): Promise<number>;
  accept(_source: DriveSourceConfig, _scan: Scan) {}
  async buildSnapshot(source: DriveSourceConfig, file: string) {
    const scan = await this.scan(source);
    const result = publish(file, [{ source, scan }]);
    this.accept(source, scan);
    return result;
  }
  async testSource(source: DriveSourceConfig) {
    try {
      const scan = await this.scan(source);
      return { ok: true, message: 'OK', itemCountEstimate: scan.items.length };
    } catch (error) {
      return { ok: false, message: String(error) };
    }
  }
}
export abstract class ComparingAdapter extends SnapshotAdapter {
  private baselines = new Map<string, Map<number, TreeItem>>();
  override accept(source: DriveSourceConfig, scan: Scan) {
    this.baselines.set(source.id, new Map(scan.items.map((i) => [i.id, i])));
  }
  async getLatestCursor(source: DriveSourceConfig) {
    const scan = await this.scan(source);
    this.accept(source, scan);
    return scan.cursor;
  }
  pollChanges = async (source: DriveSourceConfig, cursor: number | null, options?: PollOptions) => {
    const file = options?.metaDbPath;
    let previous = this.baselines.get(source.id);
    if (!previous && file && existsSync(file)) {
      const saved = withMetaDb(file, (db) =>
        rows<TreeItem>(
          db,
          `SELECT * FROM items WHERE scope_key IN (
        SELECT substr(key,8) FROM meta_info WHERE key LIKE 'source:%' AND value=?)`,
          source.id,
        ),
      );
      previous = new Map(saved.map((i) => [i.id, i]));
    }
    const scan = await this.scan(source);
    const current = new Map(scan.items.map((i) => [i.id, i]));
    const maxAnchor = Math.max(scan.cursor, (cursor ?? 0) + 1);
    const events: PushEvent[] = [];
    if (previous) {
      for (const i of scan.items) {
        const old = previous.get(i.id);
        const actions: string[] = [];
        if (!old) actions.push('新建');
        else {
          if (i.name !== old.name) actions.push('重命名');
          if (i.parent_id !== old.parent_id) actions.push('移动');
          if (
            !i.is_folder &&
            (i.size !== old.size ||
              i.mtime !== old.mtime ||
              i.etag !== old.etag ||
              i.content_hash !== old.content_hash ||
              i.materialized !== old.materialized)
          )
            actions.push('内容变更');
        }
        if (!actions.length) continue;
        const event = toEvent(i, itemPath(i, current), maxAnchor, actions);
        if (old && actions.some((a) => a === '移动' || a === '重命名')) {
          event.old_parent_id = old.parent_id;
          event.old_path = itemPath(old, previous);
        }
        events.push({ ...event, synced_at: now() });
      }
      for (const old of previous.values()) {
        if (current.has(old.id)) continue;
        events.push({
          ...toEvent(old, itemPath(old, previous), maxAnchor, ['删除']),
          tombstoned: true,
          synced_at: now(),
        });
      }
    }
    this.baselines.set(source.id, current);
    return { maxAnchor, events };
  };
}

// DBFS and SyncEngine native indices are only unique within one account.
// Keep legacy Business1 IDs and give additional accounts independent ID spaces.
export function enabledSources(sources: DriveSourceConfig[]) {
  const native = sources.filter((s) => s.adapter !== 'generic-filesystem');
  const primary = native.find((s) => s.id === 'Business1') ?? native[0];
  return sources
    .filter((s) => s.enabled)
    .map((s) => ({ ...s, namespaceIndices: s !== primary && s.adapter !== 'generic-filesystem' }));
}
export function nativeId(source: DriveSourceConfig, id: number) {
  return id && 'namespaceIndices' in source && source.namespaceIndices
    ? stableId(source, String(id))
    : id;
}
