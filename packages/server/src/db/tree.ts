import type { TreeItem } from '@watchtower/shared';
import type { DatabaseSync } from 'node:sqlite';
import { extname } from 'node:path';

export function extension(name: string) {
  return extname(name).slice(1).toLowerCase();
}
export function makeItem(
  item: Pick<TreeItem, 'id' | 'name' | 'parent_id' | 'is_folder'> & Partial<TreeItem>,
): TreeItem {
  return {
    scope_key: '',
    ext: item.is_folder ? '' : extension(item.name),
    size: 0,
    direct_children: 0,
    total_files: item.is_folder ? 0 : 1,
    total_folders: 0,
    cloud_only_files: !item.is_folder && !item.materialized ? 1 : 0,
    materialized: 0,
    ctime: 0,
    mtime: 0,
    last_change: item.mtime ?? 0,
    last_action: '云端同步',
    uti: '',
    content_hash: '',
    etag: '',
    modified_by: '',
    created_by: '',
    shared_item: 0,
    irm_encrypted: 0,
    media_width: null,
    media_height: null,
    media_duration: null,
    ...item,
  };
}
const columns = Object.keys(
  makeItem({ id: 0, name: '', parent_id: 0, is_folder: 0 }),
) as (keyof TreeItem)[];
export function itemWriter(db: DatabaseSync, replace = false) {
  const stmt = db.prepare(
    `INSERT ${replace ? 'OR REPLACE' : ''} INTO items(${columns.join(',')}) VALUES(${columns.map(() => '?').join(',')})`,
  );
  return (item: TreeItem) =>
    stmt.run(
      ...columns.map((key) => {
        const v = item[key];
        return typeof v === 'number' || typeof v === 'string' ? v : null;
      }),
    );
}
export function saveScope(db: DatabaseSync, root: TreeItem, url = '', latest?: number) {
  db.prepare(
    `INSERT INTO scopes(scope_key,root_id,display_name,web_url,total_files,total_folders,total_size,cloud_only_files,downloaded_files,latest_mtime)
    VALUES (?,?,?,?,?,?,?,?,?,coalesce(?,(SELECT max(mtime) FROM items WHERE scope_key=?),0))
    ON CONFLICT(scope_key) DO UPDATE SET display_name=excluded.display_name,total_files=excluded.total_files,
      total_folders=excluded.total_folders,total_size=excluded.total_size,cloud_only_files=excluded.cloud_only_files,
      downloaded_files=excluded.downloaded_files,latest_mtime=excluded.latest_mtime`,
  ).run(
    root.scope_key,
    root.id,
    root.name,
    url,
    root.total_files,
    root.total_folders,
    root.size,
    root.cloud_only_files,
    root.total_files - root.cloud_only_files,
    latest ?? null,
    root.scope_key,
  );
}
