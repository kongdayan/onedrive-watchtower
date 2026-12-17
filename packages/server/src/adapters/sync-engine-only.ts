import type { DatabaseSync } from 'node:sqlite';
import type { DriveSourceConfig, TreeItem } from '@watchtower/shared';
import { rows, withMetaDb } from '../db/database.js';
import { makeItem } from '../db/tree.js';
import { assemble, ComparingAdapter, nativeId, stableId } from './common.js';

export function columns(db: DatabaseSync, table: string) {
  return new Set(
    rows<{ name: string }>(db, 'SELECT name FROM pragma_table_info(?)', table).map((r) =>
      r.name.toLowerCase(),
    ),
  );
}
export function projection(fields: Set<string>, names: string[], prefix = '') {
  return names
    .map((name) => (fields.has(name.toLowerCase()) ? prefix + name : 'NULL AS ' + name))
    .join(',');
}
interface RecordRow {
  resourceID: string;
  parentResourceID: string;
  parentScopeID?: string;
  itemIndex: string | null;
  eTag: string;
  fileName?: string;
  folderName?: string;
  sharedItem: number;
  irmEncrypted: number;
  size: number;
  lastChange: number;
  fileStatus: number;
  mediaWidth: number | null;
  mediaHeight: number | null;
  mediaDuration: number | null;
  modifiedBy: string;
  createdBy: string;
  webURL: string;
}
function records(db: DatabaseSync, folder: boolean, indices?: number[]) {
  const table = folder ? 'od_ClientFolder_Records' : 'od_ClientFile_Records';
  const fields = columns(db, table);
  if (!fields.size) return [];
  const graph = columns(db, 'od_GraphMetadata_Records');
  const scopes = columns(db, 'od_ScopeInfo_Records');
  const hasGraph = graph.has('resourceid');
  const hasScope = folder && scopes.has('scopeid') && scopes.has('weburl');
  const predicates = ['locallyDeleted', 'serverDeleted']
    .filter((k) => fields.has(k.toLowerCase()))
    .map((k) => 'coalesce(r.' + k + ',0)=0');
  if (indices) predicates.push('r.itemIndex IN (SELECT value FROM json_each(?))');
  return rows<RecordRow>(
    db,
    `SELECT ${projection(fields, ['resourceID', 'parentResourceID', 'parentScopeID', 'eTag', 'fileName', 'folderName', 'sharedItem', 'irmEncrypted', 'size', 'lastChange', 'fileStatus', 'mediaWidth', 'mediaHeight', 'mediaDuration'], 'r.')},
    ${fields.has('itemindex') ? 'CAST(r.itemIndex AS TEXT)' : 'NULL'} AS itemIndex,
    ${projection(graph, ['modifiedBy', 'createdBy'], 'g.')},${hasScope ? 's.webURL' : 'NULL AS webURL'}
    FROM ${table} r
    ${hasGraph ? 'LEFT JOIN od_GraphMetadata_Records g ON r.resourceID=g.resourceID' : ''}
    ${hasScope ? 'LEFT JOIN od_ScopeInfo_Records s ON r.resourceID=s.scopeID' : ''}
    WHERE ${predicates.join(' AND ') || '1'}`,
    ...(indices ? [JSON.stringify(indices)] : []),
  );
}
function metadata(r: RecordRow) {
  return {
    modified_by: r.modifiedBy ?? '',
    created_by: r.createdBy ?? '',
    etag: r.eTag ?? '',
    shared_item: r.sharedItem ?? 0,
    irm_encrypted: r.irmEncrypted ?? 0,
  };
}
export function enrich(source: DriveSourceConfig, items: TreeItem[], incremental = false) {
  const urls = new Map<number, string>();
  if (!source.syncDbPath || !items.length) return urls;
  const byIndex = new Map(items.map((i) => [i.id, i]));
  withMetaDb(source.syncDbPath, (db) => {
    for (const folder of [true, false]) {
      for (const r of records(db, folder, incremental ? [...byIndex.keys()] : undefined)) {
        const item = byIndex.get(Number(r.itemIndex));
        if (!item || item.is_folder !== Number(folder)) continue;
        Object.assign(item, metadata(r));
        if (r.webURL) urls.set(item.id, r.webURL);
      }
    }
  });
  return urls;
}
export class SyncEngineOnlyAdapter extends ComparingAdapter {
  readonly type = 'sync-engine-only';
  async scan(source: DriveSourceConfig) {
    if (!source.syncDbPath) throw new Error('Missing syncDbPath');
    return withMetaDb(source.syncDbPath, (db) => {
      db.exec('BEGIN');
      if (!columns(db, 'od_ClientFolder_Records').size)
        throw new Error('Invalid SyncEngine database');
      const folders = records(db, true);
      const files = records(db, false);
      const urls = new Map<number, string>();
      const ids = new Map<string, number>();
      const used = new Set<number>();
      for (const r of [...folders, ...files]) {
        const index = Number(r.itemIndex);
        const id =
          Number.isSafeInteger(index) && index > 0 && !used.has(nativeId(source, index))
            ? nativeId(source, index)
            : stableId(source, r.resourceID);
        ids.set(r.resourceID.toLowerCase(), id);
        used.add(id);
      }
      const scopeUrls = new Map<string, string>();
      if (columns(db, 'od_ScopeInfo_Records').has('weburl')) {
        for (const s of rows<{ scopeID: string; webURL: string }>(
          db,
          'SELECT scopeID,webURL FROM od_ScopeInfo_Records',
        ))
          scopeUrls.set(s.scopeID.toLowerCase(), s.webURL);
      }
      const items: TreeItem[] = [];
      for (const r of [...folders, ...files]) {
        const id = ids.get(r.resourceID.toLowerCase());
        const folder = r.folderName != null;
        const parent_id = ids.get(r.parentResourceID?.toLowerCase()) ?? 0;
        if (!id || (!folder && !parent_id)) continue;
        const url = r.webURL || scopeUrls.get(r.parentScopeID?.toLowerCase() ?? '');
        if (url) urls.set(id, url);
        items.push(
          makeItem({
            id,
            parent_id: parent_id === id ? 0 : parent_id,
            is_folder: Number(folder),
            name: r.folderName ?? r.fileName ?? '',
            size: folder ? 0 : (r.size ?? 0),
            mtime: r.lastChange ?? 0,
            materialized: Number(r.fileStatus === 2),
            media_width: r.mediaWidth,
            media_height: r.mediaHeight,
            media_duration: r.mediaDuration,
            ...metadata(r),
          }),
        );
      }
      return assemble(source, items, Date.now(), urls);
    });
  }
}
