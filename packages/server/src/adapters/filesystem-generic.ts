import { lstat, readdir } from 'node:fs/promises';
import path from 'node:path';
import type { DriveSourceConfig, TreeItem } from '@watchtower/shared';
import { makeItem } from '../db/tree.js';
import { assemble, ComparingAdapter, selected, stableId } from './common.js';

export class GenericFilesystemAdapter extends ComparingAdapter {
  readonly type = 'generic-filesystem';
  async scan(source: DriveSourceConfig) {
    if (!source.mountRootPath) throw new Error('Missing mountRootPath');
    const root = path.resolve(source.mountRootPath);
    const rootStat = await lstat(root);
    if (!rootStat.isDirectory()) throw new Error('Expected a directory');
    const items: TreeItem[] = [];
    const ids = new Set<number>();
    const rootId = stableId(source, 'mount');
    // Unfiltered mounts have a synthetic root so loose files are visible too.
    const filtered = !!source.includeRootFolders?.length;
    if (!filtered)
      items.push(
        makeItem({
          id: rootId,
          parent_id: 0,
          name: path.basename(root) || 'Drive',
          is_folder: 1,
          materialized: 1,
        }),
      );
    const pending = [{ dir: root, parent: filtered ? 0 : rootId }];
    for (const { dir, parent } of pending) {
      for (const entry of await readdir(dir, { withFileTypes: true })) {
        if (entry.isSymbolicLink() || (!parent && !selected(source, entry.name))) continue;
        const file = path.join(dir, entry.name);
        const stat = await lstat(file, { bigint: true });
        const folder = stat.isDirectory();
        if (!folder && (!stat.isFile() || !parent)) continue;
        const identity =
          stat.ino && (folder || stat.nlink === 1n)
            ? stat.dev + ':' + stat.ino
            : path.relative(root, file);
        let id = stableId(source, identity);
        if (ids.has(id)) id = stableId(source, path.relative(root, file));
        ids.add(id);
        const attrs = 'fileAttributes' in stat ? Number(stat.fileAttributes) : 0;
        const cloud =
          !folder &&
          (process.platform === 'win32'
            ? (attrs & 0x441000) !== 0
            : stat.size > 0n && stat.blocks === 0n);
        const mtime = Number(stat.mtimeMs) / 1000;
        items.push(
          makeItem({
            id,
            parent_id: parent,
            name: entry.name,
            is_folder: Number(folder),
            size: folder ? 0 : Number(stat.size),
            materialized: Number(!cloud),
            ctime: Number(stat.birthtimeMs) / 1000,
            mtime,
            last_change: mtime,
          }),
        );
        if (folder) pending.push({ dir: file, parent: id });
      }
    }
    return assemble(source, items, Date.now());
  }
}
