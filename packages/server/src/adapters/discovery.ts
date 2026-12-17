import { existsSync, readdirSync } from 'node:fs';
import { homedir } from 'node:os';
import { join } from 'node:path';
import type { DiscoveredDriveSource } from '@watchtower/shared';
import { count, rows, withMetaDb } from '../db/database.js';
import { stripDbfsName } from './macos-onedrive-dbfs.js';

function dirs(dir: string) {
  try {
    return readdirSync(dir, { withFileTypes: true })
      .filter((d) => d.isDirectory())
      .map((d) => d.name)
      .sort();
  } catch {
    return [];
  }
}
function inspect(file: string, dbfs: boolean) {
  return withMetaDb(file, (db) => {
    const roots = dbfs
      ? 'SELECT name FROM dbfs_mftrecord WHERE parentid=1 AND itemtype=2 AND tombstoned=0'
      : 'SELECT folderName name FROM od_ClientFolder_Records f WHERE NOT EXISTS (SELECT 1 FROM od_ClientFolder_Records p WHERE p.resourceID=f.parentResourceID)';
    const total = dbfs
      ? 'SELECT count(*) n FROM dbfs_mftrecord WHERE tombstoned=0'
      : 'SELECT (SELECT count(*) FROM od_ClientFolder_Records)+(SELECT count(*) FROM od_ClientFile_Records) n';
    return {
      detectedRootFolders: rows<{ name: string }>(db, roots)
        .map((r) => stripDbfsName(r.name))
        .sort(),
      itemCountEstimate: count(db, total),
    };
  });
}
export function discoverLocalDriveSources(home = homedir()): DiscoveredDriveSource[] {
  const sources: DiscoveredDriveSource[] = [];
  const suite = join(home, 'Library/Group Containers/UBF8T346G9.OneDriveStandaloneSuite');
  const dbfs = new Map<string, string>();
  for (const d of dirs(suite)) {
    const domain = /^\.Dbfs\.(.+)\.noindex$/i.exec(d)?.[1];
    if (!domain || /bootstrap/i.test(domain)) continue;
    const account = /(Business\d+|Personal)$/i.exec(domain)?.[1] ?? domain;
    const file = join(suite, d, 'dbfs.db');
    if (account && existsSync(file)) dbfs.set(account, file);
  }
  const mac = join(home, 'Library/Application Support/OneDrive/settings');
  const win = join(
    process.env.LOCALAPPDATA || join(home, 'AppData/Local'),
    'Microsoft/OneDrive/settings',
  );
  const settings = existsSync(mac) || dbfs.size ? mac : win;
  const mountBase =
    settings === mac ? join(home, 'Library/CloudStorage') : process.env.USERPROFILE || home;
  const mounts = dirs(mountBase).filter((d) => /^OneDrive/i.test(d));
  const accounts = new Set([
    ...dbfs.keys(),
    ...dirs(settings).filter((d) => settings === win || /^(Business\d+|Personal)$/i.test(d)),
  ]);
  for (const account of [...accounts].sort()) {
    const sync = join(settings, account, 'SyncEngineDatabase.db');
    const syncDbPath = existsSync(sync) ? sync : undefined;
    const dbfsPath = dbfs.get(account);
    if (!syncDbPath && !dbfsPath) continue;
    const candidates = mounts.filter(
      (d) => /^(OneDrive|OneDrive[- ]+Personal)$/i.test(d) === /^Personal$/i.test(account),
    );

    const source: DiscoveredDriveSource = {
      id: account,
      label: 'OneDrive ' + account,
      adapter: dbfsPath ? 'macos-onedrive-dbfs' : 'sync-engine-only',
      dbfsPath,
      syncDbPath,
      detectedRootFolders: [],
      status: 'locked',
      notes: 'Metadata database unavailable',
    };
    for (const file of [dbfsPath, syncDbPath]) {
      if (!file) continue;
      try {
        Object.assign(source, inspect(file, file === dbfsPath));
        if (file !== dbfsPath) source.adapter = 'sync-engine-only';
        // Some macOS migrations leave both the original and a suffixed mount.
        // Match directory names only and decline ambiguous matches.
        const roots = new Set(source.detectedRootFolders.map((n) => n.normalize()));
        const ranked = mounts
          .map((name) => ({
            name,
            hits: dirs(join(mountBase, name)).filter((n) => roots.has(n.normalize())).length,
          }))
          .sort((a, b) => b.hits - a.hits);
        const best = ranked[0];
        const mount =
          best && best.hits > (ranked[1]?.hits ?? 0)
            ? best.name
            : candidates.length === 1 && best?.hits === 0
              ? candidates[0]
              : undefined;
        if (mount) {
          mounts.splice(mounts.indexOf(mount), 1);
          source.mountRootPath = join(mountBase, mount);
        }
        source.status = mount ? 'ready' : 'partial';
        source.notes = mount ? '' : 'Mount missing or ambiguous';
        break;
      } catch {
        continue;
      }
    }
    sources.push(source);
  }
  for (const mount of mounts) {
    sources.push({
      id: 'mount:' + mount,
      label: mount,
      adapter: 'generic-filesystem',
      mountRootPath: join(mountBase, mount),
      detectedRootFolders: [],
      status: 'partial',
      notes: 'Unpaired mount',
    });
  }
  return sources;
}
