import { execFile } from 'node:child_process';
import { existsSync, readdirSync, statSync } from 'node:fs';
import { homedir } from 'node:os';
import { dirname, extname, join, resolve } from 'node:path';
import { promisify } from 'node:util';
import type {
  BrowsePathEntry,
  BrowsePathResponse,
  BrowsePathShortcut,
  DiscoveredDriveSource,
  DriveSourceConfig,
  InspectSourceResponse,
  NativePickResponse,
} from '@watchtower/shared';
import { count, rows, withMetaDb } from '../db/database.js';
import { discoverLocalTeamsIndexedDbPath } from '../services/teams-idb.js';
import { stripDbfsName } from './macos-onedrive-dbfs.js';

const execFileAsync = promisify(execFile);

function expandHome(raw: string, home = homedir()): string {
  const trimmed = raw.trim();
  if (!trimmed) return '';
  if (trimmed === '~') return home;
  if (trimmed.startsWith('~/') || trimmed.startsWith('~\\')) return join(home, trimmed.slice(2));
  return trimmed;
}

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
        .filter((name) => Boolean(name) && !name.startsWith('.'))
        .sort((a, b) => a.localeCompare(b)),
      itemCountEstimate: count(db, total),
    };
  });
}

/**
 * Inspects a DriveSourceConfig to list its top-level folders without opening or hydrating any cloud file.
 */
export function inspectDriveSourceRoots(
  source: Partial<DriveSourceConfig>,
  home = homedir(),
): InspectSourceResponse {
  const dbfsPath = source.dbfsPath ? expandHome(source.dbfsPath, home) : '';
  const syncDbPath = source.syncDbPath ? expandHome(source.syncDbPath, home) : '';
  const mountRootPath = source.mountRootPath ? expandHome(source.mountRootPath, home) : '';
  const adapter = source.adapter ?? 'macos-onedrive-dbfs';

  if (adapter === 'macos-onedrive-dbfs' && dbfsPath && existsSync(dbfsPath)) {
    try {
      const info = inspect(dbfsPath, true);
      return {
        rootFolders: info.detectedRootFolders,
        itemCountEstimate: info.itemCountEstimate,
        sourceUsed: 'dbfs',
      };
    } catch {
      /* Fall through to syncDbPath or mountRootPath if dbfs is locked/unreadable. */
    }
  }

  if (adapter !== 'generic-filesystem' && syncDbPath && existsSync(syncDbPath)) {
    try {
      const info = inspect(syncDbPath, false);
      return {
        rootFolders: info.detectedRootFolders,
        itemCountEstimate: info.itemCountEstimate,
        sourceUsed: 'sync',
      };
    } catch {
      /* Fall through to mountRootPath if SyncEngine DB is unreadable. */
    }
  }

  if (mountRootPath && existsSync(mountRootPath)) {
    try {
      const st = statSync(mountRootPath);
      if (st.isDirectory()) {
        const rootFolders = readdirSync(mountRootPath, { withFileTypes: true })
          .filter((d) => d.isDirectory() && !d.name.startsWith('.'))
          .map((d) => d.name)
          .sort((a, b) => a.localeCompare(b));
        return { rootFolders, sourceUsed: 'filesystem' };
      }
    } catch {
      return { rootFolders: [], sourceUsed: 'none', note: '目录无读取权限或不存在' };
    }
  }

  return {
    rootFolders: [],
    sourceUsed: 'none',
    note: '未找到可用的本地云盘数据库或挂载目录',
  };
}

function buildBrowseShortcuts(home = homedir()): BrowsePathShortcut[] {
  const candidates: BrowsePathShortcut[] = [{ label: '主目录 (~)', path: home }];
  if (process.platform === 'darwin') {
    candidates.push(
      {
        label: 'OneDrive 云盘',
        path: join(home, 'Library/CloudStorage'),
        hint: 'CloudStorage',
      },
      {
        label: 'OneDrive DBFS 库',
        path: join(home, 'Library/Group Containers/UBF8T346G9.OneDriveStandaloneSuite'),
        hint: 'dbfs.db',
      },
      {
        label: 'OneDrive SyncEngine',
        path: join(home, 'Library/Application Support/OneDrive/settings'),
        hint: 'SyncEngineDatabase.db',
      },
    );
  } else if (process.platform === 'win32') {
    const localAppData = process.env.LOCALAPPDATA || join(home, 'AppData/Local');
    candidates.push(
      {
        label: 'OneDrive SyncEngine',
        path: join(localAppData, 'Microsoft/OneDrive/settings'),
        hint: 'SyncEngineDatabase.db',
      },
    );
  }
  const teamsPath = discoverLocalTeamsIndexedDbPath(home);
  if (teamsPath) {
    candidates.push({
      label: 'Teams 缓存目录',
      path: dirname(teamsPath),
      hint: 'IndexedDB',
    });
  }
  const seen = new Set<string>();
  return candidates.filter((c) => {
    const resolved = resolve(c.path);
    if (seen.has(resolved) || !existsSync(resolved)) return false;
    seen.add(resolved);
    return true;
  });
}

/**
 * Pure metadata directory listing (`readdirSync` only — never opens or hydrates OneDrive cloud files).
 */
export function browseLocalPath(
  rawPath?: string,
  options?: {
    mode?: 'dir' | 'file';
    exts?: string[];
    home?: string;
  },
): BrowsePathResponse {
  const home = options?.home ?? homedir();
  const mode = options?.mode ?? 'dir';
  const allowedExts = new Set(
    (options?.exts ?? []).map((e) => (e.startsWith('.') ? e.toLowerCase() : `.${e.toLowerCase()}`)),
  );

  let target = rawPath ? resolve(expandHome(rawPath, home)) : resolve(home);
  // If path points to an existing file (e.g. .../dbfs.db), open its parent folder.
  while (target) {
    const st = statSync(target, { throwIfNoEntry: false });
    if (st) {
      if (!st.isDirectory()) target = dirname(target);
      break;
    }
    const up = dirname(target);
    if (up === target) {
      target = resolve(home);
      break;
    }
    target = up;
  }

  const entries: BrowsePathEntry[] = [];
  try {
    for (const dirent of readdirSync(target, { withFileTypes: true })) {
      const isDir = dirent.isDirectory();
      if (!isDir && mode !== 'file') continue;
      if (!isDir && allowedExts.size > 0 && !allowedExts.has(extname(dirent.name).toLowerCase())) {
        continue;
      }
      entries.push({
        name: dirent.name,
        path: join(target, dirent.name),
        is_dir: isDir,
        is_hidden: dirent.name.startsWith('.'),
      });
    }
  } catch {
    /* Return empty entries when OS denies permission on a system directory. */
  }

  entries.sort((a, b) => {
    if (a.is_dir !== b.is_dir) return a.is_dir ? -1 : 1;
    if (a.is_hidden !== b.is_hidden) return a.is_hidden ? 1 : -1;
    return a.name.localeCompare(b.name, undefined, { sensitivity: 'base' });
  });

  const up = dirname(target);
  return {
    current: target,
    parent: up !== target ? up : null,
    entries,
    shortcuts: buildBrowseShortcuts(home),
    can_native_pick: process.platform === 'darwin' || process.platform === 'win32',
  };
}

/**
 * Opens the native OS Finder / Explorer dialog when explicitly requested by the user.
 */
export async function pickNativeLocalPath(options: {
  mode: 'dir' | 'file';
  defaultPath?: string;
  prompt?: string;
}): Promise<NativePickResponse> {
  const promptText = (options.prompt || (options.mode === 'dir' ? '选择文件夹' : '选择文件'))
    .replace(/["\\]/g, ' ')
    .slice(0, 80);

  if (process.platform === 'darwin') {
    const defaultDir = options.defaultPath ? expandHome(options.defaultPath) : '';
    const existingDefault =
      defaultDir && existsSync(defaultDir)
        ? statSync(defaultDir).isDirectory()
          ? defaultDir
          : dirname(defaultDir)
        : '';
    const escapedDir = existingDefault.replace(/["\\]/g, '\\$&');
    const locClause = escapedDir ? ` default location POSIX file "${escapedDir}"` : '';
    const picker =
      options.mode === 'dir'
        ? `POSIX path of (choose folder with prompt "${promptText}"${locClause} with invisibles)`
        : `POSIX path of (choose file with prompt "${promptText}"${locClause} with invisibles)`;
    try {
      const { stdout } = await execFileAsync('osascript', ['-e', picker], { timeout: 120_000 });
      const chosen = stdout.trim().replace(/\/+$/, '') || '/';
      return { path: chosen, cancelled: false };
    } catch (err) {
      const msg = err instanceof Error ? err.message : String(err);
      if (/User canceled|-128/i.test(msg)) return { path: null, cancelled: true };
      return { path: null, cancelled: false, error: '无法打开系统访达选择器，请直接在内置浏览器中选择' };
    }
  }

  if (process.platform === 'win32') {
    const script =
      options.mode === 'dir'
        ? "Add-Type -AssemblyName System.Windows.Forms; $d = New-Object System.Windows.Forms.FolderBrowserDialog; if ($d.ShowDialog() -eq 'OK') { Write-Output $d.SelectedPath }"
        : "Add-Type -AssemblyName System.Windows.Forms; $d = New-Object System.Windows.Forms.OpenFileDialog; if ($d.ShowDialog() -eq 'OK') { Write-Output $d.FileName }";
    try {
      const { stdout } = await execFileAsync(
        'powershell.exe',
        ['-NoProfile', '-STA', '-Command', script],
        { timeout: 120_000 },
      );
      const chosen = stdout.trim();
      return chosen ? { path: chosen, cancelled: false } : { path: null, cancelled: true };
    } catch {
      return { path: null, cancelled: false, error: '无法打开系统资源管理器，请直接在内置浏览器中选择' };
    }
  }

  return { path: null, cancelled: false, error: '当前系统不支持原生弹窗，请使用内置路径浏览器' };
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
