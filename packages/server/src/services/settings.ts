import type { DatabaseSync } from 'node:sqlite';
import type { AppSettings } from '@watchtower/shared';
import { discoverLocalDriveSources } from '../adapters/discovery.js';
import { now } from '../db/database.js';

function base(): AppSettings {
  return {
    driveSources: [],
    defaultSilentDays: 7,
    hotspotWindowHours: 48,
    hotspotMinEdits: 2,
    maxDiffFileSizeMb: 20,
    autoEvictAfterDiff: true,
    llm: { enabled: false, baseUrl: '', model: '', apiKey: '' },
    webhook: { enabled: false, url: '', provider: 'generic' },
    sharepoint: { enabled: false, authMode: 'cookie', credential: '' },
    teams: { enabled: true, indexedDbPath: '' },
  };
}
export function getDefaultSettings(): AppSettings {
  const sources = discoverLocalDriveSources();
  const preferred = ['AI Hub - 文档', 'SJ AI Studio (SH) - 文档'];
  const active =
    sources.find((s) => s.id === 'Business1' && s.status !== 'locked') ??
    sources.find((s) => s.status !== 'locked' && s.adapter !== 'generic-filesystem');
  return {
    ...base(),
    driveSources: sources.map(
      ({ id, label, adapter, dbfsPath, syncDbPath, mountRootPath, detectedRootFolders }) => ({
        id,
        label,
        adapter,
        dbfsPath,
        syncDbPath,
        mountRootPath,
        enabled: id === active?.id,
        pollIntervalMs: 2000,
        includeRootFolders:
          id === 'Business1' && preferred.every((n) => detectedRootFolders.includes(n))
            ? preferred
            : [],
      }),
    ),
  };
}
type SettingsPatch = Partial<Omit<AppSettings, 'llm' | 'webhook' | 'sharepoint' | 'teams'>> & {
  llm?: Partial<AppSettings['llm']>;
  webhook?: Partial<AppSettings['webhook']>;
  sharepoint?: Partial<NonNullable<AppSettings['sharepoint']>>;
  teams?: Partial<NonNullable<AppSettings['teams']>>;
};
function merge(current: AppSettings, patch: SettingsPatch): AppSettings {
  return {
    ...current,
    ...patch,
    llm: { ...current.llm, ...patch.llm },
    webhook: { ...current.webhook, ...patch.webhook },
    sharepoint: {
      enabled: false,
      authMode: 'cookie',
      credential: '',
      ...current.sharepoint,
      ...patch.sharepoint,
    },
    teams: {
      enabled: true,
      indexedDbPath: '',
      ...current.teams,
      ...patch.teams,
    },
  };
}
export function loadSettings(db: DatabaseSync): AppSettings {
  const saved = db.prepare("SELECT value_json FROM app_settings WHERE key='settings'").get();
  return saved ? merge(base(), JSON.parse(String(saved.value_json))) : getDefaultSettings();
}
export function saveSettings(db: DatabaseSync, patch: SettingsPatch): AppSettings {
  const settings = merge(
    patch.driveSources && !db.prepare("SELECT 1 FROM app_settings WHERE key='settings'").get()
      ? base()
      : loadSettings(db),
    patch,
  );
  db.prepare(
    "INSERT OR REPLACE INTO app_settings(key,value_json,updated_at) VALUES ('settings',?,?)",
  ).run(JSON.stringify(settings), now());
  return settings;
}
