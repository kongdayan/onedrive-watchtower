import type { DatabaseSync } from 'node:sqlite';
import type { AppSettings, AutomationConfig } from '@watchtower/shared';
import { discoverLocalDriveSources } from '../adapters/discovery.js';
import { now } from '../db/database.js';

export const DEFAULT_AUTOMATION: AutomationConfig = {
  autoPreDiffEnabled: true,
  autoPreDiffMaxMb: 10,
  instantWebhookAlert: false,
  digestScheduleEnabled: false,
  digestScheduleTime: '09:00',
  digestScheduleDays: [1, 2, 3, 4, 5],
  digestWindowDays: 1,
  digestTags: [],
};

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
    automation: { ...DEFAULT_AUTOMATION, digestScheduleDays: [...DEFAULT_AUTOMATION.digestScheduleDays], digestTags: [] },
  };
}
export function getDefaultSettings(): AppSettings {
  const sources = discoverLocalDriveSources();
  const active =
    sources.find((s) => s.id === 'Business1' && s.status !== 'locked') ??
    sources.find((s) => s.status !== 'locked' && s.adapter !== 'generic-filesystem') ??
    sources.find((s) => s.status !== 'locked');
  return {
    ...base(),
    driveSources: sources.map(
      ({ id, label, adapter, dbfsPath, syncDbPath, mountRootPath }) => ({
        id,
        label,
        adapter,
        dbfsPath,
        syncDbPath,
        mountRootPath,
        enabled: id === active?.id,
        pollIntervalMs: 2000,
        includeRootFolders: [],
      }),
    ),
  };
}
type SettingsPatch = Partial<
  Omit<AppSettings, 'llm' | 'webhook' | 'sharepoint' | 'teams' | 'automation'>
> & {
  llm?: Partial<AppSettings['llm']>;
  webhook?: Partial<AppSettings['webhook']>;
  sharepoint?: Partial<NonNullable<AppSettings['sharepoint']>>;
  teams?: Partial<NonNullable<AppSettings['teams']>>;
  automation?: Partial<AutomationConfig>;
};
function merge(current: AppSettings, patch: SettingsPatch): AppSettings {
  const mergedWebhook = { ...current.webhook, ...patch.webhook };
  const webhookProvider: AppSettings['webhook']['provider'] =
    mergedWebhook.provider === 'teams' ? 'teams' : 'generic';
  return {
    ...current,
    ...patch,
    llm: { ...current.llm, ...patch.llm },
    webhook: { ...mergedWebhook, provider: webhookProvider },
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
    automation: {
      ...DEFAULT_AUTOMATION,
      ...current.automation,
      ...patch.automation,
      digestScheduleDays: Array.isArray(patch.automation?.digestScheduleDays)
        ? patch.automation.digestScheduleDays
        : Array.isArray(current.automation?.digestScheduleDays)
          ? current.automation.digestScheduleDays
          : [...DEFAULT_AUTOMATION.digestScheduleDays],
      digestTags: Array.isArray(patch.automation?.digestTags)
        ? patch.automation.digestTags
        : Array.isArray(current.automation?.digestTags)
          ? current.automation.digestTags
          : [],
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
