import { useCallback, useEffect, useMemo, useState } from 'react';
import {
  Activity,
  AlertCircle,
  Check,
  CheckCircle2,
  Clock,
  Cloud,
  ExternalLink,
  Eye,
  EyeOff,
  Folder,
  FolderOpen,
  HardDrive,
  LoaderCircle,
  Play,
  Plus,
  RefreshCw,
  Save,
  ScanSearch,
  Send,
  SlidersHorizontal,
  Sparkles,
  Trash2,
  Video,
  X,
  Zap,
} from 'lucide-react';
import type {
  AppSettings,
  AutomationConfig,
  AutomationStatus,
  DriveSourceConfig,
  DriveSourceSyncStatus,
  DiscoveredDriveSource,
  SharePointAuthConfig,
  TeamsConfig,
  TeamsMeetingRecord,
} from '@watchtower/shared';
import { api } from '@/api/client';
import { useAppDispatch, useAppSelector } from '@/store/hooks';
import {
  fetchSettings,
  updateSettings,
  discoverSources,
  rebuildSnapshot,
  rebuildSourceSnapshot,
} from '@/store/settingsSlice';
import { scanTeamsMeetings } from '@/store/teamsSlice';
import { fetchRoots, setSettingsSection, toast, type SettingsSection } from '@/store/appSlice';
import { resetFinder } from '@/store/finderSlice';
import { Choice, Toggle, Empty, Segments, TestPush } from '@/components/Common';
import { PathPickerDialog } from '@/components/PathPickerDialog';
import { collectTagSuggestions } from '@/lib/tags';
import { Button } from '@/components/ui/button';
import { Card } from '@/components/ui/card';
import { Badge } from '@/components/ui/badge';
import { Input, Textarea } from '@/components/ui/input';
import { cn, formatBytes, formatCount, formatTimeShort } from '@/lib/utils';

const EMPTY_MEETINGS: TeamsMeetingRecord[] = [];
const DEFAULT_AUTOMATION: AutomationConfig = {
  autoPreDiffEnabled: true,
  autoPreDiffMaxMb: 10,
  instantWebhookAlert: false,
  digestScheduleEnabled: false,
  digestScheduleTime: '09:00',
  digestScheduleDays: [1, 2, 3, 4, 5],
  digestWindowDays: 1,
  digestTags: [],
};
const WEEKDAY_OPTIONS: ReadonlyArray<[number, string]> = [
  [1, '周一'],
  [2, '周二'],
  [3, '周三'],
  [4, '周四'],
  [5, '周五'],
  [6, '周六'],
  [0, '周日'],
];

const adapters: [DriveSourceConfig['adapter'], string][] = [
  ['macos-onedrive-dbfs', 'macOS OneDrive DBFS'],
  ['sync-engine-only', 'SyncEngine Only（跨平台）'],
  ['generic-filesystem', '通用文件系统（Windows / Google Drive / Dropbox / 本地）'],
];

const numbers = [
  ['defaultSilentDays', '默认静默天数（开启时）'],
  ['hotspotWindowHours', '热点时间窗（小时）'],
  ['hotspotMinEdits', '热点最少编辑次数'],
  ['maxDiffFileSizeMb', 'Diff 上限（MB）'],
] as const;

const llmFields: Array<{
  key: keyof Pick<AppSettings['llm'], 'baseUrl' | 'model' | 'apiKey'>;
  label: string;
  placeholder: string;
  type: string;
}> = [
  {
    key: 'baseUrl',
    label: '接口地址（Base URL）',
    placeholder: 'https://api.openai.com/v1',
    type: 'url',
  },
  {
    key: 'model',
    label: '模型名称（Model）',
    placeholder: 'gpt-4o-mini / deepseek-chat',
    type: 'text',
  },
  {
    key: 'apiKey',
    label: 'API Key',
    placeholder: 'sk-...',
    type: 'password',
  },
];

function Field({
  label,
  value,
  onChange,
  type = 'text',
  secret = false,
  placeholder,
  required = false,
}: {
  label: string;
  value: string;
  onChange: (s: string) => void;
  type?: string;
  secret?: boolean;
  placeholder?: string;
  required?: boolean;
}) {
  return (
    <label className="block min-w-0 space-y-1.5 text-xs">
      {label}
      <Input
        className={cn('mt-1.5', secret && 'secret-mask font-mono')}
        type={secret ? 'text' : type}
        placeholder={placeholder}
        autoComplete="off"
        autoCorrect="off"
        autoCapitalize="off"
        spellCheck={false}
        data-lpignore="true"
        data-1p-ignore="true"
        data-bwignore="true"
        value={value}
        onChange={(e) => onChange(e.target.value)}
        required={required}
      />
    </label>
  );
}

function TestResultBanner({ result }: { result: { ok: boolean; message: string } | null }) {
  if (!result) return null;
  return (
    <div
      className={
        result.ok
          ? 'flex items-center gap-2 rounded-lg border border-emerald-500/30 bg-emerald-500/10 px-3 py-2 text-xs text-emerald-700 dark:text-emerald-300'
          : 'flex items-center gap-2 rounded-lg border border-red-500/30 bg-red-500/10 px-3 py-2 text-xs text-red-700 dark:text-red-300'
      }
    >
      {result.ok ? (
        <CheckCircle2 className="size-4 shrink-0" />
      ) : (
        <AlertCircle className="size-4 shrink-0" />
      )}
      <span>{result.message}</span>
    </div>
  );
}

function PathField({
  label,
  value,
  onChange,
  onBrowse,
  placeholder,
  required = false,
}: {
  label: string;
  value: string;
  onChange: (s: string) => void;
  onBrowse: () => void;
  placeholder?: string;
  required?: boolean;
}) {
  return (
    <label className="block min-w-0 space-y-1.5 text-xs">
      <span>{label}</span>
      <div className="mt-1.5 flex items-center gap-1.5">
        <Input
          className="min-w-0 flex-1"
          type="text"
          placeholder={placeholder}
          autoComplete="off"
          value={value}
          onChange={(e) => onChange(e.target.value)}
          required={required}
        />
        <Button
          type="button"
          size="sm"
          variant="outline"
          className="h-9 shrink-0 px-2.5 text-xs"
          onClick={onBrowse}
          title="使用本地目录浏览器选择路径"
        >
          <FolderOpen className="size-3.5" />
          浏览
        </Button>
      </div>
    </label>
  );
}

interface PickerTarget {
  mode: 'dir' | 'file';
  title: string;
  description?: string;
  initialPath?: string;
  exts?: string[];
  onSelect: (path: string) => void;
}

function RootFolderPicker({
  source,
  selected,
  onChange,
}: {
  source: DriveSourceConfig;
  selected: string[];
  onChange: (folders: string[]) => void;
}) {
  const [available, setAvailable] = useState<string[]>([]);
  const [estimate, setEstimate] = useState<number | undefined>();
  const [note, setNote] = useState('');
  const [loading, setLoading] = useState(false);
  const [customInput, setCustomInput] = useState('');
  const [showCustom, setShowCustom] = useState(false);

  const inspectKey = `${source.adapter}|${source.dbfsPath ?? ''}|${source.syncDbPath ?? ''}|${source.mountRootPath ?? ''}`;
  const hasAnyPath = Boolean(
    source.dbfsPath?.trim() || source.syncDbPath?.trim() || source.mountRootPath?.trim(),
  );

  const inspectNow = useCallback(async () => {
    if (!hasAnyPath) {
      setAvailable([]);
      setEstimate(undefined);
      setNote('');
      return;
    }
    setLoading(true);
    try {
      const res = await api.inspectSource({
        adapter: source.adapter,
        dbfsPath: source.dbfsPath,
        syncDbPath: source.syncDbPath,
        mountRootPath: source.mountRootPath,
      });
      setAvailable(res.rootFolders ?? []);
      setEstimate(res.itemCountEstimate);
      setNote(res.note ?? '');
    } catch {
      setAvailable([]);
      setEstimate(undefined);
    } finally {
      setLoading(false);
    }
  }, [hasAnyPath, source.adapter, source.dbfsPath, source.syncDbPath, source.mountRootPath]);

  useEffect(() => {
    let active = true;
    if (!hasAnyPath) {
      setAvailable([]);
      setEstimate(undefined);
      setNote('');
      return;
    }
    const timer = setTimeout(() => {
      if (active) void inspectNow();
    }, 120);
    return () => {
      active = false;
      clearTimeout(timer);
    };
  }, [inspectKey, hasAnyPath, inspectNow]);

  const selectedSet = new Set(selected);
  const availableSet = new Set(available);
  const customOnly = selected.filter((name) => !availableSet.has(name));

  function toggleFolder(name: string) {
    if (selectedSet.has(name)) {
      onChange(selected.filter((n) => n !== name));
    } else {
      onChange([...selected, name]);
    }
  }

  function addCustomFolder() {
    const clean = customInput.trim();
    if (!clean) return;
    if (!selectedSet.has(clean)) onChange([...selected, clean]);
    setCustomInput('');
    setShowCustom(false);
  }

  return (
    <div className="space-y-2 rounded-lg border bg-muted/20 p-3.5">
      <div className="flex flex-wrap items-center justify-between gap-2">
        <div className="flex flex-wrap items-center gap-2 text-xs">
          <span className="font-medium text-foreground">同步范围（顶层文件夹）</span>
          <span className="text-muted-foreground">
            {selected.length === 0
              ? '当前：全部顶层目录（不限）'
              : `已选 ${selected.length} 个目录`}
          </span>
          {estimate !== undefined && estimate > 0 && (
            <Badge variant="secondary" className="h-5 px-1.5 text-[10px]">
              库内约 {formatCount(estimate)} 项
            </Badge>
          )}
        </div>
        <div className="flex items-center gap-1.5">
          <Button
            type="button"
            size="sm"
            variant="ghost"
            className="h-7 px-2 text-xs text-muted-foreground"
            disabled={loading || !hasAnyPath}
            onClick={() => void inspectNow()}
          >
            <RefreshCw className={cn('size-3', loading && 'animate-spin')} />
            读取目录
          </Button>
          <Button
            type="button"
            size="sm"
            variant="ghost"
            className="h-7 px-2 text-xs text-muted-foreground"
            onClick={() => setShowCustom((v) => !v)}
          >
            <Plus className="size-3" />
            手动添加
          </Button>
        </div>
      </div>

      <div className="flex flex-wrap gap-1.5">
        <button
          type="button"
          onClick={() => onChange([])}
          className={cn(
            'inline-flex items-center gap-1.5 rounded-full border px-3 py-1 text-xs font-medium transition-colors',
            selected.length === 0
              ? 'border-primary bg-primary text-primary-foreground shadow-xs'
              : 'border-border bg-background text-muted-foreground hover:bg-accent hover:text-foreground',
          )}
        >
          {selected.length === 0 && <Check className="size-3" />}
          全部顶层目录
        </button>

        {available.map((folder) => {
          const checked = selectedSet.has(folder);
          return (
            <button
              key={folder}
              type="button"
              onClick={() => toggleFolder(folder)}
              className={cn(
                'inline-flex items-center gap-1.5 rounded-full border px-3 py-1 text-xs transition-colors',
                checked
                  ? 'border-blue-500/50 bg-blue-500/12 font-medium text-blue-700 dark:text-blue-300'
                  : 'border-border bg-background text-foreground hover:bg-accent',
              )}
            >
              {checked ? (
                <Check className="size-3 text-blue-500" />
              ) : (
                <Folder className="size-3 text-muted-foreground" />
              )}
              <span>{folder}</span>
            </button>
          );
        })}

        {customOnly.map((folder) => (
          <span
            key={folder}
            className="inline-flex items-center gap-1 rounded-full border border-blue-500/50 bg-blue-500/12 py-1 pl-3 pr-2 text-xs font-medium text-blue-700 dark:text-blue-300"
          >
            <Folder className="size-3 text-blue-500" />
            <span>{folder}</span>
            <button
              type="button"
              aria-label={`移除 ${folder}`}
              className="ml-0.5 rounded-full p-0.5 hover:bg-blue-500/20"
              onClick={() => toggleFolder(folder)}
            >
              <X className="size-3" />
            </button>
          </span>
        ))}
      </div>

      {!loading && available.length === 0 && (
        <p className="text-[11px] text-muted-foreground">
          {note ||
            (hasAnyPath
              ? '暂未读取到顶层子目录；留空即默认索引全部目录，或点击「手动添加」指定名称。'
              : '请先点击上方「浏览」指定 OneDrive 数据库或本地目录，即可直接勾选要监控的顶层文件夹。')}
        </p>
      )}

      {showCustom && (
        <div className="flex items-center gap-2 pt-1">
          <Input
            className="h-8 max-w-xs text-xs"
            placeholder="输入顶层文件夹名称后回车或点击添加"
            value={customInput}
            onChange={(e) => setCustomInput(e.target.value)}
            onKeyDown={(e) => {
              if (e.key === 'Enter') {
                e.preventDefault();
                addCustomFolder();
              }
            }}
          />
          <Button type="button" size="sm" variant="outline" className="h-8 text-xs" onClick={addCustomFolder}>
            添加
          </Button>
        </div>
      )}
    </div>
  );
}

function Source({
  source,
  status,
  syncing,
  lastRun,
  globalBusy,
  patch,
  remove,
  openPicker,
  onSync,
}: {
  source: DriveSourceConfig;
  status?: DriveSourceSyncStatus;
  syncing: boolean;
  lastRun?: { duration_ms: number; source_nodes: number; synced_at: number };
  globalBusy: boolean;
  patch: (v: Partial<DriveSourceConfig>) => void;
  remove: () => void;
  openPicker: (target: PickerTarget) => void;
  onSync: () => void;
}) {
  const showDbfs = source.adapter === 'macos-onedrive-dbfs';
  const showSyncDb = source.adapter === 'macos-onedrive-dbfs' || source.adapter === 'sync-engine-only';
  const lastSyncedAt = lastRun?.synced_at ?? status?.last_synced_at ?? null;
  const indexedNodes = lastRun?.source_nodes ?? status?.indexed_nodes ?? 0;

  let statusVariant: 'success' | 'warning' | 'destructive' | 'secondary' = 'secondary';
  let statusLabel = '已停用';
  if (syncing) {
    statusVariant = 'warning';
    statusLabel = '正在同步…';
  } else if (!source.enabled) {
    statusVariant = 'secondary';
    statusLabel = '已停用';
  } else if (status?.last_error) {
    statusVariant = 'destructive';
    statusLabel = '同步异常';
  } else if (status?.online && indexedNodes > 0) {
    statusVariant = 'success';
    statusLabel = '实时同步中';
  } else if (indexedNodes > 0) {
    statusVariant = 'secondary';
    statusLabel = '已收录 · 待连接';
  } else {
    statusVariant = 'warning';
    statusLabel = '尚未同步';
  }

  return (
    <Card className="space-y-4 p-5">
      <div className="heading">
        <Choice
          width="w-[min(100%,420px)]"
          label="适配器"
          value={source.adapter}
          options={adapters}
          onChange={(v) => patch({ adapter: v as DriveSourceConfig['adapter'] })}
        />
        <div className="line">
          <Toggle
            label="启用"
            checked={source.enabled}
            onChange={(enabled) => patch({ enabled })}
          />
          <Button
            type="button"
            size="icon"
            aria-label="移除数据源"
            variant="ghost"
            onClick={remove}
          >
            <Trash2 />
          </Button>
        </div>
      </div>
      <div className="grid grid-cols-1 gap-4 md:grid-cols-2">
        <Field
          label="数据源名称"
          required
          value={source.label}
          onChange={(label) => patch({ label })}
        />
        <PathField
          label={
            source.adapter === 'generic-filesystem'
              ? '本地根目录（mountRootPath）'
              : '挂载目录（mountRootPath，本地回退可选）'
          }
          value={source.mountRootPath ?? ''}
          required={source.enabled && source.adapter === 'generic-filesystem'}
          onChange={(mountRootPath) => patch({ mountRootPath })}
          onBrowse={() =>
            openPicker({
              mode: 'dir',
              title: '选择 OneDrive 挂载目录或本地文件夹',
              initialPath: source.mountRootPath,
              onSelect: (mountRootPath) => patch({ mountRootPath }),
            })
          }
        />
        {showDbfs && (
          <PathField
            label="OneDrive DBFS 数据库（dbfsPath）"
            value={source.dbfsPath ?? ''}
            required={source.enabled}
            onChange={(dbfsPath) => patch({ dbfsPath })}
            onBrowse={() =>
              openPicker({
                mode: 'file',
                title: '选择 OneDrive dbfs.db 文件',
                description:
                  '通常位于 ~/Library/Group Containers/UBF8T346G9.OneDriveStandaloneSuite/.Dbfs.*.noindex/dbfs.db',
                initialPath: source.dbfsPath,
                exts: ['.db', '.sqlite'],
                onSelect: (dbfsPath) => patch({ dbfsPath }),
              })
            }
          />
        )}
        {showSyncDb && (
          <PathField
            label={
              source.adapter === 'sync-engine-only'
                ? 'SyncEngine 数据库（syncDbPath）'
                : 'SyncEngine 数据库（syncDbPath，补充修改人与站点链接）'
            }
            value={source.syncDbPath ?? ''}
            required={source.enabled && source.adapter === 'sync-engine-only'}
            onChange={(syncDbPath) => patch({ syncDbPath })}
            onBrowse={() =>
              openPicker({
                mode: 'file',
                title: '选择 SyncEngineDatabase.db 文件',
                description:
                  'macOS 位于 ~/Library/Application Support/OneDrive/settings/；Windows 位于 %LOCALAPPDATA%/Microsoft/OneDrive/settings/',
                initialPath: source.syncDbPath,
                exts: ['.db', '.sqlite'],
                onSelect: (syncDbPath) => patch({ syncDbPath }),
              })
            }
          />
        )}
      </div>
      <RootFolderPicker
        source={source}
        selected={source.includeRootFolders ?? []}
        onChange={(includeRootFolders) => patch({ includeRootFolders })}
      />
      <div className="flex flex-wrap items-center justify-between gap-3 border-t pt-3.5 text-xs">
        <div className="flex min-w-0 flex-wrap items-center gap-2">
          <Badge variant={statusVariant} title={status?.last_error || undefined}>
            <span className="size-1.5 rounded-full bg-current" />
            {statusLabel}
          </Badge>
          <span className="text-muted-foreground">
            {lastSyncedAt ? `最近同步：${formatTimeShort(lastSyncedAt)}` : '尚未同步'}
          </span>
          {indexedNodes > 0 && (
            <span className="text-muted-foreground">
              · 已收录 {formatCount(indexedNodes)} 项
              {status?.scope_count ? `（${status.scope_count} 个顶层目录` : ''}
              {status?.total_size ? ` · ${formatBytes(status.total_size)}` : ''}
              {status?.scope_count ? '）' : ''}
            </span>
          )}
          {lastRun && (
            <span className="text-emerald-600 dark:text-emerald-400">
              · 本次耗时 {lastRun.duration_ms} ms
            </span>
          )}
        </div>
        <Button
          type="button"
          size="sm"
          variant="outline"
          disabled={!source.enabled || syncing || globalBusy}
          onClick={onSync}
          title={source.enabled ? '仅同步此云盘的目录结构，不影响其他云盘' : '请先启用此数据源'}
        >
          <RefreshCw className={cn('size-3.5', syncing && 'animate-spin')} />
          {syncing ? '同步中…' : '同步此云盘'}
        </Button>
      </div>
    </Card>
  );
}

export function SettingsView() {
  const d = useAppDispatch();
  const {
    settings,
    discovered,
    discovering,
    rebuilding,
    rebuildingSourceIds,
    saving,
    result,
    sourceResults,
  } = useAppSelector((s) => s.settings);
  const { scopes, perf, watcher, sseConnected, sourceStatuses, settingsSection } = useAppSelector(
    (s) => s.app,
  );
  const { data: teamsData, scanning: teamsScanning } = useAppSelector((s) => s.teams);
  const watches = useAppSelector((s) => s.watchlist.items);
  const teamsItems = useAppSelector((s) => s.teams.data?.items ?? EMPTY_MEETINGS);
  const [draft, set] = useState<AppSettings>();
  const [spTesting, setSpTesting] = useState(false);
  const [spTestResult, setSpTestResult] = useState<{ ok: boolean; message: string } | null>(null);
  const [showSpCred, setShowSpCred] = useState(false);
  const [llmTesting, setLlmTesting] = useState(false);
  const [llmTestResult, setLlmTestResult] = useState<{ ok: boolean; message: string } | null>(null);
  const [whTesting, setWhTesting] = useState(false);
  const [whTestResult, setWhTestResult] = useState<{ ok: boolean; message: string } | null>(null);
  const [autoStatus, setAutoStatus] = useState<AutomationStatus | null>(null);
  const [runningDigestNow, setRunningDigestNow] = useState(false);
  const [digestRunResult, setDigestRunResult] = useState<{ ok: boolean; message: string } | null>(
    null,
  );
  const [pickerTarget, setPickerTarget] = useState<PickerTarget | null>(null);

  const availableTags = useMemo(
    () =>
      collectTagSuggestions([
        ...watches,
        ...teamsItems.map((m) => ({ tags: m.tags ?? [] })),
      ]).map((s) => s.tag),
    [watches, teamsItems],
  );

  useEffect(() => {
    let active = true;
    void api
      .automationStatus()
      .then((res) => {
        if (active) setAutoStatus(res);
      })
      .catch(() => {
        /* Ignore when optional endpoint is unavailable in isolated tests. */
      });
    return () => {
      active = false;
    };
  }, []);

  const config = draft ?? settings;
  if (!config)
    return (
      <Empty>
        <Button onClick={() => d(fetchSettings())}>重新加载设置</Button>
      </Empty>
    );

  const { driveSources, llm, webhook } = config;
  const sharepoint: SharePointAuthConfig = config.sharepoint ?? {
    enabled: false,
    authMode: 'cookie',
    credential: '',
  };
  const teams: TeamsConfig = config.teams ?? {
    enabled: true,
    indexedDbPath: '',
  };
  const automation: AutomationConfig = {
    ...DEFAULT_AUTOMATION,
    ...config.automation,
    digestScheduleDays: config.automation?.digestScheduleDays ?? DEFAULT_AUTOMATION.digestScheduleDays,
    digestTags: config.automation?.digestTags ?? [],
  };
  const spSites = scopes.filter((s) => s.web_url && s.web_url.startsWith('https://'));
  const patch = (v: Partial<AppSettings>) => set({ ...config, ...v });
  const patchAutomation = (v: Partial<AutomationConfig>) =>
    patch({ automation: { ...automation, ...v } });

  async function testSharePoint() {
    setSpTesting(true);
    setSpTestResult(null);
    try {
      const res = await api.testSharePoint({
        siteUrl: spSites[0]?.web_url,
        sharepoint,
      });
      setSpTestResult({ ok: res.ok, message: res.message });
    } catch (e) {
      setSpTestResult({ ok: false, message: e instanceof Error ? e.message : String(e) });
    } finally {
      setSpTesting(false);
    }
  }

  async function testLlm() {
    setLlmTesting(true);
    setLlmTestResult(null);
    try {
      const res = await api.testLlm({ llm });
      setLlmTestResult({ ok: res.ok, message: res.message });
    } catch (e) {
      setLlmTestResult({ ok: false, message: e instanceof Error ? e.message : String(e) });
    } finally {
      setLlmTesting(false);
    }
  }

  async function testWebhook() {
    setWhTesting(true);
    setWhTestResult(null);
    try {
      const res = await api.testWebhook({ webhook });
      setWhTestResult({ ok: res.ok, message: res.message });
    } catch (e) {
      setWhTestResult({ ok: false, message: e instanceof Error ? e.message : String(e) });
    } finally {
      setWhTesting(false);
    }
  }

  async function runDigestNow() {
    if (draft) {
      const ok = await handleSave(config);
      if (!ok) return;
    }
    setRunningDigestNow(true);
    setDigestRunResult(null);
    try {
      const res = await api.runDigestNow();
      setDigestRunResult({ ok: res.ok, message: res.message });
      if (res.automation_status) setAutoStatus(res.automation_status);
      d(toast(res.ok ? `已推送定时简报：${res.title ?? '成功'}` : res.message));
    } catch (e) {
      const msg = e instanceof Error ? e.message : String(e);
      setDigestRunResult({ ok: false, message: msg });
      d(toast(msg));
    } finally {
      setRunningDigestNow(false);
    }
  }

  function toggleScheduleDay(day: number) {
    const next = automation.digestScheduleDays.includes(day)
      ? automation.digestScheduleDays.filter((v) => v !== day)
      : [...automation.digestScheduleDays, day].sort((a, b) => a - b);
    patchAutomation({ digestScheduleDays: next });
  }

  function toggleDigestTag(tag: string) {
    const next = automation.digestTags.includes(tag)
      ? automation.digestTags.filter((v) => v !== tag)
      : [...automation.digestTags, tag];
    patchAutomation({ digestTags: next });
  }

  function apply({
    id,
    label,
    adapter,
    mountRootPath,
    syncDbPath,
    dbfsPath,
  }: DiscoveredDriveSource) {
    const item = { id, label, adapter, mountRootPath, syncDbPath, dbfsPath, enabled: true };
    patch({
      driveSources: driveSources.some((s) => s.id === id)
        ? driveSources.map((s) => (s.id === id ? { ...s, ...item } : s))
        : [...driveSources, item],
    });
    d(toast('已应用至表单，保存后生效'));
  }

  async function discover() {
    const r = await d(discoverSources());
    if (discoverSources.fulfilled.match(r) && !r.payload.sources.length)
      d(toast('未探测到云盘，可手动添加数据源'));
  }

  async function handleSave(targetConfig = config) {
    if (!targetConfig) return false;
    for (const s of targetConfig.driveSources) {
      if (!s.label.trim()) {
        d(toast('请填写数据源名称'));
        return false;
      }
      if (s.enabled) {
        if (s.adapter === 'macos-onedrive-dbfs' && !s.dbfsPath?.trim()) {
          d(toast(`数据源「${s.label}」缺少 dbfs.db 路径`));
          return false;
        }
        if (s.adapter === 'sync-engine-only' && !s.syncDbPath?.trim()) {
          d(toast(`数据源「${s.label}」缺少 SyncEngineDatabase.db 路径`));
          return false;
        }
        if (s.adapter === 'generic-filesystem' && !s.mountRootPath?.trim()) {
          d(toast(`数据源「${s.label}」缺少本地根目录路径`));
          return false;
        }
      }
    }
    const r = await d(updateSettings(targetConfig));
    if (updateSettings.fulfilled.match(r)) {
      set(undefined);
      d(fetchRoots());
      d(resetFinder());
      d(toast('配置已保存'));
      return true;
    }
    return false;
  }

  async function rebuildAll() {
    if (draft) {
      const ok = await handleSave(config);
      if (!ok) return;
    }
    const r = await d(rebuildSnapshot());
    if (rebuildSnapshot.fulfilled.match(r)) {
      d(fetchRoots());
      d(resetFinder());
      d(toast(`全部云盘同步完成：共 ${formatCount(r.payload.total_nodes)} 项 · ${r.payload.duration_ms} ms`));
    }
  }

  async function syncSingleSource(source: DriveSourceConfig) {
    if (draft) {
      const ok = await handleSave(config);
      if (!ok) return;
    }
    const r = await d(rebuildSourceSnapshot(source.id));
    if (rebuildSourceSnapshot.fulfilled.match(r)) {
      d(fetchRoots());
      d(resetFinder());
      d(
        toast(
          `${source.label} 同步完成：收录 ${formatCount(r.payload.source_nodes)} 项 · ${r.payload.duration_ms} ms`,
        ),
      );
    }
  }

  const statusBySourceId = new Map(sourceStatuses.map((s) => [s.source_id, s]));
  const anySourceSyncing = rebuildingSourceIds.length > 0;
  const enabledDrivesCount = driveSources.filter((s) => s.enabled).length;
  const spReady = Boolean(sharepoint.enabled && sharepoint.credential.trim());
  const webhookReady = Boolean(webhook.enabled && webhook.url.trim());
  const llmReady = Boolean(llm.enabled && llm.baseUrl.trim() && llm.model.trim());

  const navItems: Array<{
    id: SettingsSection;
    label: string;
    desc: string;
    heading: string;
    headingDesc: string;
    icon: typeof HardDrive;
    badge?: string;
    badgeVariant?: 'success' | 'info' | 'purple' | 'secondary' | 'warning';
  }> = [
    {
      id: 'sources',
      label: '数据源',
      desc: 'OneDrive · SharePoint',
      heading: '数据源（OneDrive / SharePoint）',
      headingDesc: '配置本机 OneDrive 数据库独立同步与 SharePoint 云端历史版本对比凭证。',
      icon: HardDrive,
      badge: enabledDrivesCount ? `${enabledDrivesCount} 盘` : undefined,
      badgeVariant: spReady ? 'success' : 'secondary',
    },
    {
      id: 'teams',
      label: 'Teams 会议',
      desc: '本地 IndexedDB 缓存',
      heading: 'Teams 本地会议缓存',
      headingDesc: '自动解析本机新版 Teams 缓存中的录屏与逐字稿链接，无需注册企业应用。',
      icon: Video,
      badge: teamsData?.total ? `${teamsData.total}` : undefined,
      badgeVariant: teams.enabled ? 'info' : 'secondary',
    },
    {
      id: 'automation',
      label: '推送自动化',
      desc: '定时简报 · Webhook · AI',
      heading: '推送与自动化',
      headingDesc: '配置后台自动预 Diff、每日/每周定时简报推送、飞书/Teams Webhook 与 AI 摘要模型。',
      icon: Zap,
      badge: automation.digestScheduleEnabled
        ? automation.digestScheduleTime
        : webhookReady
          ? '已配'
          : undefined,
      badgeVariant: automation.digestScheduleEnabled ? 'success' : 'purple',
    },
    {
      id: 'general',
      label: '系统常规',
      desc: 'Diff 规则 · 运行诊断',
      heading: '系统常规与运行诊断',
      headingDesc: '管理静默告警默认阈值、热点与 Diff 大小上限，查看服务性能与本地库空间占用。',
      icon: SlidersHorizontal,
      badge: sseConnected && watcher?.online ? '在线' : '重连',
      badgeVariant: sseConnected && watcher?.online ? 'success' : 'warning',
    },
  ];
  const currentNav = navItems.find((n) => n.id === settingsSection) ?? navItems[0]!;

  return (
    <>
    <div className="mx-auto flex w-full max-w-6xl flex-col gap-5 px-5 pb-12 pt-4 lg:flex-row lg:items-start lg:gap-7 xl:px-8">
      <nav
        aria-label="设置分类导航"
        className="flex shrink-0 gap-1.5 overflow-x-auto border-b pb-3 lg:sticky lg:top-5 lg:w-56 lg:flex-col lg:overflow-visible lg:border-b-0 lg:pb-0"
      >
        <p className="mb-1 hidden px-2.5 text-[11px] font-medium text-muted-foreground lg:block">
          设置分类
        </p>
        {navItems.map((item) => {
          const Icon = item.icon;
          const active = settingsSection === item.id;
          return (
            <button
              key={item.id}
              type="button"
              aria-current={active ? 'page' : undefined}
              onClick={() => d(setSettingsSection(item.id))}
              className={cn(
                'flex shrink-0 items-center gap-2.5 rounded-lg border px-3 py-2 text-left transition-colors lg:w-full',
                active
                  ? 'border-border bg-card text-foreground shadow-xs'
                  : 'border-transparent text-muted-foreground hover:bg-accent/70 hover:text-foreground',
              )}
            >
              <Icon className={cn('size-4 shrink-0', active && 'text-blue-500')} />
              <div className="min-w-0 flex-1 leading-tight">
                <div className="flex items-center justify-between gap-2">
                  <span className="truncate text-[13px] font-medium">{item.label}</span>
                  {item.badge && (
                    <Badge
                      variant={item.badgeVariant ?? 'secondary'}
                      className="h-4.5 px-1.5 text-[10px]"
                    >
                      {item.badge}
                    </Badge>
                  )}
                </div>
                <p className="mt-0.5 hidden truncate text-[11px] font-normal text-muted-foreground lg:block">
                  {item.desc}
                </p>
              </div>
            </button>
          );
        })}
      </nav>

      <div className="min-w-0 flex-1 space-y-5">
        <div className="heading sticky top-0 z-10 border-b bg-background/95 py-3 backdrop-blur">
          <div className="min-w-0">
            <h2>{currentNav.heading}</h2>
            <p className="sub mt-0.5">{currentNav.headingDesc}</p>
          </div>
          <div className="line shrink-0">
            {draft && (
              <span className="text-xs font-medium text-amber-600 dark:text-amber-400">
                有未保存的更改
              </span>
            )}
            <Button
              type="button"
              disabled={saving || rebuilding || anySourceSyncing}
              onClick={() => void handleSave()}
            >
              {saving ? <LoaderCircle className="animate-spin" /> : <Save />}保存配置
            </Button>
          </div>
        </div>

        <div
          className={cn(
            'min-w-0 space-y-5',
            (saving || rebuilding) && 'pointer-events-none opacity-75',
          )}
        >
          {settingsSection === 'sources' && (
            <>
              <div className="space-y-4">
                <div className="heading">
                  <h3>OneDrive 与云盘路径</h3>
                  <div className="line">
                    <Button
                      type="button"
                      size="sm"
                      variant="outline"
                      disabled={discovering}
                      onClick={discover}
                    >
                      {discovering ? <LoaderCircle className="animate-spin" /> : <ScanSearch />}
                      自动探测本机云盘数据库
                    </Button>
                    <Button
                      type="button"
                      size="sm"
                      variant="outline"
                      disabled={rebuilding || anySourceSyncing || !driveSources.some((s) => s.enabled)}
                      onClick={() => void rebuildAll()}
                      title="按已启用配置重新全量同步所有云盘"
                    >
                      <RefreshCw className={cn('size-3.5', rebuilding && 'animate-spin')} />
                      全部重新同步
                    </Button>
                    <Button
                      type="button"
                      size="sm"
                      variant="outline"
                      onClick={() =>
                        patch({
                          driveSources: [
                            ...driveSources,
                            {
                              id: crypto.randomUUID(),
                              label: '新数据源',
                              adapter: 'generic-filesystem',
                              enabled: true,
                            },
                          ],
                        })
                      }
                    >
                      <Plus />
                      添加数据源
                    </Button>
                  </div>
                </div>
                {result && (
                  <p className="sub">
                    上次全量同步：{formatCount(result.total_nodes)} 项 · {result.scopes.length} 个顶层目录 ·{' '}
                    {result.duration_ms} ms
                  </p>
                )}
                {discovered.map((s) => (
                  <Card key={s.id} className="flex items-center justify-between gap-4 p-4">
                    <div className="min-w-0 space-y-1 break-all">
                      <div className="line">
                        <b>{s.label}</b>
                        <Badge variant={s.status === 'ready' ? 'success' : 'warning'}>{s.status}</Badge>
                      </div>
                      {[s.dbfsPath, s.syncDbPath, s.mountRootPath].map(
                        (v, i) =>
                          v && (
                            <p className="sub" key={i}>
                              {v}
                            </p>
                          ),
                      )}
                      <p className="sub">
                        {s.notes} {s.detectedRootFolders.join('、')}
                      </p>
                    </div>
                    <Button type="button" variant="outline" size="sm" onClick={() => apply(s)}>
                      应用此配置
                    </Button>
                  </Card>
                ))}
                {driveSources.map((s) => (
                  <Source
                    key={s.id}
                    source={s}
                    status={statusBySourceId.get(s.id)}
                    syncing={rebuilding || rebuildingSourceIds.includes(s.id)}
                    lastRun={sourceResults[s.id]}
                    globalBusy={saving || rebuilding}
                    patch={(v) =>
                      patch({ driveSources: driveSources.map((c) => (c.id === s.id ? { ...s, ...v } : c)) })
                    }
                    remove={() => patch({ driveSources: driveSources.filter((c) => c.id !== s.id) })}
                    openPicker={setPickerTarget}
                    onSync={() => void syncSingleSource(s)}
                  />
                ))}
              </div>

              <Card className="space-y-4 p-5">
                <div className="heading">
                  <h3 className="line">
                    <Cloud className="size-4 text-sky-500" />
                    SharePoint 云端历史版本
                  </h3>
                  <Badge variant={spReady ? 'success' : 'secondary'}>
                    {spReady ? '已启用' : '未配置'}
                  </Badge>
                </div>
                <Toggle
                  label="启用 SharePoint 官方历史版本对比（任意文件直接对比 v(N-1) vs v(N)）"
                  checked={sharepoint.enabled}
                  onChange={(enabled) => patch({ sharepoint: { ...sharepoint, enabled } })}
                />
                <div className="space-y-1.5 rounded-lg border bg-muted/30 p-3.5 text-xs text-muted-foreground">
                  <p className="font-medium text-foreground">
                    免注册企业应用配置步骤（凭证仅存本地数据库，且严格只发往官方 *.sharepoint.com）：
                  </p>
                  <ol className="list-decimal space-y-1 pl-4 leading-relaxed">
                    <li>
                      在浏览器打开并确认已登录公司 SharePoint 站点
                      {spSites.length > 0 && (
                        <span className="ml-1 inline-flex flex-wrap gap-2">
                          {spSites.map((s) => (
                            <a
                              key={s.scope_key}
                              href={s.web_url}
                              target="_blank"
                              rel="noreferrer"
                              className="inline-flex items-center gap-0.5 text-primary underline underline-offset-2"
                            >
                              {s.display_name}
                              <ExternalLink className="size-3" />
                            </a>
                          ))}
                        </span>
                      )}
                    </li>
                    <li>
                      可使用 <b>Cookie-Editor</b> 等浏览器插件直接导出 JSON 数组，或按{' '}
                      <code>⌥⌘I</code>（F12）→ <b>Network</b> 复制 <code>sharepoint.com</code> 请求头里的{' '}
                      <code>Cookie</code>（含 <code>FedAuth</code> 与 <code>rtFa</code>）
                    </li>
                    <li>粘贴到下方并点击「测试连接」，显示你的姓名与站点名称后保存即可。</li>
                  </ol>
                </div>
                <div className="flex flex-wrap items-center gap-3">
                  <Choice
                    label="鉴权方式"
                    width="w-60"
                    value={sharepoint.authMode}
                    options={[
                      ['cookie', '浏览器会话 Cookie（推荐 · 免审批）'],
                      ['bearer', 'OAuth Bearer Access Token'],
                    ]}
                    onChange={(v) =>
                      patch({
                        sharepoint: { ...sharepoint, authMode: v as SharePointAuthConfig['authMode'] },
                      })
                    }
                  />
                  <Button
                    type="button"
                    size="sm"
                    variant="outline"
                    className="shrink-0"
                    disabled={spTesting || !sharepoint.credential.trim()}
                    onClick={() => void testSharePoint()}
                  >
                    {spTesting ? (
                      <LoaderCircle className="size-3.5 animate-spin" />
                    ) : (
                      <Cloud className="size-3.5" />
                    )}
                    测试连接
                  </Button>
                  <Button
                    type="button"
                    size="sm"
                    variant="ghost"
                    className="shrink-0"
                    onClick={() => setShowSpCred((v) => !v)}
                  >
                    {showSpCred ? <EyeOff className="size-3.5" /> : <Eye className="size-3.5" />}
                    {showSpCred ? '隐藏凭证' : '明文查看'}
                  </Button>
                </div>
                <label className="block space-y-1.5 text-xs">
                  <span>
                    {sharepoint.authMode === 'bearer'
                      ? 'OAuth Bearer Access Token'
                      : 'SharePoint Cookie（支持直接粘贴 Cookie-Editor 导出的 JSON 数组，或 FedAuth=...; rtFa=...）'}
                  </span>
                  {showSpCred ? (
                    <Textarea
                      rows={3}
                      className="font-mono text-xs"
                      placeholder={
                        sharepoint.authMode === 'bearer'
                          ? 'eyJ0eXAiOiJKV1QiLCJhbGciOi...'
                          : 'FedAuth=...; rtFa=...'
                      }
                      value={sharepoint.credential}
                      onChange={(e) =>
                        patch({ sharepoint: { ...sharepoint, credential: e.target.value } })
                      }
                    />
                  ) : (
                    <Input
                      type="text"
                      autoComplete="off"
                      autoCorrect="off"
                      autoCapitalize="off"
                      spellCheck={false}
                      data-lpignore="true"
                      data-1p-ignore="true"
                      data-bwignore="true"
                      className="secret-mask font-mono text-xs"
                      placeholder={
                        sharepoint.authMode === 'bearer'
                          ? '粘贴 Bearer Access Token...'
                          : '粘贴浏览器 Request Headers 中的 Cookie...'
                      }
                      value={sharepoint.credential}
                      onChange={(e) =>
                        patch({ sharepoint: { ...sharepoint, credential: e.target.value } })
                      }
                    />
                  )}
                </label>
                <TestResultBanner result={spTestResult} />
              </Card>
            </>
          )}

          {settingsSection === 'teams' && (
            <Card className="space-y-4 p-5">
              <div className="heading">
                <h3 className="line">
                  <Video className="size-4 text-blue-500" />
                  Teams 本地会议缓存（IndexedDB）
                </h3>
                <Badge variant={teams.enabled ? 'success' : 'secondary'}>
                  {teamsData?.total ? `已索引 ${teamsData.total} 场会议` : teams.enabled ? '自动探测' : '已禁用'}
                </Badge>
              </div>
              <Toggle
                label="启用本地 Microsoft Teams 会议记录与逐字稿解读"
                checked={teams.enabled}
                onChange={(enabled) => patch({ teams: { ...teams, enabled } })}
              />
              <PathField
                label="Teams IndexedDB 路径（留空自动探测 macOS / Windows 新版 Teams 缓存）"
                placeholder={
                  teamsData?.detected_path ||
                  '~/Library/Containers/com.microsoft.teams2/.../https_teams.microsoft.com_0.indexeddb.leveldb'
                }
                value={teams.indexedDbPath}
                onChange={(indexedDbPath) => patch({ teams: { ...teams, indexedDbPath } })}
                onBrowse={() =>
                  setPickerTarget({
                    mode: 'dir',
                    title: '选择 Teams IndexedDB 目录（*.indexeddb.leveldb）',
                    initialPath: teams.indexedDbPath || teamsData?.detected_path || undefined,
                    onSelect: (indexedDbPath) => patch({ teams: { ...teams, indexedDbPath } }),
                  })
                }
              />
              {teamsData?.detected_path && !teams.indexedDbPath && (
                <p className="sub break-all">已自动探测：{teamsData.detected_path}</p>
              )}
              {teamsData && (
                <div className="grid grid-cols-2 gap-3 rounded-lg border bg-muted/25 p-3.5 text-xs sm:grid-cols-4">
                  <div>
                    <p className="sub">已索引会议</p>
                    <b className="mt-1 block">{formatCount(teamsData.stats.total)}</b>
                  </div>
                  <div>
                    <p className="sub">有 Transcript</p>
                    <b className="mt-1 block">{formatCount(teamsData.stats.available_transcripts)}</b>
                  </div>
                  <div>
                    <p className="sub">已本地解读</p>
                    <b className="mt-1 block">{formatCount(teamsData.stats.local_interpreted)}</b>
                  </div>
                  <div>
                    <p className="sub">上次扫描</p>
                    <b className="mt-1 block">
                      {teamsData.last_scanned_at ? formatTimeShort(teamsData.last_scanned_at) : '尚未扫描'}
                    </b>
                  </div>
                </div>
              )}
              <div className="line">
                <Button
                  type="button"
                  size="sm"
                  variant="outline"
                  disabled={teamsScanning}
                  onClick={async () => {
                    const res = await d(scanTeamsMeetings(teams.indexedDbPath || undefined));
                    if (scanTeamsMeetings.fulfilled.match(res)) {
                      d(toast(`Teams 扫描完成：共 ${res.payload.total} 场会议`));
                    }
                  }}
                >
                  {teamsScanning ? (
                    <LoaderCircle className="size-3.5 animate-spin" />
                  ) : (
                    <RefreshCw className="size-3.5" />
                  )}
                  立即扫描 Teams 会议
                </Button>
                <span className="sub">后台每 30 秒自动检测本地 Teams 缓存变化并增量刷新。</span>
              </div>
            </Card>
          )}

          {settingsSection === 'automation' && (
            <>
              <Card className="space-y-5 p-5">
                <div className="heading">
                  <h3 className="line">
                    <Zap className="size-4 text-amber-500" />
                    自动化智能与定时推送
                  </h3>
                  <div className="line">
                    {automation.autoPreDiffEnabled && <Badge variant="purple">后台自动预 Diff</Badge>}
                    <Badge variant={automation.digestScheduleEnabled ? 'success' : 'secondary'}>
                      {automation.digestScheduleEnabled
                        ? `定时 ${automation.digestScheduleTime}`
                        : '定时未开启'}
                    </Badge>
                  </div>
                </div>

                <div className="space-y-3 rounded-lg border bg-muted/20 p-4">
                  <div className="flex flex-wrap items-center justify-between gap-2">
                    <span className="text-xs font-semibold">关注目录变动 · 后台自动预 Diff</span>
                    {autoStatus && (
                      <span className="text-[11px] text-muted-foreground">
                        队列 {autoStatus.auto_diff_queue_size} · 已完成 {autoStatus.auto_diff_completed}
                        {autoStatus.auto_diff_failed > 0 ? ` · 跳过/失败 ${autoStatus.auto_diff_failed}` : ''}
                      </span>
                    )}
                  </div>
                  <Toggle
                    label="关注目录有新变动时，后台自动计算 Diff 并在通知与更新流中直出 1 句话结论"
                    checked={automation.autoPreDiffEnabled}
                    onChange={(autoPreDiffEnabled) => patchAutomation({ autoPreDiffEnabled })}
                  />
                  <div className="flex flex-wrap items-center gap-4 text-xs">
                    <label className="flex items-center gap-2">
                      <span className="text-muted-foreground">自动预 Diff 文件上限</span>
                      <Input
                        className="h-8 w-20"
                        type="number"
                        min="1"
                        max="50"
                        value={automation.autoPreDiffMaxMb || ''}
                        onChange={(e) =>
                          patchAutomation({ autoPreDiffMaxMb: Math.max(1, Number(e.target.value) || 10) })
                        }
                      />
                      <span className="text-muted-foreground">MB</span>
                    </label>
                    <span className="text-[11px] text-muted-foreground">
                      优先走 SharePoint 内存拉取（零本地下载），配合下方已启用的 LLM 直接输出业务结论。
                    </span>
                  </div>
                  <Toggle
                    label="预 Diff 产出结论后，立即推送单条变动速报到 Webhook（飞书 / Teams）"
                    checked={automation.instantWebhookAlert}
                    onChange={(instantWebhookAlert) => patchAutomation({ instantWebhookAlert })}
                  />
                  {automation.instantWebhookAlert && !webhookReady && (
                    <p className="text-[11px] text-amber-700 dark:text-amber-300">
                      提示：需先在下方启用并填写 Webhook URL 才会实际发出实时速报。
                    </p>
                  )}
                </div>

                <div className="space-y-3.5 rounded-lg border bg-muted/20 p-4">
                  <div className="flex flex-wrap items-center justify-between gap-2">
                    <span className="flex items-center gap-1.5 text-xs font-semibold">
                      <Clock className="size-3.5 text-blue-500" />
                      每日 / 每周定时简报自动推送（覆盖文档变动 + Teams 会议结论）
                    </span>
                    {autoStatus?.last_digest_run_at && (
                      <span
                        className={cn(
                          'text-[11px]',
                          autoStatus.last_digest_ok
                            ? 'text-emerald-600 dark:text-emerald-400'
                            : 'text-amber-700 dark:text-amber-300',
                        )}
                      >
                        上次推送 {formatTimeShort(autoStatus.last_digest_run_at)} ·{' '}
                        {autoStatus.last_digest_message || (autoStatus.last_digest_ok ? '成功' : '失败')}
                      </span>
                    )}
                  </div>
                  <Toggle
                    label="开启定时自动汇总并推送到 Webhook（每天自动喂到飞书 / Teams）"
                    checked={automation.digestScheduleEnabled}
                    onChange={(digestScheduleEnabled) => patchAutomation({ digestScheduleEnabled })}
                  />
                  <div className="flex flex-wrap items-center gap-4 text-xs">
                    <label className="flex items-center gap-2">
                      <span className="text-muted-foreground">推送时间</span>
                      <Input
                        type="time"
                        className="h-8 w-32"
                        value={automation.digestScheduleTime}
                        onChange={(e) => patchAutomation({ digestScheduleTime: e.target.value })}
                      />
                    </label>
                    <div className="flex items-center gap-2">
                      <span className="text-muted-foreground">统计窗口</span>
                      <Segments
                        value={String(automation.digestWindowDays)}
                        options={[
                          ['1', '近 1 天（日报）'],
                          ['7', '近 7 天（周报）'],
                        ]}
                        onChange={(v) => patchAutomation({ digestWindowDays: v === '7' ? 7 : 1 })}
                      />
                    </div>
                  </div>
                  <div className="space-y-1.5 text-xs">
                    <span className="text-muted-foreground">推送工作日</span>
                    <div className="flex flex-wrap gap-1.5">
                      {WEEKDAY_OPTIONS.map(([day, label]) => {
                        const active = automation.digestScheduleDays.includes(day);
                        return (
                          <button
                            key={day}
                            type="button"
                            aria-pressed={active}
                            onClick={() => toggleScheduleDay(day)}
                            className={cn(
                              'rounded-md border px-2.5 py-1 text-xs font-medium transition-colors',
                              active
                                ? 'border-primary/40 bg-primary/12 text-primary'
                                : 'border-border bg-background text-muted-foreground hover:bg-accent',
                            )}
                          >
                            {label}
                          </button>
                        );
                      })}
                    </div>
                  </div>
                  {availableTags.length > 0 && (
                    <div className="space-y-1.5 text-xs">
                      <span className="text-muted-foreground">
                        推送范围 Tag（不选则涵盖全部已关注目录与会议 Tag）
                      </span>
                      <div className="flex flex-wrap gap-1.5">
                        {availableTags.map((tag) => {
                          const active = automation.digestTags.includes(tag);
                          return (
                            <button
                              key={tag}
                              type="button"
                              aria-pressed={active}
                              onClick={() => toggleDigestTag(tag)}
                              className={cn(
                                'inline-flex items-center gap-1 rounded-full border px-2.5 py-0.5 text-xs transition-colors',
                                active
                                  ? 'border-primary/40 bg-primary/12 font-medium text-primary'
                                  : 'border-border bg-background text-muted-foreground hover:bg-accent',
                              )}
                            >
                              {active && <Check className="size-3" />}
                              {tag}
                            </button>
                          );
                        })}
                      </div>
                    </div>
                  )}
                  <div className="flex flex-wrap items-center gap-2 pt-1">
                    <Button
                      type="button"
                      size="sm"
                      variant="outline"
                      disabled={runningDigestNow || !webhookReady}
                      onClick={() => void runDigestNow()}
                    >
                      {runningDigestNow ? (
                        <LoaderCircle className="size-3.5 animate-spin" />
                      ) : (
                        <Play className="size-3.5" />
                      )}
                      {runningDigestNow ? '正在汇总并推送…' : '立即试跑定时推送'}
                    </Button>
                    {!webhookReady && (
                      <span className="text-[11px] text-muted-foreground">
                        先在下方配置并启用 Webhook 即可一键试跑
                      </span>
                    )}
                  </div>
                  <TestResultBanner result={digestRunResult} />
                </div>
              </Card>

              <Card className="space-y-4 p-5">
                <div className="heading">
                  <h3 className="line">
                    <Send className="size-4 text-blue-500" />
                    简报推送 Webhook
                  </h3>
                  <Badge variant={webhookReady ? 'success' : 'secondary'}>
                    {webhookReady ? '已启用' : '未配置'}
                  </Badge>
                </div>
                <Toggle
                  label="启用简报 Webhook 推送"
                  checked={webhook.enabled}
                  onChange={(enabled) => patch({ webhook: { ...webhook, enabled } })}
                />
                <div className="flex flex-wrap items-center gap-3">
                  <Choice
                    label="Webhook 服务"
                    value={webhook.provider}
                    options={[
                      ['feishu', '飞书'],
                      ['teams', 'Teams'],
                      ['generic', '通用 Webhook'],
                    ]}
                    onChange={(v) =>
                      patch({ webhook: { ...webhook, provider: v as typeof webhook.provider } })
                    }
                  />
                  <Button
                    type="button"
                    size="sm"
                    variant="outline"
                    disabled={whTesting || !webhook.url.trim()}
                    onClick={() => void testWebhook()}
                  >
                    {whTesting ? (
                      <LoaderCircle className="size-3.5 animate-spin" />
                    ) : (
                      <Send className="size-3.5" />
                    )}
                    发送测试消息
                  </Button>
                </div>
                <Field
                  label="Webhook URL"
                  secret
                  placeholder="https://open.feishu.cn/open-apis/bot/v2/hook/..."
                  value={webhook.url}
                  required={webhook.enabled}
                  onChange={(url) => patch({ webhook: { ...webhook, url } })}
                />
                <TestResultBanner result={whTestResult} />
              </Card>

              <Card className="space-y-4 p-5">
                <div className="heading">
                  <h3 className="line">
                    <Sparkles className="size-4 text-violet-500" />
                    AI 智能摘要（OpenAI 兼容模型）
                  </h3>
                  <Badge variant={llmReady ? 'success' : 'secondary'}>
                    {llmReady ? '已启用' : '规则引擎'}
                  </Badge>
                </div>
                <Toggle
                  label="启用 OpenAI 兼容模型生成三点变更结论与会议纪要"
                  checked={llm.enabled}
                  onChange={(enabled) => patch({ llm: { ...llm, enabled } })}
                />
                <p className="sub">未启用时自动使用本地规则引擎；启用后会将差异片段发送到下方模型服务。</p>
                <div className="grid grid-cols-1 gap-4 md:grid-cols-3">
                  {llmFields.map((f) => (
                    <Field
                      key={f.key}
                      label={f.label}
                      placeholder={f.placeholder}
                      value={llm[f.key]}
                      required={llm.enabled && f.key !== 'apiKey'}
                      type={f.type === 'password' ? 'text' : f.type}
                      secret={f.type === 'password'}
                      onChange={(v) => patch({ llm: { ...llm, [f.key]: v } })}
                    />
                  ))}
                </div>
                <div className="line">
                  <Button
                    type="button"
                    size="sm"
                    variant="outline"
                    disabled={llmTesting || !llm.baseUrl.trim() || !llm.model.trim()}
                    onClick={() => void testLlm()}
                  >
                    {llmTesting ? (
                      <LoaderCircle className="size-3.5 animate-spin" />
                    ) : (
                      <Sparkles className="size-3.5" />
                    )}
                    测试模型连接
                  </Button>
                </div>
                <TestResultBanner result={llmTestResult} />
              </Card>
            </>
          )}

          {settingsSection === 'general' && (
            <>
              <Card className="space-y-4 p-5">
                <h3>分析与内容 Diff 规则</h3>
                <div className="grid grid-cols-1 gap-4 sm:grid-cols-2 lg:grid-cols-4">
                  {numbers.map(([k, t]) => (
                    <label className="text-xs" key={k}>
                      {t}
                      <Input
                        className="mt-2"
                        type="number"
                        required
                        min="1"
                        value={config[k] || ''}
                        onChange={(e) => patch({ [k]: Number(e.target.value) })}
                      />
                    </label>
                  ))}
                </div>
                <Toggle
                  label="阅读云端文件后自动释放本地空间（阅后即焚）"
                  checked={config.autoEvictAfterDiff}
                  onChange={(autoEvictAfterDiff) => patch({ autoEvictAfterDiff })}
                />
              </Card>

              <Card className="space-y-4 p-5">
                <div className="heading">
                  <h3 className="line">
                    <Activity className="size-4 text-emerald-500" />
                    系统运行状态与诊断
                  </h3>
                  <Badge variant={sseConnected && watcher?.online ? 'success' : 'warning'}>
                    {sseConnected && watcher?.online ? '实时同步中' : '同步连接中'}
                  </Badge>
                </div>
                {perf && (
                  <div className="space-y-3">
                    <div className="grid grid-cols-2 gap-3 rounded-lg border bg-muted/25 p-3.5 text-xs sm:grid-cols-3 lg:grid-cols-6">
                      <div>
                        <p className="sub">查询 P50 / P95</p>
                        <b className="mt-1 block">
                          {perf.query_p50_ms.toFixed(1)} / {perf.query_p95_ms.toFixed(1)} ms
                        </b>
                      </div>
                      <div>
                        <p className="sub">索引节点</p>
                        <b className="mt-1 block">{formatCount(perf.indexed_nodes)}</b>
                      </div>
                      <div>
                        <p className="sub">本地 DB 占用</p>
                        <b className="mt-1 block">
                          {perf.storage ? `${perf.storage.total_db_mb.toFixed(1)} MB` : '—'}
                        </b>
                      </div>
                      <div>
                        <p className="sub">内存占用 (RSS)</p>
                        <b className="mt-1 block">{perf.rss_mb.toFixed(1)} MB</b>
                      </div>
                      <div>
                        <p className="sub">运行时长</p>
                        <b className="mt-1 block">
                          {Math.floor(perf.uptime_sec / 3600)}h {Math.floor(perf.uptime_sec / 60) % 60}m
                        </b>
                      </div>
                      <div>
                        <p className="sub">SSE 客户端</p>
                        <b className="mt-1 block">{perf.sse_clients}</b>
                      </div>
                    </div>
                    {perf.storage && (
                      <p className="sub">
                        目录索引库 {perf.storage.meta_db_mb.toFixed(1)} MB · 状态与缓存库{' '}
                        {perf.storage.state_db_mb.toFixed(1)} MB（事件流水{' '}
                        {formatCount(perf.storage.update_events_rows)} 条、Diff 缓存{' '}
                        {formatCount(perf.storage.diff_cache_rows)} 份、Teams 会议{' '}
                        {formatCount(perf.storage.teams_meetings_rows)} 场）。后台每 6 小时自动修剪超过
                        90 天 / 5 万条的历史流水与超过 200 份的 Diff 缓存，防止本地库无限增长。
                      </p>
                    )}
                  </div>
                )}
                <div className="heading">
                  <p className="sub">
                    发送一条模拟变动提醒，测试右上角弹窗与未读红点是否正常。
                  </p>
                  <TestPush label="测试通知" />
                </div>
              </Card>
            </>
          )}
        </div>
      </div>
    </div>
    {pickerTarget && (
      <PathPickerDialog
        open
        onOpenChange={(open) => {
          if (!open) setPickerTarget(null);
        }}
        mode={pickerTarget.mode}
        title={pickerTarget.title}
        description={pickerTarget.description}
        initialPath={pickerTarget.initialPath}
        exts={pickerTarget.exts}
        onSelect={pickerTarget.onSelect}
      />
    )}
    </>
  );
}
