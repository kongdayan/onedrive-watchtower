import { useCallback, useEffect, useMemo, useState, type ReactNode } from 'react';
import {
  Activity,
  AlertCircle,
  Check,
  CheckCircle2,
  ChevronDown,
  ChevronRight,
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
import {
  fetchRoots,
  setSettingsSection,
  setSharePointStatus,
  toast,
  type SettingsSection,
} from '@/store/appSlice';
import { resetFinder } from '@/store/finderSlice';
import { Choice, Empty, Segments, TestPush } from '@/components/Common';
import { PathPickerDialog } from '@/components/PathPickerDialog';
import { collectTagSuggestions } from '@/lib/tags';
import { Button } from '@/components/ui/button';
import { Badge } from '@/components/ui/badge';
import { Input, Textarea } from '@/components/ui/input';
import { Switch } from '@/components/ui/switch';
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
  ['defaultSilentDays', '默认静默天数'],
  ['hotspotWindowHours', '热点时间窗（小时）'],
  ['hotspotMinEdits', '热点编辑阈值'],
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

function SectionHeader({
  icon,
  title,
  description,
  actions,
}: {
  icon?: ReactNode;
  title: string;
  description?: string;
  actions?: ReactNode;
}) {
  return (
    <div className="mb-2 flex flex-wrap items-center justify-between gap-2">
      <div className="min-w-0">
        <h3 className="flex items-center gap-1.5 text-[13px] font-semibold text-foreground">
          {icon}
          <span>{title}</span>
        </h3>
        {description && <p className="mt-0.5 text-xs text-muted-foreground">{description}</p>}
      </div>
      {actions && <div className="flex flex-wrap items-center gap-1.5">{actions}</div>}
    </div>
  );
}

function SettingRow({
  title,
  description,
  control,
  className,
}: {
  title: ReactNode;
  description?: ReactNode;
  control: ReactNode;
  className?: string;
}) {
  return (
    <div className={cn('flex flex-wrap items-center justify-between gap-3 px-4 py-3', className)}>
      <div className="min-w-0 flex-1">
        <div className="flex flex-wrap items-center gap-2 text-[13px] font-medium text-foreground">
          {title}
        </div>
        {description && (
          <p className="mt-0.5 text-xs leading-relaxed text-muted-foreground">{description}</p>
        )}
      </div>
      <div className="flex shrink-0 items-center gap-2">{control}</div>
    </div>
  );
}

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
    <label className="block min-w-0 text-xs text-muted-foreground">
      <span className="font-medium text-foreground/85">{label}</span>
      <Input
        className={cn('mt-1 text-foreground', secret && 'secret-mask font-mono')}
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
      className={cn(
        'flex items-center gap-2 rounded-md border px-3 py-2 text-xs',
        result.ok
          ? 'border-emerald-500/30 bg-emerald-500/10 text-emerald-700 dark:text-emerald-300'
          : 'border-red-500/30 bg-red-500/10 text-red-700 dark:text-red-300',
      )}
    >
      {result.ok ? (
        <CheckCircle2 className="size-3.5 shrink-0" />
      ) : (
        <AlertCircle className="size-3.5 shrink-0" />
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
    <label className="block min-w-0 text-xs text-muted-foreground">
      <span className="font-medium text-foreground/85">{label}</span>
      <div className="mt-1 flex items-center gap-1.5">
        <Input
          className="min-w-0 flex-1 font-mono text-xs text-foreground"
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
          className="h-8 shrink-0 px-2.5 text-xs"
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
    <div className="space-y-2 border-t pt-3">
      <div className="flex flex-wrap items-center justify-between gap-2">
        <div className="flex flex-wrap items-center gap-2 text-xs">
          <span className="font-medium text-foreground">同步范围（顶层文件夹）</span>
          <span className="text-muted-foreground">
            {selected.length === 0 ? '全部顶层目录' : `已选 ${selected.length} 个`}
          </span>
          {estimate !== undefined && estimate > 0 && (
            <span className="rounded bg-muted px-1.5 py-0.5 text-[11px] text-muted-foreground">
              约 {formatCount(estimate)} 项
            </span>
          )}
        </div>
        <div className="flex items-center gap-1">
          <Button
            type="button"
            size="xs"
            variant="ghost"
            className="text-muted-foreground"
            disabled={loading || !hasAnyPath}
            onClick={() => void inspectNow()}
          >
            <RefreshCw className={cn('size-3', loading && 'animate-spin')} />
            读取目录
          </Button>
          <Button
            type="button"
            size="xs"
            variant="ghost"
            className="text-muted-foreground"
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
            'inline-flex items-center gap-1 rounded-md border px-2 py-0.5 text-xs font-medium transition-colors',
            selected.length === 0
              ? 'border-primary bg-primary text-primary-foreground'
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
                'inline-flex items-center gap-1 rounded-md border px-2 py-0.5 text-xs transition-colors',
                checked
                  ? 'border-blue-500/45 bg-blue-500/12 font-medium text-blue-700 dark:text-blue-300'
                  : 'border-border bg-background text-foreground/85 hover:bg-accent',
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
            className="inline-flex items-center gap-1 rounded-md border border-blue-500/45 bg-blue-500/12 py-0.5 pl-2 pr-1 text-xs font-medium text-blue-700 dark:text-blue-300"
          >
            <Folder className="size-3 text-blue-500" />
            <span>{folder}</span>
            <button
              type="button"
              aria-label={`移除 ${folder}`}
              className="rounded p-0.5 hover:bg-blue-500/20"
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
              ? '暂未读取到顶层子目录；留空即索引全部目录，或点击「手动添加」指定名称。'
              : '请先指定 OneDrive 数据库或本地目录，即可直接勾选顶层文件夹。')}
        </p>
      )}

      {showCustom && (
        <div className="flex items-center gap-1.5 pt-1">
          <Input
            className="h-7 max-w-xs text-xs"
            placeholder="输入顶层文件夹名称后回车"
            value={customInput}
            onChange={(e) => setCustomInput(e.target.value)}
            onKeyDown={(e) => {
              if (e.key === 'Enter') {
                e.preventDefault();
                addCustomFolder();
              }
            }}
          />
          <Button type="button" size="sm" variant="outline" onClick={addCustomFolder}>
            添加
          </Button>
        </div>
      )}
    </div>
  );
}

function DriveSourceRow({
  source,
  status,
  syncing,
  expanded,
  onToggleExpand,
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
  expanded: boolean;
  onToggleExpand: () => void;
  lastRun?: { duration_ms: number; source_nodes: number; synced_at: number };
  globalBusy: boolean;
  patch: (v: Partial<DriveSourceConfig>) => void;
  remove: () => void;
  openPicker: (target: PickerTarget) => void;
  onSync: () => void;
}) {
  const showDbfs = source.adapter === 'macos-onedrive-dbfs';
  const showSyncDb =
    source.adapter === 'macos-onedrive-dbfs' || source.adapter === 'sync-engine-only';
  const lastSyncedAt = lastRun?.synced_at ?? status?.last_synced_at ?? null;
  const indexedNodes = lastRun?.source_nodes ?? status?.indexed_nodes ?? 0;
  const selectedFolders = source.includeRootFolders ?? [];

  let statusVariant: 'success' | 'warning' | 'destructive' | 'secondary' = 'secondary';
  let statusLabel = '已停用';
  let dotClass = 'bg-muted-foreground/40';
  if (syncing) {
    statusVariant = 'warning';
    statusLabel = '同步中…';
    dotClass = 'bg-amber-500 animate-pulse';
  } else if (!source.enabled) {
    statusVariant = 'secondary';
    statusLabel = '已停用';
    dotClass = 'bg-muted-foreground/35';
  } else if (status?.last_error) {
    statusVariant = 'destructive';
    statusLabel = '同步异常';
    dotClass = 'bg-red-500';
  } else if (status?.online && indexedNodes > 0) {
    statusVariant = 'success';
    statusLabel = '实时同步中';
    dotClass = 'bg-emerald-500';
  } else if (indexedNodes > 0) {
    statusVariant = 'secondary';
    statusLabel = '待连接';
    dotClass = 'bg-amber-500';
  } else {
    statusVariant = 'warning';
    statusLabel = '未同步';
    dotClass = 'bg-amber-500';
  }

  return (
    <div>
      {/* Compact single-row summary */}
      <div className="flex flex-wrap items-center gap-3 px-4 py-3">
        <button
          type="button"
          onClick={onToggleExpand}
          aria-expanded={expanded}
          className="flex min-w-0 flex-1 items-center gap-2.5 text-left"
        >
          {expanded ? (
            <ChevronDown className="size-3.5 shrink-0 text-muted-foreground" />
          ) : (
            <ChevronRight className="size-3.5 shrink-0 text-muted-foreground" />
          )}
          <span className={cn('size-2 shrink-0 rounded-full', dotClass)} />
          <div className="min-w-0 flex-1">
            <div className="flex flex-wrap items-center gap-2">
              <span className="truncate text-[13px] font-medium text-foreground">
                {source.label || '未命名数据源'}
              </span>
              <Badge
                variant={statusVariant}
                className="h-5 px-1.5 text-[10px]"
                title={status?.last_error || undefined}
              >
                {statusLabel}
              </Badge>
              {lastRun && (
                <span className="text-[11px] text-emerald-600 dark:text-emerald-400">
                  本次 {lastRun.duration_ms} ms
                </span>
              )}
            </div>
            <p className="mt-0.5 truncate text-xs text-muted-foreground">
              {indexedNodes > 0 ? `${formatCount(indexedNodes)} 项` : '尚未索引'}
              {status?.total_size ? ` · ${formatBytes(status.total_size)}` : ''}
              {' · '}
              {selectedFolders.length > 0
                ? `限定 ${selectedFolders.length} 个目录（${selectedFolders.slice(0, 2).join('、')}${selectedFolders.length > 2 ? '…' : ''}）`
                : '全部顶层目录'}
              {lastSyncedAt ? ` · 最近同步 ${formatTimeShort(lastSyncedAt)}` : ''}
            </p>
          </div>
        </button>

        <div className="flex shrink-0 items-center gap-2">
          <Button
            type="button"
            size="sm"
            variant="outline"
            disabled={!source.enabled || syncing || globalBusy}
            onClick={onSync}
            title={source.enabled ? '仅同步此云盘的目录结构，不影响其他云盘' : '请先启用此数据源'}
          >
            <RefreshCw className={cn('size-3', syncing && 'animate-spin')} />
            {syncing ? '同步中' : '同步此云盘'}
          </Button>
          <Button
            type="button"
            size="sm"
            variant="ghost"
            onClick={onToggleExpand}
            className="text-muted-foreground"
          >
            {expanded ? '收起' : '配置'}
          </Button>
          <Switch
            aria-label={`启用 ${source.label}`}
            checked={source.enabled}
            onCheckedChange={(enabled) => patch({ enabled })}
          />
          <Button
            type="button"
            size="icon"
            aria-label="移除数据源"
            variant="ghost"
            className="text-muted-foreground hover:text-destructive"
            onClick={remove}
          >
            <Trash2 />
          </Button>
        </div>
      </div>

      {/* Expandable detailed configuration drawer */}
      {expanded && (
        <div className="space-y-3 border-t bg-muted/20 px-4 py-3.5 pl-9">
          <div className="grid grid-cols-1 gap-3 md:grid-cols-2">
            <Field
              label="数据源名称"
              required
              value={source.label}
              onChange={(label) => patch({ label })}
            />
            <div className="min-w-0 text-xs text-muted-foreground">
              <span className="font-medium text-foreground/85">同步适配器</span>
              <div className="mt-1">
                <Choice
                  width="w-full"
                  label="适配器"
                  value={source.adapter}
                  options={adapters}
                  onChange={(v) => patch({ adapter: v as DriveSourceConfig['adapter'] })}
                />
              </div>
            </div>
          </div>

          <div className="space-y-2.5">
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
            selected={selectedFolders}
            onChange={(includeRootFolders) => patch({ includeRootFolders })}
          />
        </div>
      )}
    </div>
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
  const { scopes, perf, watcher, sseConnected, sourceStatuses, sharepointStatus, settingsSection } =
    useAppSelector((s) => s.app);
  const { data: teamsData, scanning: teamsScanning } = useAppSelector((s) => s.teams);
  const watches = useAppSelector((s) => s.watchlist.items);
  const teamsItems = useAppSelector((s) => s.teams.data?.items ?? EMPTY_MEETINGS);
  const [draft, set] = useState<AppSettings>();
  const [expandedSourceIds, setExpandedSourceIds] = useState<Record<string, boolean>>({});
  const [spTesting, setSpTesting] = useState(false);
  const [spChecking, setSpChecking] = useState(false);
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
    digestScheduleDays:
      config.automation?.digestScheduleDays ?? DEFAULT_AUTOMATION.digestScheduleDays,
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
      void api
        .sharepointStatus()
        .then((st) => d(setSharePointStatus(st)))
        .catch(() => undefined);
    } catch (e) {
      setSpTestResult({ ok: false, message: e instanceof Error ? e.message : String(e) });
    } finally {
      setSpTesting(false);
    }
  }

  async function checkSharePointNow() {
    if (draft) {
      const ok = await handleSave(config);
      if (!ok) return;
    }
    setSpChecking(true);
    setSpTestResult(null);
    try {
      const st = await api.checkSharePoint();
      d(setSharePointStatus(st));
      setSpTestResult({
        ok: st.state === 'valid' || st.state === 'expiring_soon',
        message: st.message,
      });
      d(toast(st.message));
    } catch (e) {
      const msg = e instanceof Error ? e.message : String(e);
      setSpTestResult({ ok: false, message: msg });
    } finally {
      setSpChecking(false);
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
    setExpandedSourceIds((prev) => ({ ...prev, [id]: true }));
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
      d(
        toast(
          `全部云盘同步完成：共 ${formatCount(r.payload.total_nodes)} 项 · ${r.payload.duration_ms} ms`,
        ),
      );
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
  const spAlertState =
    sharepointStatus?.state === 'expired' || sharepointStatus?.state === 'expiring_soon'
      ? sharepointStatus.state
      : null;
  const spBadgeVariant: 'success' | 'warning' | 'destructive' | 'secondary' =
    sharepointStatus?.state === 'valid'
      ? 'success'
      : sharepointStatus?.state === 'expiring_soon'
        ? 'warning'
        : sharepointStatus?.state === 'expired' || sharepointStatus?.state === 'error'
          ? 'destructive'
          : spReady
            ? 'success'
            : 'secondary';
  const spBadgeLabel =
    sharepointStatus && sharepointStatus.state !== 'disabled' && sharepointStatus.state !== 'unconfigured'
      ? sharepointStatus.state === 'expired'
        ? '已过期'
        : sharepointStatus.state === 'error'
          ? '巡检异常'
          : sharepointStatus.message
      : spReady
        ? '已启用'
        : '未配置';
  const spExpirySourceLabel =
    sharepointStatus?.expires_source === 'fedauth_xml'
      ? 'FedAuth 内嵌时间戳'
      : sharepointStatus?.expires_source === 'cookie_json'
        ? 'Cookie JSON'
        : sharepointStatus?.expires_source === 'jwt_exp'
          ? 'JWT exp'
          : '';
  const webhookReady = Boolean(webhook.enabled && webhook.url.trim());
  const llmReady = Boolean(llm.enabled && llm.baseUrl.trim() && llm.model.trim());

  const tabs: Array<{
    id: SettingsSection;
    label: string;
    icon: typeof HardDrive;
    meta?: string;
  }> = [
    {
      id: 'sources',
      label: '数据源',
      icon: HardDrive,
      meta: enabledDrivesCount ? `${enabledDrivesCount}` : undefined,
    },
    {
      id: 'teams',
      label: 'Teams 会议',
      icon: Video,
      meta: teamsData?.total ? `${teamsData.total}` : undefined,
    },
    {
      id: 'automation',
      label: '推送自动化',
      icon: Zap,
      meta: automation.digestScheduleEnabled ? automation.digestScheduleTime : undefined,
    },
    {
      id: 'general',
      label: '系统常规',
      icon: SlidersHorizontal,
    },
  ];

  return (
    <>
      <div className="flex min-h-full w-full flex-col">
        {/* Top sticky underline tab bar (full-width, zero dead space, single action row) */}
        <div className="sticky top-0 z-10 flex h-11 shrink-0 items-center justify-between gap-4 border-b bg-background/95 px-5 backdrop-blur xl:px-6">
          <nav
            aria-label="设置分类导航"
            className="flex h-full min-w-0 items-stretch gap-5 overflow-x-auto"
          >
            {tabs.map((tab) => {
              const Icon = tab.icon;
              const active = settingsSection === tab.id;
              return (
                <button
                  key={tab.id}
                  type="button"
                  aria-current={active ? 'page' : undefined}
                  onClick={() => d(setSettingsSection(tab.id))}
                  className={cn(
                    'inline-flex h-full shrink-0 items-center gap-1.5 border-b-2 text-[13px] transition-colors',
                    active
                      ? 'border-foreground font-medium text-foreground'
                      : 'border-transparent text-muted-foreground hover:text-foreground',
                  )}
                >
                  <Icon className={cn('size-3.5', active && 'text-blue-500')} />
                  <span>{tab.label}</span>
                  {tab.id === 'sources' && spAlertState && (
                    <span
                      className={cn(
                        'size-1.5 rounded-full',
                        spAlertState === 'expired' ? 'bg-red-500' : 'bg-amber-500',
                      )}
                      title={sharepointStatus?.message}
                    />
                  )}
                  {tab.meta && (
                    <span className="rounded-full bg-muted px-1.5 py-px text-[10px] font-normal text-muted-foreground">
                      {tab.meta}
                    </span>
                  )}
                </button>
              );
            })}
          </nav>

          <div className="flex shrink-0 items-center gap-2.5">
            {draft && (
              <span className="hidden text-xs font-medium text-amber-600 sm:inline dark:text-amber-400">
                有未保存更改
              </span>
            )}
            <Button
              type="button"
              size="sm"
              disabled={saving || rebuilding || anySourceSyncing}
              onClick={() => void handleSave()}
            >
              {saving ? <LoaderCircle className="animate-spin" /> : <Save />}
              保存配置
            </Button>
          </div>
        </div>

        {/* Left-aligned compact settings canvas */}
        <div
          className={cn(
            'w-full max-w-4xl space-y-6 px-5 py-5 pb-12 xl:px-6',
            (saving || rebuilding) && 'pointer-events-none opacity-75',
          )}
        >
          {settingsSection === 'sources' && (
            <>
              <section>
                <SectionHeader
                  icon={<HardDrive className="size-3.5 text-blue-500" />}
                  title="OneDrive 与云盘数据源"
                  description="每个云盘可独立启用、独立同步，点击行内「配置」展开路径与顶层目录范围。"
                  actions={
                    <>
                      <Button
                        type="button"
                        size="sm"
                        variant="outline"
                        disabled={discovering}
                        onClick={discover}
                      >
                        {discovering ? <LoaderCircle className="animate-spin" /> : <ScanSearch />}
                        自动探测
                      </Button>
                      <Button
                        type="button"
                        size="sm"
                        variant="outline"
                        disabled={
                          rebuilding || anySourceSyncing || !driveSources.some((s) => s.enabled)
                        }
                        onClick={() => void rebuildAll()}
                        title="按已启用配置重新全量同步所有云盘"
                      >
                        <RefreshCw className={cn('size-3', rebuilding && 'animate-spin')} />
                        全部同步
                      </Button>
                      <Button
                        type="button"
                        size="sm"
                        variant="outline"
                        onClick={() => {
                          const newId = crypto.randomUUID();
                          patch({
                            driveSources: [
                              ...driveSources,
                              {
                                id: newId,
                                label: '新数据源',
                                adapter: 'generic-filesystem',
                                enabled: true,
                              },
                            ],
                          });
                          setExpandedSourceIds((prev) => ({ ...prev, [newId]: true }));
                        }}
                      >
                        <Plus />
                        添加数据源
                      </Button>
                    </>
                  }
                />

                {result && (
                  <p className="mb-2 text-xs text-muted-foreground">
                    上次全量同步：{formatCount(result.total_nodes)} 项 · {result.scopes.length}{' '}
                    个顶层目录 · {result.duration_ms} ms
                  </p>
                )}

                {discovered.length > 0 && (
                  <div className="mb-3 divide-y rounded-lg border border-blue-500/25 bg-blue-500/[0.04]">
                    {discovered.map((s) => (
                      <div
                        key={s.id}
                        className="flex flex-wrap items-center justify-between gap-3 px-4 py-2.5"
                      >
                        <div className="min-w-0 flex-1">
                          <div className="flex items-center gap-2">
                            <span className="text-[13px] font-medium">{s.label}</span>
                            <Badge variant={s.status === 'ready' ? 'success' : 'warning'}>
                              {s.status}
                            </Badge>
                          </div>
                          <p className="mt-0.5 truncate text-xs text-muted-foreground">
                            {s.mountRootPath || s.dbfsPath || s.syncDbPath}
                            {s.detectedRootFolders.length
                              ? ` · ${s.detectedRootFolders.slice(0, 4).join('、')}`
                              : ''}
                          </p>
                        </div>
                        <Button type="button" variant="outline" size="sm" onClick={() => apply(s)}>
                          应用此配置
                        </Button>
                      </div>
                    ))}
                  </div>
                )}

                <div className="divide-y rounded-lg border bg-card shadow-xs">
                  {driveSources.map((s) => {
                    const missingPath =
                      s.enabled &&
                      ((s.adapter === 'macos-onedrive-dbfs' && !s.dbfsPath?.trim()) ||
                        (s.adapter === 'sync-engine-only' && !s.syncDbPath?.trim()) ||
                        (s.adapter === 'generic-filesystem' && !s.mountRootPath?.trim()));
                    const expanded = expandedSourceIds[s.id] ?? missingPath;
                    return (
                      <DriveSourceRow
                        key={s.id}
                        source={s}
                        status={statusBySourceId.get(s.id)}
                        syncing={rebuilding || rebuildingSourceIds.includes(s.id)}
                        expanded={expanded}
                        onToggleExpand={() =>
                          setExpandedSourceIds((prev) => ({ ...prev, [s.id]: !expanded }))
                        }
                        lastRun={sourceResults[s.id]}
                        globalBusy={saving || rebuilding}
                        patch={(v) =>
                          patch({
                            driveSources: driveSources.map((c) =>
                              c.id === s.id ? { ...s, ...v } : c,
                            ),
                          })
                        }
                        remove={() =>
                          patch({ driveSources: driveSources.filter((c) => c.id !== s.id) })
                        }
                        openPicker={setPickerTarget}
                        onSync={() => void syncSingleSource(s)}
                      />
                    );
                  })}
                  {driveSources.length === 0 && (
                    <div className="px-4 py-8 text-center text-xs text-muted-foreground">
                      暂无数据源，点击右上角「自动探测」或「添加数据源」开始配置。
                    </div>
                  )}
                </div>
              </section>

              <section>
                <SectionHeader
                  icon={<Cloud className="size-3.5 text-sky-500" />}
                  title="SharePoint 云端历史版本"
                  description="用于零本地下载对比云端历史版本 v(N-1) vs v(N)，后台每 30 分钟自动巡检并支持滑窗 Cookie 自动续期。"
                  actions={
                    <Button
                      type="button"
                      size="sm"
                      variant="outline"
                      disabled={spChecking || !spReady}
                      onClick={() => void checkSharePointNow()}
                    >
                      {spChecking ? (
                        <LoaderCircle className="size-3 animate-spin" />
                      ) : (
                        <RefreshCw className="size-3" />
                      )}
                      立即巡检
                    </Button>
                  }
                />
                <div className="divide-y rounded-lg border bg-card shadow-xs">
                  <SettingRow
                    title={
                      <>
                        <span>启用 SharePoint 云端版本对比</span>
                        <Badge variant={spBadgeVariant}>{spBadgeLabel}</Badge>
                      </>
                    }
                    description="支持任意历史文档直接拉取云端版本进行红绿左右对比，无需提前缓存到本地。"
                    control={
                      <Switch
                        aria-label="启用 SharePoint 云端版本对比"
                        checked={sharepoint.enabled}
                        onCheckedChange={(enabled) =>
                          patch({ sharepoint: { ...sharepoint, enabled } })
                        }
                      />
                    }
                  />
                  {sharepointStatus && sharepoint.enabled && (
                    <div
                      className={cn(
                        'flex flex-wrap items-center justify-between gap-2 px-4 py-2.5 text-xs',
                        sharepointStatus.state === 'expired'
                          ? 'bg-red-500/[0.06] text-red-700 dark:text-red-300'
                          : sharepointStatus.state === 'expiring_soon'
                            ? 'bg-amber-500/[0.07] text-amber-800 dark:text-amber-300'
                            : 'bg-muted/25 text-muted-foreground',
                      )}
                    >
                      <div className="flex flex-wrap items-center gap-x-3 gap-y-1">
                        <span className="inline-flex items-center gap-1.5 font-medium text-foreground">
                          {sharepointStatus.state === 'expired' || sharepointStatus.state === 'error' ? (
                            <AlertCircle className="size-3.5 text-red-500" />
                          ) : sharepointStatus.state === 'expiring_soon' ? (
                            <Clock className="size-3.5 text-amber-500" />
                          ) : (
                            <CheckCircle2 className="size-3.5 text-emerald-500" />
                          )}
                          {sharepointStatus.message}
                        </span>
                        {sharepointStatus.expires_at && (
                          <span>
                            预计到期：{formatTimeShort(sharepointStatus.expires_at)}
                            {spExpirySourceLabel ? `（${spExpirySourceLabel}）` : ''}
                          </span>
                        )}
                        {sharepointStatus.user_title && (
                          <span>账号：{sharepointStatus.user_title}</span>
                        )}
                        {sharepointStatus.site_title && (
                          <span>站点：{sharepointStatus.site_title}</span>
                        )}
                      </div>
                      <div className="flex flex-wrap items-center gap-x-3 gap-y-1 text-[11px] opacity-85">
                        {sharepointStatus.last_checked_at && (
                          <span>最近巡检：{formatTimeShort(sharepointStatus.last_checked_at)}</span>
                        )}
                        {sharepointStatus.last_renewed_at && (
                          <span className="text-emerald-600 dark:text-emerald-400">
                            自动续期：{formatTimeShort(sharepointStatus.last_renewed_at)}
                          </span>
                        )}
                      </div>
                    </div>
                  )}
                  <SettingRow
                    title="鉴权方式"
                    control={
                      <div className="flex flex-wrap items-center gap-2">
                        <Choice
                          label="鉴权方式"
                          width="w-56"
                          value={sharepoint.authMode}
                          options={[
                            ['cookie', '浏览器 Cookie（推荐 · 免审批）'],
                            ['bearer', 'OAuth Bearer Access Token'],
                          ]}
                          onChange={(v) =>
                            patch({
                              sharepoint: {
                                ...sharepoint,
                                authMode: v as SharePointAuthConfig['authMode'],
                              },
                            })
                          }
                        />
                        <Button
                          type="button"
                          size="sm"
                          variant="outline"
                          disabled={spTesting || !sharepoint.credential.trim()}
                          onClick={() => void testSharePoint()}
                        >
                          {spTesting ? (
                            <LoaderCircle className="size-3 animate-spin" />
                          ) : (
                            <Cloud className="size-3" />
                          )}
                          测试连接
                        </Button>
                        <Button
                          type="button"
                          size="sm"
                          variant="ghost"
                          onClick={() => setShowSpCred((v) => !v)}
                        >
                          {showSpCred ? <EyeOff className="size-3" /> : <Eye className="size-3" />}
                          {showSpCred ? '隐藏' : '明文'}
                        </Button>
                      </div>
                    }
                  />
                  <div className="space-y-2.5 px-4 py-3">
                    <label className="block space-y-1 text-xs">
                      <span className="font-medium text-foreground/85">
                        {sharepoint.authMode === 'bearer'
                          ? 'OAuth Bearer Access Token'
                          : 'SharePoint Cookie（支持直接粘贴 Cookie-Editor 导出的 JSON 数组或 FedAuth=...; rtFa=...）'}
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
                    <details className="text-xs text-muted-foreground" open={sharepoint.enabled && !sharepoint.credential.trim()}>
                      <summary className="cursor-pointer select-none font-medium text-foreground/75 hover:text-foreground">
                        免审批获取步骤（3 步）
                      </summary>
                      <ol className="mt-2 list-decimal space-y-1 pl-4 leading-relaxed">
                        <li>
                          在浏览器确认已登录公司 SharePoint 站点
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
                          用 <b>Cookie-Editor</b> 插件直接导出 JSON 数组，或按 <code>⌥⌘I</code> →{' '}
                          <b>Network</b> 复制 <code>sharepoint.com</code> 请求头里的{' '}
                          <code>Cookie</code>（含 <code>FedAuth</code> 与 <code>rtFa</code>）。
                        </li>
                        <li>粘贴到上方并点击「测试连接」，显示你的姓名后保存即可。</li>
                      </ol>
                    </details>
                  </div>
                </div>
              </section>
            </>
          )}

          {settingsSection === 'teams' && (
            <section>
              <SectionHeader
                icon={<Video className="size-3.5 text-blue-500" />}
                title="Teams 本地会议缓存（IndexedDB）"
                description="直接解析本机新版 Microsoft Teams 缓存（含外部 Blob），无需注册企业应用。"
                actions={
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
                      <LoaderCircle className="size-3 animate-spin" />
                    ) : (
                      <RefreshCw className="size-3" />
                    )}
                    立即扫描
                  </Button>
                }
              />
              <div className="divide-y rounded-lg border bg-card shadow-xs">
                <SettingRow
                  title={
                    <>
                      <span>启用本地 Teams 会议记录与逐字稿解读</span>
                      <Badge variant={teams.enabled ? 'success' : 'secondary'}>
                        {teamsData?.total
                          ? `已索引 ${teamsData.total} 场`
                          : teams.enabled
                            ? '自动探测'
                            : '已禁用'}
                      </Badge>
                    </>
                  }
                  description="后台每 30 秒自动检测本地 Teams 缓存更新，支持按会议主题系列继承业务 Tag。"
                  control={
                    <Switch
                      aria-label="启用本地 Teams 会议记录"
                      checked={teams.enabled}
                      onCheckedChange={(enabled) => patch({ teams: { ...teams, enabled } })}
                    />
                  }
                />
                <div className="space-y-2 px-4 py-3">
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
                    <p className="break-all text-xs text-muted-foreground">
                      已自动探测：{teamsData.detected_path}
                    </p>
                  )}
                </div>
                {teamsData && (
                  <div className="grid grid-cols-2 divide-x px-2 py-2.5 text-xs sm:grid-cols-4">
                    <div className="px-3">
                      <span className="text-muted-foreground">已索引会议</span>
                      <b className="mt-0.5 block text-sm">{formatCount(teamsData.stats.total)}</b>
                    </div>
                    <div className="px-3">
                      <span className="text-muted-foreground">有 Transcript</span>
                      <b className="mt-0.5 block text-sm">
                        {formatCount(teamsData.stats.available_transcripts)}
                      </b>
                    </div>
                    <div className="px-3">
                      <span className="text-muted-foreground">已本地解读</span>
                      <b className="mt-0.5 block text-sm">
                        {formatCount(teamsData.stats.local_interpreted)}
                      </b>
                    </div>
                    <div className="px-3">
                      <span className="text-muted-foreground">上次扫描</span>
                      <b className="mt-0.5 block text-sm">
                        {teamsData.last_scanned_at
                          ? formatTimeShort(teamsData.last_scanned_at)
                          : '尚未扫描'}
                      </b>
                    </div>
                  </div>
                )}
              </div>
            </section>
          )}

          {settingsSection === 'automation' && (
            <>
              <section>
                <SectionHeader
                  icon={<Zap className="size-3.5 text-amber-500" />}
                  title="自动化智能与定时推送"
                  description="关注目录变动后后台自动预 Diff 直出结论，并按计划定时汇总文档与会议推送到群。"
                />
                <div className="divide-y rounded-lg border bg-card shadow-xs">
                  <SettingRow
                    title={
                      <>
                        <span>关注目录变动自动预 Diff</span>
                        {autoStatus && (
                          <span className="text-[11px] font-normal text-muted-foreground">
                            队列 {autoStatus.auto_diff_queue_size} · 已完成{' '}
                            {autoStatus.auto_diff_completed}
                          </span>
                        )}
                      </>
                    }
                    description="优先走 SharePoint 内存拉取（零本地下载），在通知和更新流中直出 1 句话业务结论。"
                    control={
                      <Switch
                        aria-label="关注目录变动自动预 Diff"
                        checked={automation.autoPreDiffEnabled}
                        onCheckedChange={(autoPreDiffEnabled) =>
                          patchAutomation({ autoPreDiffEnabled })
                        }
                      />
                    }
                  />
                  <SettingRow
                    title="自动预 Diff 文件大小上限"
                    description="超过该体积的大文件跳过后台自动预 Diff，保留手动按需对比。"
                    control={
                      <div className="flex items-center gap-1.5 text-xs text-muted-foreground">
                        <Input
                          className="h-7 w-20 text-foreground"
                          type="number"
                          min="1"
                          max="50"
                          value={automation.autoPreDiffMaxMb || ''}
                          onChange={(e) =>
                            patchAutomation({
                              autoPreDiffMaxMb: Math.max(1, Number(e.target.value) || 10),
                            })
                          }
                        />
                        <span>MB</span>
                      </div>
                    }
                  />
                  <SettingRow
                    title="预 Diff 完成后立即推送单条速报"
                    description={
                      automation.instantWebhookAlert && !webhookReady
                        ? '需在下方启用并配置 Webhook URL 后生效。'
                        : '每当关注目录核心文档产出新结论，立即向 Teams / 通用 Webhook 推一张单条变动卡片。'
                    }
                    control={
                      <Switch
                        aria-label="预 Diff 完成后立即推送单条速报"
                        checked={automation.instantWebhookAlert}
                        onCheckedChange={(instantWebhookAlert) =>
                          patchAutomation({ instantWebhookAlert })
                        }
                      />
                    }
                  />
                  <SettingRow
                    title={
                      <>
                        <Clock className="size-3.5 text-blue-500" />
                        <span>每日 / 每周定时简报推送</span>
                        <Badge variant={automation.digestScheduleEnabled ? 'success' : 'secondary'}>
                          {automation.digestScheduleEnabled
                            ? `定时 ${automation.digestScheduleTime}`
                            : '未开启'}
                        </Badge>
                      </>
                    }
                    description={
                      autoStatus?.last_digest_run_at
                        ? `上次推送 ${formatTimeShort(autoStatus.last_digest_run_at)} · ${autoStatus.last_digest_message || (autoStatus.last_digest_ok ? '成功' : '失败')}`
                        : '定时汇总已关注 Tag 的文档变更与 Teams 会议结论并自动推送到 Webhook。'
                    }
                    control={
                      <Switch
                        aria-label="开启定时简报推送"
                        checked={automation.digestScheduleEnabled}
                        onCheckedChange={(digestScheduleEnabled) =>
                          patchAutomation({ digestScheduleEnabled })
                        }
                      />
                    }
                  />
                  <div className="space-y-3 bg-muted/15 px-4 py-3 text-xs">
                    <div className="flex flex-wrap items-center gap-4">
                      <label className="flex items-center gap-2">
                        <span className="text-muted-foreground">推送时间</span>
                        <Input
                          type="time"
                          className="h-7 w-28 text-xs"
                          value={automation.digestScheduleTime}
                          onChange={(e) =>
                            patchAutomation({ digestScheduleTime: e.target.value })
                          }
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
                      <div className="flex flex-wrap items-center gap-1">
                        {WEEKDAY_OPTIONS.map(([day, label]) => {
                          const active = automation.digestScheduleDays.includes(day);
                          return (
                            <button
                              key={day}
                              type="button"
                              aria-pressed={active}
                              onClick={() => toggleScheduleDay(day)}
                              className={cn(
                                'rounded border px-2 py-0.5 text-xs transition-colors',
                                active
                                  ? 'border-primary/40 bg-primary/12 font-medium text-primary'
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
                      <div className="flex flex-wrap items-center gap-1.5">
                        <span className="text-muted-foreground">范围 Tag（不选=全部）：</span>
                        {availableTags.map((tag) => {
                          const active = automation.digestTags.includes(tag);
                          return (
                            <button
                              key={tag}
                              type="button"
                              aria-pressed={active}
                              onClick={() => toggleDigestTag(tag)}
                              className={cn(
                                'inline-flex items-center gap-1 rounded-full border px-2 py-0.5 text-xs transition-colors',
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
                    )}

                    <div className="flex flex-wrap items-center gap-2 pt-0.5">
                      <Button
                        type="button"
                        size="sm"
                        variant="outline"
                        disabled={runningDigestNow || !webhookReady}
                        onClick={() => void runDigestNow()}
                      >
                        {runningDigestNow ? (
                          <LoaderCircle className="size-3 animate-spin" />
                        ) : (
                          <Play className="size-3" />
                        )}
                        {runningDigestNow ? '正在推送…' : '立即试跑定时推送'}
                      </Button>
                      {!webhookReady && (
                        <span className="text-[11px] text-muted-foreground">
                          请先在下方启用并配置 Webhook URL
                        </span>
                      )}
                    </div>
                    <TestResultBanner result={digestRunResult} />
                  </div>
                </div>
              </section>

              <section>
                <SectionHeader
                  icon={<Send className="size-3.5 text-blue-500" />}
                  title="简报推送 Webhook"
                  description="支持 Microsoft Teams Incoming Webhook / Power Automate 或通用 JSON Webhook。"
                />
                <div className="divide-y rounded-lg border bg-card shadow-xs">
                  <SettingRow
                    title={
                      <>
                        <span>启用 Webhook 推送通道</span>
                        <Badge variant={webhookReady ? 'success' : 'secondary'}>
                          {webhookReady ? '已启用' : '未配置'}
                        </Badge>
                      </>
                    }
                    control={
                      <Switch
                        aria-label="启用 Webhook 推送通道"
                        checked={webhook.enabled}
                        onCheckedChange={(enabled) => patch({ webhook: { ...webhook, enabled } })}
                      />
                    }
                  />
                  <SettingRow
                    title="服务类型"
                    control={
                      <div className="flex items-center gap-2">
                        <Choice
                          label="Webhook 服务"
                          width="w-40"
                          value={webhook.provider}
                          options={[
                            ['teams', 'Microsoft Teams'],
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
                            <LoaderCircle className="size-3 animate-spin" />
                          ) : (
                            <Send className="size-3" />
                          )}
                          发送测试消息
                        </Button>
                      </div>
                    }
                  />
                  <div className="space-y-2 px-4 py-3">
                    <Field
                      label="Webhook URL"
                      secret
                      placeholder="https://prod-xx.southeastasia.logic.azure.com/workflows/..."
                      value={webhook.url}
                      required={webhook.enabled}
                      onChange={(url) => patch({ webhook: { ...webhook, url } })}
                    />
                    <TestResultBanner result={whTestResult} />
                  </div>
                </div>
              </section>

              <section>
                <SectionHeader
                  icon={<Sparkles className="size-3.5 text-violet-500" />}
                  title="AI 智能摘要（OpenAI 兼容模型）"
                  description="未启用时自动使用本地规则引擎；启用后会将差异片段与会议逐字稿发送至下方模型。"
                />
                <div className="divide-y rounded-lg border bg-card shadow-xs">
                  <SettingRow
                    title={
                      <>
                        <span>启用 OpenAI 兼容模型</span>
                        <Badge variant={llmReady ? 'success' : 'secondary'}>
                          {llmReady ? '已启用' : '规则引擎'}
                        </Badge>
                      </>
                    }
                    control={
                      <div className="flex items-center gap-2">
                        <Button
                          type="button"
                          size="sm"
                          variant="outline"
                          disabled={llmTesting || !llm.baseUrl.trim() || !llm.model.trim()}
                          onClick={() => void testLlm()}
                        >
                          {llmTesting ? (
                            <LoaderCircle className="size-3 animate-spin" />
                          ) : (
                            <Sparkles className="size-3" />
                          )}
                          测试模型连接
                        </Button>
                        <Switch
                          aria-label="启用 OpenAI 兼容模型"
                          checked={llm.enabled}
                          onCheckedChange={(enabled) => patch({ llm: { ...llm, enabled } })}
                        />
                      </div>
                    }
                  />
                  <div className="space-y-2.5 px-4 py-3">
                    <div className="grid grid-cols-1 gap-3 md:grid-cols-3">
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
                    <TestResultBanner result={llmTestResult} />
                  </div>
                </div>
              </section>
            </>
          )}

          {settingsSection === 'general' && (
            <>
              <section>
                <SectionHeader
                  icon={<SlidersHorizontal className="size-3.5 text-blue-500" />}
                  title="分析与内容 Diff 规则"
                />
                <div className="divide-y rounded-lg border bg-card shadow-xs">
                  <div className="grid grid-cols-2 gap-3 px-4 py-3 sm:grid-cols-4">
                    {numbers.map(([k, t]) => (
                      <label className="text-xs text-muted-foreground" key={k}>
                        <span className="font-medium text-foreground/85">{t}</span>
                        <Input
                          className="mt-1 text-foreground"
                          type="number"
                          required
                          min="1"
                          value={config[k] || ''}
                          onChange={(e) => patch({ [k]: Number(e.target.value) })}
                        />
                      </label>
                    ))}
                  </div>
                  <SettingRow
                    title="阅后即焚（自动释放本地云端文件）"
                    description="本地回退读取完仅云端文档后，自动调用 macOS FileProvider evict 释放本地磁盘占用。"
                    control={
                      <Switch
                        aria-label="阅读云端文件后自动释放本地空间"
                        checked={config.autoEvictAfterDiff}
                        onCheckedChange={(autoEvictAfterDiff) => patch({ autoEvictAfterDiff })}
                      />
                    }
                  />
                </div>
              </section>

              <section>
                <SectionHeader
                  icon={<Activity className="size-3.5 text-emerald-500" />}
                  title="系统运行状态与诊断"
                  actions={
                    <Badge variant={sseConnected && watcher?.online ? 'success' : 'warning'}>
                      {sseConnected && watcher?.online ? '实时同步中' : '同步连接中'}
                    </Badge>
                  }
                />
                <div className="divide-y rounded-lg border bg-card shadow-xs">
                  {perf && (
                    <div className="space-y-2.5 px-4 py-3">
                      <div className="grid grid-cols-2 gap-3 text-xs sm:grid-cols-3 lg:grid-cols-6">
                        <div>
                          <p className="text-muted-foreground">查询 P50 / P95</p>
                          <b className="mt-0.5 block">
                            {perf.query_p50_ms.toFixed(1)} / {perf.query_p95_ms.toFixed(1)} ms
                          </b>
                        </div>
                        <div>
                          <p className="text-muted-foreground">索引节点</p>
                          <b className="mt-0.5 block">{formatCount(perf.indexed_nodes)}</b>
                        </div>
                        <div>
                          <p className="text-muted-foreground">本地 DB 占用</p>
                          <b className="mt-0.5 block">
                            {perf.storage ? `${perf.storage.total_db_mb.toFixed(1)} MB` : '—'}
                          </b>
                        </div>
                        <div>
                          <p className="text-muted-foreground">内存 (RSS)</p>
                          <b className="mt-0.5 block">{perf.rss_mb.toFixed(1)} MB</b>
                        </div>
                        <div>
                          <p className="text-muted-foreground">运行时长</p>
                          <b className="mt-0.5 block">
                            {Math.floor(perf.uptime_sec / 3600)}h{' '}
                            {Math.floor(perf.uptime_sec / 60) % 60}m
                          </b>
                        </div>
                        <div>
                          <p className="text-muted-foreground">SSE 客户端</p>
                          <b className="mt-0.5 block">{perf.sse_clients}</b>
                        </div>
                      </div>
                      {perf.storage && (
                        <p className="text-[11px] text-muted-foreground">
                          目录索引库 {perf.storage.meta_db_mb.toFixed(1)} MB · 状态与缓存库{' '}
                          {perf.storage.state_db_mb.toFixed(1)} MB（事件流水{' '}
                          {formatCount(perf.storage.update_events_rows)} 条、Diff 缓存{' '}
                          {formatCount(perf.storage.diff_cache_rows)} 份、Teams 会议{' '}
                          {formatCount(perf.storage.teams_meetings_rows)} 场）。每 6 小时自动修剪
                          &gt;90 天 / 5 万条历史流水与 &gt;200 份 Diff 缓存。
                        </p>
                      )}
                    </div>
                  )}
                  <SettingRow
                    title="模拟变动通知测试"
                    description="发送一条测试事件，验证右上角弹窗、未读红点与通知面板工作正常。"
                    control={<TestPush label="测试通知" />}
                  />
                </div>
              </section>
            </>
          )}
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
