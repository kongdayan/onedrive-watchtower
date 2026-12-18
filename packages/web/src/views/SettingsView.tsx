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
  Globe,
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
import { formatSharePointStatusMessage, useI18n, type Locale } from '@/lib/i18n';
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
const WEEKDAY_OPTIONS: ReadonlyArray<[number, string, string]> = [
  [1, '周一', 'Mon'],
  [2, '周二', 'Tue'],
  [3, '周三', 'Wed'],
  [4, '周四', 'Thu'],
  [5, '周五', 'Fri'],
  [6, '周六', 'Sat'],
  [0, '周日', 'Sun'],
];

const ADAPTER_OPTIONS: ReadonlyArray<[DriveSourceConfig['adapter'], string, string]> = [
  ['macos-onedrive-dbfs', 'macOS OneDrive DBFS', 'macOS OneDrive DBFS'],
  ['sync-engine-only', 'SyncEngine Only（跨平台）', 'SyncEngine Only (Cross-Platform)'],
  [
    'generic-filesystem',
    '通用文件系统（Windows / Google Drive / Dropbox / 本地）',
    'Generic Filesystem (Windows / Google Drive / Dropbox / Local)',
  ],
];

const NUMBER_FIELDS = [
  ['defaultSilentDays', '默认静默天数', 'Default Silent Days'],
  ['hotspotWindowHours', '热点时间窗（小时）', 'Hotspot Window (hrs)'],
  ['hotspotMinEdits', '热点编辑阈值', 'Hotspot Min Edits'],
  ['maxDiffFileSizeMb', 'Diff 上限（MB）', 'Max Diff Size (MB)'],
] as const;

const LLM_FIELDS: Array<{
  key: keyof Pick<AppSettings['llm'], 'baseUrl' | 'model' | 'apiKey'>;
  labelZh: string;
  labelEn: string;
  placeholder: string;
  type: 'url' | 'text';
  secret?: boolean;
}> = [
  {
    key: 'baseUrl',
    labelZh: '接口地址（Base URL）',
    labelEn: 'Base URL',
    placeholder: 'https://api.openai.com/v1',
    type: 'url',
  },
  {
    key: 'model',
    labelZh: '模型名称（Model）',
    labelEn: 'Model Name',
    placeholder: 'gpt-4o-mini / deepseek-chat',
    type: 'text',
  },
  {
    key: 'apiKey',
    labelZh: 'API Key',
    labelEn: 'API Key',
    placeholder: 'sk-...',
    type: 'text',
    secret: true,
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
  const { t } = useI18n();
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
          title={t('使用本地目录浏览器选择路径', 'Pick a path using the local directory browser')}
        >
          <FolderOpen className="size-3.5" />
          {t('浏览', 'Browse')}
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
  const { t, tf } = useI18n();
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
          <span className="font-medium text-foreground">
            {t('同步范围（顶层文件夹）', 'Sync Scope (Top-Level Folders)')}
          </span>
          <span className="text-muted-foreground">
            {selected.length === 0
              ? t('全部顶层目录', 'All top-level folders')
              : tf('已选 {n} 个', '{n} selected', { n: selected.length })}
          </span>
          {estimate !== undefined && estimate > 0 && (
            <span className="rounded bg-muted px-1.5 py-0.5 text-[11px] text-muted-foreground">
              {tf('约 {n} 项', '~{n} items', { n: formatCount(estimate) })}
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
            {t('读取目录', 'Scan Folders')}
          </Button>
          <Button
            type="button"
            size="xs"
            variant="ghost"
            className="text-muted-foreground"
            onClick={() => setShowCustom((v) => !v)}
          >
            <Plus className="size-3" />
            {t('手动添加', 'Add Custom')}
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
          {t('全部顶层目录', 'All top-level folders')}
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
              aria-label={tf('移除 {folder}', 'Remove {folder}', { folder })}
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
              ? t(
                  '暂未读取到顶层子目录；留空即索引全部目录，或点击「手动添加」指定名称。',
                  'No top-level subfolders found yet; leave empty to index everything, or click "Add Custom" to specify a folder name.',
                )
              : t(
                  '请先指定 OneDrive 数据库或本地目录，即可直接勾选顶层文件夹。',
                  'Specify an OneDrive database or local directory first to pick top-level folders.',
                ))}
        </p>
      )}

      {showCustom && (
        <div className="flex items-center gap-1.5 pt-1">
          <Input
            className="h-7 max-w-xs text-xs"
            placeholder={t(
              '输入顶层文件夹名称后回车',
              'Type a top-level folder name and press Enter',
            )}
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
            {t('添加', 'Add')}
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
  const { isEn, t, tf } = useI18n();
  const showDbfs = source.adapter === 'macos-onedrive-dbfs';
  const showSyncDb =
    source.adapter === 'macos-onedrive-dbfs' || source.adapter === 'sync-engine-only';
  const lastSyncedAt = lastRun?.synced_at ?? status?.last_synced_at ?? null;
  const indexedNodes = lastRun?.source_nodes ?? status?.indexed_nodes ?? 0;
  const selectedFolders = source.includeRootFolders ?? [];
  const adapterOptions: [string, string][] = ADAPTER_OPTIONS.map(([value, zh, en]) => [
    value,
    t(zh, en),
  ]);

  let statusVariant: 'success' | 'warning' | 'destructive' | 'secondary' = 'secondary';
  let statusLabel = t('已停用', 'Disabled');
  let dotClass = 'bg-muted-foreground/40';
  if (syncing) {
    statusVariant = 'warning';
    statusLabel = t('同步中…', 'Syncing…');
    dotClass = 'bg-amber-500 animate-pulse';
  } else if (!source.enabled) {
    statusVariant = 'secondary';
    statusLabel = t('已停用', 'Disabled');
    dotClass = 'bg-muted-foreground/35';
  } else if (status?.last_error) {
    statusVariant = 'destructive';
    statusLabel = t('同步异常', 'Sync Error');
    dotClass = 'bg-red-500';
  } else if (status?.online && indexedNodes > 0) {
    statusVariant = 'success';
    statusLabel = t('实时同步中', 'Live Sync');
    dotClass = 'bg-emerald-500';
  } else if (indexedNodes > 0) {
    statusVariant = 'secondary';
    statusLabel = t('待连接', 'Standby');
    dotClass = 'bg-amber-500';
  } else {
    statusVariant = 'warning';
    statusLabel = t('未同步', 'Not Synced');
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
                {source.label || t('未命名数据源', 'Untitled Source')}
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
                  {tf('本次 {ms} ms', 'Last run {ms} ms', { ms: lastRun.duration_ms })}
                </span>
              )}
            </div>
            <p className="mt-0.5 truncate text-xs text-muted-foreground">
              {indexedNodes > 0
                ? tf('{n} 项', '{n} items', { n: formatCount(indexedNodes) })
                : t('尚未索引', 'Not indexed yet')}
              {status?.total_size ? ` · ${formatBytes(status.total_size)}` : ''}
              {' · '}
              {selectedFolders.length > 0
                ? tf('限定 {n} 个目录（{names}）', '{n} folders ({names})', {
                    n: selectedFolders.length,
                    names:
                      selectedFolders.slice(0, 2).join(isEn ? ', ' : '、') +
                      (selectedFolders.length > 2 ? '…' : ''),
                  })
                : t('全部顶层目录', 'All top-level folders')}
              {lastSyncedAt
                ? tf(' · 最近同步 {time}', ' · Last synced {time}', {
                    time: formatTimeShort(lastSyncedAt),
                  })
                : ''}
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
            title={
              source.enabled
                ? t(
                    '仅同步此云盘的目录结构，不影响其他云盘',
                    'Sync only this drive without affecting other sources',
                  )
                : t('请先启用此数据源', 'Enable this source first')
            }
          >
            <RefreshCw className={cn('size-3', syncing && 'animate-spin')} />
            {syncing ? t('同步中', 'Syncing') : t('同步此云盘', 'Sync Drive')}
          </Button>
          <Button
            type="button"
            size="sm"
            variant="ghost"
            onClick={onToggleExpand}
            className="text-muted-foreground"
          >
            {expanded ? t('收起', 'Collapse') : t('配置', 'Configure')}
          </Button>
          <Switch
            aria-label={tf('启用 {label}', 'Enable {label}', { label: source.label })}
            checked={source.enabled}
            onCheckedChange={(enabled) => patch({ enabled })}
          />
          <Button
            type="button"
            size="icon"
            aria-label={t('移除数据源', 'Remove source')}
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
              label={t('数据源名称', 'Source Name')}
              required
              value={source.label}
              onChange={(label) => patch({ label })}
            />
            <div className="min-w-0 text-xs text-muted-foreground">
              <span className="font-medium text-foreground/85">{t('同步适配器', 'Sync Adapter')}</span>
              <div className="mt-1">
                <Choice
                  width="w-full"
                  label={t('适配器', 'Adapter')}
                  value={source.adapter}
                  options={adapterOptions}
                  onChange={(v) => patch({ adapter: v as DriveSourceConfig['adapter'] })}
                />
              </div>
            </div>
          </div>

          <div className="space-y-2.5">
            <PathField
              label={
                source.adapter === 'generic-filesystem'
                  ? t('本地根目录（mountRootPath）', 'Local Root Folder (mountRootPath)')
                  : t(
                      '挂载目录（mountRootPath，本地回退可选）',
                      'Mount Folder (mountRootPath, optional local fallback)',
                    )
              }
              value={source.mountRootPath ?? ''}
              required={source.enabled && source.adapter === 'generic-filesystem'}
              onChange={(mountRootPath) => patch({ mountRootPath })}
              onBrowse={() =>
                openPicker({
                  mode: 'dir',
                  title: t(
                    '选择 OneDrive 挂载目录或本地文件夹',
                    'Select OneDrive mount or local folder',
                  ),
                  initialPath: source.mountRootPath,
                  onSelect: (mountRootPath) => patch({ mountRootPath }),
                })
              }
            />
            {showDbfs && (
              <PathField
                label={t('OneDrive DBFS 数据库（dbfsPath）', 'OneDrive DBFS Database (dbfsPath)')}
                value={source.dbfsPath ?? ''}
                required={source.enabled}
                onChange={(dbfsPath) => patch({ dbfsPath })}
                onBrowse={() =>
                  openPicker({
                    mode: 'file',
                    title: t('选择 OneDrive dbfs.db 文件', 'Select OneDrive dbfs.db file'),
                    description: t(
                      '通常位于 ~/Library/Group Containers/UBF8T346G9.OneDriveStandaloneSuite/.Dbfs.*.noindex/dbfs.db',
                      'Usually at ~/Library/Group Containers/UBF8T346G9.OneDriveStandaloneSuite/.Dbfs.*.noindex/dbfs.db',
                    ),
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
                    ? t('SyncEngine 数据库（syncDbPath）', 'SyncEngine Database (syncDbPath)')
                    : t(
                        'SyncEngine 数据库（syncDbPath，补充修改人与站点链接）',
                        'SyncEngine Database (syncDbPath, enriches editors & site URLs)',
                      )
                }
                value={source.syncDbPath ?? ''}
                required={source.enabled && source.adapter === 'sync-engine-only'}
                onChange={(syncDbPath) => patch({ syncDbPath })}
                onBrowse={() =>
                  openPicker({
                    mode: 'file',
                    title: t(
                      '选择 SyncEngineDatabase.db 文件',
                      'Select SyncEngineDatabase.db file',
                    ),
                    description: t(
                      'macOS 位于 ~/Library/Application Support/OneDrive/settings/；Windows 位于 %LOCALAPPDATA%/Microsoft/OneDrive/settings/',
                      'macOS: ~/Library/Application Support/OneDrive/settings/ · Windows: %LOCALAPPDATA%/Microsoft/OneDrive/settings/',
                    ),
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
  const { locale, isEn, setLocale, t, tf } = useI18n();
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
        <Button onClick={() => d(fetchSettings())}>{t('重新加载设置', 'Reload Settings')}</Button>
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
      const msg = formatSharePointStatusMessage(st, locale);
      setSpTestResult({
        ok: st.state === 'valid' || st.state === 'expiring_soon',
        message: msg,
      });
      d(toast(msg));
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
      d(
        toast(
          res.ok
            ? tf('已推送定时简报：{title}', 'Digest pushed: {title}', {
                title: res.title ?? t('成功', 'Success'),
              })
            : res.message,
        ),
      );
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
    d(toast(t('已应用至表单，保存后生效', 'Applied to form — save to take effect')));
  }

  async function discover() {
    const r = await d(discoverSources());
    if (discoverSources.fulfilled.match(r) && !r.payload.sources.length)
      d(
        toast(
          t(
            '未探测到云盘，可手动添加数据源',
            'No cloud drives detected — add a source manually',
          ),
        ),
      );
  }

  async function handleSave(targetConfig = config) {
    if (!targetConfig) return false;
    for (const s of targetConfig.driveSources) {
      if (!s.label.trim()) {
        d(toast(t('请填写数据源名称', 'Please enter a source name')));
        return false;
      }
      if (s.enabled) {
        if (s.adapter === 'macos-onedrive-dbfs' && !s.dbfsPath?.trim()) {
          d(
            toast(
              tf('数据源「{label}」缺少 dbfs.db 路径', 'Source "{label}" is missing a dbfs.db path', {
                label: s.label,
              }),
            ),
          );
          return false;
        }
        if (s.adapter === 'sync-engine-only' && !s.syncDbPath?.trim()) {
          d(
            toast(
              tf(
                '数据源「{label}」缺少 SyncEngineDatabase.db 路径',
                'Source "{label}" is missing a SyncEngineDatabase.db path',
                { label: s.label },
              ),
            ),
          );
          return false;
        }
        if (s.adapter === 'generic-filesystem' && !s.mountRootPath?.trim()) {
          d(
            toast(
              tf(
                '数据源「{label}」缺少本地根目录路径',
                'Source "{label}" is missing a local root folder path',
                { label: s.label },
              ),
            ),
          );
          return false;
        }
      }
    }
    const r = await d(updateSettings(targetConfig));
    if (updateSettings.fulfilled.match(r)) {
      set(undefined);
      d(fetchRoots());
      d(resetFinder());
      d(toast(t('配置已保存', 'Settings saved')));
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
          tf(
            '全部云盘同步完成：共 {nodes} 项 · {ms} ms',
            'All drives synced: {nodes} items · {ms} ms',
            {
              nodes: formatCount(r.payload.total_nodes),
              ms: r.payload.duration_ms,
            },
          ),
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
          tf(
            '{label} 同步完成：收录 {nodes} 项 · {ms} ms',
            '{label} synced: {nodes} items indexed · {ms} ms',
            {
              label: source.label,
              nodes: formatCount(r.payload.source_nodes),
              ms: r.payload.duration_ms,
            },
          ),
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
  const spStatusMessage = sharepointStatus
    ? formatSharePointStatusMessage(sharepointStatus, locale)
    : '';
  const spBadgeLabel =
    sharepointStatus && sharepointStatus.state !== 'disabled' && sharepointStatus.state !== 'unconfigured'
      ? sharepointStatus.state === 'expired'
        ? t('已过期', 'Expired')
        : sharepointStatus.state === 'error'
          ? t('巡检异常', 'Check Error')
          : spStatusMessage
      : spReady
        ? t('已启用', 'Enabled')
        : t('未配置', 'Not Configured');
  const spExpirySourceLabel =
    sharepointStatus?.expires_source === 'fedauth_xml'
      ? t('FedAuth 内嵌时间戳', 'FedAuth embedded timestamp')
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
      label: t('数据源', 'Sources'),
      icon: HardDrive,
      meta: enabledDrivesCount ? `${enabledDrivesCount}` : undefined,
    },
    {
      id: 'teams',
      label: t('Teams 会议', 'Teams Meetings'),
      icon: Video,
      meta: teamsData?.total ? `${teamsData.total}` : undefined,
    },
    {
      id: 'automation',
      label: t('推送自动化', 'Automation'),
      icon: Zap,
      meta: automation.digestScheduleEnabled ? automation.digestScheduleTime : undefined,
    },
    {
      id: 'general',
      label: t('系统常规', 'General'),
      icon: SlidersHorizontal,
    },
  ];

  return (
    <>
      <div className="flex min-h-full w-full flex-col">
        {/* Top sticky underline tab bar (full-width, zero dead space, single action row) */}
        <div className="sticky top-0 z-10 flex h-11 shrink-0 items-center justify-between gap-4 border-b bg-background/95 px-5 backdrop-blur xl:px-6">
          <nav
            aria-label={t('设置分类导航', 'Settings navigation')}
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
                      title={spStatusMessage || undefined}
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
                {t('有未保存更改', 'Unsaved changes')}
              </span>
            )}
            <Button
              type="button"
              size="sm"
              disabled={saving || rebuilding || anySourceSyncing}
              onClick={() => void handleSave()}
            >
              {saving ? <LoaderCircle className="animate-spin" /> : <Save />}
              {t('保存配置', 'Save Settings')}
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
                  title={t('OneDrive 与云盘数据源', 'OneDrive & Cloud Drive Sources')}
                  description={t(
                    '每个云盘可独立启用、独立同步，点击行内「配置」展开路径与顶层目录范围。',
                    'Enable and sync each drive independently. Click "Configure" on a row to edit paths and folder scope.',
                  )}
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
                        {t('自动探测', 'Auto-Detect')}
                      </Button>
                      <Button
                        type="button"
                        size="sm"
                        variant="outline"
                        disabled={
                          rebuilding || anySourceSyncing || !driveSources.some((s) => s.enabled)
                        }
                        onClick={() => void rebuildAll()}
                        title={t(
                          '按已启用配置重新全量同步所有云盘',
                          'Rebuild snapshot across all enabled drive sources',
                        )}
                      >
                        <RefreshCw className={cn('size-3', rebuilding && 'animate-spin')} />
                        {t('全部同步', 'Sync All')}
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
                                label: t('新数据源', 'New Source'),
                                adapter: 'generic-filesystem',
                                enabled: true,
                              },
                            ],
                          });
                          setExpandedSourceIds((prev) => ({ ...prev, [newId]: true }));
                        }}
                      >
                        <Plus />
                        {t('添加数据源', 'Add Source')}
                      </Button>
                    </>
                  }
                />

                {result && (
                  <p className="mb-2 text-xs text-muted-foreground">
                    {tf(
                      '上次全量同步：{nodes} 项 · {scopes} 个顶层目录 · {ms} ms',
                      'Last full sync: {nodes} items · {scopes} top-level folders · {ms} ms',
                      {
                        nodes: formatCount(result.total_nodes),
                        scopes: result.scopes.length,
                        ms: result.duration_ms,
                      },
                    )}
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
                              ? ` · ${s.detectedRootFolders.slice(0, 4).join(isEn ? ', ' : '、')}`
                              : ''}
                          </p>
                        </div>
                        <Button type="button" variant="outline" size="sm" onClick={() => apply(s)}>
                          {t('应用此配置', 'Apply Source')}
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
                      {t(
                        '暂无数据源，点击右上角「自动探测」或「添加数据源」开始配置。',
                        'No sources configured yet. Click "Auto-Detect" or "Add Source" above to get started.',
                      )}
                    </div>
                  )}
                </div>
              </section>

              <section>
                <SectionHeader
                  icon={<Cloud className="size-3.5 text-sky-500" />}
                  title={t('SharePoint 云端历史版本', 'SharePoint Cloud Version History')}
                  description={t(
                    '用于零本地下载对比云端历史版本 v(N-1) vs v(N)，后台每 30 分钟自动巡检并支持滑窗 Cookie 自动续期。',
                    'Compare cloud versions v(N-1) vs v(N) with zero local download. Checks session health every 30 min with sliding Cookie auto-renewal.',
                  )}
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
                      {t('立即巡检', 'Check Now')}
                    </Button>
                  }
                />
                <div className="divide-y rounded-lg border bg-card shadow-xs">
                  <SettingRow
                    title={
                      <>
                        <span>
                          {t('启用 SharePoint 云端版本对比', 'Enable SharePoint Cloud Diff')}
                        </span>
                        <Badge variant={spBadgeVariant}>{spBadgeLabel}</Badge>
                      </>
                    }
                    description={t(
                      '支持任意历史文档直接拉取云端版本进行红绿左右对比，无需提前缓存到本地。',
                      'Fetch cloud revisions on demand for side-by-side diff without downloading files locally.',
                    )}
                    control={
                      <Switch
                        aria-label={t('启用 SharePoint 云端版本对比', 'Enable SharePoint Cloud Diff')}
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
                          {spStatusMessage}
                        </span>
                        {sharepointStatus.expires_at && (
                          <span>
                            {tf('预计到期：{time}', 'Expires: {time}', {
                              time: formatTimeShort(sharepointStatus.expires_at),
                            })}
                            {spExpirySourceLabel
                              ? isEn
                                ? ` (${spExpirySourceLabel})`
                                : `（${spExpirySourceLabel}）`
                              : ''}
                          </span>
                        )}
                        {sharepointStatus.user_title && (
                          <span>
                            {tf('账号：{user}', 'Account: {user}', {
                              user: sharepointStatus.user_title,
                            })}
                          </span>
                        )}
                        {sharepointStatus.site_title && (
                          <span>
                            {tf('站点：{site}', 'Site: {site}', {
                              site: sharepointStatus.site_title,
                            })}
                          </span>
                        )}
                      </div>
                      <div className="flex flex-wrap items-center gap-x-3 gap-y-1 text-[11px] opacity-85">
                        {sharepointStatus.last_checked_at && (
                          <span>
                            {tf('最近巡检：{time}', 'Last checked: {time}', {
                              time: formatTimeShort(sharepointStatus.last_checked_at),
                            })}
                          </span>
                        )}
                        {sharepointStatus.last_renewed_at && (
                          <span className="text-emerald-600 dark:text-emerald-400">
                            {tf('自动续期：{time}', 'Auto-renewed: {time}', {
                              time: formatTimeShort(sharepointStatus.last_renewed_at),
                            })}
                          </span>
                        )}
                      </div>
                    </div>
                  )}
                  <SettingRow
                    title={t('鉴权方式', 'Auth Method')}
                    control={
                      <div className="flex flex-wrap items-center gap-2">
                        <Choice
                          label={t('鉴权方式', 'Auth Method')}
                          width="w-56"
                          value={sharepoint.authMode}
                          options={[
                            [
                              'cookie',
                              t(
                                '浏览器 Cookie（推荐 · 免审批）',
                                'Browser Cookie (Recommended · No Approval)',
                              ),
                            ],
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
                          {t('测试连接', 'Test Connection')}
                        </Button>
                        <Button
                          type="button"
                          size="sm"
                          variant="ghost"
                          onClick={() => setShowSpCred((v) => !v)}
                        >
                          {showSpCred ? <EyeOff className="size-3" /> : <Eye className="size-3" />}
                          {showSpCred ? t('隐藏', 'Hide') : t('明文', 'Reveal')}
                        </Button>
                      </div>
                    }
                  />
                  <div className="space-y-2.5 px-4 py-3">
                    <label className="block space-y-1 text-xs">
                      <span className="font-medium text-foreground/85">
                        {sharepoint.authMode === 'bearer'
                          ? 'OAuth Bearer Access Token'
                          : t(
                              'SharePoint Cookie（支持直接粘贴 Cookie-Editor 导出的 JSON 数组或 FedAuth=...; rtFa=...）',
                              'SharePoint Cookie (paste a Cookie-Editor JSON array or FedAuth=...; rtFa=...)',
                            )}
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
                              ? t('粘贴 Bearer Access Token...', 'Paste Bearer Access Token...')
                              : t(
                                  '粘贴浏览器 Request Headers 中的 Cookie...',
                                  'Paste Cookie from browser Request Headers...',
                                )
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
                        {t(
                          '免审批获取步骤（3 步）',
                          'How to get credentials without admin approval (3 steps)',
                        )}
                      </summary>
                      <ol className="mt-2 list-decimal space-y-1 pl-4 leading-relaxed">
                        <li>
                          {t(
                            '在浏览器确认已登录公司 SharePoint 站点',
                            'Sign in to your SharePoint site in the browser',
                          )}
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
                        {isEn ? (
                          <li>
                            Export cookies as JSON with the <b>Cookie-Editor</b> extension, or press{' '}
                            <code>⌥⌘I</code> → <b>Network</b> and copy the <code>Cookie</code>{' '}
                            request header from <code>sharepoint.com</code> (including{' '}
                            <code>FedAuth</code> and <code>rtFa</code>).
                          </li>
                        ) : (
                          <li>
                            用 <b>Cookie-Editor</b> 插件直接导出 JSON 数组，或按 <code>⌥⌘I</code> →{' '}
                            <b>Network</b> 复制 <code>sharepoint.com</code> 请求头里的{' '}
                            <code>Cookie</code>（含 <code>FedAuth</code> 与 <code>rtFa</code>）。
                          </li>
                        )}
                        <li>
                          {t(
                            '粘贴到上方并点击「测试连接」，显示你的姓名后保存即可。',
                            'Paste above and click "Test Connection". Save once your name appears.',
                          )}
                        </li>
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
                title={t('Teams 本地会议缓存（IndexedDB）', 'Teams Local Meeting Cache (IndexedDB)')}
                description={t(
                  '直接解析本机新版 Microsoft Teams 缓存（含外部 Blob），无需注册企业应用。',
                  'Parses the local New Microsoft Teams cache (including external Blobs) directly — no enterprise app registration needed.',
                )}
                actions={
                  <Button
                    type="button"
                    size="sm"
                    variant="outline"
                    disabled={teamsScanning}
                    onClick={async () => {
                      const res = await d(scanTeamsMeetings(teams.indexedDbPath || undefined));
                      if (scanTeamsMeetings.fulfilled.match(res)) {
                        d(
                          toast(
                            tf(
                              'Teams 扫描完成：共 {n} 场会议',
                              'Teams scan complete: {n} meetings found',
                              { n: res.payload.total },
                            ),
                          ),
                        );
                      }
                    }}
                  >
                    {teamsScanning ? (
                      <LoaderCircle className="size-3 animate-spin" />
                    ) : (
                      <RefreshCw className="size-3" />
                    )}
                    {t('立即扫描', 'Scan Now')}
                  </Button>
                }
              />
              <div className="divide-y rounded-lg border bg-card shadow-xs">
                <SettingRow
                  title={
                    <>
                      <span>
                        {t(
                          '启用本地 Teams 会议记录与逐字稿解读',
                          'Enable Local Teams Meetings & Transcripts',
                        )}
                      </span>
                      <Badge variant={teams.enabled ? 'success' : 'secondary'}>
                        {teamsData?.total
                          ? tf('已索引 {n} 场', '{n} indexed', { n: teamsData.total })
                          : teams.enabled
                            ? t('自动探测', 'Auto-Detect')
                            : t('已禁用', 'Disabled')}
                      </Badge>
                    </>
                  }
                  description={t(
                    '后台每 30 秒自动检测本地 Teams 缓存更新，支持按会议主题系列继承业务 Tag。',
                    'Checks local Teams cache every 30s and inherits business tags across recurring meeting series.',
                  )}
                  control={
                    <Switch
                      aria-label={t('启用本地 Teams 会议记录', 'Enable local Teams meetings')}
                      checked={teams.enabled}
                      onCheckedChange={(enabled) => patch({ teams: { ...teams, enabled } })}
                    />
                  }
                />
                <div className="space-y-2 px-4 py-3">
                  <PathField
                    label={t(
                      'Teams IndexedDB 路径（留空自动探测 macOS / Windows 新版 Teams 缓存）',
                      'Teams IndexedDB Path (leave empty to auto-detect macOS / Windows New Teams cache)',
                    )}
                    placeholder={
                      teamsData?.detected_path ||
                      '~/Library/Containers/com.microsoft.teams2/.../https_teams.microsoft.com_0.indexeddb.leveldb'
                    }
                    value={teams.indexedDbPath}
                    onChange={(indexedDbPath) => patch({ teams: { ...teams, indexedDbPath } })}
                    onBrowse={() =>
                      setPickerTarget({
                        mode: 'dir',
                        title: t(
                          '选择 Teams IndexedDB 目录（*.indexeddb.leveldb）',
                          'Select Teams IndexedDB directory (*.indexeddb.leveldb)',
                        ),
                        initialPath: teams.indexedDbPath || teamsData?.detected_path || undefined,
                        onSelect: (indexedDbPath) => patch({ teams: { ...teams, indexedDbPath } }),
                      })
                    }
                  />
                  {teamsData?.detected_path && !teams.indexedDbPath && (
                    <p className="break-all text-xs text-muted-foreground">
                      {tf('已自动探测：{path}', 'Auto-detected: {path}', {
                        path: teamsData.detected_path,
                      })}
                    </p>
                  )}
                </div>
                {teamsData && (
                  <div className="grid grid-cols-2 divide-x px-2 py-2.5 text-xs sm:grid-cols-4">
                    <div className="px-3">
                      <span className="text-muted-foreground">
                        {t('已索引会议', 'Indexed Meetings')}
                      </span>
                      <b className="mt-0.5 block text-sm">{formatCount(teamsData.stats.total)}</b>
                    </div>
                    <div className="px-3">
                      <span className="text-muted-foreground">
                        {t('有 Transcript', 'With Transcript')}
                      </span>
                      <b className="mt-0.5 block text-sm">
                        {formatCount(teamsData.stats.available_transcripts)}
                      </b>
                    </div>
                    <div className="px-3">
                      <span className="text-muted-foreground">
                        {t('已本地解读', 'Locally Summarized')}
                      </span>
                      <b className="mt-0.5 block text-sm">
                        {formatCount(teamsData.stats.local_interpreted)}
                      </b>
                    </div>
                    <div className="px-3">
                      <span className="text-muted-foreground">
                        {t('上次扫描', 'Last Scanned')}
                      </span>
                      <b className="mt-0.5 block text-sm">
                        {teamsData.last_scanned_at
                          ? formatTimeShort(teamsData.last_scanned_at)
                          : t('尚未扫描', 'Never')}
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
                  title={t('自动化智能与定时推送', 'Automation & Scheduled Digests')}
                  description={t(
                    '关注目录变动后后台自动预 Diff 直出结论，并按计划定时汇总文档与会议推送到群。',
                    'Auto pre-diffs watched changes in the background and sends scheduled document & meeting digests to your channel.',
                  )}
                />
                <div className="divide-y rounded-lg border bg-card shadow-xs">
                  <SettingRow
                    title={
                      <>
                        <span>{t('关注目录变动自动预 Diff', 'Auto Pre-Diff Watched Changes')}</span>
                        {autoStatus && (
                          <span className="text-[11px] font-normal text-muted-foreground">
                            {tf('队列 {q} · 已完成 {done}', 'Queue {q} · Completed {done}', {
                              q: autoStatus.auto_diff_queue_size,
                              done: autoStatus.auto_diff_completed,
                            })}
                          </span>
                        )}
                      </>
                    }
                    description={t(
                      '优先走 SharePoint 内存拉取（零本地下载），在通知和更新流中直出 1 句话业务结论。',
                      'Prefers in-memory SharePoint fetches (zero local download) to surface one-line takeaways in alerts and the feed.',
                    )}
                    control={
                      <Switch
                        aria-label={t('关注目录变动自动预 Diff', 'Auto Pre-Diff Watched Changes')}
                        checked={automation.autoPreDiffEnabled}
                        onCheckedChange={(autoPreDiffEnabled) =>
                          patchAutomation({ autoPreDiffEnabled })
                        }
                      />
                    }
                  />
                  <SettingRow
                    title={t('自动预 Diff 文件大小上限', 'Auto Pre-Diff Max File Size')}
                    description={t(
                      '超过该体积的大文件跳过后台自动预 Diff，保留手动按需对比。',
                      'Files larger than this skip background pre-diff while remaining available for manual on-demand diff.',
                    )}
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
                    title={t('预 Diff 完成后立即推送单条速报', 'Instant Single-Change Webhook Alert')}
                    description={
                      automation.instantWebhookAlert && !webhookReady
                        ? t(
                            '需在下方启用并配置 Webhook URL 后生效。',
                            'Enable and configure a Webhook URL below to activate.',
                          )
                        : t(
                            '每当关注目录核心文档产出新结论，立即向 Teams / 通用 Webhook 推一张单条变动卡片。',
                            'Push an instant card to Teams or your generic Webhook whenever a watched document produces a new summary.',
                          )
                    }
                    control={
                      <Switch
                        aria-label={t(
                          '预 Diff 完成后立即推送单条速报',
                          'Instant Single-Change Webhook Alert',
                        )}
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
                        <span>{t('每日 / 每周定时简报推送', 'Scheduled Daily / Weekly Digest')}</span>
                        <Badge variant={automation.digestScheduleEnabled ? 'success' : 'secondary'}>
                          {automation.digestScheduleEnabled
                            ? tf('定时 {time}', 'Scheduled {time}', {
                                time: automation.digestScheduleTime,
                              })
                            : t('未开启', 'Off')}
                        </Badge>
                      </>
                    }
                    description={
                      autoStatus?.last_digest_run_at
                        ? tf('上次推送 {time} · {msg}', 'Last push {time} · {msg}', {
                            time: formatTimeShort(autoStatus.last_digest_run_at),
                            msg:
                              autoStatus.last_digest_message ||
                              (autoStatus.last_digest_ok
                                ? t('成功', 'Success')
                                : t('失败', 'Failed')),
                          })
                        : t(
                            '定时汇总已关注 Tag 的文档变更与 Teams 会议结论并自动推送到 Webhook。',
                            'Automatically summarize watched document changes and Teams meeting takeaways and push to your Webhook.',
                          )
                    }
                    control={
                      <Switch
                        aria-label={t('开启定时简报推送', 'Enable scheduled digest push')}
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
                        <span className="text-muted-foreground">{t('推送时间', 'Push Time')}</span>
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
                        <span className="text-muted-foreground">{t('统计窗口', 'Window')}</span>
                        <Segments
                          value={String(automation.digestWindowDays)}
                          options={[
                            ['1', t('近 1 天（日报）', 'Last 1d (Daily)')],
                            ['7', t('近 7 天（周报）', 'Last 7d (Weekly)')],
                          ]}
                          onChange={(v) => patchAutomation({ digestWindowDays: v === '7' ? 7 : 1 })}
                        />
                      </div>
                      <div className="flex flex-wrap items-center gap-1">
                        {WEEKDAY_OPTIONS.map(([day, labelZh, labelEn]) => {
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
                              {t(labelZh, labelEn)}
                            </button>
                          );
                        })}
                      </div>
                    </div>

                    {availableTags.length > 0 && (
                      <div className="flex flex-wrap items-center gap-1.5">
                        <span className="text-muted-foreground">
                          {t('范围 Tag（不选=全部）：', 'Scope Tags (none = all):')}
                        </span>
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
                        {runningDigestNow
                          ? t('正在推送…', 'Sending…')
                          : t('立即试跑定时推送', 'Run Digest Now')}
                      </Button>
                      {!webhookReady && (
                        <span className="text-[11px] text-muted-foreground">
                          {t(
                            '请先在下方启用并配置 Webhook URL',
                            'Enable and configure a Webhook URL below first',
                          )}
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
                  title={t('简报推送 Webhook', 'Digest Webhook')}
                  description={t(
                    '支持 Microsoft Teams Incoming Webhook / Power Automate 或通用 JSON Webhook。',
                    'Supports Microsoft Teams Incoming Webhooks, Power Automate workflows, or generic JSON webhooks.',
                  )}
                />
                <div className="divide-y rounded-lg border bg-card shadow-xs">
                  <SettingRow
                    title={
                      <>
                        <span>{t('启用 Webhook 推送通道', 'Enable Webhook Channel')}</span>
                        <Badge variant={webhookReady ? 'success' : 'secondary'}>
                          {webhookReady ? t('已启用', 'Enabled') : t('未配置', 'Not Configured')}
                        </Badge>
                      </>
                    }
                    control={
                      <Switch
                        aria-label={t('启用 Webhook 推送通道', 'Enable Webhook Channel')}
                        checked={webhook.enabled}
                        onCheckedChange={(enabled) => patch({ webhook: { ...webhook, enabled } })}
                      />
                    }
                  />
                  <SettingRow
                    title={t('服务类型', 'Provider')}
                    control={
                      <div className="flex items-center gap-2">
                        <Choice
                          label={t('Webhook 服务', 'Webhook Provider')}
                          width="w-40"
                          value={webhook.provider}
                          options={[
                            ['teams', 'Microsoft Teams'],
                            ['generic', t('通用 Webhook', 'Generic Webhook')],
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
                          {t('发送测试消息', 'Send Test')}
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
                  title={t('AI 智能摘要（OpenAI 兼容模型）', 'AI Summaries (OpenAI-Compatible)')}
                  description={t(
                    '未启用时自动使用本地规则引擎；启用后会将差异片段与会议逐字稿发送至下方模型。',
                    'Uses the local heuristic engine when disabled. When enabled, diff snippets and meeting transcripts are sent to the configured model.',
                  )}
                />
                <div className="divide-y rounded-lg border bg-card shadow-xs">
                  <SettingRow
                    title={
                      <>
                        <span>{t('启用 OpenAI 兼容模型', 'Enable OpenAI-Compatible Model')}</span>
                        <Badge variant={llmReady ? 'success' : 'secondary'}>
                          {llmReady ? t('已启用', 'Enabled') : t('规则引擎', 'Heuristic')}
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
                          {t('测试模型连接', 'Test Model')}
                        </Button>
                        <Switch
                          aria-label={t('启用 OpenAI 兼容模型', 'Enable OpenAI-Compatible Model')}
                          checked={llm.enabled}
                          onCheckedChange={(enabled) => patch({ llm: { ...llm, enabled } })}
                        />
                      </div>
                    }
                  />
                  <div className="space-y-2.5 px-4 py-3">
                    <div className="grid grid-cols-1 gap-3 md:grid-cols-3">
                      {LLM_FIELDS.map((f) => (
                        <Field
                          key={f.key}
                          label={t(f.labelZh, f.labelEn)}
                          placeholder={f.placeholder}
                          value={llm[f.key]}
                          required={llm.enabled && f.key !== 'apiKey'}
                          type={f.type}
                          secret={f.secret}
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
                  icon={<Globe className="size-3.5 text-blue-500" />}
                  title={t('外观与语言', 'Appearance & Language')}
                />
                <div className="divide-y rounded-lg border bg-card shadow-xs">
                  <SettingRow
                    title={t('界面语言', 'Interface Language')}
                    description={t(
                      '即时切换整个控制台的显示语言，偏好将保存在当前浏览器中。',
                      'Switch the display language across the console immediately. Saved locally in this browser.',
                    )}
                    control={
                      <Segments
                        value={locale}
                        options={[
                          ['en', 'English'],
                          ['zh-CN', '简体中文'],
                        ]}
                        onChange={(v) => setLocale(v as Locale)}
                      />
                    }
                  />
                </div>
              </section>

              <section>
                <SectionHeader
                  icon={<SlidersHorizontal className="size-3.5 text-blue-500" />}
                  title={t('分析与内容 Diff 规则', 'Analysis & Content Diff Rules')}
                />
                <div className="divide-y rounded-lg border bg-card shadow-xs">
                  <div className="grid grid-cols-2 gap-3 px-4 py-3 sm:grid-cols-4">
                    {NUMBER_FIELDS.map(([k, labelZh, labelEn]) => (
                      <label className="text-xs text-muted-foreground" key={k}>
                        <span className="font-medium text-foreground/85">
                          {t(labelZh, labelEn)}
                        </span>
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
                    title={t(
                      '阅后即焚（自动释放本地云端文件）',
                      'Auto-Evict After Diff (Free Local Space)',
                    )}
                    description={t(
                      '本地回退读取完仅云端文档后，自动调用 macOS FileProvider evict 释放本地磁盘占用。',
                      'Automatically evicts macOS File Provider placeholders after reading cloud-only documents via local fallback.',
                    )}
                    control={
                      <Switch
                        aria-label={t(
                          '阅读云端文件后自动释放本地空间',
                          'Auto-evict cloud files after reading',
                        )}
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
                  title={t('系统运行状态与诊断', 'Runtime Status & Diagnostics')}
                  actions={
                    <Badge variant={sseConnected && watcher?.online ? 'success' : 'warning'}>
                      {sseConnected && watcher?.online
                        ? t('实时同步中', 'Live Sync')
                        : t('同步连接中', 'Connecting')}
                    </Badge>
                  }
                />
                <div className="divide-y rounded-lg border bg-card shadow-xs">
                  {perf && (
                    <div className="space-y-2.5 px-4 py-3">
                      <div className="grid grid-cols-2 gap-3 text-xs sm:grid-cols-3 lg:grid-cols-6">
                        <div>
                          <p className="text-muted-foreground">
                            {t('查询 P50 / P95', 'Query P50 / P95')}
                          </p>
                          <b className="mt-0.5 block">
                            {perf.query_p50_ms.toFixed(1)} / {perf.query_p95_ms.toFixed(1)} ms
                          </b>
                        </div>
                        <div>
                          <p className="text-muted-foreground">
                            {t('索引节点', 'Indexed Nodes')}
                          </p>
                          <b className="mt-0.5 block">{formatCount(perf.indexed_nodes)}</b>
                        </div>
                        <div>
                          <p className="text-muted-foreground">
                            {t('本地 DB 占用', 'Local DB Size')}
                          </p>
                          <b className="mt-0.5 block">
                            {perf.storage ? `${perf.storage.total_db_mb.toFixed(1)} MB` : '—'}
                          </b>
                        </div>
                        <div>
                          <p className="text-muted-foreground">
                            {t('内存 (RSS)', 'Memory (RSS)')}
                          </p>
                          <b className="mt-0.5 block">{perf.rss_mb.toFixed(1)} MB</b>
                        </div>
                        <div>
                          <p className="text-muted-foreground">{t('运行时长', 'Uptime')}</p>
                          <b className="mt-0.5 block">
                            {Math.floor(perf.uptime_sec / 3600)}h{' '}
                            {Math.floor(perf.uptime_sec / 60) % 60}m
                          </b>
                        </div>
                        <div>
                          <p className="text-muted-foreground">
                            {t('SSE 客户端', 'SSE Clients')}
                          </p>
                          <b className="mt-0.5 block">{perf.sse_clients}</b>
                        </div>
                      </div>
                      {perf.storage && (
                        <p className="text-[11px] text-muted-foreground">
                          {tf(
                            '目录索引库 {metaMb} MB · 状态与缓存库 {stateMb} MB（事件流水 {events} 条、Diff 缓存 {diffs} 份、Teams 会议 {teams} 场）。每 6 小时自动修剪 >90 天 / 5 万条历史流水与 >200 份 Diff 缓存。',
                            'Index DB {metaMb} MB · State & cache DB {stateMb} MB ({events} events, {diffs} cached diffs, {teams} Teams meetings). Auto-prunes every 6h (>90d / 50k events and >200 cached diffs).',
                            {
                              metaMb: perf.storage.meta_db_mb.toFixed(1),
                              stateMb: perf.storage.state_db_mb.toFixed(1),
                              events: formatCount(perf.storage.update_events_rows),
                              diffs: formatCount(perf.storage.diff_cache_rows),
                              teams: formatCount(perf.storage.teams_meetings_rows),
                            },
                          )}
                        </p>
                      )}
                    </div>
                  )}
                  <SettingRow
                    title={t('模拟变动通知测试', 'Simulated Change Alert Test')}
                    description={t(
                      '发送一条测试事件，验证右上角弹窗、未读红点与通知面板工作正常。',
                      'Send a synthetic change event to verify toast popups, unread badge, and the notification center.',
                    )}
                    control={<TestPush label={t('测试通知', 'Test Alert')} />}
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
