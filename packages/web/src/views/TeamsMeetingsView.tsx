import { useEffect, useMemo, useState } from 'react';
import {
  AlertTriangle,
  Copy,
  ExternalLink,
  FileAudio,
  FileText,
  LoaderCircle,
  MessageSquareText,
  Play,
  RefreshCw,
  Search,
  Settings2,
  Sparkles,
  Tag,
  Video,
} from 'lucide-react';
import type { TeamsMeetingRecord, TeamsStorageBucket, TeamsTranscriptStatus } from '@watchtower/shared';
import { useAppDispatch, useAppSelector } from '@/store/hooks';
import { openSettings, toast } from '@/store/appSlice';
import {
  fetchTeamsMeetings,
  openTeamsMeeting,
  openTeamsTagDialog,
  scanTeamsMeetings,
} from '@/store/teamsSlice';
import { Choice, Empty } from '@/components/Common';
import { collectTagSuggestions } from '@/lib/tags';
import { Button } from '@/components/ui/button';
import { Badge } from '@/components/ui/badge';
import { Card } from '@/components/ui/card';
import { Input } from '@/components/ui/input';
import {
  Table,
  TableBody,
  TableCell,
  TableColGroup,
  TableHead,
  TableHeader,
  TableRow,
} from '@/components/ui/table';
import { useResizableColumns, type ResizableColumnDef } from '@/lib/tableColumns';
import { useI18n } from '@/lib/i18n';
import { cn, formatCount, formatTimeShort, formatTimestamp } from '@/lib/utils';

const TEAMS_COLUMNS: readonly ResizableColumnDef[] = [
  { key: 'time', defaultWidth: 164, minWidth: 130 },
  { key: 'title', minWidth: 260 },
  { key: 'status', defaultWidth: 152, minWidth: 120 },
  { key: 'owner', defaultWidth: 210, minWidth: 140 },
  { key: 'links', defaultWidth: 252, minWidth: 200 },
  { key: 'action', defaultWidth: 128, minWidth: 104 },
];

const GREASYFORK_URL = 'https://greasyfork.org/zh-CN/scripts/593870-teams-transcript-exporter';

const STATUS_BADGE: Record<
  TeamsTranscriptStatus,
  { zh: string; en: string; variant: 'success' | 'info' | 'warning' | 'secondary' }
> = {
  available: { zh: '有 Transcript', en: 'Transcript Available', variant: 'success' },
  recap_pending: { zh: 'Recap 待查', en: 'Recap Pending', variant: 'info' },
  recording_only: { zh: '仅录屏 · 下音频', en: 'Recording Only', variant: 'warning' },
  short_chunk: { zh: '过短片段', en: 'Short Clip', variant: 'secondary' },
};

function bucketLabel(m: TeamsMeetingRecord, isEn: boolean): string {
  switch (m.storage_bucket) {
    case 'MyOneDrive':
      return isEn ? 'My OneDrive' : '我的 OneDrive';
    case 'OtherUserOneDrive':
      return isEn ? "Colleague's OneDrive" : '同事 OneDrive';
    case 'SharePointTeamSite':
      return isEn ? 'SharePoint Team Site' : 'SharePoint 团队站点';
    case 'ExternalTenant':
      return isEn
        ? `External · ${m.tenant_label || 'Tenant'}`
        : `外部 · ${m.tenant_label || '租户'}`;
    case 'ShortChunk':
      return isEn ? 'Unexported Short Clip' : '未导出短片段';
  }
}

export function TeamsMeetingsView() {
  const d = useAppDispatch();
  const { isEn, t, tf } = useI18n();
  const { data, loading, scanning } = useAppSelector((s) => s.teams);
  const [query, setQuery] = useState('');
  const [statusFilter, setStatusFilter] = useState('');
  const [bucketFilter, setBucketFilter] = useState('');
  const [tagFilter, setTagFilter] = useState('');
  const { columns, minTableWidth, setColumnWidth, resetColumn } = useResizableColumns(
    'teams-meetings',
    TEAMS_COLUMNS,
  );

  useEffect(() => {
    if (!data && !loading) void d(fetchTeamsMeetings());
  }, [d, data, loading]);

  const tagOptions = useMemo(() => {
    const items = data?.items ?? [];
    return collectTagSuggestions(items.map((m) => ({ tags: m.tags ?? [] })));
  }, [data]);

  const filtered = useMemo(() => {
    const items = data?.items ?? [];
    const q = query.trim().toLowerCase();
    return items.filter((m) => {
      if (statusFilter === 'interpreted') {
        if (!m.has_local_transcript) return false;
      } else if (statusFilter && m.transcript_status !== statusFilter) {
        return false;
      }
      if (bucketFilter === 'internal') {
        if (m.storage_bucket === 'ExternalTenant' || m.storage_bucket === 'ShortChunk') return false;
      } else if (bucketFilter && m.storage_bucket !== bucketFilter) return false;
      if (tagFilter === '__untagged__') {
        if ((m.tags?.length ?? 0) > 0) return false;
      } else if (tagFilter) {
        if (!(m.tags ?? []).some((tag) => tag.toLowerCase() === tagFilter.toLowerCase()))
          return false;
      }
      if (q) {
        const hay = `${m.title} ${m.file_title} ${m.organizer} ${m.storage_owner} ${m.tenant_label} ${(m.tags ?? []).join(' ')}`.toLowerCase();
        if (!hay.includes(q)) return false;
      }
      return true;
    });
  }, [data, query, statusFilter, bucketFilter, tagFilter]);

  async function handleScan() {
    const res = await d(scanTeamsMeetings());
    if (scanTeamsMeetings.fulfilled.match(res)) {
      d(
        toast(
          tf(
            '已扫描本地 Teams 缓存：共 {total} 场会议记录',
            'Scanned local Teams cache: {total} meetings found',
            { total: res.payload.total },
          ),
        ),
      );
    }
  }

  async function copyApi(url: string) {
    try {
      await navigator.clipboard.writeText(url);
      d(toast(t('已复制 SharePoint Transcript API 链接', 'Copied SharePoint Transcript API link')));
    } catch {
      d(toast(t('复制失败', 'Copy failed')));
    }
  }

  const stats = data?.stats;
  const kpis = [
    {
      key: 'all',
      label: t('全部会议', 'All Meetings'),
      value: stats?.total ?? 0,
      filter: '',
      icon: Video,
      accent: 'text-blue-500',
    },
    {
      key: 'available',
      label: t('有 Transcript', 'Transcript Available'),
      value: stats?.available_transcripts ?? 0,
      filter: 'available',
      icon: FileText,
      accent: 'text-emerald-600',
    },
    {
      key: 'recording_only',
      label: t('仅录屏（下音频）', 'Recording Only'),
      value: stats?.recording_only ?? 0,
      filter: 'recording_only',
      icon: FileAudio,
      accent: 'text-amber-600',
    },
    {
      key: 'interpreted',
      label: t('已本地解读', 'Interpreted'),
      value: stats?.local_interpreted ?? 0,
      filter: 'interpreted',
      icon: Sparkles,
      accent: 'text-violet-600',
    },
  ];

  return (
    <div className="page">
      <div className="heading">
        <div>
          <div className="line">
            <Video className="size-5 text-blue-500" />
            <h2>{t('Teams 会议记录与逐字稿解读', 'Teams Meetings & Transcripts')}</h2>
          </div>
          <p className="sub mt-1">
            {t(
              '直接解析本机 Microsoft Teams IndexedDB（含外部 Blob）',
              'Directly parses local Microsoft Teams IndexedDB (including external Blobs)',
            )}{' '}
            ·{' '}
            {data?.last_scanned_at
              ? tf('上次扫描 {time}', 'Last scanned {time}', {
                  time: formatTimeShort(data.last_scanned_at),
                })
              : t('尚未扫描', 'Not scanned yet')}
          </p>
        </div>
        <div className="line">
          <a
            href={GREASYFORK_URL}
            target="_blank"
            rel="noreferrer"
            className="inline-flex h-7 items-center gap-1.5 rounded-md border bg-card px-2.5 text-xs font-medium text-muted-foreground shadow-xs transition-colors hover:bg-accent hover:text-foreground"
            title={t(
              '打开 GreasyFork 安装脚本，在 SharePoint 录屏页或 Teams Recap 页一键导出音频/逐字稿',
              'Install the GreasyFork userscript to export audio or transcripts from SharePoint or Teams Recap pages',
            )}
          >
            {t('油猴下载脚本', 'Userscript')}
            <ExternalLink className="size-3.5" />
          </a>
          <Button size="sm" variant="outline" disabled={scanning} onClick={() => void handleScan()}>
            {scanning ? <LoaderCircle className="animate-spin" /> : <RefreshCw />}
            {scanning ? t('正在扫描…', 'Scanning…') : t('重新扫描本地 Teams', 'Rescan Local Teams')}
          </Button>
        </div>
      </div>

      {/* KPI Cards (clickable quick filter) */}
      <div className="grid grid-cols-2 gap-3.5 lg:grid-cols-4">
        {kpis.map((k) => {
          const Icon = k.icon;
          const active = statusFilter === k.filter;
          return (
            <button
              key={k.key}
              type="button"
              onClick={() => setStatusFilter(active && k.filter ? '' : k.filter)}
              className={cn(
                'rounded-xl border bg-card px-5 py-4 text-left shadow-xs transition-colors hover:border-border/90 hover:bg-card/80',
                active && 'border-blue-500/45 bg-blue-500/[0.04]',
              )}
            >
              <div className="sub flex items-center gap-1.5">
                <Icon className={cn('size-3.5', k.accent)} />
                <span>{k.label}</span>
              </div>
              <strong className="mt-2 block text-2xl font-semibold tracking-tight">
                {formatCount(k.value)}
              </strong>
            </button>
          );
        })}
      </div>

      {/* Filter bar */}
      <div className="line">
        <div className="relative min-w-56 flex-1 max-w-sm">
          <Search className="absolute left-2.5 top-2 size-3.5 text-muted-foreground" />
          <Input
            className="pl-8"
            placeholder={t('搜索会议主题、文件名或组织者…', 'Search meeting title, file, or organizer…')}
            value={query}
            onChange={(e) => setQuery(e.target.value)}
          />
        </div>
        <Choice
          label={t('逐字稿状态', 'Transcript status')}
          width="w-40"
          value={statusFilter}
          options={[
            ['', t('全部状态', 'All statuses')],
            ['available', t('有 Transcript', 'Transcript Available')],
            ['recap_pending', t('Recap 待查', 'Recap Pending')],
            ['recording_only', t('仅录屏（下音频）', 'Recording Only')],
            ['interpreted', t('已本地解读', 'Interpreted')],
            ['short_chunk', t('过短片段', 'Short Clip')],
          ]}
          onChange={setStatusFilter}
        />
        <Choice
          label={t('存储归属', 'Storage location')}
          width="w-48"
          value={bucketFilter}
          options={[
            ['', t('全部存储归属', 'All storage locations')],
            ['internal', t('本公司租户（可直接打开）', 'Internal Tenant (Direct Access)')],
            ['MyOneDrive' satisfies TeamsStorageBucket, t('我的 OneDrive', 'My OneDrive')],
            [
              'OtherUserOneDrive' satisfies TeamsStorageBucket,
              t('同事 OneDrive', "Colleague's OneDrive"),
            ],
            [
              'SharePointTeamSite' satisfies TeamsStorageBucket,
              t('SharePoint 团队站点', 'SharePoint Team Site'),
            ],
            [
              'ExternalTenant' satisfies TeamsStorageBucket,
              t('外部租户（需跨组织权限）', 'External Tenant'),
            ],
          ]}
          onChange={setBucketFilter}
        />
        <Choice
          label={t('业务 Tag', 'Tag')}
          width="w-40"
          value={tagFilter}
          options={[
            ['', t('全部业务 Tag', 'All Tags')],
            ...tagOptions.map(({ tag, count }): [string, string] => [tag, `${tag} (${count ?? 0})`]),
            ['__untagged__', t('未打标签', 'Untagged')],
          ]}
          onChange={setTagFilter}
        />
        {(query || statusFilter || bucketFilter || tagFilter) && (
          <Button
            size="sm"
            variant="ghost"
            onClick={() => {
              setQuery('');
              setStatusFilter('');
              setBucketFilter('');
              setTagFilter('');
            }}
          >
            {t('重置筛选', 'Reset filters')}
          </Button>
        )}
        <span className="sub ml-auto">
          {tf('显示 {shown} / {total} 场会议', 'Showing {shown} / {total} meetings', {
            shown: formatCount(filtered.length),
            total: formatCount(data?.total ?? 0),
          })}
        </span>
      </div>

      {/* Table */}
      <Card className="overflow-auto">
        {!data && loading ? (
          <Empty busy>{t('正在扫描本机 Teams 会议记录…', 'Scanning local Teams meetings…')}</Empty>
        ) : data && data.total === 0 ? (
          <div className="flex flex-col items-center gap-3 py-16 text-center">
            <Video className="size-9 text-muted-foreground" />
            <p className="text-sm font-medium">
              {t('暂未扫描到本机 Microsoft Teams 会议记录', 'No local Microsoft Teams meetings found')}
            </p>
            <p className="sub max-w-md">
              {data.indexed_db_path
                ? tf('当前路径：{path}', 'Current path: {path}', { path: data.indexed_db_path })
                : t(
                    '未自动探测到 Teams IndexedDB 目录，可前往配置页手动指定路径。',
                    'Could not auto-detect the Teams IndexedDB directory. Set it manually in Settings.',
                  )}
            </p>
            <div className="line">
              <Button size="sm" disabled={scanning} onClick={() => void handleScan()}>
                <RefreshCw className={scanning ? 'animate-spin' : ''} />
                {t('扫描本地 Teams', 'Scan Local Teams')}
              </Button>
              <Button size="sm" variant="outline" onClick={() => d(openSettings('teams'))}>
                <Settings2 />
                {t('配置 Teams 缓存路径', 'Configure Teams Cache Path')}
              </Button>
            </div>
          </div>
        ) : (
          <Table className="table-fixed" style={{ minWidth: minTableWidth }}>
            <TableColGroup columns={columns} />
            <TableHeader>
              <TableRow>
                {[
                  ['time', t('会议时间 / 时长', 'Time / Duration'), ''],
                  ['title', t('会议主题', 'Meeting'), ''],
                  ['status', t('Transcript 状态', 'Transcript'), ''],
                  ['owner', t('组织者 / 归属', 'Organizer / Storage'), ''],
                  ['links', t('在线回放与链接', 'Links'), ''],
                  ['action', t('解读', 'Insights'), 'text-right'],
                ].map(([key, label, cls], idx, arr) => {
                  const col = columns[idx];
                  return (
                    <TableHead
                      key={key}
                      className={cls}
                      resizable={idx < arr.length - 1}
                      minWidth={col?.minWidth}
                      maxWidth={col?.maxWidth}
                      onResizeWidth={(w) => setColumnWidth(key!, w)}
                      onResetWidth={() => resetColumn(key!)}
                    >
                      {label}
                    </TableHead>
                  );
                })}
              </TableRow>
            </TableHeader>
            <TableBody>
              {filtered.map((m) => {
                const badge = STATUS_BADGE[m.transcript_status];
                const playUrl = m.recording_share_url || m.recording_web_url;
                return (
                  <TableRow key={m.id}>
                    <TableCell>
                      <div className="font-medium">
                        {m.timestamp_ms ? formatTimestamp(m.timestamp_ms / 1000) : '—'}
                      </div>
                      <p className="sub mt-0.5">
                        {m.duration
                          ? tf('时长 {duration}', 'Duration {duration}', { duration: m.duration })
                          : '—'}
                      </p>
                    </TableCell>
                    <TableCell>
                      <button
                        type="button"
                        onClick={() => d(openTeamsMeeting(m.id))}
                        className="block w-full truncate text-left font-medium hover:text-primary hover:underline"
                        title={m.title}
                      >
                        {m.title}
                      </button>
                      <p
                        className="sub mt-0.5 truncate"
                        title={m.transcript_summary_preview || m.file_title}
                      >
                        {m.transcript_summary_preview || m.file_title || m.conv_topic || '—'}
                      </p>
                      <div className="mt-1.5 flex flex-wrap items-center gap-1">
                        {(m.tags ?? []).map((tag) => (
                          <button
                            key={tag}
                            type="button"
                            onClick={() => d(openTeamsTagDialog(m.id))}
                            title={t(
                              '点击编辑该会议或同主题系列的业务 Tag',
                              'Edit tags for this meeting or series',
                            )}
                            className="inline-flex max-w-36 items-center gap-1 rounded-full border border-primary/25 bg-primary/10 px-2 py-0.5 text-[11px] font-medium text-primary transition-colors hover:bg-primary/18"
                          >
                            <Tag className="size-2.5 shrink-0" />
                            <span className="truncate">{tag}</span>
                          </button>
                        ))}
                        <button
                          type="button"
                          onClick={() => d(openTeamsTagDialog(m.id))}
                          title={
                            (m.series_count ?? 1) > 1
                              ? tf(
                                  '为同主题系列（共 {count} 场）设置业务 Tag',
                                  'Set tags for this series ({count} meetings)',
                                  { count: m.series_count ?? 1 },
                                )
                              : t('为该会议设置业务 Tag', 'Set tags for this meeting')
                          }
                          className="inline-flex items-center gap-1 rounded-full border border-dashed border-border px-2 py-0.5 text-[11px] text-muted-foreground transition-colors hover:border-primary/40 hover:text-primary"
                        >
                          <Tag className="size-2.5" />
                          <span>
                            {(m.tags?.length ?? 0) > 0 ? t('编辑', 'Edit') : t('打 Tag', 'Add Tag')}
                          </span>
                        </button>
                      </div>
                    </TableCell>
                    <TableCell>
                      <div className="flex flex-wrap items-center gap-1">
                        <Badge variant={badge.variant}>{t(badge.zh, badge.en)}</Badge>
                        {m.has_local_transcript && (
                          <Badge variant="purple">{t('已解读', 'Interpreted')}</Badge>
                        )}
                      </div>
                    </TableCell>
                    <TableCell>
                      <div className="truncate" title={m.storage_owner || m.organizer}>
                        {m.organizer || m.storage_owner || '—'}
                      </div>
                      {m.storage_bucket === 'ExternalTenant' ? (
                        <p
                          className="mt-0.5 inline-flex items-center gap-1 text-[11px] font-medium text-amber-700 dark:text-amber-400"
                          title={tf(
                            '该录屏存储在外部租户（{tenant}），公司账号直开 SharePoint 可能报 AADSTS50020，需外部组织开通访客权限或请组织者分享',
                            'Stored in an external tenant ({tenant}). Opening SharePoint directly may fail with AADSTS50020 unless guest access is granted or the organizer shares it.',
                            { tenant: m.tenant_label || t('外部组织', 'External org') },
                          )}
                        >
                          <AlertTriangle className="size-3 shrink-0" />
                          <span className="truncate">
                            {bucketLabel(m, isEn)} · {t('跨租户受限', 'Cross-tenant restricted')}
                          </span>
                        </p>
                      ) : (
                        <p className="sub mt-0.5 truncate">{bucketLabel(m, isEn)}</p>
                      )}
                    </TableCell>
                    <TableCell>
                      <div className="flex items-center gap-1.5 whitespace-nowrap">
                        {playUrl && (
                          <a
                            href={playUrl}
                            target="_blank"
                            rel="noreferrer"
                            title={t(
                              '打开 SharePoint Stream 播放页（配合油猴脚本可下载音频或逐字稿）',
                              'Open SharePoint Stream playback (use the userscript to export audio or transcript)',
                            )}
                            className="inline-flex h-7 shrink-0 items-center gap-1 rounded-md border bg-background px-2 text-xs font-medium transition-colors hover:bg-accent"
                          >
                            <Play className="size-3 text-blue-500" />
                            {t('回放', 'Play')}
                            <ExternalLink className="size-2.5 opacity-60" />
                          </a>
                        )}
                        {m.teams_recap_url && (
                          <a
                            href={m.teams_recap_url}
                            target="_blank"
                            rel="noreferrer"
                            title={t('在浏览器打开 Teams Web Recap 页', 'Open Teams Web Recap in browser')}
                            className="inline-flex h-7 shrink-0 items-center gap-1 rounded-md border bg-background px-2 text-xs font-medium text-muted-foreground transition-colors hover:bg-accent hover:text-foreground"
                          >
                            Recap
                            <ExternalLink className="size-2.5 opacity-60" />
                          </a>
                        )}
                        {m.transcript_api_url && (
                          <Button
                            size="xs"
                            variant="ghost"
                            className="shrink-0 px-2"
                            title={t(
                              '复制 SharePoint Transcript API 永久直链',
                              'Copy permanent SharePoint Transcript API URL',
                            )}
                            onClick={() => void copyApi(m.transcript_api_url)}
                          >
                            <Copy className="size-3" />
                            API
                          </Button>
                        )}
                      </div>
                    </TableCell>
                    <TableCell className="text-right">
                      <Button
                        size="xs"
                        variant={m.has_local_transcript ? 'default' : 'outline'}
                        onClick={() => d(openTeamsMeeting(m.id))}
                      >
                        <MessageSquareText className="size-3" />
                        {m.has_local_transcript
                          ? t('查看解读', 'View Summary')
                          : t('解读 / 详情', 'Details')}
                      </Button>
                    </TableCell>
                  </TableRow>
                );
              })}
            </TableBody>
          </Table>
        )}
        {data && data.total > 0 && !filtered.length && (
          <Empty>{t('没有符合当前筛选条件的会议记录', 'No meetings match the current filters')}</Empty>
        )}
      </Card>
    </div>
  );
}
