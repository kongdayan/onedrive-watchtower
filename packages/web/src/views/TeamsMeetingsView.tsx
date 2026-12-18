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
import { setActiveView, toast } from '@/store/appSlice';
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
  { label: string; variant: 'success' | 'info' | 'warning' | 'secondary' }
> = {
  available: { label: '有 Transcript', variant: 'success' },
  recap_pending: { label: 'Recap 待查', variant: 'info' },
  recording_only: { label: '仅录屏 · 下音频', variant: 'warning' },
  short_chunk: { label: '过短片段', variant: 'secondary' },
};

function bucketLabel(m: TeamsMeetingRecord): string {
  switch (m.storage_bucket) {
    case 'MyOneDrive':
      return '我的 OneDrive';
    case 'OtherUserOneDrive':
      return '同事 OneDrive';
    case 'SharePointTeamSite':
      return 'SharePoint 团队站点';
    case 'ExternalTenant':
      return `外部 · ${m.tenant_label || '租户'}`;
    case 'ShortChunk':
      return '未导出短片段';
  }
}

export function TeamsMeetingsView() {
  const d = useAppDispatch();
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
        if (!(m.tags ?? []).some((t) => t.toLowerCase() === tagFilter.toLowerCase())) return false;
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
      d(toast(`已扫描本地 Teams 缓存：共 ${res.payload.total} 场会议记录`));
    }
  }

  async function copyApi(url: string) {
    try {
      await navigator.clipboard.writeText(url);
      d(toast('已复制 SharePoint Transcript API 链接'));
    } catch {
      d(toast('复制失败'));
    }
  }

  const stats = data?.stats;
  const kpis = [
    {
      label: '全部会议',
      value: stats?.total ?? 0,
      filter: '',
      icon: Video,
      accent: 'text-blue-500',
    },
    {
      label: '有 Transcript',
      value: stats?.available_transcripts ?? 0,
      filter: 'available',
      icon: FileText,
      accent: 'text-emerald-600',
    },
    {
      label: '仅录屏（下音频）',
      value: stats?.recording_only ?? 0,
      filter: 'recording_only',
      icon: FileAudio,
      accent: 'text-amber-600',
    },
    {
      label: '已本地解读',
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
            <h2>Teams 会议记录与逐字稿解读</h2>
          </div>
          <p className="sub mt-1">
            直接解析本机 Microsoft Teams IndexedDB（含外部 Blob） ·{' '}
            {data?.last_scanned_at
              ? `上次扫描 ${formatTimeShort(data.last_scanned_at)}`
              : '尚未扫描'}
          </p>
        </div>
        <div className="line">
          <a
            href={GREASYFORK_URL}
            target="_blank"
            rel="noreferrer"
            className="inline-flex h-9 items-center gap-1.5 rounded-md border bg-card px-3.5 text-xs font-medium text-muted-foreground shadow-xs transition-colors hover:bg-accent hover:text-foreground"
            title="打开 GreasyFork 安装脚本，在 SharePoint 录屏页或 Teams Recap 页一键导出音频/逐字稿"
          >
            油猴下载脚本
            <ExternalLink className="size-3.5" />
          </a>
          <Button size="sm" variant="outline" disabled={scanning} onClick={() => void handleScan()}>
            {scanning ? <LoaderCircle className="animate-spin" /> : <RefreshCw />}
            {scanning ? '正在扫描…' : '重新扫描本地 Teams'}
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
              key={k.label}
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
          <Search className="absolute left-3 top-2.5 size-4 text-muted-foreground" />
          <Input
            className="pl-9"
            placeholder="搜索会议主题、文件名或组织者…"
            value={query}
            onChange={(e) => setQuery(e.target.value)}
          />
        </div>
        <Choice
          label="逐字稿状态"
          width="w-40"
          value={statusFilter}
          options={[
            ['', '全部状态'],
            ['available', '有 Transcript'],
            ['recap_pending', 'Recap 待查'],
            ['recording_only', '仅录屏（下音频）'],
            ['interpreted', '已本地解读'],
            ['short_chunk', '过短片段'],
          ]}
          onChange={setStatusFilter}
        />
        <Choice
          label="存储归属"
          width="w-48"
          value={bucketFilter}
          options={[
            ['', '全部存储归属'],
            ['internal', '本公司租户（可直接打开）'],
            ['MyOneDrive' satisfies TeamsStorageBucket, '我的 OneDrive'],
            ['OtherUserOneDrive' satisfies TeamsStorageBucket, '同事 OneDrive'],
            ['SharePointTeamSite' satisfies TeamsStorageBucket, 'SharePoint 团队站点'],
            ['ExternalTenant' satisfies TeamsStorageBucket, '外部租户（需跨组织权限）'],
          ]}
          onChange={setBucketFilter}
        />
        <Choice
          label="业务 Tag"
          width="w-40"
          value={tagFilter}
          options={[
            ['', '全部业务 Tag'],
            ...tagOptions.map(({ tag, count }): [string, string] => [tag, `${tag} (${count ?? 0})`]),
            ['__untagged__', '未打标签'],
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
            重置筛选
          </Button>
        )}
        <span className="sub ml-auto">
          显示 {formatCount(filtered.length)} / {formatCount(data?.total ?? 0)} 场会议
        </span>
      </div>

      {/* Table */}
      <Card className="overflow-auto">
        {!data && loading ? (
          <Empty busy>正在扫描本机 Teams 会议记录…</Empty>
        ) : data && data.total === 0 ? (
          <div className="flex flex-col items-center gap-3 py-16 text-center">
            <Video className="size-9 text-muted-foreground" />
            <p className="text-sm font-medium">暂未扫描到本机 Microsoft Teams 会议记录</p>
            <p className="sub max-w-md">
              {data.indexed_db_path
                ? `当前路径：${data.indexed_db_path}`
                : '未自动探测到 Teams IndexedDB 目录，可前往配置页手动指定路径。'}
            </p>
            <div className="line">
              <Button size="sm" disabled={scanning} onClick={() => void handleScan()}>
                <RefreshCw className={scanning ? 'animate-spin' : ''} />
                扫描本地 Teams
              </Button>
              <Button size="sm" variant="outline" onClick={() => d(setActiveView('settings'))}>
                <Settings2 />
                配置 Teams 缓存路径
              </Button>
            </div>
          </div>
        ) : (
          <Table className="table-fixed" style={{ minWidth: minTableWidth }}>
            <TableColGroup columns={columns} />
            <TableHeader>
              <TableRow>
                {[
                  ['time', '会议时间 / 时长', ''],
                  ['title', '会议主题', ''],
                  ['status', 'Transcript 状态', ''],
                  ['owner', '组织者 / 归属', ''],
                  ['links', '在线回放与链接', ''],
                  ['action', '解读', 'text-right'],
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
                      <p className="sub mt-0.5">{m.duration ? `时长 ${m.duration}` : '—'}</p>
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
                            title="点击编辑该会议或同主题系列的业务 Tag"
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
                              ? `为同主题系列（共 ${m.series_count} 场）设置业务 Tag`
                              : '为该会议设置业务 Tag'
                          }
                          className="inline-flex items-center gap-1 rounded-full border border-dashed border-border px-2 py-0.5 text-[11px] text-muted-foreground transition-colors hover:border-primary/40 hover:text-primary"
                        >
                          <Tag className="size-2.5" />
                          <span>{(m.tags?.length ?? 0) > 0 ? '编辑' : '打 Tag'}</span>
                        </button>
                      </div>
                    </TableCell>
                    <TableCell>
                      <div className="flex flex-wrap items-center gap-1">
                        <Badge variant={badge.variant}>{badge.label}</Badge>
                        {m.has_local_transcript && <Badge variant="purple">已解读</Badge>}
                      </div>
                    </TableCell>
                    <TableCell>
                      <div className="truncate" title={m.storage_owner || m.organizer}>
                        {m.organizer || m.storage_owner || '—'}
                      </div>
                      {m.storage_bucket === 'ExternalTenant' ? (
                        <p
                          className="mt-0.5 inline-flex items-center gap-1 text-[11px] font-medium text-amber-700 dark:text-amber-400"
                          title={`该录屏存储在外部租户（${m.tenant_label || '外部组织'}），公司账号直开 SharePoint 可能报 AADSTS50020，需外部组织开通访客权限或请组织者分享`}
                        >
                          <AlertTriangle className="size-3 shrink-0" />
                          <span className="truncate">{bucketLabel(m)} · 跨租户受限</span>
                        </p>
                      ) : (
                        <p className="sub mt-0.5 truncate">{bucketLabel(m)}</p>
                      )}
                    </TableCell>
                    <TableCell>
                      <div className="flex items-center gap-1.5 whitespace-nowrap">
                        {playUrl && (
                          <a
                            href={playUrl}
                            target="_blank"
                            rel="noreferrer"
                            title="打开 SharePoint Stream 播放页（配合油猴脚本可下载音频或逐字稿）"
                            className="inline-flex h-7 shrink-0 items-center gap-1 rounded-md border bg-background px-2 text-xs font-medium transition-colors hover:bg-accent"
                          >
                            <Play className="size-3 text-blue-500" />
                            回放
                            <ExternalLink className="size-2.5 opacity-60" />
                          </a>
                        )}
                        {m.teams_recap_url && (
                          <a
                            href={m.teams_recap_url}
                            target="_blank"
                            rel="noreferrer"
                            title="在浏览器打开 Teams Web Recap 页"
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
                            title="复制 SharePoint Transcript API 永久直链"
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
                        {m.has_local_transcript ? '查看解读' : '解读 / 详情'}
                      </Button>
                    </TableCell>
                  </TableRow>
                );
              })}
            </TableBody>
          </Table>
        )}
        {data && data.total > 0 && !filtered.length && (
          <Empty>没有符合当前筛选条件的会议记录</Empty>
        )}
      </Card>
    </div>
  );
}
