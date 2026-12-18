import { useEffect, useMemo, useRef, useState, type KeyboardEvent } from 'react';
import {
  Activity,
  CheckCircle2,
  Clock,
  Cloud,
  Columns2,
  Compass,
  Database,
  ExternalLink,
  Eye,
  FileText,
  FolderTree,
  Grid2X2,
  LoaderCircle,
  NotebookText,
  Search,
  Settings2,
  Sparkles,
  Star,
  Video,
  X,
  Zap,
} from 'lucide-react';
import type { TeamsMeetingRecord, TreeItem } from '@watchtower/shared';
import { api } from '@/api/client';
import { useAppDispatch, useAppSelector } from '@/store/hooks';
import {
  openDiff,
  openWatch,
  setActiveView,
  setSearchOpen,
  type View,
} from '@/store/appSlice';
import { jumpToItem, smartSearch } from '@/store/finderSlice';
import { fetchTeamsMeetings, openTeamsMeeting } from '@/store/teamsSlice';
import { FileIcon } from '@/components/Common';
import { Badge } from '@/components/ui/badge';
import { Button } from '@/components/ui/button';
import { Dialog, DialogContent, DialogDescription, DialogTitle } from '@/components/ui/dialog';
import { canDiff, cn, formatBytes } from '@/lib/utils';

type ScopeTab = 'all' | 'files' | 'teams';

const EMPTY_TEAMS: TeamsMeetingRecord[] = [];

const VIEW_COMMANDS: Array<{
  view: View;
  label: string;
  keywords: string;
  shortcut: string;
  icon: typeof Activity;
}> = [
  { view: 'pulse', label: '业务脉搏', keywords: 'pulse 脉搏 tag 首页 概览', shortcut: 'G P', icon: Activity },
  { view: 'matrix', label: '团队热力矩阵', keywords: 'matrix 热力 矩阵 成员 团队', shortcut: 'G M', icon: Grid2X2 },
  { view: 'updates', label: '实时更新流', keywords: 'updates live 实时 更新 动态 流', shortcut: 'G U', icon: Zap },
  { view: 'digest', label: '周报 / 简报', keywords: 'digest 周报 简报 晨会 汇报', shortcut: 'G D', icon: NotebookText },
  { view: 'finder', label: 'OneDrive 云盘', keywords: 'finder onedrive 云盘 目录 文件', shortcut: 'G F', icon: FolderTree },
  { view: 'teams', label: 'Teams 会议', keywords: 'teams 会议 录屏 逐字稿 transcript', shortcut: 'G T', icon: Video },
  { view: 'watchlist', label: '已关注列表', keywords: 'watchlist 关注 收藏 tag 管理', shortcut: 'G W', icon: Star },
  { view: 'settings', label: '数据源与配置', keywords: 'settings 配置 设置 路径 sharepoint', shortcut: 'G S', icon: Settings2 },
];

function formatMeetingTime(iso: string, ms: number): string {
  const ts = ms || (iso ? Date.parse(iso) : 0);
  if (!ts) return '—';
  const d = new Date(ts);
  const pad = (n: number) => String(n).padStart(2, '0');
  return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())} ${pad(d.getHours())}:${pad(d.getMinutes())}`;
}

function statusBadge(status: TeamsMeetingRecord['transcript_status']) {
  switch (status) {
    case 'available':
      return <Badge variant="success">有 Transcript</Badge>;
    case 'recap_pending':
      return <Badge variant="warning">Recap 待查</Badge>;
    case 'recording_only':
      return <Badge variant="secondary">仅录屏</Badge>;
    default:
      return <Badge variant="outline">短片段</Badge>;
  }
}

type FlatRow =
  | { kind: 'view'; id: string; command: (typeof VIEW_COMMANDS)[number] }
  | { kind: 'file'; id: string; item: TreeItem }
  | { kind: 'team'; id: string; meeting: TeamsMeetingRecord };

export function GlobalSearchDialog() {
  const d = useAppDispatch();
  const open = useAppSelector((s) => s.app.searchOpen);
  const watches = useAppSelector((s) => s.watchlist.items);
  const teamsList = useAppSelector((s) => s.teams.data?.items ?? EMPTY_TEAMS);
  const maxDiffMb = useAppSelector((s) => s.settings.settings?.maxDiffFileSizeMb);

  const [query, setQuery] = useState('');
  const [tab, setTab] = useState<ScopeTab>('all');
  const [loading, setLoading] = useState(false);
  const [fileResults, setFileResults] = useState<TreeItem[]>([]);
  const [teamResults, setTeamResults] = useState<TeamsMeetingRecord[]>([]);
  const [elapsedMs, setElapsedMs] = useState<number | null>(null);
  const [activeIdx, setActiveIdx] = useState(0);

  const inputRef = useRef<HTMLInputElement>(null);
  const rowRefs = useRef(new Map<string, HTMLElement>());
  const reqSeq = useRef(0);

  useEffect(() => {
    if (!open) return;
    if (!teamsList.length) void d(fetchTeamsMeetings());
    requestAnimationFrame(() => inputRef.current?.select());
  }, [open, teamsList.length, d]);

  useEffect(() => {
    if (!open) return;
    const trimmed = query.trim();
    if (!trimmed) {
      reqSeq.current += 1;
      setFileResults([]);
      setTeamResults([]);
      setElapsedMs(null);
      setLoading(false);
      setActiveIdx(0);
      return;
    }

    const seq = ++reqSeq.current;
    setLoading(true);
    const timer = setTimeout(async () => {
      try {
        const [filesRes, teamsRes] = await Promise.all([
          api.search(trimmed, 25).catch(() => ({ items: [] as TreeItem[], truncated: false, elapsed_ms: 0 })),
          api.searchTeams(trimmed, 20).catch(() => ({ items: [] as TeamsMeetingRecord[], elapsed_ms: 0 })),
        ]);
        if (seq !== reqSeq.current) return;
        setFileResults(filesRes.items);
        setTeamResults(teamsRes.items);
        setElapsedMs(Math.round((Math.max(filesRes.elapsed_ms, teamsRes.elapsed_ms) || 0) * 10) / 10);
        setActiveIdx(0);
      } finally {
        if (seq === reqSeq.current) setLoading(false);
      }
    }, 150);
    return () => clearTimeout(timer);
  }, [open, query]);

  const trimmed = query.trim();
  const showFiles = tab === 'all' || tab === 'files';
  const showTeams = tab === 'all' || tab === 'teams';

  const matchedViews = useMemo(() => {
    if (!trimmed || tab !== 'all') return [];
    const q = trimmed.toLowerCase();
    return VIEW_COMMANDS.filter(
      (v) => v.label.toLowerCase().includes(q) || v.keywords.toLowerCase().includes(q),
    );
  }, [trimmed, tab]);

  const flatRows = useMemo<FlatRow[]>(() => {
    const out: FlatRow[] = [];
    for (const command of matchedViews) out.push({ kind: 'view', id: `v:${command.view}`, command });
    if (showFiles) {
      for (const item of fileResults) out.push({ kind: 'file', id: `f:${item.id}`, item });
    }
    if (showTeams) {
      for (const meeting of teamResults) out.push({ kind: 'team', id: `t:${meeting.id}`, meeting });
    }
    return out;
  }, [matchedViews, showFiles, showTeams, fileResults, teamResults]);

  const activeRow = flatRows[activeIdx];

  useEffect(() => {
    if (!activeRow) return;
    const node = rowRefs.current.get(activeRow.id);
    if (node && typeof node.scrollIntoView === 'function') {
      node.scrollIntoView({ block: 'nearest' });
    }
  }, [activeRow]);

  function dismissOverlays(keep?: 'diff' | 'teams') {
    d(setSearchOpen(false));
    d(openWatch(null));
    if (keep !== 'diff') d(openDiff(null));
    if (keep !== 'teams') d(openTeamsMeeting(null));
  }

  function openView(view: View) {
    dismissOverlays();
    d(setActiveView(view));
  }

  function openFileLocation(item: TreeItem) {
    dismissOverlays();
    d(jumpToItem(item.id));
  }

  function openFileInspect(item: TreeItem, tabMode: 'diff' | 'preview') {
    dismissOverlays('diff');
    d(openDiff({ id: item.id, tab: tabMode, path: item.path }));
  }

  function openMeetingDetail(meeting: TeamsMeetingRecord) {
    dismissOverlays('teams');
    d(openTeamsMeeting(meeting.id));
  }

  function onKeyDown(e: KeyboardEvent<HTMLInputElement>) {
    if (!flatRows.length) return;
    if (e.key === 'ArrowDown') {
      e.preventDefault();
      setActiveIdx((idx) => (idx + 1) % flatRows.length);
    } else if (e.key === 'ArrowUp') {
      e.preventDefault();
      setActiveIdx((idx) => (idx - 1 + flatRows.length) % flatRows.length);
    } else if (e.key === 'Enter') {
      const current = flatRows[activeIdx];
      if (!current) return;
      e.preventDefault();
      if (current.kind === 'view') openView(current.command.view);
      else if (current.kind === 'file') openFileLocation(current.item);
      else openMeetingDetail(current.meeting);
    }
  }

  const visibleFiles = showFiles ? fileResults : [];
  const visibleTeams = showTeams ? teamResults : [];

  return (
    <Dialog open={open} onOpenChange={(v) => d(setSearchOpen(v))}>
      <DialogContent className="flex max-h-[82vh] w-[94vw] max-w-2xl flex-col gap-0 overflow-hidden p-0">
        <DialogTitle className="sr-only">全局快速搜索 OneDrive 文件、Teams 会议与页面</DialogTitle>
        <DialogDescription className="sr-only">
          跨云盘目录索引、本地 Teams 会议逐字稿与页面导航的实时命令面板
        </DialogDescription>

        {/* Search Input Header */}
        <div className="flex items-center gap-2.5 border-b px-4 py-3 pr-11">
          {loading ? (
            <LoaderCircle className="size-4 shrink-0 animate-spin text-blue-500" />
          ) : (
            <Search className="size-4 shrink-0 text-muted-foreground" />
          )}
          <input
            ref={inputRef}
            id="command-search-input"
            type="text"
            role="combobox"
            aria-expanded={flatRows.length > 0}
            aria-controls="command-search-listbox"
            aria-activedescendant={activeRow ? `cmd-opt-${activeRow.id}` : undefined}
            value={query}
            onChange={(e) => setQuery(e.target.value)}
            onKeyDown={onKeyDown}
            placeholder="搜索 OneDrive 文件/目录、Teams 会议或输入页面名跳转…"
            className="min-w-0 flex-1 bg-transparent text-sm outline-none placeholder:text-muted-foreground"
            autoComplete="off"
          />
          {query && (
            <button
              type="button"
              aria-label="清空搜索词"
              onClick={() => {
                setQuery('');
                inputRef.current?.focus();
              }}
              className="rounded-md p-1 text-muted-foreground hover:bg-muted hover:text-foreground"
            >
              <X className="size-3.5" />
            </button>
          )}
        </div>

        {/* Scope Filter Pills */}
        <div className="flex flex-wrap items-center justify-between gap-2 border-b bg-muted/25 px-4 py-2 text-xs">
          <div className="flex items-center gap-1.5" role="tablist" aria-label="搜索范围">
            {(
              [
                ['all', `全部${trimmed ? ` (${matchedViews.length + fileResults.length + teamResults.length})` : ''}`],
                ['files', `OneDrive 云盘${trimmed ? ` (${fileResults.length})` : ''}`],
                ['teams', `Teams 会议${trimmed ? ` (${teamResults.length})` : ''}`],
              ] as const
            ).map(([key, label]) => (
              <button
                key={key}
                type="button"
                role="tab"
                aria-selected={tab === key}
                onClick={() => {
                  setTab(key);
                  setActiveIdx(0);
                }}
                className={cn(
                  'rounded-full px-2.5 py-1 text-xs font-medium transition-colors',
                  tab === key
                    ? 'bg-primary text-primary-foreground shadow-xs'
                    : 'text-muted-foreground hover:bg-accent hover:text-foreground',
                )}
              >
                {label}
              </button>
            ))}
          </div>
          <span className="text-[11px] text-muted-foreground">
            {elapsedMs !== null ? `耗时 ${elapsedMs} ms · ` : ''}↑↓ 选择 · ↵ 打开 · Esc 关闭
          </span>
        </div>

        {/* Results / Quick Commands Body */}
        <div
          id="command-search-listbox"
          role="listbox"
          aria-label="搜索结果"
          className="min-h-0 flex-1 overflow-y-auto p-3"
        >
          {!trimmed ? (
            <div className="space-y-4">
              <div>
                <p className="mb-2 px-2 text-[11px] font-medium text-muted-foreground">
                  快捷入口
                </p>
                <div className="grid grid-cols-1 gap-2 sm:grid-cols-3">
                  <button
                    type="button"
                    onClick={() => {
                      dismissOverlays();
                      d(setActiveView('finder'));
                      d(smartSearch({ mode: 'recent' }));
                    }}
                    className="flex items-center gap-2 rounded-lg border bg-card px-3 py-2.5 text-left text-xs font-medium transition-colors hover:bg-accent"
                  >
                    <Clock className="size-4 shrink-0 text-blue-500" />
                    <span>最近 72h 变动文件</span>
                  </button>
                  <button
                    type="button"
                    onClick={() => {
                      dismissOverlays();
                      d(setActiveView('finder'));
                      d(smartSearch({ mode: 'large' }));
                    }}
                    className="flex items-center gap-2 rounded-lg border bg-card px-3 py-2.5 text-left text-xs font-medium transition-colors hover:bg-accent"
                  >
                    <Database className="size-4 shrink-0 text-amber-500" />
                    <span>大文件 &gt;50MB</span>
                  </button>
                  <button
                    type="button"
                    onClick={() => openView('updates')}
                    className="flex items-center gap-2 rounded-lg border bg-card px-3 py-2.5 text-left text-xs font-medium transition-colors hover:bg-accent"
                  >
                    <Zap className="size-4 shrink-0 text-emerald-500" />
                    <span>实时更新流</span>
                  </button>
                </div>
              </div>

              {watches.length > 0 && (
                <div>
                  <p className="mb-1.5 px-2 text-[11px] font-medium text-muted-foreground">
                    已关注快捷直达
                  </p>
                  <div className="space-y-0.5">
                    {watches.slice(0, 5).map((w) => (
                      <button
                        key={w.id}
                        type="button"
                        onClick={() => {
                          dismissOverlays();
                          d(jumpToItem(w.item_id));
                        }}
                        className="flex w-full items-center gap-2.5 rounded-lg px-2.5 py-2 text-left text-xs transition-colors hover:bg-muted"
                      >
                        <Star className="size-3.5 shrink-0 fill-amber-400 text-amber-400" />
                        <div className="min-w-0 flex-1">
                          <span className="block truncate font-medium">{w.name}</span>
                          <span className="block truncate text-[11px] text-muted-foreground">
                            {w.path}
                          </span>
                        </div>
                        {w.tags.slice(0, 2).map((t) => (
                          <Badge key={t} variant="secondary" className="text-[10px]">
                            {t}
                          </Badge>
                        ))}
                      </button>
                    ))}
                  </div>
                </div>
              )}

              {teamsList.length > 0 && (
                <div>
                  <p className="mb-1.5 px-2 text-[11px] font-medium text-muted-foreground">
                    最近 Teams 会议
                  </p>
                  <div className="space-y-0.5">
                    {teamsList.slice(0, 4).map((m) => (
                      <button
                        key={m.id}
                        type="button"
                        onClick={() => openMeetingDetail(m)}
                        className="flex w-full items-center gap-2.5 rounded-lg px-2.5 py-2 text-left text-xs transition-colors hover:bg-muted"
                      >
                        <Video className="size-3.5 shrink-0 text-blue-500" />
                        <div className="min-w-0 flex-1">
                          <span className="block truncate font-medium">{m.title}</span>
                          <span className="block truncate text-[11px] text-muted-foreground">
                            {formatMeetingTime(m.timestamp, m.timestamp_ms)}
                            {m.duration ? ` · ${m.duration}` : ''}
                            {m.organizer ? ` · ${m.organizer}` : ''}
                          </span>
                        </div>
                        {statusBadge(m.transcript_status)}
                      </button>
                    ))}
                  </div>
                </div>
              )}
            </div>
          ) : flatRows.length === 0 && !loading ? (
            <div className="py-12 text-center text-xs text-muted-foreground">
              没有找到匹配「{trimmed}」的文件、会议记录或页面
            </div>
          ) : (
            <div className="space-y-4">
              {matchedViews.length > 0 && (
                <div>
                  <div className="mb-1.5 flex items-center gap-1.5 px-2 text-[11px] font-medium text-muted-foreground">
                    <Compass className="size-3.5" />
                    页面直达（{matchedViews.length}）
                  </div>
                  <div className="space-y-0.5">
                    {matchedViews.map((cmd) => {
                      const rowId = `v:${cmd.view}`;
                      const rowIdx = flatRows.findIndex((r) => r.id === rowId);
                      const isActive = rowIdx === activeIdx;
                      const Icon = cmd.icon;
                      return (
                        <div
                          key={cmd.view}
                          id={`cmd-opt-${rowId}`}
                          ref={(el) => {
                            if (el) rowRefs.current.set(rowId, el);
                            else rowRefs.current.delete(rowId);
                          }}
                          role="option"
                          aria-selected={isActive}
                          tabIndex={0}
                          onMouseEnter={() => setActiveIdx(rowIdx)}
                          onClick={() => openView(cmd.view)}
                          onKeyDown={(e) => {
                            if (e.key === 'Enter' || e.key === ' ') {
                              e.preventDefault();
                              openView(cmd.view);
                            }
                          }}
                          className={cn(
                            'flex cursor-pointer items-center justify-between gap-2.5 rounded-lg px-2.5 py-2 text-xs transition-colors',
                            isActive ? 'bg-blue-500/12' : 'hover:bg-muted',
                          )}
                        >
                          <div className="flex items-center gap-2">
                            <Icon className="size-4 text-blue-500" />
                            <span className="font-medium">前往 {cmd.label}</span>
                          </div>
                          <kbd className="rounded border bg-muted px-1.5 py-0.5 font-mono text-[10px] text-muted-foreground">
                            {cmd.shortcut}
                          </kbd>
                        </div>
                      );
                    })}
                  </div>
                </div>
              )}

              {visibleFiles.length > 0 && (
                <div>
                  <div className="mb-1.5 flex items-center gap-1.5 px-2 text-[11px] font-medium text-muted-foreground">
                    <FolderTree className="size-3.5" />
                    OneDrive 云盘（{visibleFiles.length}）
                  </div>
                  <div className="space-y-0.5">
                    {visibleFiles.map((item) => {
                      const rowId = `f:${item.id}`;
                      const rowIdx = flatRows.findIndex((r) => r.id === rowId);
                      const isActive = rowIdx === activeIdx;
                      const diffable = !item.is_folder && canDiff(item, maxDiffMb);
                      return (
                        <div
                          key={item.id}
                          id={`cmd-opt-${rowId}`}
                          ref={(el) => {
                            if (el) rowRefs.current.set(rowId, el);
                            else rowRefs.current.delete(rowId);
                          }}
                          role="option"
                          aria-selected={isActive}
                          tabIndex={0}
                          onMouseEnter={() => setActiveIdx(rowIdx)}
                          onClick={() => openFileLocation(item)}
                          onKeyDown={(e) => {
                            if (e.key === 'Enter' || e.key === ' ') {
                              e.preventDefault();
                              openFileLocation(item);
                            }
                          }}
                          className={cn(
                            'flex cursor-pointer items-center gap-2.5 rounded-lg px-2.5 py-2 text-xs transition-colors',
                            isActive ? 'bg-blue-500/12' : 'hover:bg-muted',
                          )}
                        >
                          <FileIcon folder={item.is_folder} />
                          <div className="min-w-0 flex-1">
                            <div className="flex items-center gap-1.5">
                              <span className="truncate font-medium">{item.name}</span>
                              {!item.is_folder &&
                                (item.materialized ? (
                                  <span title="本地已同步（可离线访问）" className="inline-flex shrink-0">
                                    <CheckCircle2 className="size-3 text-emerald-600 dark:text-emerald-400" />
                                  </span>
                                ) : (
                                  <span title="仅在线可用（未占本地空间）" className="inline-flex shrink-0">
                                    <Cloud className="size-3 text-sky-500/85" />
                                  </span>
                                ))}
                            </div>
                            <p className="truncate text-[11px] text-muted-foreground">
                              {item.path || '/' + item.name}
                            </p>
                          </div>
                          {diffable && (
                            <div className="flex shrink-0 items-center gap-1">
                              <Button
                                type="button"
                                size="sm"
                                variant="ghost"
                                className="h-7 px-2 text-[11px]"
                                onClick={(e) => {
                                  e.stopPropagation();
                                  openFileInspect(item, 'preview');
                                }}
                              >
                                <Eye className="size-3" />
                                预览
                              </Button>
                              <Button
                                type="button"
                                size="sm"
                                variant="ghost"
                                className="h-7 px-2 text-[11px]"
                                onClick={(e) => {
                                  e.stopPropagation();
                                  openFileInspect(item, 'diff');
                                }}
                              >
                                <Columns2 className="size-3" />
                                对比
                              </Button>
                            </div>
                          )}
                          <span className="shrink-0 text-[11px] text-muted-foreground">
                            {formatBytes(item.size)}
                          </span>
                        </div>
                      );
                    })}
                  </div>
                </div>
              )}

              {visibleTeams.length > 0 && (
                <div>
                  <div className="mb-1.5 flex items-center gap-1.5 px-2 text-[11px] font-medium text-muted-foreground">
                    <Video className="size-3.5" />
                    Teams 会议与逐字稿（{visibleTeams.length}）
                  </div>
                  <div className="space-y-0.5">
                    {visibleTeams.map((m) => {
                      const rowId = `t:${m.id}`;
                      const rowIdx = flatRows.findIndex((r) => r.id === rowId);
                      const isActive = rowIdx === activeIdx;
                      const playUrl = m.recording_share_url || m.recording_web_url;
                      return (
                        <div
                          key={m.id}
                          id={`cmd-opt-${rowId}`}
                          ref={(el) => {
                            if (el) rowRefs.current.set(rowId, el);
                            else rowRefs.current.delete(rowId);
                          }}
                          role="option"
                          aria-selected={isActive}
                          tabIndex={0}
                          onMouseEnter={() => setActiveIdx(rowIdx)}
                          onClick={() => openMeetingDetail(m)}
                          onKeyDown={(e) => {
                            if (e.key === 'Enter' || e.key === ' ') {
                              e.preventDefault();
                              openMeetingDetail(m);
                            }
                          }}
                          className={cn(
                            'flex cursor-pointer items-center gap-2.5 rounded-lg px-2.5 py-2 text-xs transition-colors',
                            isActive ? 'bg-blue-500/12' : 'hover:bg-muted',
                          )}
                        >
                          <Video className="size-4 shrink-0 text-blue-500" />
                          <div className="min-w-0 flex-1">
                            <div className="flex items-center gap-1.5">
                              <span className="truncate font-medium">{m.title}</span>
                              {m.has_local_transcript && (
                                <Sparkles className="size-3 shrink-0 text-violet-500" />
                              )}
                            </div>
                            <p className="truncate text-[11px] text-muted-foreground">
                              {formatMeetingTime(m.timestamp, m.timestamp_ms)}
                              {m.duration ? ` · ${m.duration}` : ''}
                              {m.organizer || m.storage_owner
                                ? ` · ${m.organizer || m.storage_owner}`
                                : ''}
                            </p>
                            {m.transcript_summary_preview && (
                              <p className="mt-0.5 truncate text-[11px] text-foreground/80">
                                {m.transcript_summary_preview}
                              </p>
                            )}
                          </div>
                          <div className="flex shrink-0 items-center gap-1.5">
                            {statusBadge(m.transcript_status)}
                            {playUrl && (
                              <a
                                href={playUrl}
                                target="_blank"
                                rel="noreferrer"
                                onClick={(e) => e.stopPropagation()}
                                className="inline-flex h-7 items-center gap-1 rounded-md border px-2 text-[11px] text-foreground hover:bg-accent"
                              >
                                回放
                                <ExternalLink className="size-3" />
                              </a>
                            )}
                            <Button
                              type="button"
                              size="sm"
                              variant="ghost"
                              className="h-7 px-2 text-[11px]"
                              onClick={(e) => {
                                e.stopPropagation();
                                openMeetingDetail(m);
                              }}
                            >
                              <FileText className="size-3" />
                              解读
                            </Button>
                          </div>
                        </div>
                      );
                    })}
                  </div>
                </div>
              )}
            </div>
          )}
        </div>
      </DialogContent>
    </Dialog>
  );
}
