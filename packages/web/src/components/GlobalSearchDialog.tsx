import { useEffect, useMemo, useRef, useState, type KeyboardEvent } from 'react';
import {
  Clock,
  Cloud,
  Columns2,
  Database,
  ExternalLink,
  Eye,
  FileText,
  FolderTree,
  LoaderCircle,
  Search,
  Sparkles,
  Star,
  Video,
  X,
} from 'lucide-react';
import type { TeamsMeetingRecord, TreeItem } from '@watchtower/shared';
import { api } from '@/api/client';
import { useAppDispatch, useAppSelector } from '@/store/hooks';
import { openDiff, openPreview, setActiveView, setSearchOpen } from '@/store/appSlice';
import { jumpToItem, smartSearch } from '@/store/finderSlice';
import { fetchTeamsMeetings, openTeamsMeeting } from '@/store/teamsSlice';
import { FileIcon } from '@/components/Common';
import { Badge } from '@/components/ui/badge';
import { Button } from '@/components/ui/button';
import { Dialog, DialogContent, DialogDescription, DialogTitle } from '@/components/ui/dialog';
import { canDiff, cn, formatBytes } from '@/lib/utils';

type ScopeTab = 'all' | 'files' | 'teams';

const EMPTY_TEAMS: TeamsMeetingRecord[] = [];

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
  const reqSeq = useRef(0);

  useEffect(() => {
    if (!open) return;
    if (!teamsList.length) void d(fetchTeamsMeetings());
    requestAnimationFrame(() => inputRef.current?.focus());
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

  const showFiles = tab === 'all' || tab === 'files';
  const showTeams = tab === 'all' || tab === 'teams';

  const flatRows = useMemo<FlatRow[]>(() => {
    const out: FlatRow[] = [];
    if (showFiles) {
      for (const item of fileResults) out.push({ kind: 'file', id: `f:${item.id}`, item });
    }
    if (showTeams) {
      for (const meeting of teamResults) out.push({ kind: 'team', id: `t:${meeting.id}`, meeting });
    }
    return out;
  }, [showFiles, showTeams, fileResults, teamResults]);

  function close() {
    d(setSearchOpen(false));
  }

  function openFileLocation(item: TreeItem) {
    close();
    d(jumpToItem(item.id));
  }

  function openMeetingDetail(meeting: TeamsMeetingRecord) {
    close();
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
      if (current.kind === 'file') openFileLocation(current.item);
      else openMeetingDetail(current.meeting);
    }
  }

  const trimmed = query.trim();
  const visibleFiles = showFiles ? fileResults : [];
  const visibleTeams = showTeams ? teamResults : [];

  return (
    <Dialog open={open} onOpenChange={(v) => d(setSearchOpen(v))}>
      <DialogContent className="flex max-h-[82vh] w-[94vw] max-w-2xl flex-col gap-0 overflow-hidden p-0">
        <DialogTitle className="sr-only">全局快速搜索 OneDrive 文件与 Teams 会议</DialogTitle>
        <DialogDescription className="sr-only">
          跨云盘目录索引与本地 Teams 会议记录、逐字稿的实时统一搜索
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
            value={query}
            onChange={(e) => setQuery(e.target.value)}
            onKeyDown={onKeyDown}
            placeholder="搜索 OneDrive 文件/目录、Teams 会议主题或逐字稿…"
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
          <div className="flex items-center gap-1.5">
            {(
              [
                ['all', `全部${trimmed ? ` (${fileResults.length + teamResults.length})` : ''}`],
                ['files', `OneDrive 云盘${trimmed ? ` (${fileResults.length})` : ''}`],
                ['teams', `Teams 会议${trimmed ? ` (${teamResults.length})` : ''}`],
              ] as const
            ).map(([key, label]) => (
              <button
                key={key}
                type="button"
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
            {elapsedMs !== null ? `耗时 ${elapsedMs} ms · ` : ''}↑↓ 选择 · ↵ 打开
          </span>
        </div>

        {/* Results / Quick Commands Body */}
        <div className="min-h-0 flex-1 overflow-y-auto p-3">
          {!trimmed ? (
            <div className="space-y-4">
              <div>
                <p className="mb-2 px-2 text-[11px] font-medium text-muted-foreground">
                  快捷索引入口
                </p>
                <div className="grid grid-cols-1 gap-2 sm:grid-cols-3">
                  <button
                    type="button"
                    onClick={() => {
                      close();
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
                      close();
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
                    onClick={() => {
                      close();
                      d(setActiveView('teams'));
                    }}
                    className="flex items-center gap-2 rounded-lg border bg-card px-3 py-2.5 text-left text-xs font-medium transition-colors hover:bg-accent"
                  >
                    <Video className="size-4 shrink-0 text-indigo-500" />
                    <span>全部 Teams 会议 ({teamsList.length})</span>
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
                          close();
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
              没有找到匹配「{trimmed}」的 OneDrive 文件或 Teams 会议记录
            </div>
          ) : (
            <div className="space-y-4">
              {visibleFiles.length > 0 && (
                <div>
                  <div className="mb-1.5 flex items-center gap-1.5 px-2 text-[11px] font-medium text-muted-foreground">
                    <FolderTree className="size-3.5" />
                    OneDrive 云盘（{visibleFiles.length}）
                  </div>
                  <div className="space-y-0.5">
                    {visibleFiles.map((item) => {
                      const rowIdx = flatRows.findIndex((r) => r.id === `f:${item.id}`);
                      const isActive = rowIdx === activeIdx;
                      const diffable = !item.is_folder && canDiff(item, maxDiffMb);
                      return (
                        <div
                          key={item.id}
                          role="button"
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
                              {!item.is_folder && !item.materialized && (
                                <Cloud className="size-3 shrink-0 text-muted-foreground" />
                              )}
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
                                  close();
                                  d(openPreview(item.id));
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
                                  close();
                                  d(openDiff(item.id));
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
                      const rowIdx = flatRows.findIndex((r) => r.id === `t:${m.id}`);
                      const isActive = rowIdx === activeIdx;
                      const playUrl = m.recording_share_url || m.recording_web_url;
                      return (
                        <div
                          key={m.id}
                          role="button"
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
