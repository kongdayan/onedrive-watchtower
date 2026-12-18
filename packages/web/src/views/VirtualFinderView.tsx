import { useEffect, useMemo, useRef, useState, type KeyboardEvent } from 'react';
import {
  Check,
  CheckCircle2,
  ChevronRight,
  Cloud,
  Columns2,
  Copy,
  Eye,
  HardDrive,
  Link2,
  Sparkles,
  Star,
  Clock,
  Database,
  LoaderCircle,
  Video,
  X,
  Zap,
} from 'lucide-react';
import type { TeamsMeetingRecord, TreeItem } from '@watchtower/shared';
import type { Ordering } from '@/api/client';
import { useAppDispatch, useAppSelector } from '@/store/hooks';
import { openDiff, openPreview, openSettings, openWatch, setActiveView, toast } from '@/store/appSlice';
import { openTeamsMeeting } from '@/store/teamsSlice';
import {
  type Column,
  selectRow,
  openDrive,
  openTagDrive,
  jumpToItem,
  smartSearch,
  setSearchQuery,
  setOrdering,
  loadMore,
} from '@/store/finderSlice';
import { defaultFilters, setFilters } from '@/store/updatesSlice';
import { setTagFilter } from '@/store/watchlistSlice';
import { Choice, Diff, Empty, FileIcon, Preview, Segments, Tags } from '@/components/Common';
import { Button } from '@/components/ui/button';
import { Badge } from '@/components/ui/badge';
import { groupScopesByDrive } from '@/lib/drives';
import { getTagDotColor } from '@/lib/tags';
import { buildShareableUrl } from '@/lib/urlState';
import { useI18n } from '@/lib/i18n';
import { cn, formatBytes, formatTimestamp, formatTimeShort, formatCount, canDiff } from '@/lib/utils';

const EMPTY_TEAMS: TeamsMeetingRecord[] = [];

function Inspector({ item }: { item: TreeItem }) {
  const d = useAppDispatch();
  const { t, tf } = useI18n();
  const watch = useAppSelector((s) => s.watchlist.items.find((w) => w.item_id === item.id));
  const inherited = useAppSelector((s) => s.finder.inheritedWatches);
  const settings = useAppSelector((s) => s.settings.settings);
  const [copied, setCopied] = useState<'link' | 'path' | null>(null);
  const fullPath = item.path || '/' + item.name;

  async function copy(kind: 'link' | 'path') {
    const value =
      kind === 'link' ? buildShareableUrl({ view: 'finder', finderPath: fullPath }) : fullPath;
    try {
      await navigator.clipboard.writeText(value);
      setCopied(kind);
      d(
        toast(
          kind === 'link'
            ? t('已复制目录直达链接', 'Copied direct link')
            : t('已复制完整云盘路径', 'Copied full cloud path'),
        ),
      );
      setTimeout(() => setCopied(null), 1800);
    } catch {
      d(
        toast(
          t(
            '复制失败，请手动复制浏览器地址栏链接',
            'Copy failed — please copy the URL from the address bar',
          ),
        ),
      );
    }
  }
  const fields = [
    [t('大小', 'Size'), formatBytes(item.size)],
    ...(item.is_folder
      ? [
          [t('直接子项', 'Direct items'), formatCount(item.direct_children)],
          [t('递归文件', 'Total files'), formatCount(item.total_files)],
          [t('递归文件夹', 'Total folders'), formatCount(item.total_folders)],
          [t('仅云端文件', 'Cloud-only files'), formatCount(item.cloud_only_files)],
        ]
      : []),
    [t('更新人', 'Modified by'), item.modified_by],
    [t('创建人', 'Created by'), item.created_by],
    [t('修改时间', 'Modified'), formatTimestamp(item.mtime)],
    [t('创建时间', 'Created'), formatTimestamp(item.ctime)],
    [t('内容哈希', 'Content Hash'), item.content_hash],
    ['eTag', item.etag],
  ];
  return (
    <div className="space-y-4 p-4">
      <div className="flex items-center gap-2">
        <FileIcon folder={item.is_folder} />
        <h3 className="break-all">{item.name}</h3>
      </div>
      <div className="line">
        <Badge variant="outline">
          {item.is_folder ? t('文件夹', 'Folder') : item.ext || t('文件', 'File')}
        </Badge>
        {!item.is_folder &&
          (item.materialized ? (
            <Badge variant="success" title={t('本地已同步（可离线访问）', 'Synced locally (available offline)')}>
              <CheckCircle2 size={13} />
              {t('本地已同步', 'Cached')}
            </Badge>
          ) : (
            <Badge variant="info" title={t('仅在线可用（未占本地空间）', 'Online-only (no local disk usage)')}>
              <Cloud size={13} />
              {t('仅在线可用', 'Cloud-only')}
            </Badge>
          ))}
      </div>
      <Button
        className="h-9 w-full shrink-0 px-2 text-xs"
        onClick={() =>
          d(openWatch({ item_id: item.id, is_folder: !!item.is_folder, name: item.name }))
        }
      >
        <Star className={watch ? 'fill-amber-400 text-amber-400' : ''} />
        {watch
          ? t('编辑关注与 Tag', 'Edit Watch & Tags')
          : item.is_folder
            ? t('关注文件夹并打 Tag', 'Watch & Tag Folder')
            : t('关注文件并打 Tag', 'Watch & Tag File')}
      </Button>
      {watch && (
        <div className="space-y-2">
          <Tags tags={watch.tags} />
          <p className="sub break-all">{watch.description}</p>
        </div>
      )}
      {canDiff(item, settings?.maxDiffFileSizeMb) && (
        <div className="grid grid-cols-2 gap-2">
          <Button
            className="h-9 shrink-0 whitespace-nowrap px-2 text-xs"
            variant="outline"
            onClick={() => d(openPreview(item.id))}
          >
            <Eye className="size-3.5" />
            {t('页面预览', 'Preview')}
          </Button>
          <Button
            className="h-9 shrink-0 whitespace-nowrap px-2 text-xs"
            variant="outline"
            onClick={() => d(openDiff(item.id))}
          >
            <Columns2 className="size-3.5" />
            {t('左右对比', 'Diff')}
          </Button>
        </div>
      )}
      <div className="grid grid-cols-2 gap-2">
        <Button
          type="button"
          className="h-8 shrink-0 whitespace-nowrap px-2 text-xs"
          variant="outline"
          onClick={() => void copy('link')}
          title={t(
            '复制 Watchtower 直达链接，发给同事即可直达此位置',
            'Copy a direct Watchtower link to share this location',
          )}
        >
          {copied === 'link' ? (
            <Check className="size-3.5 text-emerald-600" />
          ) : (
            <Link2 className="size-3.5" />
          )}
          {copied === 'link' ? t('已复制链接', 'Link Copied') : t('复制直达链接', 'Copy Direct Link')}
        </Button>
        <Button
          type="button"
          className="h-8 shrink-0 whitespace-nowrap px-2 text-xs"
          variant="outline"
          onClick={() => void copy('path')}
          title={fullPath}
        >
          {copied === 'path' ? (
            <Check className="size-3.5 text-emerald-600" />
          ) : (
            <Copy className="size-3.5" />
          )}
          {copied === 'path' ? t('已复制路径', 'Path Copied') : t('复制路径', 'Copy Path')}
        </Button>
      </div>
      <dl className="space-y-3 border-t pt-4 text-xs">
        {fields.map(([k, v]) => (
          <div className="flex gap-3" key={k}>
            <dt className="w-20 shrink-0 text-muted-foreground">{k}</dt>
            <dd className="min-w-0 flex-1 break-all text-right">{v || '—'}</dd>
          </div>
        ))}
      </dl>
      {inherited.map((w) => (
        <div className="space-y-1 border-t pt-3" key={w.id}>
          <p className="sub break-all">
            {tf('继承关注 · {name}', 'Inherited watch · {name}', { name: w.name })}
          </p>
          <Tags tags={w.tags} />
        </div>
      ))}
    </div>
  );
}
const rowHeight = 34;
function MillerColumn({
  column: c,
  index,
  watched,
  maxDiffMb,
}: {
  column: Column;
  index: number;
  watched: Set<number>;
  maxDiffMb?: number;
}) {
  const d = useAppDispatch();
  const { t, tf } = useI18n();
  const [width, resize] = useState(242);
  const [top, scroll] = useState(0);
  const [height, setHeight] = useState(800);
  const list = useRef<HTMLDivElement>(null);
  const drag = useRef(0);
  const start = Math.max(0, Math.floor(top / rowHeight) - 6);
  const selected = c.items.findIndex((i) => i.id === c.selected);
  useEffect(() => {
    const el = list.current;
    if (!el) return;
    const observer = new ResizeObserver(() => setHeight(el.clientHeight));
    observer.observe(el);
    return () => observer.disconnect();
  }, []);
  useEffect(() => {
    const el = list.current;
    if (!el || selected < 0) return;
    if (selected * rowHeight < el.scrollTop) el.scrollTop = selected * rowHeight;
    if ((selected + 1) * rowHeight > el.scrollTop + el.clientHeight)
      el.scrollTop = (selected + 1) * rowHeight - el.clientHeight;
  }, [selected]);
  return (
    <div className="relative flex shrink-0 flex-col border-r" style={{ width }}>
      <div className="flex h-9 shrink-0 items-center justify-between gap-1 border-b bg-muted/50 px-3 text-xs">
        <b className="truncate" title={c.title}>
          {c.title}
        </b>
        <span className="sub">{formatCount(c.total)}</span>
      </div>
      <div
        ref={list}
        className="min-h-0 flex-1 overflow-y-auto"
        onScroll={(e) => scroll(e.currentTarget.scrollTop)}
      >
        <div style={{ height: c.items.length * rowHeight, paddingTop: start * rowHeight }}>
          {c.items.slice(start, start + Math.ceil(height / rowHeight) + 12).map((item) => (
            <button
              key={item.id}
              className={cn(
                'flex w-full items-center gap-2 px-3 text-left hover:bg-muted',
                item.id === c.selected &&
                  'bg-blue-500/15 text-blue-700 hover:bg-blue-500/20 dark:text-blue-300',
              )}
              style={{ height: rowHeight }}
              title={item.name}
              onClick={() => d(selectRow({ item, index }))}
              onDoubleClick={() => {
                if (item.is_folder) return;
                if (canDiff(item, maxDiffMb)) d(openDiff(item.id));
                else
                  d(
                    toast(
                      t(
                        '该文件类型或大小暂不支持在线预览/对比',
                        'Online preview/diff is not supported for this file type or size',
                      ),
                    ),
                  );
              }}
            >
              <FileIcon folder={item.is_folder} />
              <span className="flex-1 truncate">{item.name}</span>
              {watched.has(item.id) && <span className="text-amber-500">★</span>}
              {item.is_folder ? (
                <ChevronRight size={13} />
              ) : item.materialized ? (
                <span
                  title={t('本地已同步（可离线访问）', 'Synced locally (available offline)')}
                  className="inline-flex shrink-0"
                >
                  <CheckCircle2 size={13} className="text-emerald-600 dark:text-emerald-400" />
                </span>
              ) : (
                <span
                  title={t('仅在线可用（未占本地空间）', 'Online-only (no local disk usage)')}
                  className="inline-flex shrink-0"
                >
                  <Cloud size={13} className="text-sky-500/85" />
                </span>
              )}
            </button>
          ))}
        </div>
        {!c.items.length && <p className="sub p-4">{t('没有匹配的项目', 'No matching items')}</p>}
        {c.more && (
          <Button
            size="sm"
            variant="ghost"
            className="w-full"
            disabled={!!c.pending}
            onClick={() => d(loadMore(index))}
          >
            {tf('加载更多 · {offset} / {total}', 'Load more · {offset} / {total}', {
              offset: c.offset,
              total: c.total,
            })}
          </Button>
        )}
      </div>
      <div
        role="separator"
        aria-orientation="vertical"
        title={t('拖动调整列宽', 'Drag to resize column')}
        className="group/colresizer absolute inset-y-0 -right-1.5 z-10 flex w-3 cursor-col-resize touch-none items-stretch justify-center"
        onPointerDown={(e) => {
          e.currentTarget.setPointerCapture(e.pointerId);
          drag.current = e.clientX - width;
        }}
        onPointerMove={(e) => {
          if (e.currentTarget.hasPointerCapture(e.pointerId))
            resize(Math.max(170, Math.min(600, e.clientX - drag.current)));
        }}
      >
        <span className="my-1 w-[2px] rounded-full bg-transparent transition-colors group-hover/colresizer:bg-blue-500/80" />
      </div>
    </div>
  );
}
export function VirtualFinderView() {
  const d = useAppDispatch();
  const { t, tf } = useI18n();
  const {
    columns,
    activeSourceId,
    activeScopeKey,
    activeTag,
    focusedColIndex,
    selectedItem,
    smartMode,
    searchQuery,
    searchResults,
    loading,
    sort,
    order,
    request,
  } = useAppSelector((s) => s.finder);
  const scopes = useAppSelector((s) => s.app.scopes);
  const watches = useAppSelector((s) => s.watchlist.items);
  const teamsItems = useAppSelector((s) => s.teams.data?.items ?? EMPTY_TEAMS);
  const maxDiffMb = useAppSelector((s) => s.settings.settings?.maxDiffFileSizeMb);
  const watched = new Set(watches.map((w) => w.item_id));
  const taggedMeetings = useMemo(
    () =>
      activeTag
        ? teamsItems.filter((m) =>
            (m.tags ?? []).some((tag) => tag.toLowerCase() === activeTag.toLowerCase()),
          )
        : [],
    [activeTag, teamsItems],
  );
  const pane = useRef<HTMLDivElement>(null);
  const drives = useMemo(() => groupScopesByDrive(scopes), [scopes]);
  const drive =
    drives.find((dr) => dr.source_id === activeSourceId) ??
    drives.find((dr) => dr.scopes.some((s) => s.scope_key === activeScopeKey)) ??
    drives[0];

  useEffect(() => {
    if (drive && !request && !columns.length && !loading && !smartMode && !searchQuery && !activeTag) {
      d(
        openDrive({
          source_id: drive.source_id,
          label: drive.label,
          fallbackScope: drive.hasExplicitSource ? undefined : drive.scopes[0],
        }),
      );
    }
  }, [d, drive, request, columns.length, loading, smartMode, searchQuery, activeTag]);
  useEffect(() => {
    if (!searchQuery.trim() || smartMode) return;
    const timer = setTimeout(() => d(smartSearch({ mode: 'search', q: searchQuery })), 280);
    return () => clearTimeout(timer);
  }, [d, searchQuery, smartMode]);
  useEffect(() => {
    const el = pane.current;
    if (el) el.scrollLeft = el.scrollWidth;
  }, [columns.length, activeSourceId, activeScopeKey, activeTag, selectedItem?.id, smartMode]);
  function change(v: Partial<Ordering>) {
    d(setOrdering(v));
    if (activeTag) {
      d(openTagDrive(activeTag));
      return;
    }
    const folder = selectedItem?.is_folder ? selectedItem.id : selectedItem?.parent_id;
    if (folder != null && folder > 0) d(jumpToItem(folder));
    else if (drive) {
      d(
        openDrive({
          source_id: drive.source_id,
          label: drive.label,
          fallbackScope: drive.hasExplicitSource ? undefined : drive.scopes[0],
        }),
      );
    }
  }
  function key(e: KeyboardEvent) {
    if (!['ArrowUp', 'ArrowDown', 'ArrowLeft', 'ArrowRight'].includes(e.key)) return;
    e.preventDefault();
    const col = columns[focusedColIndex];
    if (!col) return;
    const pos = col.items.findIndex((i) => i.id === col.selected);
    const index = focusedColIndex + (e.key === 'ArrowRight' ? 1 : e.key === 'ArrowLeft' ? -1 : 0);
    const target = columns[index];
    if (!target) return;
    const item =
      index < focusedColIndex
        ? target.items.find((i) => i.id === target.selected)
        : target.items[
            index > focusedColIndex ? 0 : Math.max(0, pos + (e.key === 'ArrowDown' ? 1 : -1))
          ];
    if (item) d(selectRow({ index, item }));
    else if (target.more) d(loadMore(index));
  }
  const path = columns.flatMap((c) => c.items.find((i) => i.id === c.selected)?.name ?? []);
  return (
    <div className="flex h-full min-h-[420px] flex-col">
      <div className="shrink-0 border-b px-4 py-2.5">
        <div className="flex flex-wrap items-center justify-between gap-2.5">
          {activeTag ? (
            <div className="flex flex-wrap items-center gap-2">
              <span className="inline-flex items-center gap-2 rounded-full border border-primary/25 bg-primary/10 px-3 py-1 text-xs font-medium text-primary">
                <span className={cn('size-2 rounded-full', getTagDotColor(activeTag))} />
                {tf('标签盘 · {tag}', 'Tag Drive · {tag}', { tag: activeTag })}
              </span>
              <Button
                size="sm"
                variant="outline"
                onClick={() => {
                  d(setFilters({ ...defaultFilters, tag: activeTag }));
                  d(setActiveView('updates'));
                }}
              >
                <Zap className="size-3.5 text-blue-500" />
                {t('查看更新流', 'View Live Feed')}
              </Button>
              <Button
                size="sm"
                variant="ghost"
                onClick={() => {
                  d(setTagFilter(activeTag));
                  d(setActiveView('watchlist'));
                }}
              >
                <Star className="size-3.5 text-amber-500" />
                {t('管理关注', 'Manage Watchlist')}
              </Button>
              {drive && (
                <Button
                  size="sm"
                  variant="ghost"
                  onClick={() =>
                    d(
                      openDrive({
                        source_id: drive.source_id,
                        label: drive.label,
                        fallbackScope: drive.hasExplicitSource ? undefined : drive.scopes[0],
                      }),
                    )
                  }
                >
                  <HardDrive className="size-3.5" />
                  {t('返回云盘', 'Back to Drive')}
                </Button>
              )}
            </div>
          ) : (
            <div className="min-w-0 overflow-auto">
              <Segments
                value={drive?.source_id ?? ''}
                options={drives.map((dr) => [dr.source_id, dr.label])}
                onChange={(sid) => {
                  const next = drives.find((dr) => dr.source_id === sid);
                  if (next) {
                    d(
                      openDrive({
                        source_id: next.source_id,
                        label: next.label,
                        fallbackScope: next.hasExplicitSource ? undefined : next.scopes[0],
                      }),
                    );
                  }
                }}
              />
            </div>
          )}
          <div className="line">
            <Choice
              label={t('排序', 'Sort')}
              width="w-32"
              value={sort + order}
              options={[
                ['nameasc', t('名称 A–Z', 'Name A–Z')],
                ['namedesc', t('名称 Z–A', 'Name Z–A')],
                ['mtimedesc', t('最近修改', 'Newest first')],
                ['mtimeasc', t('最早修改', 'Oldest first')],
                ['sizedesc', t('从大到小', 'Largest first')],
                ['sizeasc', t('从小到大', 'Smallest first')],
              ]}
              onChange={(v) => {
                const nextOrder = v.endsWith('asc') ? 'asc' : 'desc';
                change({ sort: v.slice(0, -nextOrder.length) as Ordering['sort'], order: nextOrder });
              }}
            />
            <Button
              size="sm"
              variant={smartMode === 'recent' ? 'default' : 'ghost'}
              onClick={() =>
                d(smartMode === 'recent' ? setSearchQuery('') : smartSearch({ mode: 'recent' }))
              }
            >
              <Clock />
              {t('最近 72h', 'Last 72h')}
            </Button>
            <Button
              size="sm"
              variant={smartMode === 'large' ? 'default' : 'ghost'}
              onClick={() =>
                d(smartMode === 'large' ? setSearchQuery('') : smartSearch({ mode: 'large' }))
              }
            >
              <Database />
              {t('大文件 >50MB', 'Large >50MB')}
            </Button>
            {smartMode && (
              <Button size="sm" variant="outline" onClick={() => d(setSearchQuery(''))}>
                <X className="size-3.5" />
                {t('返回云盘目录', 'Back to Drive')}
              </Button>
            )}
            {loading && <LoaderCircle className="size-4 animate-spin" />}
          </div>
        </div>
      </div>
      {activeTag && taggedMeetings.length > 0 && !smartMode && (
        <div className="flex shrink-0 items-center gap-2 overflow-x-auto border-b bg-muted/25 px-4 py-2 text-xs">
          <span className="inline-flex shrink-0 items-center gap-1.5 font-medium text-muted-foreground">
            <Video className="size-3.5 text-violet-500" />
            {tf('关联 Teams 会议 ({count})', 'Related Teams Meetings ({count})', {
              count: taggedMeetings.length,
            })}
          </span>
          <div className="flex items-center gap-1.5">
            {taggedMeetings.slice(0, 8).map((m) => (
              <button
                key={m.id}
                type="button"
                onClick={() => d(openTeamsMeeting(m.id))}
                title={m.transcript_summary_preview || `${m.title} · ${m.organizer}`}
                className="inline-flex max-w-60 shrink-0 items-center gap-1.5 rounded-full border bg-card px-2.5 py-1 text-xs transition-colors hover:border-violet-500/40 hover:bg-violet-500/5"
              >
                {m.has_local_transcript && (
                  <Sparkles className="size-3 shrink-0 text-violet-500" />
                )}
                <span className="truncate font-medium">{m.title}</span>
                {m.timestamp_ms > 0 && (
                  <span className="shrink-0 text-[10px] text-muted-foreground">
                    {formatTimeShort(m.timestamp_ms / 1000)}
                  </span>
                )}
              </button>
            ))}
            {taggedMeetings.length > 8 && (
              <Button
                size="xs"
                variant="ghost"
                className="shrink-0"
                onClick={() => d(setActiveView('teams'))}
              >
                {tf('全部 {count} 场 →', 'All {count} →', { count: taggedMeetings.length })}
              </Button>
            )}
          </div>
        </div>
      )}
      {smartMode ? (
        <div className="min-h-0 flex-1 overflow-auto bg-card">
          {searchResults.map((i) => (
            <div
              key={i.id}
              role="button"
              tabIndex={0}
              className="flex w-full cursor-pointer items-center gap-3 border-b px-5 py-3 text-left hover:bg-muted"
              onClick={() => d(jumpToItem(i.id))}
              onKeyDown={(e) => {
                if (e.key === 'Enter' || e.key === ' ') {
                  e.preventDefault();
                  d(jumpToItem(i.id));
                }
              }}
              onDoubleClick={() => {
                if (i.is_folder) return;
                if (canDiff(i, maxDiffMb)) d(openDiff(i.id));
                else
                  d(
                    toast(
                      t(
                        '该文件类型或大小暂不支持在线预览/对比',
                        'Online preview/diff is not supported for this file type or size',
                      ),
                    ),
                  );
              }}
            >
              <FileIcon folder={i.is_folder} />
              <div className="min-w-0 flex-1">
                <b className="block truncate">{i.name}</b>
                <p className="sub truncate">{i.path}</p>
              </div>
              {watched.has(i.id) && <span className="text-amber-500">★</span>}
              {!i.is_folder &&
                (i.materialized ? (
                  <span
                    title={t('本地已同步（可离线访问）', 'Synced locally (available offline)')}
                    className="inline-flex shrink-0"
                  >
                    <CheckCircle2 size={14} className="text-emerald-600 dark:text-emerald-400" />
                  </span>
                ) : (
                  <span
                    title={t('仅在线可用（未占本地空间）', 'Online-only (no local disk usage)')}
                    className="inline-flex shrink-0"
                  >
                    <Cloud size={14} className="text-sky-500/85" />
                  </span>
                ))}
              {!i.is_folder && canDiff(i, maxDiffMb) && (
                <div className="flex items-center gap-1 whitespace-nowrap">
                  <Preview id={i.id} label={t('预览', 'Preview')} />
                  <Diff id={i.id} label={t('对比', 'Diff')} />
                </div>
              )}
              <span className="sub shrink-0">{formatBytes(i.size)}</span>
              <ChevronRight size={14} />
            </div>
          ))}
          {!searchResults.length && <Empty busy={loading}>{t('暂无结果', 'No results')}</Empty>}
        </div>
      ) : (
        <div className="flex min-h-0 flex-1 bg-card">
          <div
            ref={pane}
            tabIndex={0}
            onKeyDown={key}
            className="flex min-w-0 flex-1 overflow-x-auto"
          >
            {columns.map((c, i) => (
              <MillerColumn
                column={c}
                index={i}
                watched={watched}
                maxDiffMb={maxDiffMb}
                key={`${c.parent}:${c.sourceId ?? ''}:${c.tag ?? ''}`}
              />
            ))}
            {!columns.length && (
              <div className="m-auto">
                <Empty busy={loading}>
                  {drive ? (
                    <Button
                      onClick={() =>
                        d(
                          openDrive({
                            source_id: drive.source_id,
                            label: drive.label,
                            fallbackScope: drive.hasExplicitSource ? undefined : drive.scopes[0],
                          }),
                        )
                      }
                    >
                      {t('重新打开目录', 'Reopen folder')}
                    </Button>
                  ) : (
                    <Button onClick={() => d(openSettings('sources'))}>
                      {t('配置云盘数据源', 'Configure Drive Sources')}
                    </Button>
                  )}
                </Empty>
              </div>
            )}
          </div>
          <aside className="w-64 shrink-0 overflow-auto border-l bg-background xl:w-80">
            {selectedItem ? (
              <Inspector item={selectedItem} />
            ) : (
              <div className="p-4">
                <Empty>
                  {activeTag
                    ? columns[0]?.total
                      ? tf(
                          '点击左侧「{tag}」标签下的文件夹展开浏览',
                          'Select a folder under "{tag}" on the left to browse',
                          { tag: activeTag },
                        )
                      : taggedMeetings.length > 0
                        ? tf(
                            '「{tag}」当前关联了 {count} 场 Teams 会议，点击上方会议胶囊即可查看逐字稿与结论',
                            '"{tag}" is linked to {count} Teams meeting(s) — click a meeting pill above to inspect transcripts & insights',
                            { tag: activeTag, count: taggedMeetings.length },
                          )
                        : tf(
                            '「{tag}」暂无已关注的云盘目录',
                            'No watched folders under "{tag}" yet',
                            { tag: activeTag },
                          )
                    : t('选择文件或文件夹查看详情', 'Select a file or folder to inspect details')}
                </Empty>
              </div>
            )}
          </aside>
        </div>
      )}
      <footer className="flex h-9 shrink-0 items-center gap-3 border-t px-4 text-xs">
        <p className="flex-1 truncate" title={path.join('/')}>
          {smartMode
            ? tf('筛选结果 · {count} 项', 'Filtered · {count} items', {
                count: searchResults.length,
              })
            : activeTag
              ? [tf('标签盘 · {tag}', 'Tag Drive · {tag}', { tag: activeTag }), ...path].join(
                  ' / ',
                )
              : [drive?.label, ...path].join(' / ')}
        </p>
        <span className="sub">
          {activeTag
            ? taggedMeetings.length
              ? tf(
                  '标签盘 · {folders} 个关注目录 · {meetings} 场关联会议',
                  'Tag Drive · {folders} watched folders · {meetings} linked meetings',
                  {
                    folders: formatCount(columns[0]?.total ?? 0),
                    meetings: taggedMeetings.length,
                  },
                )
              : tf('标签盘 · {folders} 个关注目录', 'Tag Drive · {folders} watched folders', {
                  folders: formatCount(columns[0]?.total ?? 0),
                })
            : tf('{label} · {files} 个文件 · {size}', '{label} · {files} files · {size}', {
                label: drive?.label ?? t('OneDrive 云盘', 'Drive Explorer'),
                files: formatCount(drive?.total_files),
                size: formatBytes(drive?.total_size ?? 0),
              })}
        </span>
      </footer>
    </div>
  );
}
