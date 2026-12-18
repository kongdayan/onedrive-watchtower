import { useEffect, useMemo, useRef } from 'react';
import { AlertTriangle, Zap, CheckCheck, Sparkles, Star } from 'lucide-react';
import { UNTAGGED_LABEL } from '@watchtower/shared';
import { useAppDispatch, useAppSelector } from '@/store/hooks';
import {
  defaultFilters,
  setFilters,
  fetchUpdatesInitial,
  fetchUpdatesMore,
  fetchUpdateFilters,
} from '@/store/updatesSlice';
import { markRead, toast } from '@/store/appSlice';
import { jumpToItem } from '@/store/finderSlice';
import { Action, Choice, Diff, Empty, FileIcon, Preview, Segments } from '@/components/Common';
import { collectTagSuggestions } from '@/lib/tags';
import {
  Table,
  TableColGroup,
  TableHead,
  TableHeader,
  TableRow,
  TableCell,
  TableBody,
} from '@/components/ui/table';
import { Badge } from '@/components/ui/badge';
import { Button } from '@/components/ui/button';
import { useResizableColumns, type ResizableColumnDef } from '@/lib/tableColumns';
import { formatBytes, formatCount, formatTimeShort, canDiff } from '@/lib/utils';
import { useI18n } from '@/lib/i18n';

const UPDATES_COLUMNS: readonly ResizableColumnDef[] = [
  { key: 'time', defaultWidth: 148, minWidth: 118 },
  { key: 'action', defaultWidth: 118, minWidth: 92 },
  { key: 'file', minWidth: 280 },
  { key: 'modifier', defaultWidth: 170, minWidth: 110 },
  { key: 'size', defaultWidth: 108, minWidth: 84 },
  { key: 'ops', defaultWidth: 178, minWidth: 148 },
];
export function LiveUpdatesView() {
  const d = useAppDispatch();
  const { t, tf, actionLabel } = useI18n();
  const {
    items,
    total,
    watchedOnly,
    action,
    tag,
    modifiedBy,
    loading,
    loadingMore,
    hasMore,
    filterOptions,
    failed,
  } = useAppSelector((s) => s.updates);
  const connected = useAppSelector((s) => s.app.sseConnected);
  const limit = useAppSelector((s) => s.settings.settings?.maxDiffFileSizeMb);
  const watches = useAppSelector((s) => s.watchlist.items);
  const availableTags = useMemo(() => {
    const list = collectTagSuggestions(watches).map((s) => s.tag);
    if (watches.some((w) => !w.tags.length)) list.push(UNTAGGED_LABEL);
    return list;
  }, [watches]);
  const root = useRef<HTMLDivElement>(null),
    target = useRef<HTMLTableRowElement>(null);
  const { columns, minTableWidth, setColumnWidth, resetColumn } = useResizableColumns(
    'live-updates',
    UPDATES_COLUMNS,
  );
  useEffect(() => {
    void d(fetchUpdateFilters());
  }, [d]);
  useEffect(() => {
    if (root.current) root.current.scrollTop = 0;
    void d(fetchUpdatesInitial());
  }, [d, watchedOnly, action, tag, modifiedBy]);
  useEffect(() => {
    const el = root.current,
      row = target.current;
    if (!el || !row || !hasMore || loadingMore || failed) return;
    function more() {
      void d(fetchUpdatesMore());
    }
    const observer =
      typeof IntersectionObserver === 'undefined'
        ? null
        : new IntersectionObserver(
            (entries) => {
              if (entries.some((e) => e.isIntersecting)) more();
            },
            { root: el },
          );
    observer?.observe(row);
    const check = () => {
      if (row.getBoundingClientRect().top <= el.getBoundingClientRect().bottom) more();
    };
    el.addEventListener('scroll', check);
    check();
    return () => {
      observer?.disconnect();
      el.removeEventListener('scroll', check);
    };
  }, [d, hasMore, loadingMore, items.length, failed]);
  function options(
    title: string,
    names: string[],
    current: string,
    formatLabel: (v: string) => string = (v) => v,
  ): [string, string][] {
    return [
      ['', title],
      ...Array.from(new Set([...names, current].filter(Boolean)), (v): [string, string] => [
        v,
        formatLabel(v),
      ]),
    ];
  }
  return (
    <div className="flex h-full min-h-80 w-full flex-col px-5 py-4 xl:px-6 xl:py-5">
      <div className="shrink-0 space-y-4 pb-4">
        <div className="heading">
          <div className="line">
            <Zap className="size-5 text-blue-500" />
            <h2>{t('实时更新流', 'Live Activity Feed')}</h2>
            <Badge variant={connected ? 'success' : 'warning'}>
              <span className="size-1.5 rounded-full bg-current motion-safe:animate-pulse" />
              {connected ? t('实时同步', 'Live Sync') : t('同步重连中', 'Reconnecting')}
            </Badge>
            <span className="sub">
              {tf('已加载 {loaded} / {total} 条', 'Loaded {loaded} / {total}', {
                loaded: formatCount(items.length),
                total: formatCount(total),
              })}
            </span>
          </div>
          <div className="line">
            <Button size="sm" variant="outline" onClick={() => d(markRead())}>
              <CheckCheck />
              {t('全部已读', 'Mark All Read')}
            </Button>
          </div>
        </div>
        <div className="line">
          <Choice
            label={t('更新人', 'Modified by')}
            value={modifiedBy}
            options={options(
              t('全部更新人', 'All Members'),
              filterOptions.modifiers.map((m) => m.name),
              modifiedBy,
            )}
            onChange={(v) => d(setFilters({ modifiedBy: v }))}
          />
          <Choice
            label={t('操作行为', 'Action')}
            value={action}
            options={options(
              t('全部操作行为', 'All Actions'),
              filterOptions.actions.map((m) => m.name),
              action,
              actionLabel,
            )}
            onChange={(v) => d(setFilters({ action: v }))}
          />
          <Choice
            label={t('业务 Tag', 'Tag')}
            value={tag}
            options={options(t('全部业务 Tag', 'All Tags'), availableTags, tag, (v) =>
              v === UNTAGGED_LABEL ? t(UNTAGGED_LABEL, 'Untagged') : v,
            )}
            onChange={(v) => d(setFilters({ tag: v }))}
          />
          <Segments
            value={watchedOnly ? 'yes' : 'no'}
            options={[
              ['no', t('全部', 'All')],
              ['yes', t('仅已关注', 'Watched Only')],
            ]}
            onChange={(v) => d(setFilters({ watchedOnly: v === 'yes' }))}
          />
          <Button size="sm" variant="ghost" onClick={() => d(setFilters(defaultFilters))}>
            {t('清空筛选', 'Clear Filters')}
          </Button>
        </div>
      </div>
      <div
        ref={root}
        className="min-h-0 flex-1 overflow-auto rounded-xl border bg-card shadow-xs"
      >
        <Table className="table-fixed" style={{ minWidth: minTableWidth }}>
          <TableColGroup columns={columns} />
          <TableHeader className="sticky top-0 z-10 bg-muted">
            <TableRow>
              {[
                ['time', t('同步时间', 'Synced At'), ''],
                ['action', t('操作行为', 'Action'), ''],
                ['file', t('文件与路径', 'File & Path'), ''],
                ['modifier', t('更新人', 'Modified By'), ''],
                ['size', t('大小', 'Size'), ''],
                ['ops', t('预览 / 对比', 'Preview / Diff'), 'text-right'],
              ].map(([key, h, cls], i, arr) => {
                const col = columns[i];
                return (
                  <TableHead
                    key={key}
                    className={cls}
                    resizable={i < arr.length - 1}
                    minWidth={col?.minWidth}
                    maxWidth={col?.maxWidth}
                    onResizeWidth={(w) => setColumnWidth(key!, w)}
                    onResetWidth={() => resetColumn(key!)}
                  >
                    {h}
                  </TableHead>
                );
              })}
            </TableRow>
          </TableHeader>
          <TableBody>
            {items.map((e, i) => {
              const jump = () =>
                d(
                  e.tombstoned
                    ? toast(t('该文件已删除', 'This file has been deleted'))
                    : jumpToItem(e.item_id),
                );
              return (
                <TableRow
                  key={e.id}
                  ref={i === Math.max(0, items.length - 50) ? target : null}
                  onClick={jump}
                  className="cursor-pointer"
                >
                  <TableCell className="text-muted-foreground">
                    {formatTimeShort(e.synced_at)}
                  </TableCell>
                  <TableCell>
                    <Action actions={e.actions} />
                  </TableCell>
                  <TableCell>
                    <button
                      title={e.path}
                      className="flex w-full items-center gap-1.5 text-left font-medium"
                    >
                      <FileIcon folder={e.is_folder} />
                      <span className="truncate">{e.name}</span>
                      {e.is_watched && <Star className="size-3 fill-amber-400 text-amber-500" />}
                      {e.is_watched && !e.is_read && (
                        <span className="size-1.5 shrink-0 rounded-full bg-red-500" />
                      )}
                    </button>
                    <p className="sub mt-1 truncate" title={e.path}>
                      {e.path}
                    </p>
                    {e.diff_summary && (
                      <div className="mt-1.5 flex flex-wrap items-center gap-1.5 text-[11px]">
                        <span
                          title={e.diff_summary}
                          className="inline-flex max-w-full items-center gap-1 rounded-md border border-violet-500/20 bg-violet-500/[0.06] px-2 py-0.5 text-foreground/90"
                        >
                          <Sparkles className="size-3 shrink-0 text-violet-500" />
                          <span className="truncate">{e.diff_summary}</span>
                        </span>
                        {e.diff_risk && (
                          <span
                            title={e.diff_risk}
                            className="inline-flex max-w-full items-center gap-1 rounded-md border border-amber-500/25 bg-amber-500/10 px-2 py-0.5 text-amber-800 dark:text-amber-300"
                          >
                            <AlertTriangle className="size-3 shrink-0" />
                            <span className="truncate">{e.diff_risk}</span>
                          </span>
                        )}
                      </div>
                    )}
                  </TableCell>
                  <TableCell className="truncate" title={e.modified_by}>
                    {e.modified_by || '—'}
                  </TableCell>
                  <TableCell>{formatBytes(e.size)}</TableCell>
                  <TableCell className="text-right">
                    {!e.tombstoned && canDiff(e, limit) && (
                      <div className="flex items-center justify-end gap-1 whitespace-nowrap">
                        <Preview id={e.item_id} path={e.path} label={t('预览', 'Preview')} />
                        <Diff id={e.item_id} path={e.path} label={t('对比', 'Diff')} />
                      </div>
                    )}
                  </TableCell>
                </TableRow>
              );
            })}
          </TableBody>
        </Table>
        {failed ? (
          <div className="p-4 text-center">
            <Button
              onClick={() => (items.length ? d(fetchUpdatesMore()) : d(fetchUpdatesInitial()))}
            >
              {t('重新加载', 'Reload')}
            </Button>
          </div>
        ) : !items.length ? (
          <Empty busy={loading}>{t('暂无匹配更新', 'No matching updates')}</Empty>
        ) : (
          <div className="sub p-4 text-center">
            {loadingMore
              ? t('正在加载…', 'Loading…')
              : hasMore
                ? t('向下滚动加载更多', 'Scroll down to load more')
                : t('已显示全部更新', 'All updates loaded')}
          </div>
        )}
      </div>
    </div>
  );
}
