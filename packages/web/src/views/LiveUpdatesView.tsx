import { useEffect, useMemo, useRef } from 'react';
import { Zap, CheckCheck, Star } from 'lucide-react';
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
  TableHead,
  TableHeader,
  TableRow,
  TableCell,
  TableBody,
} from '@/components/ui/table';
import { Badge } from '@/components/ui/badge';
import { Button } from '@/components/ui/button';
import { formatBytes, formatCount, formatTimeShort, canDiff } from '@/lib/utils';
export function LiveUpdatesView() {
  const d = useAppDispatch();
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
  function options(title: string, names: string[], current: string): [string, string][] {
    return [
      ['', title],
      ...Array.from(new Set([...names, current].filter(Boolean)), (v): [string, string] => [v, v]),
    ];
  }
  return (
    <div className="flex h-full min-h-80 flex-col">
      <div className="shrink-0 space-y-4 border-b p-5">
        <div className="heading">
          <div className="line">
            <Zap className="size-5 text-blue-500" />
            <h2>实时更新流</h2>
            <Badge variant={connected ? 'success' : 'warning'}>
              <span className="size-1.5 rounded-full bg-current motion-safe:animate-pulse" />
              {connected ? 'LIVE' : '重连中'}
            </Badge>
            <span className="sub">
              已加载 {formatCount(items.length)} / {formatCount(total)} 条
            </span>
          </div>
          <div className="line">
            <Button size="sm" variant="outline" onClick={() => d(markRead())}>
              <CheckCheck />
              全部已读
            </Button>
          </div>
        </div>
        <div className="line">
          <Choice
            label="更新人"
            value={modifiedBy}
            options={options(
              '全部更新人',
              filterOptions.modifiers.map((m) => m.name),
              modifiedBy,
            )}
            onChange={(v) => d(setFilters({ modifiedBy: v }))}
          />
          <Choice
            label="操作行为"
            value={action}
            options={options(
              '全部操作行为',
              filterOptions.actions.map((m) => m.name),
              action,
            )}
            onChange={(v) => d(setFilters({ action: v }))}
          />
          <Choice
            label="业务 Tag"
            value={tag}
            options={options('全部业务 Tag', availableTags, tag)}
            onChange={(v) => d(setFilters({ tag: v }))}
          />
          <Segments
            value={watchedOnly ? 'yes' : 'no'}
            options={[
              ['no', '全部'],
              ['yes', '仅已关注'],
            ]}
            onChange={(v) => d(setFilters({ watchedOnly: v === 'yes' }))}
          />
          <Button size="sm" variant="ghost" onClick={() => d(setFilters(defaultFilters))}>
            重置过滤
          </Button>
        </div>
      </div>
      <div ref={root} className="min-h-0 flex-1 overflow-auto bg-card">
        <Table className="table-fixed">
          <TableHeader className="sticky top-0 z-10 bg-muted">
            <TableRow>
              {['同步时间', '操作行为', '文件与路径', '更新人', '大小', '预览 / 对比'].map((h, i) => (
                <TableHead key={h} className={['w-32', 'w-28', '', 'w-[15%]', 'w-24', 'w-40'][i]}>
                  {h}
                </TableHead>
              ))}
            </TableRow>
          </TableHeader>
          <TableBody>
            {items.map((e, i) => {
              const jump = () => d(e.tombstoned ? toast('该文件已删除') : jumpToItem(e.item_id));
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
                  </TableCell>
                  <TableCell className="truncate" title={e.modified_by}>
                    {e.modified_by || '—'}
                  </TableCell>
                  <TableCell>{formatBytes(e.size)}</TableCell>
                  <TableCell>
                    {!e.tombstoned && canDiff(e, limit) && (
                      <div className="flex items-center gap-1 whitespace-nowrap">
                        <Preview id={e.item_id} label="预览" />
                        <Diff id={e.item_id} label="对比" />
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
              重新加载
            </Button>
          </div>
        ) : !items.length ? (
          <Empty busy={loading}>暂无匹配更新</Empty>
        ) : (
          <div className="sub p-4 text-center">
            {loadingMore ? '正在加载…' : hasMore ? '向下滚动加载更多' : '已显示全部更新'}
          </div>
        )}
      </div>
    </div>
  );
}
