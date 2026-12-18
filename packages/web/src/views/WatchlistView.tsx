import { useCallback, useEffect, useMemo, useState } from 'react';
import { FolderPlus, Zap } from 'lucide-react';
import { UNTAGGED_LABEL, type WatchItem } from '@watchtower/shared';
import { useAppDispatch, useAppSelector } from '@/store/hooks';
import { removeWatch, setTagFilter, fetchWatchlist } from '@/store/watchlistSlice';
import { defaultFilters, setFilters } from '@/store/updatesSlice';
import { openWatch, setActiveView } from '@/store/appSlice';
import { Empty, FileIcon, Jump, Tags } from '@/components/Common';
import { collectTagSuggestions } from '@/lib/tags';
import { Card } from '@/components/ui/card';
import { Button } from '@/components/ui/button';
import { Badge } from '@/components/ui/badge';
import {
  Dialog,
  DialogContent,
  DialogTitle,
  DialogDescription,
  DialogFooter,
} from '@/components/ui/dialog';
import {
  Table,
  TableColGroup,
  TableHead,
  TableHeader,
  TableRow,
  TableCell,
  TableBody,
} from '@/components/ui/table';
import { useResizableColumns, type ResizableColumnDef } from '@/lib/tableColumns';
import { useI18n } from '@/lib/i18n';
import { formatBytes, formatCount } from '@/lib/utils';

const WATCHLIST_COLUMNS: readonly ResizableColumnDef[] = [
  { key: 'name', minWidth: 260 },
  { key: 'tags', defaultWidth: 230, minWidth: 150 },
  { key: 'silent', defaultWidth: 150, minWidth: 110 },
  { key: 'stats', defaultWidth: 152, minWidth: 118 },
  { key: 'ops', defaultWidth: 288, minWidth: 236 },
];

export function WatchlistView() {
  const d = useAppDispatch();
  const { t, tf } = useI18n();
  const { items, tagFilter, ready } = useAppSelector((s) => s.watchlist);
  const [target, set] = useState<WatchItem>();
  const { columns, minTableWidth, setColumnWidth, resetColumn } = useResizableColumns(
    'watchlist',
    WATCHLIST_COLUMNS,
  );
  const tags = useMemo(() => {
    const list = collectTagSuggestions(items).map((s) => s.tag);
    if (items.some((w) => !w.tags.length)) list.push(UNTAGGED_LABEL);
    return list;
  }, [items]);
  const filtered = items.filter((w) => {
    if (!tagFilter) return true;
    if (tagFilter === UNTAGGED_LABEL) return w.tags.length === 0;
    return w.tags.includes(tagFilter);
  });

  const goLiveUpdates = useCallback(
    (specificTag?: string) => {
      const targetTag = specificTag ?? tagFilter;
      if (targetTag) {
        d(setFilters({ ...defaultFilters, tag: targetTag }));
      } else {
        d(setFilters({ ...defaultFilters, watchedOnly: true }));
      }
      d(setActiveView('updates'));
    },
    [d, tagFilter],
  );

  // Single-key `U` shortcut inside Watchlist jumps straight to Live Updates (keeping active Tag filter)
  useEffect(() => {
    function onKey(e: KeyboardEvent) {
      if (e.metaKey || e.ctrlKey || e.altKey || e.shiftKey) return;
      if (document.querySelector('[role="dialog"]')) return;
      if (
        e.target instanceof HTMLInputElement ||
        e.target instanceof HTMLTextAreaElement ||
        e.target instanceof HTMLSelectElement
      )
        return;
      if (e.key.toLowerCase() === 'u') {
        e.preventDefault();
        goLiveUpdates();
      }
    }
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [goLiveUpdates]);

  const displayTag = (tag: string) =>
    tag === UNTAGGED_LABEL ? t(UNTAGGED_LABEL, 'Untagged') : tag;

  return (
    <div className="page">
      <div className="heading">
        <h2>{tf('已关注列表 · {count}', 'Watchlist · {count}', { count: filtered.length })}</h2>
        <div className="line">
          <Button
            size="sm"
            variant="outline"
            onClick={() => goLiveUpdates()}
            title={t(
              '快捷键 U：直接前往实时更新流（自动带入当前筛选 Tag）',
              'Shortcut U: Jump to Live Feed with the active tag filter',
            )}
          >
            <Zap className="size-3.5 text-blue-500" />
            {tagFilter
              ? tf('查看「{tag}」更新流', 'View "{tag}" Live Feed', {
                  tag: displayTag(tagFilter),
                })
              : t('查看已关注更新流', 'View Watched Feed')}
            <kbd className="ml-1 rounded border bg-muted px-1 py-px font-mono text-[10px] text-muted-foreground">
              U
            </kbd>
          </Button>
          <Button size="sm" onClick={() => d(setActiveView('finder'))}>
            <FolderPlus className="size-3.5" />
            {t('去云盘添加关注', 'Add from Drive')}
          </Button>
        </div>
      </div>
      <div className="line">
        {['', ...tags].map((tag) => (
          <Button
            className="max-w-full rounded-full"
            key={tag}
            size="sm"
            variant={tag === tagFilter ? 'default' : 'outline'}
            onClick={() => d(setTagFilter(tag))}
          >
            <span className="truncate">{tag ? displayTag(tag) : t('全部', 'All')}</span>
          </Button>
        ))}
      </div>
      <Card className="overflow-auto">
        <Table className="table-fixed" style={{ minWidth: minTableWidth }}>
          <TableColGroup columns={columns} />
          <TableHeader>
            <TableRow>
              {[
                ['name', t('名称与路径', 'Name & Path'), ''],
                ['tags', t('Tag 与备注', 'Tags & Notes'), ''],
                ['silent', t('静默告警', 'Silent Alert'), ''],
                ['stats', t('体积 / 近 7 天', 'Size / Last 7d'), ''],
                ['ops', t('操作', 'Actions'), 'text-right'],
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
            {filtered.map((w) => (
              <TableRow key={w.id}>
                <TableCell>
                  <div className="flex items-center gap-2">
                    <FileIcon folder={w.is_folder} />
                    <b className="truncate" title={w.name}>
                      {w.name}
                    </b>
                  </div>
                  <p className="sub mt-1 truncate" title={w.path}>
                    {w.path}
                  </p>
                </TableCell>
                <TableCell>
                  {w.tags.length ? (
                    <Tags tags={w.tags} />
                  ) : (
                    <Badge variant="outline" className="text-muted-foreground">
                      {t(UNTAGGED_LABEL, 'Untagged')}
                    </Badge>
                  )}
                  <p className="sub mt-1 truncate" title={w.description}>
                    {w.description}
                  </p>
                </TableCell>
                <TableCell>
                  {w.silent_days > 0 ? (
                    <span>
                      {tf('{days} 天无更新告警', 'Alert after {days}d silent', {
                        days: w.silent_days,
                      })}
                    </span>
                  ) : (
                    <span className="sub">{t('已关闭', 'Off')}</span>
                  )}
                </TableCell>
                <TableCell>
                  {formatBytes(w.size ?? 0)}
                  <p className="sub mt-1">
                    {tf('近 7 天 {count} 次变动', '{count} changes in 7d', {
                      count: formatCount(w.recent_7d_count ?? w.update_count),
                    })}
                  </p>
                </TableCell>
                <TableCell>
                  <div className="flex justify-end gap-0.5">
                    <Button
                      size="xs"
                      variant="ghost"
                      title={
                        w.tags[0]
                          ? tf('前往实时更新流查看「{tag}」动态', 'View "{tag}" activity in Live Feed', {
                              tag: w.tags[0],
                            })
                          : t('前往实时更新流查看已关注动态', 'View watched activity in Live Feed')
                      }
                      onClick={() => goLiveUpdates(w.tags[0] ?? '')}
                    >
                      <Zap className="size-3 text-blue-500" />
                      {t('动态', 'Feed')}
                    </Button>
                    <Jump id={w.item_id} />
                    <Button size="xs" variant="ghost" onClick={() => d(openWatch(w))}>
                      {t('编辑', 'Edit')}
                    </Button>
                    <Button
                      size="xs"
                      variant="ghost"
                      className="text-red-500"
                      onClick={() => set(w)}
                    >
                      {t('取消关注', 'Unwatch')}
                    </Button>
                  </div>
                </TableCell>
              </TableRow>
            ))}
          </TableBody>
        </Table>
        {!filtered.length && (
          <Empty>
            {ready ? (
              t('没有匹配的关注项目', 'No matching watched items')
            ) : (
              <Button onClick={() => d(fetchWatchlist())}>{t('重新加载', 'Reload')}</Button>
            )}
          </Empty>
        )}
      </Card>
      <Dialog open={!!target} onOpenChange={() => set(undefined)}>
        <DialogContent>
          <DialogTitle>{t('取消关注？', 'Unwatch item?')}</DialogTitle>
          <DialogDescription>
            {tf(
              '取消后将停止接收「{name}」的更新提醒。云盘内容会保留。',
              'You will stop receiving update alerts for "{name}". Your cloud files remain untouched.',
              { name: target?.name ?? '' },
            )}
          </DialogDescription>
          <DialogFooter>
            <Button variant="outline" onClick={() => set(undefined)}>
              {t('保留', 'Keep')}
            </Button>
            <Button
              variant="destructive"
              onClick={() => {
                if (target) d(removeWatch(target.item_id));
                set(undefined);
              }}
            >
              {t('取消关注', 'Unwatch')}
            </Button>
          </DialogFooter>
        </DialogContent>
      </Dialog>
    </div>
  );
}
