import { useMemo, useState } from 'react';
import { UNTAGGED_LABEL, type WatchItem } from '@watchtower/shared';
import { useAppDispatch, useAppSelector } from '@/store/hooks';
import { removeWatch, setTagFilter, fetchWatchlist } from '@/store/watchlistSlice';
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
import { formatBytes, formatCount } from '@/lib/utils';

const WATCHLIST_COLUMNS: readonly ResizableColumnDef[] = [
  { key: 'name', minWidth: 280 },
  { key: 'tags', defaultWidth: 240, minWidth: 160 },
  { key: 'silent', defaultWidth: 154, minWidth: 110 },
  { key: 'stats', defaultWidth: 156, minWidth: 120 },
  { key: 'ops', defaultWidth: 230, minWidth: 190 },
];

export function WatchlistView() {
  const d = useAppDispatch();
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

  return (
    <div className="page">
      <div className="heading">
        <h2>已关注列表 · {filtered.length}</h2>
        <Button size="sm" onClick={() => d(setActiveView('finder'))}>
          前往目录添加关注
        </Button>
      </div>
      <div className="line">
        {['', ...tags].map((t) => (
          <Button
            className="max-w-full rounded-full"
            key={t}
            size="sm"
            variant={t === tagFilter ? 'default' : 'outline'}
            onClick={() => d(setTagFilter(t))}
          >
            <span className="truncate">{t || '全部'}</span>
          </Button>
        ))}
      </div>
      <Card className="overflow-auto">
        <Table className="table-fixed" style={{ minWidth: minTableWidth }}>
          <TableColGroup columns={columns} />
          <TableHeader>
            <TableRow>
              {[
                ['name', '名称与路径', ''],
                ['tags', 'Tag 与备注', ''],
                ['silent', '静默告警', ''],
                ['stats', '容量 / 近 7 天', ''],
                ['ops', '操作', 'text-right'],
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
                      {UNTAGGED_LABEL}
                    </Badge>
                  )}
                  <p className="sub mt-1 truncate" title={w.description}>
                    {w.description}
                  </p>
                </TableCell>
                <TableCell>
                  {w.silent_days > 0 ? (
                    <span>{w.silent_days} 天无更新告警</span>
                  ) : (
                    <span className="sub">已关闭</span>
                  )}
                </TableCell>
                <TableCell>
                  {formatBytes(w.size ?? 0)}
                  <p className="sub mt-1">
                    近 7 天 {formatCount(w.recent_7d_count ?? w.update_count)} 次变动
                  </p>
                </TableCell>
                <TableCell>
                  <div className="flex justify-end">
                    <Jump id={w.item_id} />
                    <Button size="xs" variant="ghost" onClick={() => d(openWatch(w))}>
                      编辑
                    </Button>
                    <Button
                      size="xs"
                      variant="ghost"
                      className="text-red-500"
                      onClick={() => set(w)}
                    >
                      取消关注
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
              '没有匹配的关注项目'
            ) : (
              <Button onClick={() => d(fetchWatchlist())}>重新加载</Button>
            )}
          </Empty>
        )}
      </Card>
      <Dialog open={!!target} onOpenChange={() => set(undefined)}>
        <DialogContent>
          <DialogTitle>取消关注？</DialogTitle>
          <DialogDescription>
            取消后将停止接收「{target?.name}」的更新提醒。云盘内容会保留。
          </DialogDescription>
          <DialogFooter>
            <Button variant="outline" onClick={() => set(undefined)}>
              保留
            </Button>
            <Button
              variant="destructive"
              onClick={() => {
                if (target) d(removeWatch(target.item_id));
                set(undefined);
              }}
            >
              取消关注
            </Button>
          </DialogFooter>
        </DialogContent>
      </Dialog>
    </div>
  );
}
