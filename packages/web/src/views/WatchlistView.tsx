import { useState } from 'react';
import type { WatchItem } from '@watchtower/shared';
import { useAppDispatch, useAppSelector } from '@/store/hooks';
import { removeWatch, setTagFilter, fetchWatchlist } from '@/store/watchlistSlice';
import { openWatch, setActiveView } from '@/store/appSlice';
import { Empty, FileIcon, Jump, Tags, TestPush } from '@/components/Common';
import { Card } from '@/components/ui/card';
import { Button } from '@/components/ui/button';
import {
  Dialog,
  DialogContent,
  DialogTitle,
  DialogDescription,
  DialogFooter,
} from '@/components/ui/dialog';
import {
  Table,
  TableHead,
  TableHeader,
  TableRow,
  TableCell,
  TableBody,
} from '@/components/ui/table';
import { formatBytes, formatCount } from '@/lib/utils';
export function WatchlistView() {
  const d = useAppDispatch();
  const { items, tagFilter, ready } = useAppSelector((s) => s.watchlist);
  const [target, set] = useState<WatchItem>();
  const tags = [...new Set(items.flatMap((w) => w.tags))];
  const filtered = items.filter((w) => !tagFilter || w.tags.includes(tagFilter));
  return (
    <div className="page">
      <div className="heading">
        <h2>已关注列表 · {filtered.length}</h2>
        <div className="line">
          <TestPush label="测试推送通知" />
          <Button size="sm" onClick={() => d(setActiveView('finder'))}>
            前往目录添加关注
          </Button>
        </div>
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
        <Table className="table-fixed">
          <TableHeader>
            <TableRow>
              <TableHead>名称与路径</TableHead>
              <TableHead className="w-[21%]">Tag 与备注</TableHead>
              <TableHead className="w-36">静默阈值</TableHead>
              <TableHead className="w-28">容量 / 更新</TableHead>
              <TableHead className="w-60 text-right">操作</TableHead>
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
                  <Tags tags={w.tags} />
                  <p className="sub mt-1 truncate" title={w.description}>
                    {w.description}
                  </p>
                </TableCell>
                <TableCell>{w.silent_days} 天无更新告警</TableCell>
                <TableCell>
                  {formatBytes(w.size ?? 0)}
                  <p className="sub mt-1">{formatCount(w.update_count)} 次更新</p>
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
