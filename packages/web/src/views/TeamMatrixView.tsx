import { useEffect, useMemo, useState } from 'react';
import type { TeamMatrixCell } from '@watchtower/shared';
import { useAppDispatch, useAppSelector } from '@/store/hooks';
import { fetchTeamMatrix, setMatrixDays } from '@/store/pulseSlice';
import { setActiveView } from '@/store/appSlice';
import { defaultFilters, setFilters } from '@/store/updatesSlice';
import { Action, Diff, Empty, Jump, Preview, Segments } from '@/components/Common';
import { Card } from '@/components/ui/card';
import { Button } from '@/components/ui/button';
import { Dialog, DialogTitle, DialogDescription, DialogContent } from '@/components/ui/dialog';
import {
  Table,
  TableColGroup,
  TableHeader,
  TableHead,
  TableBody,
  TableRow,
  TableCell,
} from '@/components/ui/table';
import { useResizableColumns, type ResizableColumnDef } from '@/lib/tableColumns';
import { formatTimeShort } from '@/lib/utils';
export function TeamMatrixView() {
  const d = useAppDispatch();
  const [cell, set] = useState<TeamMatrixCell>();
  const { matrixData: data, matrixDays: days, matrixLoading } = useAppSelector((s) => s.pulse);
  useEffect(() => {
    void d(fetchTeamMatrix());
  }, [d, days]);
  const colDefs = useMemo<ResizableColumnDef[]>(
    () => [
      { key: '__member__', defaultWidth: 230, minWidth: 160, maxWidth: 420 },
      ...(data?.tags ?? []).map((t) => ({
        key: t,
        defaultWidth: 136,
        minWidth: 96,
        maxWidth: 320,
      })),
    ],
    [data?.tags],
  );
  const { columns, minTableWidth, setColumnWidth, resetColumn } = useResizableColumns(
    'team-matrix',
    colDefs,
  );
  const lookup = new Map(data?.cells.map((c) => [JSON.stringify([c.member, c.tag]), c]));
  const max = data?.cells.reduce((n, c) => Math.max(n, c.change_count), 1) ?? 1;
  return (
    <div className="page">
      <div className="heading">
        <h2>人 × Tag 投入热力矩阵</h2>
        <Segments
          options={[
            ['7', '7 天'],
            ['30', '30 天'],
            ['90', '90 天'],
          ]}
          value={String(days)}
          onChange={(v) => d(setMatrixDays(v === '7' ? 7 : v === '30' ? 30 : 90))}
        />
      </div>
      <div className="heading sub">
        <span>点击任意高亮格子，查看该成员在该业务方向下的详细变动文件。</span>
        <span className="line">
          0 <span className="h-2 w-24 rounded bg-gradient-to-r from-blue-100 to-blue-700" />
          {max} 次
        </span>
      </div>
      <Card className="max-h-[72vh] overflow-auto">
        {data?.members.length && data.tags.length ? (
          <Table className="table-fixed" style={{ minWidth: minTableWidth }}>
            <TableColGroup columns={columns} />
            <TableHeader className="sticky top-0 z-20 bg-muted">
              <TableRow>
                <TableHead
                  className="sticky left-0 z-30 bg-muted"
                  resizable
                  minWidth={160}
                  maxWidth={420}
                  onResizeWidth={(w) => setColumnWidth('__member__', w)}
                  onResetWidth={() => resetColumn('__member__')}
                >
                  成员 / 变动总数
                </TableHead>
                {data.tags.map((t, idx) => (
                  <TableHead
                    className="text-center"
                    title={t}
                    key={t}
                    resizable={idx < data.tags.length - 1}
                    minWidth={96}
                    maxWidth={320}
                    onResizeWidth={(w) => setColumnWidth(t, w)}
                    onResetWidth={() => resetColumn(t)}
                  >
                    {t}
                  </TableHead>
                ))}
              </TableRow>
            </TableHeader>
            <TableBody>
              {data.members.map((m) => (
                <TableRow key={m.name}>
                  <TableCell className="sticky left-0 z-10 bg-card">
                    <div className="flex items-center gap-3">
                      <b className="flex-1 truncate" title={m.name}>
                        {m.name}
                      </b>
                      <span className="sub">{m.total_changes}</span>
                    </div>
                  </TableCell>
                  {data.tags.map((t) => {
                    const c = lookup.get(JSON.stringify([m.name, t]));
                    const level = Math.sqrt((c?.change_count ?? 0) / max);
                    return (
                      <TableCell key={t} className="px-2 py-1.5 first:pl-2 last:pr-3">
                        {c?.change_count ? (
                          <button
                            title={m.name + ' · ' + t + ' · ' + c.file_count + ' 个文件'}
                            onClick={() => set(c)}
                            className="h-11 w-full rounded-md font-semibold hover:ring-2 hover:ring-blue-400"
                            style={{
                              backgroundColor: 'rgba(37,99,235,' + (0.11 + 0.89 * level) + ')',
                              color: level > 0.6 ? 'white' : undefined,
                            }}
                          >
                            {c.change_count}
                          </button>
                        ) : (
                          <div className="rounded-md bg-muted/40 py-3 text-center text-muted-foreground">
                            —
                          </div>
                        )}
                      </TableCell>
                    );
                  })}
                </TableRow>
              ))}
            </TableBody>
          </Table>
        ) : (
          <Empty busy={matrixLoading}>
            {data ? (
              '当前时间段暂无成员变动'
            ) : (
              <Button onClick={() => d(fetchTeamMatrix())}>重试</Button>
            )}
          </Empty>
        )}
      </Card>
      <Dialog open={!!cell} onOpenChange={() => set(undefined)}>
        {cell && (
          <DialogContent className="left-auto right-0 top-0 flex h-dvh translate-x-0 translate-y-0 flex-col overflow-auto rounded-none">
            <DialogTitle className="break-all pr-6">
              {cell.member} · {cell.tag}
            </DialogTitle>
            <DialogDescription>
              近 {days} 天变动 {cell.change_count} 次，共 {cell.file_count} 个文件，显示{' '}
              {cell.top_files.length} 项
            </DialogDescription>
            {cell.file_count > cell.top_files.length && (
              <Button
                variant="outline"
                onClick={() => {
                  d(setFilters({ ...defaultFilters, modifiedBy: cell.member, tag: cell.tag }));
                  d(setActiveView('updates'));
                }}
              >
                前往实时更新流查看全部记录
              </Button>
            )}
            {!cell.file_count && <p className="sub">此时间段仅有文件夹变动。</p>}
            {cell.top_files.map((f, i) => (
              <div className="space-y-2 border-t pt-4" key={i}>
                <b className="break-all">{f.name}</b>
                <p className="sub break-all">{f.path}</p>
                <div className="line">
                  <Action actions={f.actions} />
                  {formatTimeShort(f.synced_at)}
                </div>
                <div className="line">
                  <Jump id={f.item_id} />
                  <Preview id={f.item_id} path={f.path} />
                  <Diff id={f.item_id} path={f.path} />
                </div>
              </div>
            ))}
          </DialogContent>
        )}
      </Dialog>
    </div>
  );
}
