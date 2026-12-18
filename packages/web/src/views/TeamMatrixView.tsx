import { useEffect, useMemo, useState } from 'react';
import { UNTAGGED_LABEL, type TeamMatrixCell } from '@watchtower/shared';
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
import { useI18n } from '@/lib/i18n';
export function TeamMatrixView() {
  const d = useAppDispatch();
  const { t, tf } = useI18n();
  const [cell, set] = useState<TeamMatrixCell>();
  const { matrixData: data, matrixDays: days, matrixLoading } = useAppSelector((s) => s.pulse);
  const displayTag = (tag: string) => (tag === UNTAGGED_LABEL ? t(UNTAGGED_LABEL, 'Untagged') : tag);
  useEffect(() => {
    void d(fetchTeamMatrix());
  }, [d, days]);
  const colDefs = useMemo<ResizableColumnDef[]>(
    () => [
      { key: '__member__', defaultWidth: 230, minWidth: 160, maxWidth: 420 },
      ...(data?.tags ?? []).map((tag) => ({
        key: tag,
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
        <h2>{t('人 × Tag 投入热力矩阵', 'Team Focus Matrix')}</h2>
        <Segments
          options={[
            ['7', t('7 天', '7d')],
            ['30', t('30 天', '30d')],
            ['90', t('90 天', '90d')],
          ]}
          value={String(days)}
          onChange={(v) => d(setMatrixDays(v === '7' ? 7 : v === '30' ? 30 : 90))}
        />
      </div>
      <div className="heading sub">
        <span>
          {t(
            '点击任意高亮格子，查看该成员在该业务方向下的详细变动文件。',
            'Click any highlighted cell to inspect files updated by that member under that tag.',
          )}
        </span>
        <span className="line">
          0 <span className="h-2 w-24 rounded bg-gradient-to-r from-blue-100 to-blue-700" />
          {tf('{max} 次', max === 1 ? '{max} change' : '{max} changes', { max })}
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
                  {t('成员 / 变动总数', 'Member / Changes')}
                </TableHead>
                {data.tags.map((tag, idx) => (
                  <TableHead
                    className="text-center"
                    title={displayTag(tag)}
                    key={tag}
                    resizable={idx < data.tags.length - 1}
                    minWidth={96}
                    maxWidth={320}
                    onResizeWidth={(w) => setColumnWidth(tag, w)}
                    onResetWidth={() => resetColumn(tag)}
                  >
                    {displayTag(tag)}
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
                  {data.tags.map((tag) => {
                    const c = lookup.get(JSON.stringify([m.name, tag]));
                    const level = Math.sqrt((c?.change_count ?? 0) / max);
                    return (
                      <TableCell key={tag} className="px-2 py-1.5 first:pl-2 last:pr-3">
                        {c?.change_count ? (
                          <button
                            title={tf(
                              '{member} · {tag} · {files} 个文件',
                              c.file_count === 1
                                ? '{member} · {tag} · {files} file'
                                : '{member} · {tag} · {files} files',
                              { member: m.name, tag: displayTag(tag), files: c.file_count },
                            )}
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
              t('当前时间段暂无成员变动', 'No member activity in this time range')
            ) : (
              <Button onClick={() => d(fetchTeamMatrix())}>{t('重试', 'Retry')}</Button>
            )}
          </Empty>
        )}
      </Card>
      <Dialog open={!!cell} onOpenChange={() => set(undefined)}>
        {cell && (
          <DialogContent className="left-auto right-0 top-0 flex h-dvh translate-x-0 translate-y-0 flex-col overflow-auto rounded-none">
            <DialogTitle className="break-all pr-6">
              {cell.member} · {displayTag(cell.tag)}
            </DialogTitle>
            <DialogDescription>
              {tf(
                '近 {days} 天变动 {changes} 次，共 {files} 个文件，显示 {shown} 项',
                'Last {days}d: {changes} {changeWord} across {files} {fileWord}, showing {shown}',
                {
                  days,
                  changes: cell.change_count,
                  changeWord: cell.change_count === 1 ? 'change' : 'changes',
                  files: cell.file_count,
                  fileWord: cell.file_count === 1 ? 'file' : 'files',
                  shown: cell.top_files.length,
                },
              )}
            </DialogDescription>
            {cell.file_count > cell.top_files.length && (
              <Button
                variant="outline"
                onClick={() => {
                  d(setFilters({ ...defaultFilters, modifiedBy: cell.member, tag: cell.tag }));
                  d(setActiveView('updates'));
                }}
              >
                {t('前往实时更新流查看全部记录', 'View all in Live Activity Feed')}
              </Button>
            )}
            {!cell.file_count && (
              <p className="sub">
                {t('此时间段仅有文件夹变动。', 'Only folder changes occurred in this period.')}
              </p>
            )}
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
