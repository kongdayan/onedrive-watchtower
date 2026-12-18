import { useMemo, useState } from 'react';
import { ArrowRight, Code2, FileSpreadsheet, ListChecks, Search, Table2 } from 'lucide-react';
import type { SheetDiff } from '@watchtower/shared';
import { diffInlineTokens } from '@/lib/textDiff';
import { useI18n } from '@/lib/i18n';
import { cn } from '@/lib/utils';
import { Badge } from './ui/badge';
import { Button } from './ui/button';
import { Input } from './ui/input';

export interface SpreadsheetDiffViewerProps {
  sheetDiffs: SheetDiff[];
  leftVersionLabel?: string;
  rightVersionLabel?: string;
  onSwitchToText?: () => void;
}

function colLetter(index: number): string {
  let n = index + 1;
  let out = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out;
}

function highlightSearch(text: string, query: string): React.ReactNode {
  if (!query || !text) return text;
  const lower = text.toLowerCase();
  const needle = query.toLowerCase();
  const nodes: React.ReactNode[] = [];
  let start = 0;
  let idx = lower.indexOf(needle, start);
  let k = 0;
  while (idx >= 0) {
    if (idx > start) nodes.push(text.slice(start, idx));
    nodes.push(
      <mark key={k++} className="rounded-[2px] bg-amber-300/80 text-zinc-950">
        {text.slice(idx, idx + needle.length)}
      </mark>,
    );
    start = idx + needle.length;
    idx = lower.indexOf(needle, start);
  }
  if (start < text.length) nodes.push(text.slice(start));
  return nodes;
}

function ChangedCellValue({
  oldVal,
  newVal,
  query,
}: {
  oldVal: string;
  newVal: string;
  query: string;
}) {
  if (!oldVal && newVal) {
    return (
      <span className="inline-block rounded bg-emerald-500/15 px-1.5 py-0.5 font-medium text-emerald-800 dark:text-emerald-200">
        + {highlightSearch(newVal, query)}
      </span>
    );
  }
  if (oldVal && !newVal) {
    return (
      <span className="inline-block rounded bg-red-500/15 px-1.5 py-0.5 text-red-700 line-through dark:text-red-300">
        {highlightSearch(oldVal, query)}
      </span>
    );
  }
  const inline = diffInlineTokens(oldVal, newVal);
  return (
    <div className="space-y-1">
      <div className="rounded bg-red-500/12 px-1.5 py-0.5 text-red-800 dark:text-red-200">
        <span className="mr-1 select-none font-mono text-[10px] opacity-60">−</span>
        <span className="line-through decoration-red-500/50">
          {inline.oldParts.map((p, i) => (
            <span
              key={i}
              className={p.changed ? 'rounded-[2px] bg-red-500/25 font-medium' : undefined}
            >
              {highlightSearch(p.text, query)}
            </span>
          ))}
        </span>
      </div>
      <div className="rounded bg-emerald-500/12 px-1.5 py-0.5 text-emerald-900 dark:text-emerald-200">
        <span className="mr-1 select-none font-mono text-[10px] opacity-60">+</span>
        {inline.newParts.map((p, i) => (
          <span
            key={i}
            className={p.changed ? 'rounded-[2px] bg-emerald-500/25 font-semibold' : undefined}
          >
            {highlightSearch(p.text, query)}
          </span>
        ))}
      </div>
    </div>
  );
}

function formatSheetHunkLabel(label: string | undefined, isEn: boolean): string {
  if (!label || !isEn) return label ?? '';
  const m = /^… 省略 (\d+) 行未变更 …$/.exec(label);
  if (m) return `… ${m[1]} unchanged rows hidden …`;
  return label;
}

export function SpreadsheetDiffViewer({
  sheetDiffs,
  leftVersionLabel,
  rightVersionLabel,
  onSwitchToText,
}: SpreadsheetDiffViewerProps) {
  const { isEn, t, tf } = useI18n();
  const defaultSheetIdx = Math.max(
    0,
    sheetDiffs.findIndex((s) => s.status !== 'unchanged'),
  );
  const [sheetIdx, setSheetIdx] = useState(defaultSheetIdx);
  const [view, setView] = useState<'grid' | 'list'>('grid');
  const [onlyChangedRows, setOnlyChangedRows] = useState(false);
  const [search, setSearch] = useState('');

  const sheet = sheetDiffs[sheetIdx] ?? sheetDiffs[0];
  const query = search.trim();

  const visibleGridRows = useMemo(() => {
    if (!sheet) return [];
    let list = sheet.rows;
    if (onlyChangedRows && sheet.status !== 'unchanged') {
      list = list.filter((r, idx) => idx === 0 || r.type !== 'context');
    }
    if (!query) return list;
    const needle = query.toLowerCase();
    return list.filter(
      (r) =>
        r.type === 'hunk' ||
        r.cells.some(
          (c) =>
            c.old_value.toLowerCase().includes(needle) ||
            c.new_value.toLowerCase().includes(needle),
        ),
    );
  }, [sheet, onlyChangedRows, query]);

  const visibleChanges = useMemo(() => {
    if (!sheet) return [];
    if (!query) return sheet.cell_changes;
    const needle = query.toLowerCase();
    return sheet.cell_changes.filter(
      (c) =>
        c.cell_ref.toLowerCase().includes(needle) ||
        c.col_header.toLowerCase().includes(needle) ||
        c.row_label.toLowerCase().includes(needle) ||
        c.old_value.toLowerCase().includes(needle) ||
        c.new_value.toLowerCase().includes(needle),
    );
  }, [sheet, query]);

  if (!sheet) return null;

  return (
    <div className="flex min-h-0 flex-1 flex-col">
      {/* Unified slim micro-bar: Sheet tabs + Grid/List/Text toggle + Search */}
      <div className="flex shrink-0 flex-wrap items-center justify-between gap-2 border-b bg-muted/20 px-3 py-1.5">
        <div className="flex min-w-0 flex-wrap items-center gap-1.5">
          {sheetDiffs.map((s, idx) => {
            const active = idx === sheetIdx;
            return (
              <Button
                key={s.name + idx}
                size="xs"
                variant={active ? 'secondary' : 'ghost'}
                className={cn(
                  'h-6 shrink-0 gap-1 px-2 text-xs whitespace-nowrap',
                  active && 'border border-border font-medium shadow-2xs',
                )}
                onClick={() => setSheetIdx(idx)}
              >
                <FileSpreadsheet className="size-3.5 text-emerald-600 dark:text-emerald-400" />
                <span>{s.name}</span>
                {s.status === 'modified' && s.changed_cells > 0 && (
                  <Badge variant="info" className="h-4 px-1 text-[10px] tabular-nums">
                    {s.changed_cells}
                  </Badge>
                )}
                {s.status === 'added' && (
                  <Badge variant="success" className="h-4 px-1 text-[10px]">
                    {t('新增', 'Added')}
                  </Badge>
                )}
                {s.status === 'removed' && (
                  <Badge variant="destructive" className="h-4 px-1 text-[10px]">
                    {t('已删', 'Removed')}
                  </Badge>
                )}
              </Button>
            );
          })}
        </div>

        <div className="flex shrink-0 flex-wrap items-center gap-1.5">
          <div className="inline-flex rounded-md border bg-background p-0.5">
            <Button
              size="xs"
              variant={view === 'grid' ? 'secondary' : 'ghost'}
              className="h-6 shrink-0 px-2 text-xs whitespace-nowrap"
              onClick={() => setView('grid')}
            >
              <Table2 className="size-3.5" />
              {t('表格对照', 'Grid Diff')}
            </Button>
            <Button
              size="xs"
              variant={view === 'list' ? 'secondary' : 'ghost'}
              className="h-6 shrink-0 px-2 text-xs whitespace-nowrap"
              onClick={() => setView('list')}
            >
              <ListChecks className="size-3.5" />
              {t('改动清单', 'Change List')}
              {sheet.cell_changes.length > 0 && (
                <span className="ml-0.5 font-mono text-[10px] tabular-nums opacity-75">
                  ({sheet.cell_changes.length})
                </span>
              )}
            </Button>
            {onSwitchToText && (
              <Button
                size="xs"
                variant="ghost"
                className="h-6 shrink-0 px-2 text-xs whitespace-nowrap"
                onClick={onSwitchToText}
              >
                <Code2 className="size-3.5" />
                {t('文本', 'Text')}
              </Button>
            )}
          </div>

          {view === 'grid' && sheet.status !== 'unchanged' && (
            <Button
              size="xs"
              variant={onlyChangedRows ? 'secondary' : 'ghost'}
              className="h-6 shrink-0 px-2 text-xs whitespace-nowrap"
              onClick={() => setOnlyChangedRows((v) => !v)}
            >
              {onlyChangedRows ? t('仅变动行', 'Changed Rows Only') : t('含上下文', 'With Context')}
            </Button>
          )}

          <div className="relative w-36 sm:w-44">
            <Search className="pointer-events-none absolute left-2 top-1/2 size-3 -translate-y-1/2 text-muted-foreground" />
            <Input
              value={search}
              onChange={(e) => setSearch(e.target.value)}
              placeholder={t('搜索单元格...', 'Search cells...')}
              className="h-6 pl-7 text-xs"
            />
          </div>
        </div>
      </div>

      {/* Main Content */}
      <div className="min-h-0 flex-1 overflow-auto bg-card">
        {view === 'grid' ? (
          sheet.col_count === 0 ? (
            <div className="flex h-40 items-center justify-center text-sm text-muted-foreground">
              {t('空工作表', 'Empty worksheet')}
            </div>
          ) : (
            <table className="w-max min-w-full border-collapse text-xs">
              <thead className="sticky top-0 z-10 bg-muted/95 backdrop-blur">
                <tr className="border-b text-[11px] text-muted-foreground">
                  <th className="w-16 border-r bg-muted px-2 py-1.5 text-center font-mono select-none">
                    {t('行号', 'Row')}
                  </th>
                  {Array.from({ length: sheet.col_count }, (_, ci) => (
                    <th
                      key={ci}
                      className="min-w-28 max-w-80 border-r px-2.5 py-1.5 text-left font-medium"
                    >
                      <span className="mr-1.5 rounded bg-background/80 px-1 py-0.5 font-mono text-[10px] text-muted-foreground">
                        {colLetter(ci)}
                      </span>
                      <span className="text-foreground/80">
                        {sheet.headers[ci] !== colLetter(ci) ? sheet.headers[ci] : ''}
                      </span>
                    </th>
                  ))}
                </tr>
              </thead>
              <tbody>
                {visibleGridRows.map((row, rIdx) => {
                  if (row.type === 'hunk') {
                    return (
                      <tr
                        key={`h-${rIdx}`}
                        className="border-y bg-sky-500/8 text-center text-[11px] text-sky-700 dark:text-sky-300"
                      >
                        <td colSpan={sheet.col_count + 1} className="px-3 py-1 select-none">
                          {formatSheetHunkLabel(row.hunk_label, isEn)}
                        </td>
                      </tr>
                    );
                  }
                  const rowTone =
                    row.type === 'added'
                      ? 'bg-emerald-500/8'
                      : row.type === 'removed'
                        ? 'bg-red-500/8'
                        : row.type === 'modified'
                          ? 'bg-amber-500/[0.03]'
                          : '';
                  const rowNumLabel =
                    row.type === 'added'
                      ? `+${row.new_row ?? ''}`
                      : row.type === 'removed'
                        ? `−${row.old_row ?? ''}`
                        : row.old_row === row.new_row
                          ? String(row.new_row ?? '')
                          : `${row.old_row ?? ''}→${row.new_row ?? ''}`;
                  return (
                    <tr
                      key={`r-${rIdx}`}
                      className={cn('border-b border-border/50 align-top hover:bg-muted/20', rowTone)}
                    >
                      <td
                        className={cn(
                          'w-16 border-r bg-muted/25 px-2 py-1.5 text-center font-mono text-[11px] tabular-nums select-none',
                          row.type === 'added'
                            ? 'font-semibold text-emerald-700 dark:text-emerald-400'
                            : row.type === 'removed'
                              ? 'font-semibold text-red-700 dark:text-red-400'
                              : row.type === 'modified'
                                ? 'font-semibold text-amber-700 dark:text-amber-400'
                                : 'text-muted-foreground',
                        )}
                      >
                        {rowNumLabel}
                      </td>
                      {Array.from({ length: sheet.col_count }, (_, ci) => {
                        const cell = row.cells[ci];
                        const ov = cell?.old_value ?? '';
                        const nv = cell?.new_value ?? '';
                        const changed = Boolean(cell?.changed);
                        return (
                          <td
                            key={ci}
                            className={cn(
                              'max-w-80 border-r px-2.5 py-1.5 whitespace-pre-wrap break-words leading-5',
                              row.type === 'modified' &&
                                changed &&
                                'bg-amber-500/8 ring-1 ring-inset ring-amber-500/30',
                              row.type === 'removed' && 'text-red-800 line-through dark:text-red-200',
                              row.type === 'added' && 'text-emerald-900 dark:text-emerald-200',
                            )}
                          >
                            {row.type === 'modified' && changed ? (
                              <ChangedCellValue oldVal={ov} newVal={nv} query={query} />
                            ) : row.type === 'removed' ? (
                              highlightSearch(ov, query) || '\u00a0'
                            ) : (
                              highlightSearch(nv, query) || '\u00a0'
                            )}
                          </td>
                        );
                      })}
                    </tr>
                  );
                })}
                {visibleGridRows.length === 0 && (
                  <tr>
                    <td
                      colSpan={sheet.col_count + 1}
                      className="py-12 text-center text-muted-foreground"
                    >
                      {query
                        ? t('没有匹配该关键词的单元格', 'No cells match this query')
                        : t('该工作表无变化', 'No changes in this worksheet')}
                    </td>
                  </tr>
                )}
              </tbody>
            </table>
          )
        ) : visibleChanges.length === 0 ? (
          <div className="flex h-40 items-center justify-center text-sm text-muted-foreground">
            {query
              ? t('没有匹配该关键词的改动记录', 'No matching change records')
              : tf(
                  '工作表「{name}」在此版本间无单元格改动',
                  'No cell changes in sheet "{name}" between these versions',
                  { name: sheet.name },
                )}
          </div>
        ) : (
          <table className="w-full table-fixed border-collapse text-xs">
            <thead className="sticky top-0 z-10 border-b bg-muted/95 text-left text-[11px] font-medium text-muted-foreground backdrop-blur">
              <tr>
                <th className="w-24 border-r px-3 py-2">{t('单元格', 'Cell')}</th>
                <th className="w-48 border-r px-3 py-2">{t('列名 / 行标识', 'Column / Row')}</th>
                <th className="w-1/2 border-r px-3 py-2">
                  {t('旧值', 'Previous Value')}
                  {leftVersionLabel ? ` (${leftVersionLabel})` : ''}
                </th>
                <th className="w-1/2 px-3 py-2">
                  {t('新值', 'New Value')}
                  {rightVersionLabel ? ` (${rightVersionLabel})` : ''}
                </th>
              </tr>
            </thead>
            <tbody>
              {visibleChanges.map((c, i) => (
                <tr key={`${c.cell_ref}-${i}`} className="border-b border-border/50 align-top">
                  <td className="border-r px-3 py-2 font-mono font-semibold text-primary">
                    {c.cell_ref}
                  </td>
                  <td className="border-r px-3 py-2">
                    <div className="truncate font-medium" title={c.col_header}>
                      {c.col_header}
                    </div>
                    {c.row_label && (
                      <div className="truncate text-[11px] text-muted-foreground" title={c.row_label}>
                        {c.row_label}
                      </div>
                    )}
                  </td>
                  <td className="border-r bg-red-500/6 px-3 py-2 whitespace-pre-wrap break-words text-red-800 dark:text-red-200">
                    {c.old_value ? (
                      highlightSearch(c.old_value, query)
                    ) : (
                      <span className="text-muted-foreground/50">{t('（空）', '(empty)')}</span>
                    )}
                  </td>
                  <td className="bg-emerald-500/6 px-3 py-2 whitespace-pre-wrap break-words text-emerald-900 dark:text-emerald-200">
                    <span className="inline-flex items-start gap-1">
                      <ArrowRight className="mt-0.5 size-3 shrink-0 opacity-50" />
                      <span>
                        {c.new_value ? (
                          highlightSearch(c.new_value, query)
                        ) : (
                          <span className="text-muted-foreground/50">
                            {t('（已清空）', '(cleared)')}
                          </span>
                        )}
                      </span>
                    </span>
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        )}
      </div>
    </div>
  );
}
