import { useMemo, useRef, useState } from 'react';
import {
  ChevronDown,
  ChevronUp,
  Columns2,
  Copy,
  Check,
  FileDiff,
  Rows3,
  Search,
  WrapText,
} from 'lucide-react';
import type { DiffLine, SplitDiffRow } from '@watchtower/shared';
import { buildClientSplitRows, diffInlineTokens, type InlineSegment } from '@/lib/textDiff';
import { cn, formatTimestamp } from '@/lib/utils';
import { Button } from './ui/button';
import { Badge } from './ui/badge';
import { Input, Textarea } from './ui/input';

export interface SplitDiffViewerProps {
  fileName: string;
  hasPreviousSnapshot: boolean;
  addedLines: number;
  removedLines: number;
  splitRows?: SplitDiffRow[];
  unifiedLines?: DiffLine[];
  oldText?: string;
  newText?: string;
  leftMeta?: string;
  rightMeta?: string;
  leftVersionLabel?: string;
  rightVersionLabel?: string;
  analyzedAt?: number;
  previousAnalyzedAt?: number | null;
  onConfigureSharePoint?: () => void;
}

function renderHighlightedText(text: string, query: string, markClass: string) {
  if (!query) return text || '\u00a0';
  const lower = text.toLowerCase();
  const needle = query.toLowerCase();
  const parts: React.ReactNode[] = [];
  let start = 0;
  let idx = lower.indexOf(needle, start);
  let key = 0;
  while (idx >= 0) {
    if (idx > start) parts.push(text.slice(start, idx));
    parts.push(
      <mark key={key++} className={markClass}>
        {text.slice(idx, idx + needle.length)}
      </mark>,
    );
    start = idx + needle.length;
    idx = lower.indexOf(needle, start);
  }
  if (start < text.length) parts.push(text.slice(start));
  return parts.length ? parts : '\u00a0';
}

function renderInlineSegments(
  segments: InlineSegment[],
  tone: 'removed' | 'added',
  query: string,
) {
  if (!segments.length) return '\u00a0';
  const cls =
    tone === 'removed'
      ? 'rounded-[2px] bg-red-500/25 text-red-900 dark:bg-red-500/35 dark:text-red-100'
      : 'rounded-[2px] bg-emerald-500/25 text-emerald-900 dark:bg-emerald-500/35 dark:text-emerald-100';
  const searchMark = 'rounded-[2px] bg-amber-300/80 text-zinc-950 dark:bg-amber-400/80';
  return segments.map((seg, idx) =>
    seg.changed ? (
      <span key={idx} className={cls}>
        {renderHighlightedText(seg.text, query, searchMark)}
      </span>
    ) : (
      <span key={idx}>{renderHighlightedText(seg.text, query, searchMark)}</span>
    ),
  );
}

function fallbackSplitFromUnified(lines: DiffLine[]): SplitDiffRow[] {
  const rows: SplitDiffRow[] = [];
  let o = 1;
  let n = 1;
  for (let i = 0; i < lines.length; i++) {
    const cur = lines[i];
    if (!cur) continue;
    if (cur.type === 'context') {
      if (cur.text.startsWith('… 省略')) {
        rows.push({
          type: 'hunk',
          old_line: null,
          new_line: null,
          old_text: cur.text,
          new_text: cur.text,
        });
      } else {
        rows.push({
          type: 'context',
          old_line: o++,
          new_line: n++,
          old_text: cur.text,
          new_text: cur.text,
        });
      }
      continue;
    }
    if (cur.type === 'removed') {
      const rem: string[] = [];
      const add: string[] = [];
      while (i < lines.length && lines[i]?.type === 'removed') rem.push(lines[i++]?.text ?? '');
      while (i < lines.length && lines[i]?.type === 'added') add.push(lines[i++]?.text ?? '');
      i--;
      const len = Math.max(rem.length, add.length);
      for (let k = 0; k < len; k++) {
        const hasR = k < rem.length;
        const hasA = k < add.length;
        if (hasR && hasA) {
          rows.push({
            type: 'modified',
            old_line: o++,
            new_line: n++,
            old_text: rem[k] ?? '',
            new_text: add[k] ?? '',
          });
        } else if (hasR) {
          rows.push({
            type: 'removed',
            old_line: o++,
            new_line: null,
            old_text: rem[k] ?? '',
            new_text: '',
          });
        } else {
          rows.push({
            type: 'added',
            old_line: null,
            new_line: n++,
            old_text: '',
            new_text: add[k] ?? '',
          });
        }
      }
    } else {
      rows.push({
        type: 'added',
        old_line: null,
        new_line: n++,
        old_text: '',
        new_text: cur.text,
      });
    }
  }
  return rows;
}

export function SplitDiffViewer({
  fileName,
  hasPreviousSnapshot,
  addedLines,
  removedLines,
  splitRows,
  unifiedLines = [],
  oldText,
  newText,
  leftMeta,
  rightMeta,
  leftVersionLabel,
  rightVersionLabel,
  analyzedAt,
  previousAnalyzedAt,
  onConfigureSharePoint,
}: SplitDiffViewerProps) {
  const [layout, setLayout] = useState<'split' | 'unified'>('split');
  const [fullContext, setFullContext] = useState(false);
  const [wrap, setWrap] = useState(true);
  const [search, setSearch] = useState('');
  const [copied, setCopied] = useState(false);
  const [customMode, setCustomMode] = useState(false);
  const [customLeft, setCustomLeft] = useState('');
  const [activeChangeCursor, setActiveChangeCursor] = useState(0);
  const rowRefs = useRef<Map<number, HTMLTableRowElement>>(new Map());

  const canFullCompare = typeof oldText === 'string' && typeof newText === 'string';

  const computed = useMemo(() => {
    if (customMode && typeof newText === 'string') {
      return buildClientSplitRows(customLeft, newText, {
        collapseContext: !fullContext,
        context: 3,
      });
    }
    if (fullContext && canFullCompare) {
      return buildClientSplitRows(oldText ?? '', newText ?? '', {
        collapseContext: false,
      });
    }
    const rows =
      splitRows && splitRows.length > 0
        ? splitRows
        : unifiedLines.length > 0
          ? fallbackSplitFromUnified(unifiedLines)
          : typeof newText === 'string'
            ? buildClientSplitRows(oldText ?? '', newText, { collapseContext: true }).rows
            : [];
    return { rows, added: addedLines, removed: removedLines };
  }, [
    customMode,
    customLeft,
    fullContext,
    canFullCompare,
    oldText,
    newText,
    splitRows,
    unifiedLines,
    addedLines,
    removedLines,
  ]);

  const query = search.trim();
  const visibleRows = useMemo(() => {
    if (!query) return computed.rows;
    const needle = query.toLowerCase();
    return computed.rows.filter(
      (r) =>
        r.type === 'hunk' ||
        r.old_text.toLowerCase().includes(needle) ||
        r.new_text.toLowerCase().includes(needle),
    );
  }, [computed.rows, query]);

  const changeIndices = useMemo(() => {
    const indices: number[] = [];
    visibleRows.forEach((r, idx) => {
      const prev = visibleRows[idx - 1];
      const isChange = r.type === 'added' || r.type === 'removed' || r.type === 'modified';
      const prevWasChange =
        prev && (prev.type === 'added' || prev.type === 'removed' || prev.type === 'modified');
      if (isChange && !prevWasChange) indices.push(idx);
    });
    return indices;
  }, [visibleRows]);

  function jumpToChange(delta: number) {
    if (!changeIndices.length) return;
    const next = (activeChangeCursor + delta + changeIndices.length) % changeIndices.length;
    setActiveChangeCursor(next);
    const rowIndex = changeIndices[next];
    if (rowIndex !== undefined) {
      rowRefs.current.get(rowIndex)?.scrollIntoView({ behavior: 'smooth', block: 'center' });
    }
  }

  async function copyLatest() {
    const payload =
      newText ??
      computed.rows
        .filter((r) => r.type !== 'removed' && r.type !== 'hunk')
        .map((r) => r.new_text)
        .join('\n');
    try {
      await navigator.clipboard.writeText(payload);
      setCopied(true);
      window.setTimeout(() => setCopied(false), 1800);
    } catch {
      /* Ignore clipboard denial inside non-secure contexts. */
    }
  }

  const cellTextClass = wrap
    ? 'whitespace-pre-wrap break-all'
    : 'whitespace-pre overflow-x-auto';
  const searchMark = 'rounded-[2px] bg-amber-300/80 text-zinc-950 dark:bg-amber-400/80';

  const leftHeader = customMode
    ? '左侧：自定义粘贴文本'
    : hasPreviousSnapshot
      ? `${leftVersionLabel ? `旧版 ${leftVersionLabel}` : '旧版本快照'}${previousAnalyzedAt ? ` · ${formatTimestamp(previousAnalyzedAt)}` : ''}${leftMeta ? ` · ${leftMeta}` : ''}`
      : '旧版本快照（尚未建立上一版）';
  const rightHeader = `${rightVersionLabel ? `新版 ${rightVersionLabel}` : '最新版本'} · ${fileName}${analyzedAt ? ` · ${formatTimestamp(analyzedAt)}` : ''}${rightMeta ? ` · ${rightMeta}` : ''}`;

  return (
    <div className="flex min-h-0 flex-1 flex-col gap-3">
      {/* Toolbar */}
      <div className="flex shrink-0 flex-wrap items-center justify-between gap-2 rounded-lg border bg-muted/30 px-3 py-2">
        <div className="flex flex-wrap items-center gap-2">
          <div className="inline-flex rounded-md border bg-background p-0.5">
            <Button
              size="xs"
              variant={layout === 'split' ? 'default' : 'ghost'}
              className="h-7 shrink-0 whitespace-nowrap"
              onClick={() => setLayout('split')}
            >
              <Columns2 className="size-3.5" />
              左右分栏
            </Button>
            <Button
              size="xs"
              variant={layout === 'unified' ? 'default' : 'ghost'}
              className="h-7 shrink-0 whitespace-nowrap"
              onClick={() => setLayout('unified')}
            >
              <Rows3 className="size-3.5" />
              合并单栏
            </Button>
          </div>

          {(canFullCompare || customMode) && (
            <Button
              size="xs"
              variant={fullContext ? 'secondary' : 'outline'}
              className="h-7 shrink-0 whitespace-nowrap"
              onClick={() => setFullContext((v) => !v)}
            >
              {fullContext ? '已显示全文' : '聚焦变更 (±3行)'}
            </Button>
          )}

          {typeof newText === 'string' && (
            <Button
              size="xs"
              variant={customMode ? 'secondary' : 'outline'}
              className="h-7 shrink-0 whitespace-nowrap"
              onClick={() => {
                setCustomMode((v) => {
                  const next = !v;
                  if (next && !customLeft && oldText) setCustomLeft(oldText);
                  return next;
                });
              }}
            >
              <FileDiff className="size-3.5" />
              {customMode ? '退出自定义对比' : '自定义左侧对比'}
            </Button>
          )}

          <Badge variant="success" className="tabular-nums whitespace-nowrap">
            +{computed.added}
          </Badge>
          <Badge variant="destructive" className="tabular-nums whitespace-nowrap">
            −{computed.removed}
          </Badge>
          {changeIndices.length > 0 && (
            <div className="inline-flex items-center gap-1">
              <Button
                size="xs"
                variant="outline"
                className="h-7 shrink-0 px-2"
                title="上一处改动"
                onClick={() => jumpToChange(-1)}
              >
                <ChevronUp className="size-3.5" />
              </Button>
              <span className="text-[11px] tabular-nums text-muted-foreground whitespace-nowrap">
                {Math.min(activeChangeCursor + 1, changeIndices.length)} / {changeIndices.length} 处
              </span>
              <Button
                size="xs"
                variant="outline"
                className="h-7 shrink-0 px-2"
                title="下一处改动"
                onClick={() => jumpToChange(1)}
              >
                <ChevronDown className="size-3.5" />
              </Button>
            </div>
          )}
        </div>

        <div className="flex items-center gap-2">
          <div className="relative w-44 sm:w-56">
            <Search className="pointer-events-none absolute left-2.5 top-1/2 size-3.5 -translate-y-1/2 text-muted-foreground" />
            <Input
              value={search}
              onChange={(e) => setSearch(e.target.value)}
              placeholder="筛选文本 / 代码..."
              className="h-7 pl-8 text-xs"
            />
          </div>
          <Button
            size="xs"
            variant={wrap ? 'secondary' : 'outline'}
            className="h-7 shrink-0 whitespace-nowrap"
            onClick={() => setWrap((v) => !v)}
            title="切换自动换行"
          >
            <WrapText className="size-3.5" />
            {wrap ? '换行' : '滚动'}
          </Button>
          <Button
            size="xs"
            variant="outline"
            className="h-7 shrink-0 whitespace-nowrap"
            onClick={copyLatest}
          >
            {copied ? <Check className="size-3.5 text-emerald-600" /> : <Copy className="size-3.5" />}
            {copied ? '已复制' : '复制新版'}
          </Button>
        </div>
      </div>

      {/* Optional custom paste baseline editor */}
      {customMode && (
        <div className="shrink-0 space-y-1.5 rounded-lg border border-dashed bg-muted/20 p-3">
          <div className="flex items-center justify-between text-xs text-muted-foreground">
            <span>在下方粘贴或编辑「参考旧版文本 / 代码」，下方左右窗口将实时逐行高亮对比：</span>
            {customLeft && (
              <Button size="xs" variant="ghost" className="h-6" onClick={() => setCustomLeft('')}>
                清空
              </Button>
            )}
          </div>
          <Textarea
            value={customLeft}
            onChange={(e) => setCustomLeft(e.target.value)}
            placeholder="粘贴要与当前云盘文件对比的旧版正文或代码片段..."
            className="h-24 font-mono text-xs"
          />
        </div>
      )}

      {/* Baseline hint when no previous snapshot */}
      {!hasPreviousSnapshot && !customMode && (
        <div className="flex shrink-0 flex-wrap items-center justify-between gap-2 rounded-lg border border-amber-500/30 bg-amber-500/5 px-3 py-2 text-xs text-amber-800 dark:text-amber-200">
          <span>
            当前文件无本地旧版快照，右侧展示最新正文。启用 <b>SharePoint 云端历史版本</b>{' '}
            后可直接拉取云端上一版 <code>v(N-1)</code> 实时左右对比，无需提前建基线。
          </span>
          {onConfigureSharePoint && (
            <Button
              size="xs"
              variant="outline"
              className="h-7 shrink-0 whitespace-nowrap"
              onClick={onConfigureSharePoint}
            >
              前往配置 SharePoint 历史版本
            </Button>
          )}
        </div>
      )}

      {/* Main Split / Unified Diff Table */}
      <div className="min-h-0 flex-1 overflow-auto rounded-lg border bg-card">
        {visibleRows.length === 0 ? (
          <div className="flex h-40 items-center justify-center text-sm text-muted-foreground">
            {query ? '没有匹配该关键词的对比行' : '未检测到正文差异'}
          </div>
        ) : layout === 'split' ? (
          <table className="w-full table-fixed border-collapse font-mono text-xs leading-5">
            <thead className="sticky top-0 z-10 border-b bg-muted/90 backdrop-blur">
              <tr className="text-left text-[11px] font-medium text-muted-foreground">
                <th className="w-12 border-r px-2 py-2 text-right select-none">#</th>
                <th className="w-1/2 truncate border-r px-3 py-2" title={leftHeader}>
                  {leftHeader}
                </th>
                <th className="w-12 border-r px-2 py-2 text-right select-none">#</th>
                <th className="w-1/2 truncate px-3 py-2" title={rightHeader}>
                  {rightHeader}
                </th>
              </tr>
            </thead>
            <tbody>
              {visibleRows.map((row, idx) => {
                if (row.type === 'hunk') {
                  return (
                    <tr
                      key={idx}
                      className="border-y bg-sky-500/8 text-center text-[11px] text-sky-700 dark:text-sky-300"
                    >
                      <td colSpan={4} className="px-3 py-1 select-none">
                        {row.old_text}
                      </td>
                    </tr>
                  );
                }
                const inline =
                  row.type === 'modified' ? diffInlineTokens(row.old_text, row.new_text) : null;
                const leftBg =
                  row.type === 'removed' || row.type === 'modified'
                    ? 'bg-red-500/10 text-red-900 dark:text-red-200'
                    : row.type === 'added'
                      ? 'bg-muted/35 text-muted-foreground/40'
                      : '';
                const rightBg =
                  row.type === 'added' || row.type === 'modified'
                    ? 'bg-emerald-500/10 text-emerald-900 dark:text-emerald-200'
                    : row.type === 'removed'
                      ? 'bg-muted/35 text-muted-foreground/40'
                      : '';
                return (
                  <tr
                    key={idx}
                    ref={(el) => {
                      if (el) rowRefs.current.set(idx, el);
                      else rowRefs.current.delete(idx);
                    }}
                    className="border-b border-border/40 align-top hover:bg-muted/20"
                  >
                    <td
                      className={cn(
                        'w-12 border-r px-2 py-0.5 text-right tabular-nums text-[11px] text-muted-foreground select-none',
                        leftBg,
                      )}
                    >
                      {row.old_line ?? ''}
                    </td>
                    <td className={cn('border-r px-3 py-0.5', cellTextClass, leftBg)}>
                      {row.type === 'added' ? (
                        '\u00a0'
                      ) : inline ? (
                        renderInlineSegments(inline.oldParts, 'removed', query)
                      ) : (
                        renderHighlightedText(row.old_text, query, searchMark)
                      )}
                    </td>
                    <td
                      className={cn(
                        'w-12 border-r px-2 py-0.5 text-right tabular-nums text-[11px] text-muted-foreground select-none',
                        rightBg,
                      )}
                    >
                      {row.new_line ?? ''}
                    </td>
                    <td className={cn('px-3 py-0.5', cellTextClass, rightBg)}>
                      {row.type === 'removed' ? (
                        '\u00a0'
                      ) : inline ? (
                        renderInlineSegments(inline.newParts, 'added', query)
                      ) : (
                        renderHighlightedText(row.new_text, query, searchMark)
                      )}
                    </td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        ) : (
          <table className="w-full table-fixed border-collapse font-mono text-xs leading-5">
            <thead className="sticky top-0 z-10 border-b bg-muted/90 backdrop-blur">
              <tr className="text-left text-[11px] font-medium text-muted-foreground">
                <th className="w-12 border-r px-2 py-2 text-right select-none">旧</th>
                <th className="w-12 border-r px-2 py-2 text-right select-none">新</th>
                <th className="w-7 border-r px-1 py-2 text-center select-none">±</th>
                <th className="px-3 py-2">合并对比 · {fileName}</th>
              </tr>
            </thead>
            <tbody>
              {visibleRows.flatMap((row, idx) => {
                if (row.type === 'hunk') {
                  return [
                    <tr
                      key={`h-${idx}`}
                      className="border-y bg-sky-500/8 text-center text-[11px] text-sky-700 dark:text-sky-300"
                    >
                      <td colSpan={4} className="px-3 py-1 select-none">
                        {row.old_text}
                      </td>
                    </tr>,
                  ];
                }
                if (row.type === 'modified') {
                  const inline = diffInlineTokens(row.old_text, row.new_text);
                  return [
                    <tr
                      key={`m-r-${idx}`}
                      ref={(el) => {
                        if (el) rowRefs.current.set(idx, el);
                        else rowRefs.current.delete(idx);
                      }}
                      className="border-b border-border/30 bg-red-500/10 text-red-900 dark:text-red-200"
                    >
                      <td className="border-r px-2 py-0.5 text-right tabular-nums text-[11px] text-muted-foreground select-none">
                        {row.old_line}
                      </td>
                      <td className="border-r px-2 py-0.5" />
                      <td className="border-r px-1 py-0.5 text-center font-bold select-none">−</td>
                      <td className={cn('px-3 py-0.5', cellTextClass)}>
                        {renderInlineSegments(inline.oldParts, 'removed', query)}
                      </td>
                    </tr>,
                    <tr
                      key={`m-a-${idx}`}
                      className="border-b border-border/30 bg-emerald-500/10 text-emerald-900 dark:text-emerald-200"
                    >
                      <td className="border-r px-2 py-0.5" />
                      <td className="border-r px-2 py-0.5 text-right tabular-nums text-[11px] text-muted-foreground select-none">
                        {row.new_line}
                      </td>
                      <td className="border-r px-1 py-0.5 text-center font-bold select-none">+</td>
                      <td className={cn('px-3 py-0.5', cellTextClass)}>
                        {renderInlineSegments(inline.newParts, 'added', query)}
                      </td>
                    </tr>,
                  ];
                }
                const cls =
                  row.type === 'added'
                    ? 'bg-emerald-500/10 text-emerald-900 dark:text-emerald-200'
                    : row.type === 'removed'
                      ? 'bg-red-500/10 text-red-900 dark:text-red-200'
                      : '';
                const sign = row.type === 'added' ? '+' : row.type === 'removed' ? '−' : ' ';
                const text = row.type === 'removed' ? row.old_text : row.new_text;
                return [
                  <tr
                    key={`u-${idx}`}
                    ref={(el) => {
                      if (el) rowRefs.current.set(idx, el);
                      else rowRefs.current.delete(idx);
                    }}
                    className={cn('border-b border-border/30', cls)}
                  >
                    <td className="border-r px-2 py-0.5 text-right tabular-nums text-[11px] text-muted-foreground select-none">
                      {row.old_line ?? ''}
                    </td>
                    <td className="border-r px-2 py-0.5 text-right tabular-nums text-[11px] text-muted-foreground select-none">
                      {row.new_line ?? ''}
                    </td>
                    <td className="border-r px-1 py-0.5 text-center font-bold select-none">
                      {sign}
                    </td>
                    <td className={cn('px-3 py-0.5', cellTextClass)}>
                      {renderHighlightedText(text, query, searchMark)}
                    </td>
                  </tr>,
                ];
              })}
            </tbody>
          </table>
        )}
      </div>
    </div>
  );
}
