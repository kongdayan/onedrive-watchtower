import { useMemo, useRef, useState } from 'react';
import {
  ChevronDown,
  ChevronUp,
  Columns2,
  Copy,
  Check,
  FileDiff,
  Image as ImageIcon,
  Info,
  Layers,
  LayoutGrid,
  MessageSquare,
  Rows3,
  Search,
  ShieldCheck,
  StickyNote,
  WrapText,
} from 'lucide-react';
import type { DiffLine, DocStructuralChange, SplitDiffRow } from '@watchtower/shared';
import { buildClientSplitRows, diffInlineTokens, type InlineSegment } from '@/lib/textDiff';
import { translateStructuralLabel, useI18n } from '@/lib/i18n';
import { cn, formatTimestamp } from '@/lib/utils';
import { Button } from './ui/button';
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
  structuralChanges?: DocStructuralChange[];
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

function structuralIcon(category: DocStructuralChange['category']) {
  switch (category) {
    case 'slides':
      return Layers;
    case 'media':
      return ImageIcon;
    case 'layout':
      return LayoutGrid;
    case 'label':
      return ShieldCheck;
    case 'notes':
      return StickyNote;
    case 'comments':
      return MessageSquare;
    case 'metadata':
      return Info;
  }
}

function formatHunkText(text: string, isEn: boolean): string {
  if (!isEn) return text;
  const omittedContent = /^… 省略 (\d+) 行未变更内容 …$/.exec(text);
  if (omittedContent) return `… ${omittedContent[1]} unchanged lines hidden …`;
  const omittedLines = /^… 省略 (\d+) 行 …$/.exec(text);
  if (omittedLines) return `… ${omittedLines[1]} lines hidden …`;
  const truncated = /^… 为保障渲染流畅，已截断剩余 (\d+) 行 …$/.exec(text);
  if (truncated) return `… ${truncated[1]} remaining lines truncated for smooth rendering …`;
  const unchangedRest = /^… 其余 (\d+) 行均未变化 …$/.exec(text);
  if (unchangedRest) return `… ${unchangedRest[1]} remaining lines unchanged …`;
  return text;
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
  structuralChanges,
  analyzedAt,
  previousAnalyzedAt,
  onConfigureSharePoint,
}: SplitDiffViewerProps) {
  const { locale, isEn, t, tf } = useI18n();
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
    ? t('左侧：自定义粘贴文本', 'Left: Custom Pasted Text')
    : hasPreviousSnapshot
      ? `${leftVersionLabel ? tf('旧版 {v}', 'Previous {v}', { v: leftVersionLabel }) : t('旧版本快照', 'Previous Snapshot')}${previousAnalyzedAt ? ` · ${formatTimestamp(previousAnalyzedAt)}` : ''}${leftMeta ? ` · ${leftMeta}` : ''}`
      : t('旧版本快照（尚未建立上一版）', 'Previous Snapshot (no baseline yet)');
  const rightHeader = `${rightVersionLabel ? tf('新版 {v}', 'New {v}', { v: rightVersionLabel }) : t('最新版本', 'Latest Version')} · ${fileName}${analyzedAt ? ` · ${formatTimestamp(analyzedAt)}` : ''}${rightMeta ? ` · ${rightMeta}` : ''}`;

  return (
    <div className="flex min-h-0 flex-1 flex-col">
      {/* Slim integrated micro-bar */}
      <div className="flex shrink-0 flex-wrap items-center justify-between gap-2 border-b bg-muted/20 px-3 py-1.5">
        <div className="flex flex-wrap items-center gap-1.5">
          <div className="inline-flex rounded-md border bg-background p-0.5">
            <Button
              size="xs"
              variant={layout === 'split' ? 'secondary' : 'ghost'}
              className="h-6 shrink-0 px-2 text-xs whitespace-nowrap"
              onClick={() => setLayout('split')}
            >
              <Columns2 className="size-3.5" />
              {t('左右', 'Split')}
            </Button>
            <Button
              size="xs"
              variant={layout === 'unified' ? 'secondary' : 'ghost'}
              className="h-6 shrink-0 px-2 text-xs whitespace-nowrap"
              onClick={() => setLayout('unified')}
            >
              <Rows3 className="size-3.5" />
              {t('合并', 'Unified')}
            </Button>
          </div>

          {(canFullCompare || customMode) && (
            <Button
              size="xs"
              variant={fullContext ? 'secondary' : 'ghost'}
              className="h-6 shrink-0 px-2 text-xs whitespace-nowrap"
              onClick={() => setFullContext((v) => !v)}
            >
              {fullContext ? t('全文对照', 'Full File') : t('仅看变更', 'Changes Only')}
            </Button>
          )}

          {typeof newText === 'string' && (!hasPreviousSnapshot || customMode) && (
            <Button
              size="xs"
              variant={customMode ? 'secondary' : 'ghost'}
              className="h-6 shrink-0 px-2 text-xs whitespace-nowrap"
              onClick={() => {
                setCustomMode((v) => {
                  const next = !v;
                  if (next && !customLeft && oldText) setCustomLeft(oldText);
                  return next;
                });
              }}
            >
              <FileDiff className="size-3.5" />
              {customMode ? t('退出粘贴对比', 'Exit Paste Diff') : t('粘贴文本对比', 'Paste Diff')}
            </Button>
          )}

          {changeIndices.length > 0 && (
            <div className="ml-1 inline-flex items-center gap-0.5 border-l pl-2">
              <Button
                size="xs"
                variant="ghost"
                className="h-6 w-6 shrink-0 p-0"
                title={t('上一处改动', 'Previous change')}
                onClick={() => jumpToChange(-1)}
              >
                <ChevronUp className="size-3.5" />
              </Button>
              <span className="px-1 text-[11px] tabular-nums text-muted-foreground whitespace-nowrap">
                {tf('{cur}/{total} 处', '{cur}/{total}', {
                  cur: Math.min(activeChangeCursor + 1, changeIndices.length),
                  total: changeIndices.length,
                })}
              </span>
              <Button
                size="xs"
                variant="ghost"
                className="h-6 w-6 shrink-0 p-0"
                title={t('下一处改动', 'Next change')}
                onClick={() => jumpToChange(1)}
              >
                <ChevronDown className="size-3.5" />
              </Button>
            </div>
          )}
        </div>

        <div className="flex items-center gap-1.5">
          <div className="relative w-40 sm:w-48">
            <Search className="pointer-events-none absolute left-2 top-1/2 size-3 -translate-y-1/2 text-muted-foreground" />
            <Input
              value={search}
              onChange={(e) => setSearch(e.target.value)}
              placeholder={t('搜索内容...', 'Search content...')}
              className="h-6 pl-7 text-xs"
            />
          </div>
          <Button
            size="xs"
            variant={wrap ? 'secondary' : 'ghost'}
            className="h-6 shrink-0 px-2 text-xs whitespace-nowrap"
            onClick={() => setWrap((v) => !v)}
            title={t('切换自动换行', 'Toggle word wrap')}
          >
            <WrapText className="size-3.5" />
            {wrap ? t('换行', 'Wrap') : t('滚动', 'Scroll')}
          </Button>
          <Button
            size="xs"
            variant="ghost"
            className="h-6 shrink-0 px-2 text-xs whitespace-nowrap"
            onClick={copyLatest}
          >
            {copied ? (
              <Check className="size-3.5 text-emerald-600" />
            ) : (
              <Copy className="size-3.5" />
            )}
            {copied ? t('已复制', 'Copied') : t('复制', 'Copy')}
          </Button>
        </div>
      </div>

      {/* Optional custom paste baseline editor */}
      {customMode && (
        <div className="shrink-0 space-y-1.5 border-b bg-muted/20 p-3">
          <div className="flex items-center justify-between text-xs text-muted-foreground">
            <span>
              {t(
                '在下方粘贴「参考旧版文本 / 代码」，左右窗口实时高亮对比：',
                'Paste reference text or code below for a live side-by-side diff:',
              )}
            </span>
            {customLeft && (
              <Button size="xs" variant="ghost" className="h-6" onClick={() => setCustomLeft('')}>
                {t('清空', 'Clear')}
              </Button>
            )}
          </div>
          <Textarea
            value={customLeft}
            onChange={(e) => setCustomLeft(e.target.value)}
            placeholder={t(
              '粘贴要对比的旧版正文或代码...',
              'Paste previous text or code to compare...',
            )}
            className="h-24 font-mono text-xs"
          />
        </div>
      )}

      {/* Baseline hint when no previous snapshot */}
      {!hasPreviousSnapshot && !customMode && (
        <div className="flex shrink-0 flex-wrap items-center justify-between gap-2 border-b bg-amber-500/8 px-3.5 py-2 text-xs text-amber-800 dark:text-amber-200">
          <span>
            {t(
              '当前版本无更早基准可对比，右侧展示完整正文。',
              'No earlier baseline available for this version — showing full content on the right.',
            )}
            {onConfigureSharePoint
              ? t(
                  ' 配置 SharePoint 后可直接在右侧时间轴点选任意历史版本。',
                  ' Configure SharePoint to pick any historical version from the timeline on the right.',
                )
              : ''}
          </span>
          {onConfigureSharePoint && (
            <Button
              size="xs"
              variant="outline"
              className="h-6 shrink-0 whitespace-nowrap"
              onClick={onConfigureSharePoint}
            >
              {t('前往配置', 'Configure')}
            </Button>
          )}
        </div>
      )}

      {/* Non-text / structural changes banner (PPTX images, layout, slide count, Purview labels, etc.) */}
      {structuralChanges && structuralChanges.length > 0 && !customMode && (
        <div className="shrink-0 space-y-2 border-b bg-violet-500/[0.06] px-3.5 py-2.5 text-xs">
          <div className="flex flex-wrap items-center justify-between gap-2">
            <span className="font-semibold text-violet-900 dark:text-violet-200">
              {tf(
                '检测到 {n} 项非文本 / 结构变更',
                'Detected {n} non-text / structural changes',
                { n: structuralChanges.length },
              )}
              {addedLines === 0 &&
                removedLines === 0 &&
                t('（正文无文本差异）', ' (no text differences)')}
            </span>
            {addedLines === 0 && removedLines === 0 && (
              <span className="text-[11px] text-muted-foreground">
                {t(
                  '可在右侧「版本历史」点选其他版本查看正文差异',
                  'Select another version in Version History on the right to inspect text changes',
                )}
              </span>
            )}
          </div>
          <div className="flex flex-wrap gap-1.5">
            {structuralChanges.map((item, i) => {
              const Icon = structuralIcon(item.category);
              return (
                <div
                  key={`${item.category}-${i}`}
                  className="inline-flex max-w-full items-center gap-1.5 rounded-md border border-violet-500/25 bg-background/90 px-2.5 py-1 text-xs"
                >
                  <Icon className="size-3.5 shrink-0 text-violet-600 dark:text-violet-400" />
                  <span className="shrink-0 font-medium text-foreground">
                    {translateStructuralLabel(item, locale)}
                    {t('：', ':')}
                  </span>
                  <span className="truncate text-muted-foreground" title={item.detail}>
                    {item.detail}
                  </span>
                </div>
              );
            })}
          </div>
        </div>
      )}

      {/* Identical text hint when neither text nor structural diffs were detected */}
      {hasPreviousSnapshot &&
        !customMode &&
        addedLines === 0 &&
        removedLines === 0 &&
        (!structuralChanges || structuralChanges.length === 0) && (
          <div className="shrink-0 border-b bg-muted/30 px-3.5 py-2 text-xs text-muted-foreground">
            {t(
              '当前对比的两个版本正文内容完全一致（0 行变动），可在右侧「版本历史」点选更早版本查看改动。',
              'The two compared versions have identical text content (0 changed lines). Select an earlier version in Version History on the right to inspect changes.',
            )}
          </div>
        )}

      {/* Main Split / Unified Diff Table */}
      <div className="min-h-0 flex-1 overflow-auto bg-card">
        {visibleRows.length === 0 ? (
          <div className="flex h-40 items-center justify-center text-sm text-muted-foreground">
            {query
              ? t('没有匹配该关键词的对比行', 'No diff lines match this query')
              : t('未检测到正文差异', 'No text differences detected')}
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
                        {formatHunkText(row.old_text, isEn)}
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
                <th className="w-12 border-r px-2 py-2 text-right select-none">{t('旧', 'Old')}</th>
                <th className="w-12 border-r px-2 py-2 text-right select-none">{t('新', 'New')}</th>
                <th className="w-7 border-r px-1 py-2 text-center select-none">±</th>
                <th className="px-3 py-2">
                  {tf('合并对比 · {name}', 'Unified Diff · {name}', { name: fileName })}
                </th>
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
                        {formatHunkText(row.old_text, isEn)}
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
