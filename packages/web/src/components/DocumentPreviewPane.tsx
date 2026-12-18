import { useMemo, useState } from 'react';
import {
  Check,
  Code2,
  Copy,
  FileSpreadsheet,
  FileText,
  Presentation,
  Search,
  WrapText,
} from 'lucide-react';
import type { PreviewSheet } from '@watchtower/shared';
import { useI18n } from '@/lib/i18n';
import { cn } from '@/lib/utils';
import { Button } from './ui/button';
import { Badge } from './ui/badge';
import { Input } from './ui/input';

export interface DocumentPreviewPaneProps {
  name: string;
  ext: string;
  content: string;
  sheets?: PreviewSheet[];
  truncated?: boolean;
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

function highlightText(text: string, query: string): React.ReactNode {
  if (!query) return text;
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

function renderInlineMarkdown(text: string, query: string): React.ReactNode {
  const parts = text.split(/(`[^`]+`|\*\*[^*]+\*\*)/g);
  return parts.map((part, i) => {
    if (part.startsWith('`') && part.endsWith('`') && part.length > 2) {
      return (
        <code key={i} className="rounded bg-muted px-1.5 py-0.5 font-mono text-[12px]">
          {highlightText(part.slice(1, -1), query)}
        </code>
      );
    }
    if (part.startsWith('**') && part.endsWith('**') && part.length > 4) {
      return (
        <strong key={i} className="font-semibold text-foreground">
          {highlightText(part.slice(2, -2), query)}
        </strong>
      );
    }
    return <span key={i}>{highlightText(part, query)}</span>;
  });
}

function MarkdownPreview({ content, query }: { content: string; query: string }) {
  const blocks = useMemo(() => {
    const lines = content.split('\n');
    const out: React.ReactNode[] = [];
    let i = 0;
    let key = 0;
    while (i < lines.length) {
      const line = lines[i] ?? '';
      if (line.trim().startsWith('```')) {
        const lang = line.trim().slice(3).trim();
        const codeLines: string[] = [];
        i++;
        while (i < lines.length && !(lines[i] ?? '').trim().startsWith('```')) {
          codeLines.push(lines[i] ?? '');
          i++;
        }
        i++;
        out.push(
          <div key={key++} className="my-3 overflow-hidden rounded-lg border bg-muted/40">
            {lang && (
              <div className="border-b bg-muted/70 px-3 py-1 font-mono text-[11px] text-muted-foreground">
                {lang}
              </div>
            )}
            <pre className="overflow-x-auto p-3 font-mono text-xs leading-6">
              {highlightText(codeLines.join('\n'), query)}
            </pre>
          </div>,
        );
        continue;
      }
      const heading = /^(#{1,4})\s+(.*)$/.exec(line);
      if (heading) {
        const level = heading[1]?.length ?? 1;
        const text = heading[2] ?? '';
        const cls =
          level === 1
            ? 'mt-5 mb-2 border-b pb-1.5 text-xl font-bold'
            : level === 2
              ? 'mt-4 mb-2 text-lg font-semibold'
              : level === 3
                ? 'mt-3 mb-1.5 text-base font-semibold'
                : 'mt-2.5 mb-1 text-sm font-semibold';
        out.push(
          <div key={key++} className={cls}>
            {renderInlineMarkdown(text, query)}
          </div>,
        );
        i++;
        continue;
      }
      if (/^---+$|^\*\*\*+$/.test(line.trim())) {
        out.push(<hr key={key++} className="my-4 border-border" />);
        i++;
        continue;
      }
      if (line.trim().startsWith('>')) {
        const quotes: string[] = [];
        while (i < lines.length && (lines[i] ?? '').trim().startsWith('>')) {
          quotes.push((lines[i] ?? '').trim().replace(/^>\s?/, ''));
          i++;
        }
        out.push(
          <blockquote
            key={key++}
            className="my-2 border-l-2 border-primary/50 bg-muted/30 px-3 py-1.5 text-sm text-muted-foreground"
          >
            {quotes.map((q, qi) => (
              <p key={qi}>{renderInlineMarkdown(q, query)}</p>
            ))}
          </blockquote>,
        );
        continue;
      }
      if (/^\s*[-*+]\s+/.test(line)) {
        const items: string[] = [];
        while (i < lines.length && /^\s*[-*+]\s+/.test(lines[i] ?? '')) {
          items.push((lines[i] ?? '').replace(/^\s*[-*+]\s+/, ''));
          i++;
        }
        out.push(
          <ul key={key++} className="my-2 list-disc space-y-1 pl-6 text-sm leading-6">
            {items.map((item, li) => (
              <li key={li}>{renderInlineMarkdown(item, query)}</li>
            ))}
          </ul>,
        );
        continue;
      }
      if (/^\s*\d+[.)]\s+/.test(line)) {
        const items: string[] = [];
        while (i < lines.length && /^\s*\d+[.)]\s+/.test(lines[i] ?? '')) {
          items.push((lines[i] ?? '').replace(/^\s*\d+[.)]\s+/, ''));
          i++;
        }
        out.push(
          <ol key={key++} className="my-2 list-decimal space-y-1 pl-6 text-sm leading-6">
            {items.map((item, li) => (
              <li key={li}>{renderInlineMarkdown(item, query)}</li>
            ))}
          </ol>,
        );
        continue;
      }
      if (line.includes('|') && (lines[i + 1] ?? '').match(/^\s*\|?[\s:-]+\|[\s|:-]*$/)) {
        const splitRow = (r: string) =>
          r
            .trim()
            .replace(/^\|/, '')
            .replace(/\|$/, '')
            .split('|')
            .map((c) => c.trim());
        const headers = splitRow(line);
        i += 2;
        const bodyRows: string[][] = [];
        while (i < lines.length && (lines[i] ?? '').includes('|') && (lines[i] ?? '').trim()) {
          bodyRows.push(splitRow(lines[i] ?? ''));
          i++;
        }
        out.push(
          <div key={key++} className="my-3 overflow-x-auto rounded-lg border">
            <table className="w-full border-collapse text-xs">
              <thead className="bg-muted/60">
                <tr>
                  {headers.map((h, hi) => (
                    <th key={hi} className="border-b border-r px-3 py-1.5 text-left font-medium last:border-r-0">
                      {renderInlineMarkdown(h, query)}
                    </th>
                  ))}
                </tr>
              </thead>
              <tbody>
                {bodyRows.map((r, ri) => (
                  <tr key={ri} className="border-b last:border-b-0">
                    {headers.map((_, ci) => (
                      <td key={ci} className="border-r px-3 py-1.5 last:border-r-0">
                        {renderInlineMarkdown(r[ci] ?? '', query)}
                      </td>
                    ))}
                  </tr>
                ))}
              </tbody>
            </table>
          </div>,
        );
        continue;
      }
      if (!line.trim()) {
        i++;
        continue;
      }
      out.push(
        <p key={key++} className="my-1.5 text-sm leading-7 text-foreground/90">
          {renderInlineMarkdown(line, query)}
        </p>,
      );
      i++;
    }
    return out;
  }, [content, query]);

  return <div className="mx-auto max-w-4xl px-6 py-5">{blocks}</div>;
}

function SheetTablePreview({
  sheets,
  query,
}: {
  sheets: PreviewSheet[];
  query: string;
}) {
  const { t, tf } = useI18n();
  const [sheetIdx, setSheetIdx] = useState(0);
  const sheet = sheets[sheetIdx] ?? sheets[0];
  if (!sheet) return null;
  const needle = query.toLowerCase();
  const filteredRows = needle
    ? sheet.rows.filter((r) => r.some((cell) => cell.toLowerCase().includes(needle)))
    : sheet.rows;

  return (
    <div className="flex min-h-0 flex-1 flex-col">
      <div className="flex shrink-0 items-center gap-1.5 overflow-x-auto border-b bg-muted/40 px-3 py-1.5">
        {sheets.map((s, idx) => (
          <Button
            key={s.name + idx}
            size="xs"
            variant={idx === sheetIdx ? 'default' : 'ghost'}
            className="h-7 shrink-0 whitespace-nowrap"
            onClick={() => setSheetIdx(idx)}
          >
            <FileSpreadsheet className="size-3.5" />
            {s.name}
            <span className="ml-1 text-[10px] opacity-75 tabular-nums">({s.total_rows})</span>
          </Button>
        ))}
        {sheet.truncated && (
          <span className="ml-auto text-[11px] text-muted-foreground whitespace-nowrap">
            {tf('仅预览前 {shown} / {total} 行', 'Showing first {shown} of {total} rows', {
              shown: sheet.rows.length + 1,
              total: sheet.total_rows,
            })}
          </span>
        )}
      </div>
      <div className="min-h-0 flex-1 overflow-auto">
        <table className="w-max min-w-full border-collapse text-xs">
          <thead className="sticky top-0 z-10 bg-muted/95 backdrop-blur">
            <tr className="border-b text-[11px] text-muted-foreground">
              <th className="w-12 border-r bg-muted px-2 py-1 text-center font-mono select-none">
                #
              </th>
              {sheet.headers.map((_, ci) => (
                <th
                  key={`col-${ci}`}
                  className="min-w-24 max-w-72 border-r px-2.5 py-1 text-center font-mono font-normal select-none"
                >
                  {colLetter(ci)}
                </th>
              ))}
            </tr>
            <tr className="border-b bg-muted/70 font-medium text-foreground">
              <td className="border-r px-2 py-1.5 text-center font-mono text-[11px] text-muted-foreground select-none">
                1
              </td>
              {sheet.headers.map((h, ci) => (
                <td key={`hdr-${ci}`} className="max-w-72 truncate border-r px-2.5 py-1.5" title={h}>
                  {highlightText(h || '\u00a0', query)}
                </td>
              ))}
            </tr>
          </thead>
          <tbody>
            {filteredRows.map((row, ri) => (
              <tr key={ri} className="border-b border-border/50 hover:bg-muted/25">
                <td className="border-r bg-muted/20 px-2 py-1 text-center font-mono text-[11px] tabular-nums text-muted-foreground select-none">
                  {ri + 2}
                </td>
                {sheet.headers.map((_, ci) => {
                  const val = row[ci] ?? '';
                  const isNumeric = /^-?[\d,]+(\.\d+)?%?$/.test(val.trim());
                  return (
                    <td
                      key={ci}
                      className={cn(
                        'max-w-80 border-r px-2.5 py-1 whitespace-pre-wrap break-words',
                        isNumeric && 'text-right font-mono tabular-nums',
                      )}
                    >
                      {highlightText(val, query)}
                    </td>
                  );
                })}
              </tr>
            ))}
            {filteredRows.length === 0 && (
              <tr>
                <td
                  colSpan={Math.max(2, sheet.headers.length + 1)}
                  className="py-8 text-center text-muted-foreground"
                >
                  {query
                    ? t(
                        '当前工作表没有匹配该关键词的单元格',
                        'No cells match this query in this worksheet',
                      )
                    : t('空工作表', 'Empty worksheet')}
                </td>
              </tr>
            )}
          </tbody>
        </table>
      </div>
    </div>
  );
}

export function DocumentPreviewPane({
  name,
  ext,
  content,
  sheets,
  truncated,
}: DocumentPreviewPaneProps) {
  const { t, tf } = useI18n();
  const lowerExt = ext.toLowerCase().replace(/^\./, '');
  const hasRichMode =
    (Boolean(sheets?.length) && ['xlsx', 'xlsm', 'csv'].includes(lowerExt)) ||
    ['md', 'docx', 'pptx', 'pdf'].includes(lowerExt);

  const [mode, setMode] = useState<'rich' | 'raw'>(hasRichMode ? 'rich' : 'raw');
  const [search, setSearch] = useState('');
  const [wrap, setWrap] = useState(true);
  const [copied, setCopied] = useState(false);

  const lines = useMemo(() => (content ? content.split('\n') : []), [content]);
  const query = search.trim();
  const filteredCodeLines = useMemo(() => {
    const indexed = lines.map((text, idx) => ({ no: idx + 1, text }));
    if (!query) return indexed;
    const needle = query.toLowerCase();
    return indexed.filter((l) => l.text.toLowerCase().includes(needle));
  }, [lines, query]);

  const slides = useMemo(() => {
    if (lowerExt !== 'pptx') return [];
    const chunks = content.split(/^--- Slide (\d+) ---$/m);
    const out: Array<{ num: string; body: string }> = [];
    for (let i = 1; i < chunks.length; i += 2) {
      out.push({ num: chunks[i] ?? String(out.length + 1), body: (chunks[i + 1] ?? '').trim() });
    }
    return out;
  }, [content, lowerExt]);

  async function copyAll() {
    try {
      await navigator.clipboard.writeText(content);
      setCopied(true);
      window.setTimeout(() => setCopied(false), 1800);
    } catch {
      /* Ignore clipboard errors. */
    }
  }

  const kindLabel = sheets?.length
    ? t('电子表格', 'Spreadsheet')
    : lowerExt === 'docx'
      ? t('Word 文档', 'Word Document')
      : lowerExt === 'pptx'
        ? t('PPT 幻灯片', 'Presentation')
        : lowerExt === 'md'
          ? t('Markdown 文档', 'Markdown')
          : lowerExt === 'pdf'
            ? t('PDF 文本', 'PDF Text')
            : tf('{ext} 代码/文本', '{ext} Code / Text', {
                ext: lowerExt.toUpperCase() || 'TXT',
              });

  return (
    <div className="flex min-h-0 flex-1 flex-col gap-3">
      <div className="flex shrink-0 flex-wrap items-center justify-between gap-2 rounded-lg border bg-muted/30 px-3 py-2">
        <div className="flex flex-wrap items-center gap-2">
          <Badge variant="secondary" className="whitespace-nowrap">
            {sheets?.length ? (
              <FileSpreadsheet className="size-3.5" />
            ) : lowerExt === 'pptx' ? (
              <Presentation className="size-3.5" />
            ) : lowerExt === 'docx' || lowerExt === 'md' || lowerExt === 'pdf' ? (
              <FileText className="size-3.5" />
            ) : (
              <Code2 className="size-3.5" />
            )}
            {kindLabel}
          </Badge>
          <span className="text-xs tabular-nums text-muted-foreground whitespace-nowrap">
            {tf('{lines} 行 · {chars} 字符', '{lines} lines · {chars} chars', {
              lines: lines.length,
              chars: content.length.toLocaleString(),
            })}
            {truncated ? t('（已截断超长部分）', ' (truncated)') : ''}
          </span>
          {hasRichMode && (
            <div className="inline-flex rounded-md border bg-background p-0.5">
              <Button
                size="xs"
                variant={mode === 'rich' ? 'default' : 'ghost'}
                className="h-7 shrink-0 whitespace-nowrap"
                onClick={() => setMode('rich')}
              >
                {t('页面预览', 'Page View')}
              </Button>
              <Button
                size="xs"
                variant={mode === 'raw' ? 'default' : 'ghost'}
                className="h-7 shrink-0 whitespace-nowrap"
                onClick={() => setMode('raw')}
              >
                <Code2 className="size-3.5" />
                {t('源码 / 行号', 'Source / Lines')}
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
              placeholder={tf('在 {name} 中查找...', 'Find in {name}...', { name })}
              className="h-7 pl-8 text-xs"
            />
          </div>
          {mode === 'raw' && (
            <Button
              size="xs"
              variant={wrap ? 'secondary' : 'outline'}
              className="h-7 shrink-0 whitespace-nowrap"
              onClick={() => setWrap((v) => !v)}
            >
              <WrapText className="size-3.5" />
              {wrap ? t('换行', 'Wrap') : t('滚动', 'Scroll')}
            </Button>
          )}
          <Button
            size="xs"
            variant="outline"
            className="h-7 shrink-0 whitespace-nowrap"
            onClick={copyAll}
          >
            {copied ? <Check className="size-3.5 text-emerald-600" /> : <Copy className="size-3.5" />}
            {copied ? t('已复制', 'Copied') : t('复制全文', 'Copy All')}
          </Button>
        </div>
      </div>

      <div className="flex min-h-0 flex-1 flex-col overflow-hidden rounded-lg border bg-card">
        {!content.trim() && !sheets?.length ? (
          <div className="flex flex-1 items-center justify-center text-sm text-muted-foreground">
            {t('未提取到可显示的文本内容', 'No displayable text extracted')}
          </div>
        ) : mode === 'rich' && sheets?.length ? (
          <SheetTablePreview sheets={sheets} query={query} />
        ) : mode === 'rich' && lowerExt === 'md' ? (
          <div className="min-h-0 flex-1 overflow-auto">
            <MarkdownPreview content={content} query={query} />
          </div>
        ) : mode === 'rich' && lowerExt === 'pptx' && slides.length > 0 ? (
          <div className="min-h-0 flex-1 space-y-4 overflow-auto bg-muted/20 p-5">
            {slides.map((s) => (
              <div key={s.num} className="mx-auto max-w-3xl rounded-xl border bg-card p-5 shadow-xs">
                <div className="mb-3 flex items-center justify-between border-b pb-2">
                  <Badge variant="outline">Slide {s.num}</Badge>
                </div>
                <div className="space-y-1.5 whitespace-pre-wrap text-sm leading-7">
                  {highlightText(s.body || t('（空白页）', '(Blank slide)'), query)}
                </div>
              </div>
            ))}
          </div>
        ) : mode === 'rich' && (lowerExt === 'docx' || lowerExt === 'pdf') ? (
          <div className="min-h-0 flex-1 overflow-auto bg-muted/15 p-5">
            <article className="mx-auto max-w-3xl space-y-2.5 rounded-xl border bg-card px-8 py-6 shadow-xs">
              {lines.map((line, i) =>
                line.trim() ? (
                  <p key={i} className="whitespace-pre-wrap break-words text-sm leading-7">
                    {highlightText(line, query)}
                  </p>
                ) : (
                  <div key={i} className="h-2" />
                ),
              )}
            </article>
          </div>
        ) : (
          <div className="min-h-0 flex-1 overflow-auto">
            <table className="w-full table-fixed border-collapse font-mono text-xs leading-6">
              <tbody>
                {filteredCodeLines.map((line) => (
                  <tr key={line.no} className="border-b border-border/30 hover:bg-muted/25">
                    <td className="w-14 border-r bg-muted/20 px-2.5 py-0.5 text-right tabular-nums text-[11px] text-muted-foreground select-none">
                      {line.no}
                    </td>
                    <td
                      className={cn(
                        'px-3 py-0.5',
                        wrap ? 'whitespace-pre-wrap break-all' : 'whitespace-pre overflow-x-auto',
                      )}
                    >
                      {highlightText(line.text || '\u00a0', query)}
                    </td>
                  </tr>
                ))}
                {filteredCodeLines.length === 0 && (
                  <tr>
                    <td colSpan={2} className="py-10 text-center text-muted-foreground">
                      {t('没有匹配该关键词的代码行', 'No lines match this query')}
                    </td>
                  </tr>
                )}
              </tbody>
            </table>
          </div>
        )}
      </div>
    </div>
  );
}
