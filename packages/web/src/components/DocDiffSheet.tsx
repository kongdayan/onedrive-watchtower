import { useCallback, useEffect, useState } from 'react';
import {
  Cloud,
  Columns2,
  Eye,
  FileText,
  LoaderCircle,
  Maximize2,
  Minimize2,
  RefreshCw,
  ScanText,
} from 'lucide-react';
import type { DocDiffResult, DocPreviewResult } from '@watchtower/shared';
import { api } from '@/api/client';
import { useAppDispatch, useAppSelector } from '@/store/hooks';
import { openDiff, type DiffModalTab } from '@/store/appSlice';
import { cn, formatBytes, formatTimestamp } from '@/lib/utils';
import { Dialog, DialogTitle, DialogContent, DialogDescription } from './ui/dialog';
import { Tabs, TabsContent, TabsList, TabsTrigger } from './ui/tabs';
import { Button } from './ui/button';
import { Badge } from './ui/badge';
import { Card } from './ui/card';
import { SplitDiffViewer } from './SplitDiffViewer';
import { DocumentPreviewPane } from './DocumentPreviewPane';

type DiffMetaResponse = Awaited<ReturnType<typeof api.diff>>;

function Content({
  id,
  initialTab,
  expanded,
  onToggleExpand,
}: {
  id: number;
  initialTab: DiffModalTab;
  expanded: boolean;
  onToggleExpand: () => void;
}) {
  const [meta, setMeta] = useState<DiffMetaResponse>();
  const [diffResult, setDiffResult] = useState<DocDiffResult | null>(null);
  const [previewResult, setPreviewResult] = useState<DocPreviewResult | null>(null);
  const [tab, setTab] = useState<DiffModalTab>(initialTab);
  const [error, setError] = useState('');
  const [busyMode, setBusyMode] = useState<null | 'preview' | 'analyze'>(null);
  const settings = useAppSelector((s) => s.settings.settings);

  const runPreview = useCallback(async () => {
    setBusyMode('preview');
    setError('');
    try {
      const res = await api.preview(id);
      setPreviewResult(res);
    } catch (e) {
      setError(e instanceof Error ? e.message : String(e));
    } finally {
      setBusyMode(null);
    }
  }, [id]);

  const runAnalyze = useCallback(async () => {
    setBusyMode('analyze');
    setError('');
    try {
      const res = await api.analyze(id);
      setDiffResult(res);
      setPreviewResult(null);
      setMeta((prev) => ({
        ...(prev ?? { supported: true }),
        supported: true,
        result: res,
        has_snapshot: true,
        snapshot_updated_at: res.analyzed_at,
      }));
    } catch (e) {
      setError(e instanceof Error ? e.message : String(e));
    } finally {
      setBusyMode(null);
    }
  }, [id]);

  useEffect(() => {
    let current = true;
    setTab(initialTab);
    setError('');
    setDiffResult(null);
    setPreviewResult(null);
    api
      .diff(id)
      .then((r) => {
        if (!current) return;
        setMeta(r);
        setDiffResult(r.result);
        // When explicitly opened via the "预览" button and no cached full text exists yet, load preview on demand.
        if (initialTab === 'preview' && r.supported && !r.result?.new_text) {
          void runPreview();
        }
      })
      .catch((e: Error) => {
        if (current) setError(e.message);
      });
    return () => {
      current = false;
    };
  }, [id, initialTab, runPreview]);

  const item = meta?.item;
  const displayName = diffResult?.name ?? previewResult?.name ?? item?.name ?? '文档预览与左右对比';
  const displayPath = diffResult?.path ?? previewResult?.path ?? item?.path ?? '';
  const displayExt = diffResult?.ext ?? previewResult?.ext ?? item?.ext ?? '';
  const displaySize = diffResult?.size ?? previewResult?.size ?? item?.size ?? 0;
  const displayModifier =
    diffResult?.modified_by ?? previewResult?.modified_by ?? item?.modified_by ?? '';

  const evictionBadge = previewResult ?? diffResult;

  // Prefer live preview diff (non-destructive) if user just previewed a newer file, else cached/analyzed diff.
  const activeDiff = previewResult?.live_diff
    ? {
        hasPreviousSnapshot: true,
        addedLines: previewResult.live_diff.added_lines,
        removedLines: previewResult.live_diff.removed_lines,
        splitRows: previewResult.live_diff.split_rows,
        unifiedLines: previewResult.live_diff.diff_lines,
        oldText: previewResult.live_diff.old_text,
        newText: previewResult.content,
        leftMeta: previewResult.previous_modified_by,
        rightMeta: previewResult.modified_by,
        analyzedAt: previewResult.previewed_at,
        previousAnalyzedAt: previewResult.previous_analyzed_at,
      }
    : diffResult
      ? {
          hasPreviousSnapshot: diffResult.has_previous_snapshot,
          addedLines: diffResult.added_lines,
          removedLines: diffResult.removed_lines,
          splitRows: diffResult.split_rows,
          unifiedLines: diffResult.diff_lines,
          oldText: diffResult.old_text,
          newText: diffResult.new_text ?? diffResult.excerpt,
          leftMeta: diffResult.previous_modified_by,
          rightMeta: diffResult.modified_by,
          analyzedAt: diffResult.analyzed_at,
          previousAnalyzedAt: diffResult.previous_analyzed_at,
        }
      : previewResult
        ? {
            hasPreviousSnapshot: false,
            addedLines: previewResult.line_count,
            removedLines: 0,
            splitRows: undefined,
            unifiedLines: [],
            oldText: undefined,
            newText: previewResult.content,
            leftMeta: '',
            rightMeta: previewResult.modified_by,
            analyzedAt: previewResult.previewed_at,
            previousAnalyzedAt: null,
          }
        : null;

  const previewContent = previewResult?.content ?? diffResult?.new_text ?? diffResult?.excerpt;
  const previewSheets = previewResult?.sheets ?? diffResult?.sheets;
  const previewTruncated = previewResult?.truncated ?? false;

  return (
    <div className="flex min-h-0 flex-1 flex-col">
      {/* Window Header */}
      <header className="flex shrink-0 flex-wrap items-start justify-between gap-3 border-b bg-muted/25 px-5 py-3.5 pr-12">
        <div className="min-w-0 flex-1 space-y-1">
          <div className="flex flex-wrap items-center gap-2">
            <FileText className="size-4 shrink-0 text-primary" />
            <DialogTitle className="truncate text-base font-semibold">{displayName}</DialogTitle>
            {displayExt && (
              <Badge variant="outline" className="uppercase whitespace-nowrap">
                {displayExt}
              </Badge>
            )}
            {evictionBadge && (
              <Badge
                variant={evictionBadge.evicted_after_read ? 'success' : 'secondary'}
                className="whitespace-nowrap"
                title={evictionBadge.evict_note}
              >
                <Cloud className="size-3" />
                {evictionBadge.evicted_after_read
                  ? '已释放回仅云端'
                  : evictionBadge.was_cloud_only
                    ? '云端文件未释放'
                    : '原为本地缓存'}
              </Badge>
            )}
          </div>
          <DialogDescription className="truncate text-xs text-muted-foreground">
            {displayPath
              ? `${displayPath} · ${formatBytes(displaySize)}${displayModifier ? ` · ${displayModifier}` : ''}`
              : '优先展示本地快照缓存；仅在点击预览或分析时按需读取文件正文。'}
          </DialogDescription>
        </div>

        <div className="flex shrink-0 flex-wrap items-center gap-2">
          {meta?.supported && (
            <>
              <Button
                size="sm"
                variant="outline"
                className="h-8 shrink-0 whitespace-nowrap"
                disabled={busyMode !== null}
                onClick={() => {
                  setTab('preview');
                  void runPreview();
                }}
              >
                {busyMode === 'preview' ? (
                  <LoaderCircle className="size-3.5 animate-spin" />
                ) : (
                  <Eye className="size-3.5" />
                )}
                {previewResult ? '刷新预览' : '按需预览'}
              </Button>
              <Button
                size="sm"
                className="h-8 shrink-0 whitespace-nowrap"
                disabled={busyMode !== null}
                onClick={() => {
                  setTab('diff');
                  void runAnalyze();
                }}
              >
                {busyMode === 'analyze' ? (
                  <LoaderCircle className="size-3.5 animate-spin" />
                ) : (
                  <RefreshCw className="size-3.5" />
                )}
                {diffResult || meta.has_snapshot ? '重新分析对比并更新基线' : '按需读取并分析'}
              </Button>
            </>
          )}
          <Button
            size="sm"
            variant="ghost"
            className="h-8 w-8 shrink-0 p-0"
            onClick={onToggleExpand}
            title={expanded ? '还原窗口大小' : '全屏对比窗口'}
          >
            {expanded ? <Minimize2 className="size-4" /> : <Maximize2 className="size-4" />}
          </Button>
        </div>
      </header>

      {/* Body */}
      <div className="flex min-h-0 flex-1 flex-col gap-3 overflow-hidden p-4">
        {!meta && !error && (
          <div className="flex flex-1 items-center justify-center gap-2 text-sm text-muted-foreground">
            <LoaderCircle className="size-5 animate-spin" />
            正在读取文件元数据与缓存...
          </div>
        )}

        {error && (
          <div
            role="alert"
            className="shrink-0 rounded-lg border border-red-500/30 bg-red-500/10 px-3.5 py-2.5 text-xs text-red-700 dark:text-red-300"
          >
            {error}
          </div>
        )}

        {meta?.supported === false && (
          <div className="flex flex-1 flex-col items-center justify-center gap-2 text-center text-sm text-muted-foreground">
            <p className="font-medium text-foreground">{meta.reason || '此文件暂不支持正文预览与对比'}</p>
            <p className="text-xs">
              支持格式：Word (.docx)、Excel (.xlsx/.xlsm)、PPT (.pptx)、PDF、Markdown、CSV、JSON、YAML 及常见代码/文本文件（≤{' '}
              {settings?.maxDiffFileSizeMb ?? 20} MB）。
            </p>
          </div>
        )}

        {meta?.supported && (
          <Tabs
            value={tab}
            onValueChange={(v) => setTab(v as DiffModalTab)}
            className="flex min-h-0 flex-1 flex-col"
          >
            <div className="mb-3 flex shrink-0 flex-wrap items-center justify-between gap-2">
              <TabsList>
                <TabsTrigger value="diff" className="gap-1.5">
                  <Columns2 className="size-3.5" />
                  左右文件对比
                  {activeDiff && (activeDiff.addedLines > 0 || activeDiff.removedLines > 0) && (
                    <span className="ml-1 font-mono text-[11px] tabular-nums">
                      +{activeDiff.addedLines}/−{activeDiff.removedLines}
                    </span>
                  )}
                </TabsTrigger>
                <TabsTrigger value="preview" className="gap-1.5">
                  <Eye className="size-3.5" />
                  页面预览
                </TabsTrigger>
                <TabsTrigger value="summary" className="gap-1.5">
                  <ScanText className="size-3.5" />
                  智能摘要
                </TabsTrigger>
              </TabsList>

              <p className="text-[11px] text-muted-foreground">
                {settings?.autoEvictAfterDiff
                  ? '☁ 阅后即焚已开启：预览或对比云端文件后立即释放本地副本'
                  : '当前配置为保留本地缓存'}
              </p>
            </div>

            {/* Tab 1: Side-by-Side Split Diff */}
            <TabsContent value="diff" className="mt-0 flex min-h-0 flex-1 flex-col gap-3">
              {diffResult && (
                <div className="flex shrink-0 flex-wrap items-center gap-x-4 gap-y-1 rounded-lg border bg-muted/20 px-3.5 py-2 text-xs">
                  <Badge variant="info" className="shrink-0 whitespace-nowrap">
                    {diffResult.summary.mode === 'llm'
                      ? `AI ${diffResult.summary.model ?? ''}`
                      : '规则摘要'}
                  </Badge>
                  <span className="min-w-0 flex-1 truncate text-foreground">
                    <b>核心改动：</b>
                    {diffResult.summary.core_change}
                  </span>
                  <Button
                    size="xs"
                    variant="ghost"
                    className="h-6 shrink-0 text-xs"
                    onClick={() => setTab('summary')}
                  >
                    查看完整 3 点结论
                  </Button>
                </div>
              )}

              {activeDiff ? (
                <SplitDiffViewer
                  fileName={displayName}
                  hasPreviousSnapshot={activeDiff.hasPreviousSnapshot}
                  addedLines={activeDiff.addedLines}
                  removedLines={activeDiff.removedLines}
                  splitRows={activeDiff.splitRows}
                  unifiedLines={activeDiff.unifiedLines}
                  oldText={activeDiff.oldText}
                  newText={activeDiff.newText}
                  leftMeta={activeDiff.leftMeta}
                  rightMeta={activeDiff.rightMeta}
                  analyzedAt={activeDiff.analyzedAt}
                  previousAnalyzedAt={activeDiff.previousAnalyzedAt}
                />
              ) : (
                <div className="flex flex-1 flex-col items-center justify-center gap-3 rounded-lg border border-dashed bg-muted/15 p-8 text-center">
                  <Columns2 className="size-9 text-muted-foreground/60" />
                  <div className="space-y-1">
                    <p className="text-sm font-medium">
                      {meta.has_snapshot
                        ? '已有历史基线快照，点击即可与最新版进行左右对比'
                        : '尚未读取过此文件的正文内容'}
                    </p>
                    <p className="text-xs text-muted-foreground">
                      零自动下载保护生效中：点击下方按钮才会按需读取文件内容并在读取后立即释放云端副本。
                    </p>
                  </div>
                  <div className="flex flex-wrap items-center justify-center gap-2 pt-1">
                    <Button
                      size="sm"
                      variant="outline"
                      disabled={busyMode !== null}
                      onClick={() => {
                        setTab('preview');
                        void runPreview();
                      }}
                    >
                      {busyMode === 'preview' ? (
                        <LoaderCircle className="size-3.5 animate-spin" />
                      ) : (
                        <Eye className="size-3.5" />
                      )}
                      仅预览最新内容（不覆盖基线）
                    </Button>
                    <Button size="sm" disabled={busyMode !== null} onClick={() => void runAnalyze()}>
                      {busyMode === 'analyze' ? (
                        <LoaderCircle className="size-3.5 animate-spin" />
                      ) : (
                        <Columns2 className="size-3.5" />
                      )}
                      {meta.has_snapshot ? '按需读取并左右对比' : '按需读取并建立基线'}
                    </Button>
                  </div>
                </div>
              )}
            </TabsContent>

            {/* Tab 2: Page Document / Code Preview */}
            <TabsContent value="preview" className="mt-0 flex min-h-0 flex-1 flex-col">
              {busyMode === 'preview' && !previewContent ? (
                <div className="flex flex-1 items-center justify-center gap-2 text-sm text-muted-foreground">
                  <LoaderCircle className="size-5 animate-spin" />
                  正在按需提取文档内容并自动释放本地缓存...
                </div>
              ) : previewContent !== undefined ? (
                <DocumentPreviewPane
                  name={displayName}
                  ext={displayExt}
                  content={previewContent}
                  sheets={previewSheets}
                  truncated={previewTruncated}
                />
              ) : (
                <div className="flex flex-1 flex-col items-center justify-center gap-3 rounded-lg border border-dashed bg-muted/15 p-8 text-center">
                  <Eye className="size-9 text-muted-foreground/60" />
                  <div className="space-y-1">
                    <p className="text-sm font-medium">按需加载页面预览</p>
                    <p className="text-xs text-muted-foreground">
                      支持 Excel 多 Sheet 表格、Markdown 排版、Word 正文、PPT 卡片及代码行号预览，不覆盖已有对比基线。
                    </p>
                  </div>
                  <Button size="sm" disabled={busyMode !== null} onClick={() => void runPreview()}>
                    {busyMode === 'preview' ? (
                      <LoaderCircle className="size-3.5 animate-spin" />
                    ) : (
                      <Eye className="size-3.5" />
                    )}
                    立即预览（阅后释放回云端）
                  </Button>
                </div>
              )}
            </TabsContent>

            {/* Tab 3: 3-Point AI/Heuristic Summary */}
            <TabsContent value="summary" className="mt-0 min-h-0 flex-1 overflow-auto">
              {diffResult ? (
                <Card className="space-y-4 p-5 text-sm">
                  <div className="flex items-center justify-between gap-2">
                    <h3 className="flex items-center gap-2 font-semibold">
                      <ScanText className="size-4 text-primary" />
                      3 点结构化改动结论
                    </h3>
                    <div className="flex items-center gap-2">
                      <Badge variant="info">
                        {diffResult.summary.mode === 'llm'
                          ? `AI 模型 ${diffResult.summary.model ?? ''}`
                          : '规则引擎'}
                      </Badge>
                      <span className="text-xs text-muted-foreground">
                        {formatTimestamp(diffResult.analyzed_at)}
                      </span>
                    </div>
                  </div>
                  {[
                    ['核心改动', diffResult.summary.core_change],
                    ['关键决策与风险信号', diffResult.summary.decisions_and_risks],
                    ['影响关联', diffResult.summary.impact_and_people],
                  ].map(([title, text]) => (
                    <div key={title} className="rounded-lg border bg-muted/20 p-3.5">
                      <div className="text-xs font-semibold text-foreground">{title}</div>
                      <p className="mt-1.5 whitespace-pre-wrap break-words leading-relaxed text-muted-foreground">
                        {text}
                      </p>
                    </div>
                  ))}
                  <div className="flex flex-wrap items-center gap-2 border-t pt-3 text-xs text-muted-foreground">
                    <span>释放状态：{diffResult.evict_note}</span>
                  </div>
                </Card>
              ) : (
                <div className="flex h-52 flex-col items-center justify-center gap-3 rounded-lg border border-dashed text-center">
                  <p className="text-sm text-muted-foreground">
                    尚未生成 3 点改动摘要，点击下方按钮执行分析（支持本地规则引擎或已配置的 OpenAI 兼容模型）。
                  </p>
                  <Button size="sm" disabled={busyMode !== null} onClick={() => void runAnalyze()}>
                    {busyMode === 'analyze' && <LoaderCircle className="size-3.5 animate-spin" />}
                    生成改动摘要与对比
                  </Button>
                </div>
              )}
            </TabsContent>
          </Tabs>
        )}
      </div>
    </div>
  );
}

export function DocDiffSheet() {
  const d = useAppDispatch();
  const id = useAppSelector((s) => s.app.activeDiffItemId);
  const initialTab = useAppSelector((s) => s.app.activeDiffTab);
  const [expanded, setExpanded] = useState(false);

  return (
    <Dialog
      open={id !== null}
      onOpenChange={(open) => {
        if (!open) {
          setExpanded(false);
          d(openDiff(null));
        }
      }}
    >
      {id !== null && (
        <DialogContent
          className={cn(
            'flex flex-col gap-0 overflow-hidden p-0 transition-all',
            expanded
              ? 'h-[96dvh] w-[99vw] max-w-none rounded-lg'
              : 'h-[88dvh] w-[95vw] max-w-[1340px] rounded-xl',
          )}
        >
          <Content
            key={`${id}-${initialTab}`}
            id={id}
            initialTab={initialTab}
            expanded={expanded}
            onToggleExpand={() => setExpanded((v) => !v)}
          />
        </DialogContent>
      )}
    </Dialog>
  );
}
