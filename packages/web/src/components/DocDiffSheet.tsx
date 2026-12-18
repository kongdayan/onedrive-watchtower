import { useCallback, useEffect, useState } from 'react';
import {
  Cloud,
  Columns2,
  Eye,
  FileText,
  History,
  LoaderCircle,
  Maximize2,
  Minimize2,
  RefreshCw,
  ScanText,
} from 'lucide-react';
import type { CloudFileVersion, DocDiffResult, DocPreviewResult } from '@watchtower/shared';
import { api } from '@/api/client';
import { useAppDispatch, useAppSelector } from '@/store/hooks';
import { openDiff, setActiveView, type DiffModalTab } from '@/store/appSlice';
import { cn, formatBytes, formatTimestamp } from '@/lib/utils';
import { Dialog, DialogTitle, DialogContent, DialogDescription } from './ui/dialog';
import { Tabs, TabsContent, TabsList, TabsTrigger } from './ui/tabs';
import { Select, SelectContent, SelectItem, SelectTrigger, SelectValue } from './ui/select';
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
  const dispatch = useAppDispatch();
  const [meta, setMeta] = useState<DiffMetaResponse>();
  const [diffResult, setDiffResult] = useState<DocDiffResult | null>(null);
  const [previewResult, setPreviewResult] = useState<DocPreviewResult | null>(null);
  const [versions, setVersions] = useState<CloudFileVersion[]>([]);
  const [versionsError, setVersionsError] = useState('');
  const [baseVersionId, setBaseVersionId] = useState('');
  const [targetVersionId, setTargetVersionId] = useState('current');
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

  const runAnalyze = useCallback(
    async (opts?: {
      mode?: 'auto' | 'sharepoint' | 'local';
      base_version_id?: string;
      target_version_id?: string;
    }) => {
      setBusyMode('analyze');
      setError('');
      try {
        const res = await api.analyze(id, opts);
        setDiffResult(res);
        setPreviewResult(null);
        if (res.available_versions?.length) {
          setVersions(res.available_versions);
          if (!opts?.base_version_id && res.available_versions[1]) {
            setBaseVersionId(res.available_versions[1].id);
          }
          if (!opts?.target_version_id && res.available_versions[0]) {
            setTargetVersionId(res.available_versions[0].id);
          }
        }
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
    },
    [id],
  );

  useEffect(() => {
    let current = true;
    setTab(initialTab);
    setError('');
    setVersionsError('');
    setVersions([]);
    setBaseVersionId('');
    setTargetVersionId('current');
    setDiffResult(null);
    setPreviewResult(null);
    api
      .diff(id)
      .then((r) => {
        if (!current) return;
        setMeta(r);
        setDiffResult(r.result);
        if (r.result?.available_versions?.length) {
          setVersions(r.result.available_versions);
          if (r.result.available_versions[1]) setBaseVersionId(r.result.available_versions[1].id);
          if (r.result.available_versions[0]) setTargetVersionId(r.result.available_versions[0].id);
        }

        if (r.supported && r.sharepoint_ready) {
          // Pure in-memory SharePoint comparison: auto-compare the latest two cloud versions immediately on open.
          const hasFreshCloudCache =
            r.result?.source === 'sharepoint' &&
            Boolean(r.result.new_text) &&
            (!r.item?.mtime || r.result.analyzed_at >= r.item.mtime);
          if (!hasFreshCloudCache) {
            void runAnalyze({ mode: 'sharepoint' });
          } else if (!r.result?.available_versions?.length) {
            api
              .versions(id)
              .then((v) => {
                if (!current) return;
                if (v.error) setVersionsError(v.error);
                if (v.versions.length) {
                  setVersions(v.versions);
                  setTargetVersionId(v.versions[0]?.id ?? 'current');
                  setBaseVersionId(v.versions[1]?.id ?? '');
                }
              })
              .catch((e: Error) => {
                if (current) setVersionsError(e.message);
              });
          }
        } else if (initialTab === 'preview' && r.supported && !r.result?.new_text) {
          // Local mode: only auto-read when user explicitly clicked "预览".
          void runPreview();
        }
      })
      .catch((e: Error) => {
        if (current) setError(e.message);
      });
    return () => {
      current = false;
    };
  }, [id, initialTab, runAnalyze, runPreview]);

  const item = meta?.item;
  const displayName = diffResult?.name ?? previewResult?.name ?? item?.name ?? '文档预览与左右对比';
  const displayPath = diffResult?.path ?? previewResult?.path ?? item?.path ?? '';
  const displayExt = diffResult?.ext ?? previewResult?.ext ?? item?.ext ?? '';
  const displaySize = diffResult?.size ?? previewResult?.size ?? item?.size ?? 0;
  const displayModifier =
    diffResult?.modified_by ?? previewResult?.modified_by ?? item?.modified_by ?? '';

  const evictionBadge = previewResult ?? diffResult;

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
        leftVersionLabel: undefined as string | undefined,
        rightVersionLabel: undefined as string | undefined,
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
          leftVersionLabel: diffResult.left_version_label,
          rightVersionLabel: diffResult.right_version_label,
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
            leftVersionLabel: undefined as string | undefined,
            rightVersionLabel: undefined as string | undefined,
            analyzedAt: previewResult.previewed_at,
            previousAnalyzedAt: null,
          }
        : null;

  const previewContent = previewResult?.content ?? diffResult?.new_text ?? diffResult?.excerpt;
  const previewSheets = previewResult?.sheets ?? diffResult?.sheets;
  const previewTruncated = previewResult?.truncated ?? false;

  const goConfigureSharePoint = () => {
    dispatch(openDiff(null));
    dispatch(setActiveView('settings'));
  };

  function handleSelectVersions(nextBase: string, nextTarget: string) {
    setBaseVersionId(nextBase);
    setTargetVersionId(nextTarget);
    if (nextBase && nextTarget && nextBase !== nextTarget) {
      void runAnalyze({
        mode: 'sharepoint',
        base_version_id: nextBase,
        target_version_id: nextTarget,
      });
    }
  }

  function handleRefresh() {
    if (meta?.sharepoint_ready) {
      void runAnalyze(
        baseVersionId && targetVersionId && baseVersionId !== targetVersionId
          ? {
              mode: 'sharepoint',
              base_version_id: baseVersionId,
              target_version_id: targetVersionId,
            }
          : { mode: 'sharepoint' },
      );
      return;
    }
    if (tab === 'preview') {
      void runPreview();
    } else {
      void runAnalyze({ mode: 'local' });
    }
  }

  return (
    <div className="flex min-h-0 flex-1 flex-col">
      {/* Compact Window Header */}
      <header className="flex shrink-0 flex-wrap items-start justify-between gap-3 border-b bg-muted/25 px-5 py-3 pr-12">
        <div className="min-w-0 flex-1 space-y-1">
          <div className="flex flex-wrap items-center gap-2">
            <FileText className="size-4 shrink-0 text-primary" />
            <DialogTitle className="truncate text-base font-semibold">{displayName}</DialogTitle>
            {displayExt && (
              <Badge variant="outline" className="uppercase whitespace-nowrap">
                {displayExt}
              </Badge>
            )}
            {diffResult?.source === 'sharepoint' ? (
              <Badge variant="info" className="whitespace-nowrap" title={diffResult.evict_note}>
                <Cloud className="size-3" />
                SharePoint 云端版本
                {diffResult.left_version_label && diffResult.right_version_label
                  ? ` ${diffResult.left_version_label} → ${diffResult.right_version_label}`
                  : ''}
              </Badge>
            ) : (
              evictionBadge && (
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
              )
            )}
          </div>
          <DialogDescription className="truncate text-xs text-muted-foreground">
            {displayPath
              ? `${displayPath} · ${formatBytes(displaySize)}${displayModifier ? ` · ${displayModifier}` : ''}`
              : '优先展示缓存或云端历史版本。'}
          </DialogDescription>
        </div>

        <div className="flex shrink-0 items-center gap-1.5">
          {meta?.supported && (activeDiff || previewContent !== undefined) && (
            <Button
              size="sm"
              variant="outline"
              className="h-8 shrink-0 whitespace-nowrap"
              disabled={busyMode !== null}
              onClick={handleRefresh}
              title="重新拉取最新版本并刷新"
            >
              <RefreshCw className={cn('size-3.5', busyMode !== null && 'animate-spin')} />
              刷新
            </Button>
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
            正在读取文件元数据...
          </div>
        )}

        {error && (
          <div
            role="alert"
            className="flex shrink-0 flex-wrap items-center justify-between gap-2 rounded-lg border border-red-500/30 bg-red-500/10 px-3.5 py-2.5 text-xs text-red-700 dark:text-red-300"
          >
            <span>{error}</span>
            {meta?.sharepoint_ready && (
              <div className="flex items-center gap-2">
                <Button size="xs" variant="outline" className="h-6" onClick={goConfigureSharePoint}>
                  更新 SharePoint 凭证
                </Button>
                <Button
                  size="xs"
                  variant="ghost"
                  className="h-6"
                  disabled={busyMode !== null}
                  onClick={() => void runAnalyze({ mode: 'local' })}
                >
                  改用本地文件读取
                </Button>
              </div>
            )}
          </div>
        )}

        {meta?.supported === false && (
          <div className="flex flex-1 flex-col items-center justify-center gap-2 text-center text-sm text-muted-foreground">
            <p className="font-medium text-foreground">
              {meta.reason || '此文件暂不支持正文预览与对比'}
            </p>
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
                {meta.sharepoint_ready
                  ? '☁ SharePoint 云端直连：自动内存对比最近两版，不触发本地下载'
                  : settings?.autoEvictAfterDiff
                    ? '☁ 阅后即焚已开启：本地读取云端文件后立即释放副本'
                    : '本地对比模式'}
              </p>
            </div>

            {/* Tab 1: Side-by-Side Split Diff */}
            <TabsContent value="diff" className="mt-0 flex min-h-0 flex-1 flex-col gap-3">
              {(versions.length > 0 || versionsError) && (
                <div className="flex shrink-0 flex-wrap items-center gap-2 rounded-lg border border-sky-500/25 bg-sky-500/5 px-3 py-2 text-xs">
                  <span className="flex items-center gap-1.5 font-medium text-sky-700 dark:text-sky-300 whitespace-nowrap">
                    <History className="size-3.5" />
                    版本切换
                  </span>
                  {versionsError ? (
                    <div className="flex flex-wrap items-center gap-2 text-red-600 dark:text-red-400">
                      <span>{versionsError}</span>
                      <Button
                        size="xs"
                        variant="outline"
                        className="h-6"
                        onClick={goConfigureSharePoint}
                      >
                        更新凭证
                      </Button>
                    </div>
                  ) : versions.length > 1 ? (
                    <>
                      <Select
                        value={baseVersionId}
                        disabled={busyMode !== null}
                        onValueChange={(v) => handleSelectVersions(v, targetVersionId)}
                      >
                        <SelectTrigger className="h-7 w-60 text-xs">
                          <SelectValue placeholder="左侧旧版本" />
                        </SelectTrigger>
                        <SelectContent>
                          {versions.map((v) => (
                            <SelectItem key={`b-${v.id}`} value={v.id}>
                              v{v.version_label}
                              {v.is_current ? ' (当前)' : ''} · {v.modified_by || '未知'} ·{' '}
                              {formatTimestamp(v.created_at)}
                            </SelectItem>
                          ))}
                        </SelectContent>
                      </Select>
                      <span className="text-muted-foreground">→</span>
                      <Select
                        value={targetVersionId}
                        disabled={busyMode !== null}
                        onValueChange={(v) => handleSelectVersions(baseVersionId, v)}
                      >
                        <SelectTrigger className="h-7 w-60 text-xs">
                          <SelectValue placeholder="右侧新版本" />
                        </SelectTrigger>
                        <SelectContent>
                          {versions.map((v) => (
                            <SelectItem key={`t-${v.id}`} value={v.id}>
                              v{v.version_label}
                              {v.is_current ? ' (当前)' : ''} · {v.modified_by || '未知'} ·{' '}
                              {formatTimestamp(v.created_at)}
                            </SelectItem>
                          ))}
                        </SelectContent>
                      </Select>
                      {busyMode === 'analyze' && (
                        <span className="flex items-center gap-1 text-muted-foreground">
                          <LoaderCircle className="size-3.5 animate-spin" />
                          正在拉取对比...
                        </span>
                      )}
                      {baseVersionId && targetVersionId && baseVersionId === targetVersionId && (
                        <span className="text-amber-600 dark:text-amber-400">
                          请选择两个不同的版本
                        </span>
                      )}
                    </>
                  ) : (
                    <span className="text-muted-foreground">
                      云端当前仅 1 个版本（v{versions[0]?.version_label ?? '1.0'}），暂无更早版本
                    </span>
                  )}
                </div>
              )}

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

              {busyMode === 'analyze' && !activeDiff ? (
                <div className="flex flex-1 flex-col items-center justify-center gap-2.5 rounded-lg border border-dashed bg-muted/15 text-sm text-muted-foreground">
                  <LoaderCircle className="size-6 animate-spin text-primary" />
                  <p>
                    {meta.sharepoint_ready
                      ? '正在从 SharePoint 内存拉取最近两个历史版本并计算差异...'
                      : '正在按需读取文件内容并计算差异...'}
                  </p>
                </div>
              ) : activeDiff ? (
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
                  leftVersionLabel={activeDiff.leftVersionLabel}
                  rightVersionLabel={activeDiff.rightVersionLabel}
                  analyzedAt={activeDiff.analyzedAt}
                  previousAnalyzedAt={activeDiff.previousAnalyzedAt}
                  onConfigureSharePoint={meta.sharepoint_ready ? undefined : goConfigureSharePoint}
                />
              ) : (
                <div className="flex flex-1 flex-col items-center justify-center gap-3 rounded-lg border border-dashed bg-muted/15 p-8 text-center">
                  <Columns2 className="size-9 text-muted-foreground/60" />
                  <div className="space-y-1">
                    <p className="text-sm font-medium">
                      {meta.has_snapshot
                        ? '已有本地基线快照，点击即可与最新版左右对比'
                        : '尚未读取过此文件的正文内容'}
                    </p>
                    <p className="text-xs text-muted-foreground">
                      零自动下载保护生效中：配置 SharePoint 会话后可免点击直连云端最近两版对比，或点击下方按钮按需本地读取。
                    </p>
                  </div>
                  <div className="flex flex-wrap items-center justify-center gap-2 pt-1">
                    <Button size="sm" variant="outline" onClick={goConfigureSharePoint}>
                      <Cloud className="size-3.5" />
                      配置 SharePoint 云端历史版本
                    </Button>
                    <Button
                      size="sm"
                      disabled={busyMode !== null}
                      onClick={() => void runAnalyze({ mode: 'local' })}
                    >
                      {busyMode === 'analyze' ? (
                        <LoaderCircle className="size-3.5 animate-spin" />
                      ) : (
                        <Columns2 className="size-3.5" />
                      )}
                      按需读取并分析
                    </Button>
                  </div>
                </div>
              )}
            </TabsContent>

            {/* Tab 2: Page Document / Code Preview */}
            <TabsContent value="preview" className="mt-0 flex min-h-0 flex-1 flex-col">
              {busyMode !== null && previewContent === undefined ? (
                <div className="flex flex-1 items-center justify-center gap-2 text-sm text-muted-foreground">
                  <LoaderCircle className="size-5 animate-spin" />
                  {meta.sharepoint_ready
                    ? '正在从 SharePoint 内存加载文档预览...'
                    : '正在按需提取文档内容并自动释放本地缓存...'}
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
                  <p className="text-sm font-medium">按需加载页面预览</p>
                  <Button size="sm" disabled={busyMode !== null} onClick={() => void runPreview()}>
                    <Eye className="size-3.5" />
                    按需读取并预览
                  </Button>
                </div>
              )}
            </TabsContent>

            {/* Tab 3: 3-Point AI/Heuristic Summary */}
            <TabsContent value="summary" className="mt-0 min-h-0 flex-1 overflow-auto">
              {busyMode === 'analyze' && !diffResult ? (
                <div className="flex h-52 items-center justify-center gap-2 text-sm text-muted-foreground">
                  <LoaderCircle className="size-5 animate-spin" />
                  正在生成 3 点结构化摘要...
                </div>
              ) : diffResult ? (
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
                    <span>方式：{diffResult.evict_note}</span>
                  </div>
                </Card>
              ) : (
                <div className="flex h-52 flex-col items-center justify-center gap-3 rounded-lg border border-dashed text-center">
                  <p className="text-sm text-muted-foreground">
                    尚未生成 3 点改动摘要，点击下方按钮执行分析。
                  </p>
                  <Button
                    size="sm"
                    disabled={busyMode !== null}
                    onClick={() => void runAnalyze({ mode: 'local' })}
                  >
                    按需读取并分析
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
