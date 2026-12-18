import { useCallback, useEffect, useRef, useState } from 'react';
import {
  Check,
  Cloud,
  Columns2,
  Eye,
  FileText,
  Link2,
  LoaderCircle,
  Maximize2,
  Minimize2,
  PanelRightClose,
  PanelRightOpen,
  RefreshCw,
} from 'lucide-react';
import type { CloudFileVersion, DocDiffResult, DocPreviewResult } from '@watchtower/shared';
import { api } from '@/api/client';
import { useAppDispatch, useAppSelector } from '@/store/hooks';
import {
  openDiff,
  openSettings,
  setActiveDiffMeta,
  toast,
  type DiffModalTab,
} from '@/store/appSlice';
import { buildShareableUrl } from '@/lib/urlState';
import { useI18n } from '@/lib/i18n';
import { cn, formatBytes } from '@/lib/utils';
import { Dialog, DialogTitle, DialogContent, DialogDescription } from './ui/dialog';
import { Button } from './ui/button';
import { Badge } from './ui/badge';
import { SplitDiffViewer } from './SplitDiffViewer';
import { SpreadsheetDiffViewer } from './SpreadsheetDiffViewer';
import { DocumentPreviewPane } from './DocumentPreviewPane';
import { VersionHistoryRail } from './VersionHistoryRail';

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
  const { t, tf } = useI18n();
  const [meta, setMeta] = useState<DiffMetaResponse>();
  const [diffResult, setDiffResult] = useState<DocDiffResult | null>(null);
  const [previewResult, setPreviewResult] = useState<DocPreviewResult | null>(null);
  const [versions, setVersions] = useState<CloudFileVersion[]>([]);
  const [versionsError, setVersionsError] = useState('');
  const [selectedBaseId, setSelectedBaseId] = useState('');
  const [selectedTargetId, setSelectedTargetId] = useState('current');
  const [compareSiblingId, setCompareSiblingId] = useState<number | null>(null);
  const [mode, setMode] = useState<'diff' | 'preview'>(
    initialTab === 'preview' ? 'preview' : 'diff',
  );
  const [showRail, setShowRail] = useState(true);
  const [preferTextDiff, setPreferTextDiff] = useState(false);
  const [error, setError] = useState('');
  const [busyMode, setBusyMode] = useState<null | 'preview' | 'analyze'>(null);
  const [copiedLink, setCopiedLink] = useState(false);
  const activeView = useAppSelector((s) => s.app.activeView);
  const settings = useAppSelector((s) => s.settings.settings);
  const initialTabRef = useRef(initialTab);
  initialTabRef.current = initialTab;

  const switchMode = useCallback(
    (next: 'diff' | 'preview') => {
      setMode(next);
      dispatch(setActiveDiffMeta({ id, tab: next }));
    },
    [dispatch, id],
  );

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
      compare_item_id?: number;
    }) => {
      setBusyMode('analyze');
      setError('');
      try {
        const res = await api.analyze(id, opts);
        setDiffResult(res);
        setPreviewResult(null);
        if (res.available_versions?.length) {
          setVersions(res.available_versions);
          if (!opts?.target_version_id && res.available_versions[0]) {
            setSelectedTargetId(res.available_versions[0].id);
          }
          if (!opts?.base_version_id) {
            setSelectedBaseId(res.available_versions[1]?.id ?? '');
          }
        }
        setMeta((prev) => ({
          ...(prev ?? { supported: true }),
          supported: true,
          result: opts?.compare_item_id ? prev?.result ?? null : res,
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
    const startTab = initialTabRef.current;
    setMode(startTab === 'preview' ? 'preview' : 'diff');
    setError('');
    setVersionsError('');
    setVersions([]);
    setSelectedBaseId('');
    setSelectedTargetId('current');
    setCompareSiblingId(null);
    setDiffResult(null);
    setPreviewResult(null);
    api
      .diff(id)
      .then((r) => {
        if (!current) return;
        setMeta(r);
        setDiffResult(r.result);
        const resolvedPath = r.result?.path ?? r.item?.path;
        if (resolvedPath) dispatch(setActiveDiffMeta({ id, path: resolvedPath }));
        if (r.result?.available_versions?.length) {
          setVersions(r.result.available_versions);
          setSelectedTargetId(r.result.available_versions[0]?.id ?? 'current');
          setSelectedBaseId(r.result.available_versions[1]?.id ?? '');
        }
        if (r.supported && r.sharepoint_ready) {
          const isSheetFile = ['xlsx', 'xlsm', 'csv'].includes((r.item?.ext ?? '').toLowerCase());
          const hasFreshCloudCache =
            r.result?.source === 'sharepoint' &&
            Boolean(r.result.new_text) &&
            (!isSheetFile || !r.result.has_previous_snapshot || Boolean(r.result.sheet_diffs?.length)) &&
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
                  setSelectedTargetId(v.versions[0]?.id ?? 'current');
                  setSelectedBaseId(v.versions[1]?.id ?? '');
                }
              })
              .catch((e: Error) => {
                if (current) setVersionsError(e.message);
              });
          }
        } else if (startTab === 'preview' && r.supported && !r.result?.new_text) {
          void runPreview();
        }
      })
      .catch((e: Error) => {
        if (current) setError(e.message);
      });
    return () => {
      current = false;
    };
  }, [dispatch, id, runAnalyze, runPreview]);

  useEffect(() => {
    setMode(initialTab === 'preview' ? 'preview' : 'diff');
  }, [initialTab]);

  const item = meta?.item;
  const displayName =
    diffResult?.name ?? previewResult?.name ?? item?.name ?? t('文档对比与预览', 'Document Diff & Preview');
  const displayPath = diffResult?.path ?? previewResult?.path ?? item?.path ?? '';
  const displayExt = diffResult?.ext ?? previewResult?.ext ?? item?.ext ?? '';
  const displaySize = diffResult?.size ?? previewResult?.size ?? item?.size ?? 0;
  const displayModifier =
    diffResult?.modified_by ?? previewResult?.modified_by ?? item?.modified_by ?? '';

  useEffect(() => {
    if (displayPath) dispatch(setActiveDiffMeta({ id, path: displayPath }));
  }, [dispatch, id, displayPath]);

  async function copyShareLink() {
    const shareUrl = buildShareableUrl({
      view: activeView,
      finderPath: activeView === 'finder' ? displayPath : undefined,
      diffId: id,
      diffPath: displayPath || undefined,
      diffTab: mode,
    });
    try {
      await navigator.clipboard.writeText(shareUrl);
      setCopiedLink(true);
      dispatch(
        toast(t('已复制直达链接（含完整云盘路径）', 'Direct link copied (with full cloud path)')),
      );
      setTimeout(() => setCopiedLink(false), 1800);
    } catch {
      dispatch(
        toast(
          t(
            '复制失败，可直接复制浏览器地址栏链接',
            'Copy failed — copy the URL directly from your browser address bar',
          ),
        ),
      );
    }
  }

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
        sheetDiffs: undefined,
        structuralChanges: undefined,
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
          sheetDiffs: diffResult.sheet_diffs,
          structuralChanges: diffResult.structural_changes,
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
            sheetDiffs: undefined,
            structuralChanges: undefined,
            analyzedAt: previewResult.previewed_at,
            previousAnalyzedAt: null,
          }
        : null;

  const previewContent = previewResult?.content ?? diffResult?.new_text ?? diffResult?.excerpt;
  const previewSheets = previewResult?.sheets ?? diffResult?.sheets;
  const previewTruncated = previewResult?.truncated ?? false;

  const goConfigureSharePoint = () => {
    dispatch(openDiff(null));
    dispatch(openSettings('sources'));
  };

  function handleSelectVersion(targetId: string, baseId: string) {
    setCompareSiblingId(null);
    setSelectedTargetId(targetId);
    setSelectedBaseId(baseId);
    switchMode('diff');
    void runAnalyze({
      mode: 'sharepoint',
      target_version_id: targetId,
      base_version_id: baseId || undefined,
    });
  }

  function handleCompareSibling(siblingId: number) {
    setCompareSiblingId(siblingId);
    switchMode('diff');
    void runAnalyze({ compare_item_id: siblingId });
  }

  function handleRefresh() {
    if (compareSiblingId !== null) {
      void runAnalyze({ compare_item_id: compareSiblingId });
      return;
    }
    if (meta?.sharepoint_ready) {
      void runAnalyze({
        mode: 'sharepoint',
        target_version_id: selectedTargetId || undefined,
        base_version_id: selectedBaseId || undefined,
      });
      return;
    }
    if (mode === 'preview') {
      void runPreview();
    } else {
      void runAnalyze({ mode: 'local' });
    }
  }

  return (
    <div className="flex min-h-0 flex-1 flex-col">
      {/* Single unified 52px Studio Header */}
      <header className="flex shrink-0 items-center justify-between gap-3 border-b bg-muted/20 px-4 py-2.5 pr-11">
        <div className="min-w-0 flex-1">
          <div className="flex items-center gap-2">
            <FileText className="size-4 shrink-0 text-primary" />
            <DialogTitle className="truncate text-sm font-semibold">{displayName}</DialogTitle>
            {displayExt && (
              <Badge variant="outline" className="h-5 px-1.5 text-[10px] uppercase whitespace-nowrap">
                {displayExt}
              </Badge>
            )}
            {activeDiff?.leftVersionLabel && activeDiff.rightVersionLabel && (
              <Badge variant="info" className="h-5 px-2 font-mono text-[11px] whitespace-nowrap">
                {activeDiff.leftVersionLabel} → {activeDiff.rightVersionLabel}
              </Badge>
            )}
            {activeDiff &&
              activeDiff.addedLines === 0 &&
              activeDiff.removedLines === 0 &&
              (activeDiff.structuralChanges?.length ?? 0) > 0 && (
                <Badge variant="purple" className="h-5 px-2 text-[11px] whitespace-nowrap">
                  {tf(
                    '{n} 项非文本变更',
                    activeDiff.structuralChanges!.length === 1
                      ? '{n} non-text change'
                      : '{n} non-text changes',
                    { n: activeDiff.structuralChanges!.length },
                  )}
                </Badge>
              )}
            {activeDiff && (activeDiff.addedLines > 0 || activeDiff.removedLines > 0) && (
              <span className="flex items-center gap-1 font-mono text-xs tabular-nums whitespace-nowrap">
                <span className="text-emerald-600 dark:text-emerald-400">
                  +{activeDiff.addedLines}
                </span>
                <span className="text-red-600 dark:text-red-400">−{activeDiff.removedLines}</span>
              </span>
            )}
          </div>
          <DialogDescription className="mt-0.5 truncate text-[11px] text-muted-foreground">
            {displayPath
              ? `${displayPath} · ${formatBytes(displaySize)}${displayModifier ? ` · ${displayModifier}` : ''}`
              : t('文档对比与版本历史', 'Document diff & version history')}
          </DialogDescription>
        </div>

        {/* Mode toggle + minimal window actions */}
        <div className="flex shrink-0 items-center gap-2">
          {meta?.supported && (
            <div className="inline-flex rounded-lg border bg-background p-0.5">
              <Button
                size="xs"
                variant={mode === 'diff' ? 'default' : 'ghost'}
                className="h-7 shrink-0 px-2.5 text-xs whitespace-nowrap"
                onClick={() => switchMode('diff')}
              >
                <Columns2 className="size-3.5" />
                {t('对比', 'Diff')}
              </Button>
              <Button
                size="xs"
                variant={mode === 'preview' ? 'default' : 'ghost'}
                className="h-7 shrink-0 px-2.5 text-xs whitespace-nowrap"
                onClick={() => switchMode('preview')}
              >
                <Eye className="size-3.5" />
                {t('预览', 'Preview')}
              </Button>
            </div>
          )}
          <Button
            size="xs"
            variant="ghost"
            className="h-7 shrink-0 gap-1 px-2 text-xs text-muted-foreground"
            onClick={() => void copyShareLink()}
            title={t(
              '复制包含完整路径的直达链接，发给同事即可打开',
              'Copy direct link with full path to share with teammates',
            )}
          >
            {copiedLink ? (
              <Check className="size-3.5 text-emerald-600" />
            ) : (
              <Link2 className="size-3.5" />
            )}
            <span className="hidden sm:inline">
              {copiedLink ? t('已复制', 'Copied') : t('复制链接', 'Copy Link')}
            </span>
          </Button>
          {meta?.supported && (activeDiff || previewContent !== undefined) && (
            <Button
              size="xs"
              variant="ghost"
              className="h-7 w-7 shrink-0 p-0"
              disabled={busyMode !== null}
              onClick={handleRefresh}
              title={t('刷新当前对比', 'Refresh current diff')}
            >
              <RefreshCw className={cn('size-3.5', busyMode !== null && 'animate-spin')} />
            </Button>
          )}
          {meta?.supported && (
            <Button
              size="xs"
              variant="ghost"
              className="h-7 w-7 shrink-0 p-0"
              onClick={() => setShowRail((v) => !v)}
              title={
                showRail
                  ? t('隐藏右侧版本历史', 'Hide version history')
                  : t('展开右侧版本历史', 'Show version history')
              }
            >
              {showRail ? (
                <PanelRightClose className="size-4" />
              ) : (
                <PanelRightOpen className="size-4" />
              )}
            </Button>
          )}
          <Button
            size="xs"
            variant="ghost"
            className="h-7 w-7 shrink-0 p-0"
            onClick={onToggleExpand}
            title={expanded ? t('还原窗口大小', 'Restore size') : t('全屏', 'Fullscreen')}
          >
            {expanded ? <Minimize2 className="size-3.5" /> : <Maximize2 className="size-3.5" />}
          </Button>
        </div>
      </header>

      {/* Error banner (only when something actually fails) */}
      {error && (
        <div
          role="alert"
          className="flex shrink-0 flex-wrap items-center justify-between gap-2 border-b border-red-500/30 bg-red-500/10 px-4 py-2 text-xs text-red-700 dark:text-red-300"
        >
          <span>{error}</span>
          {meta?.sharepoint_ready && (
            <div className="flex items-center gap-2">
              <Button size="xs" variant="outline" className="h-6" onClick={goConfigureSharePoint}>
                {t('更新凭证', 'Update Credentials')}
              </Button>
              <Button
                size="xs"
                variant="ghost"
                className="h-6"
                disabled={busyMode !== null}
                onClick={() => void runAnalyze({ mode: 'local' })}
              >
                {t('改用本地读取', 'Read Locally Instead')}
              </Button>
            </div>
          )}
        </div>
      )}

      {/* Main 2-Pane Google-Docs-Style Body */}
      <div className="flex min-h-0 flex-1 overflow-hidden">
        {/* Left Canvas: Diff or Rich Preview */}
        <div className="flex min-h-0 min-w-0 flex-1 flex-col overflow-hidden">
          {!meta && !error ? (
            <div className="flex flex-1 items-center justify-center gap-2 text-sm text-muted-foreground">
              <LoaderCircle className="size-5 animate-spin" />
              {t('正在加载文档信息...', 'Loading document details...')}
            </div>
          ) : meta?.supported === false ? (
            <div className="flex flex-1 flex-col items-center justify-center gap-2 p-8 text-center text-sm text-muted-foreground">
              <p className="font-medium text-foreground">
                {meta.reason ||
                  t(
                    '此文件暂不支持正文预览与对比',
                    'Preview and diff are not supported for this file',
                  )}
              </p>
              <p className="text-xs">
                {tf(
                  '支持 Word (.docx)、Excel (.xlsx/.xlsm)、PPT (.pptx)、PDF、Markdown、CSV、JSON、YAML 及常见代码/文本（≤ {mb} MB）。',
                  'Supports Word (.docx), Excel (.xlsx/.xlsm), PowerPoint (.pptx), PDF, Markdown, CSV, JSON, YAML, and common code/text files (≤ {mb} MB).',
                  { mb: settings?.maxDiffFileSizeMb ?? 20 },
                )}
              </p>
            </div>
          ) : mode === 'diff' ? (
            busyMode === 'analyze' && !activeDiff ? (
              <div className="flex flex-1 flex-col items-center justify-center gap-2.5 text-sm text-muted-foreground">
                <LoaderCircle className="size-6 animate-spin text-primary" />
                <p>
                  {meta?.sharepoint_ready
                    ? t(
                        '正在从 SharePoint 内存拉取最近两个版本对比...',
                        'Fetching the latest two versions from SharePoint in memory...',
                      )
                    : t('正在按需读取文件内容...', 'Reading file content on demand...')}
                </p>
              </div>
            ) : activeDiff ? (
              activeDiff.sheetDiffs?.length && !preferTextDiff ? (
                <SpreadsheetDiffViewer
                  key={`${selectedBaseId}-${selectedTargetId}-${activeDiff.analyzedAt}`}
                  sheetDiffs={activeDiff.sheetDiffs}
                  leftVersionLabel={activeDiff.leftVersionLabel}
                  rightVersionLabel={activeDiff.rightVersionLabel}
                  onSwitchToText={() => setPreferTextDiff(true)}
                />
              ) : (
                <div className="flex min-h-0 flex-1 flex-col">
                  {activeDiff.sheetDiffs?.length ? (
                    <div className="flex shrink-0 items-center justify-between border-b bg-emerald-500/8 px-3 py-1 text-xs">
                      <span className="text-muted-foreground">
                        {t('当前为纯文本对照视图', 'Viewing plain-text diff')}
                      </span>
                      <Button
                        size="xs"
                        variant="ghost"
                        className="h-6 text-xs text-emerald-700 dark:text-emerald-300"
                        onClick={() => setPreferTextDiff(false)}
                      >
                        {t('切回 Excel 表格对照', 'Switch back to Spreadsheet Diff')}
                      </Button>
                    </div>
                  ) : null}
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
                    structuralChanges={activeDiff.structuralChanges}
                    analyzedAt={activeDiff.analyzedAt}
                    previousAnalyzedAt={activeDiff.previousAnalyzedAt}
                    onConfigureSharePoint={meta?.sharepoint_ready ? undefined : goConfigureSharePoint}
                  />
                </div>
              )
            ) : (
              <div className="flex flex-1 flex-col items-center justify-center gap-3 p-8 text-center">
                <Columns2 className="size-9 text-muted-foreground/50" />
                <div className="space-y-1">
                  <p className="text-sm font-medium">
                    {meta?.has_snapshot
                      ? t(
                          '点击按需读取并与本地基线对比',
                          'Read on demand and diff against local baseline',
                        )
                      : t('零自动下载保护生效中', 'Zero auto-download protection active')}
                  </p>
                  <p className="text-xs text-muted-foreground">
                    {t(
                      '配置 SharePoint 会话后可免下载自动直连云端历史版本，或点击下方按钮按需本地读取。',
                      'Configure a SharePoint session to compare cloud versions directly without downloading, or read locally on demand below.',
                    )}
                  </p>
                </div>
                <div className="flex flex-wrap items-center justify-center gap-2">
                  <Button size="sm" variant="outline" onClick={goConfigureSharePoint}>
                    <Cloud className="size-3.5" />
                    {t('配置 SharePoint', 'Configure SharePoint')}
                  </Button>
                  <Button
                    size="sm"
                    disabled={busyMode !== null}
                    onClick={() => void runAnalyze({ mode: 'local' })}
                  >
                    {t('按需读取并分析', 'Read & Analyze On Demand')}
                  </Button>
                </div>
              </div>
            )
          ) : busyMode !== null && previewContent === undefined ? (
            <div className="flex flex-1 items-center justify-center gap-2 text-sm text-muted-foreground">
              <LoaderCircle className="size-5 animate-spin" />
              {t('正在加载页面预览...', 'Loading preview...')}
            </div>
          ) : previewContent !== undefined ? (
            <div className="flex min-h-0 flex-1 flex-col p-3">
              <DocumentPreviewPane
                name={displayName}
                ext={displayExt}
                content={previewContent}
                sheets={previewSheets}
                truncated={previewTruncated}
              />
            </div>
          ) : (
            <div className="flex flex-1 flex-col items-center justify-center gap-3 p-8 text-center">
              <Eye className="size-9 text-muted-foreground/50" />
              <p className="text-sm font-medium">{t('按需加载页面预览', 'Load preview on demand')}</p>
              <Button size="sm" disabled={busyMode !== null} onClick={() => void runPreview()}>
                {t('按需读取并预览', 'Read & Preview On Demand')}
              </Button>
            </div>
          )}
        </div>

        {/* Right Rail: Google Docs-style Version History Timeline + Inline Summary */}
        {meta?.supported && showRail && (
          <VersionHistoryRail
            versions={versions}
            siblings={meta.siblings}
            selectedTargetId={selectedTargetId}
            selectedBaseId={selectedBaseId}
            compareSiblingId={compareSiblingId}
            loading={busyMode !== null}
            sharepointReady={Boolean(meta.sharepoint_ready)}
            error={versionsError}
            summary={diffResult?.summary}
            evictNote={diffResult?.evict_note ?? previewResult?.evict_note}
            onSelectVersion={handleSelectVersion}
            onCompareSibling={handleCompareSibling}
            onConfigureSharePoint={goConfigureSharePoint}
          />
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
              : 'h-[88dvh] w-[95vw] max-w-[1440px] rounded-xl',
          )}
        >
          <Content
            key={id}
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
