import { useMemo, useState } from 'react';
import {
  Cloud,
  FileDiff,
  GitCompareArrows,
  History,
  LoaderCircle,
  ScanText,
  Settings2,
} from 'lucide-react';
import type { CloudFileVersion, DiffStructuredSummary } from '@watchtower/shared';
import { type Locale, useI18n } from '@/lib/i18n';
import { cn, formatBytes } from '@/lib/utils';
import { Badge } from './ui/badge';
import { Button } from './ui/button';
import { Select, SelectContent, SelectItem, SelectTrigger, SelectValue } from './ui/select';

export interface SiblingFile {
  id: number;
  name: string;
  ext: string;
  size: number;
  modified_by: string;
  mtime: number;
}

export interface VersionHistoryRailProps {
  versions: CloudFileVersion[];
  siblings?: SiblingFile[];
  selectedTargetId: string;
  selectedBaseId: string;
  compareSiblingId: number | null;
  loading: boolean;
  sharepointReady: boolean;
  error?: string;
  summary?: DiffStructuredSummary | null;
  evictNote?: string;
  onSelectVersion: (targetId: string, baseId: string) => void;
  onCompareSibling: (siblingId: number) => void;
  onConfigureSharePoint: () => void;
}

function formatDayGroup(ts: number, locale: Locale): string {
  if (!ts) return locale === 'en' ? 'History' : '历史记录';
  const d = new Date(ts * 1000);
  const now = new Date();
  const startOfDay = (x: Date) => new Date(x.getFullYear(), x.getMonth(), x.getDate()).getTime();
  const diffDays = Math.round((startOfDay(now) - startOfDay(d)) / 86_400_000);
  if (diffDays === 0) return locale === 'en' ? 'Today' : '今天';
  if (diffDays === 1) return locale === 'en' ? 'Yesterday' : '昨天';
  if (locale === 'en') {
    return d.getFullYear() === now.getFullYear()
      ? d.toLocaleDateString('en-US', { month: 'short', day: 'numeric' })
      : d.toLocaleDateString('en-US', { year: 'numeric', month: 'short', day: 'numeric' });
  }
  const pad = (n: number) => String(n).padStart(2, '0');
  return d.getFullYear() === now.getFullYear()
    ? `${pad(d.getMonth() + 1)}月${pad(d.getDate())}日`
    : `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;
}

function formatClock(ts: number): string {
  if (!ts) return '';
  const d = new Date(ts * 1000);
  const pad = (n: number) => String(n).padStart(2, '0');
  return `${pad(d.getHours())}:${pad(d.getMinutes())}`;
}

function SummaryBlock({
  summary,
  evictNote,
}: {
  summary: DiffStructuredSummary;
  evictNote?: string;
}) {
  const { t } = useI18n();
  const hasRisk =
    summary.decisions_and_risks &&
    !/^未发现明确|^正文为空/.test(summary.decisions_and_risks.trim());
  return (
    <div className="mt-2.5 space-y-2 rounded-md border bg-background/90 p-2.5 text-[11px] leading-relaxed">
      <div className="flex items-center justify-between gap-1.5">
        <span className="flex items-center gap-1 font-medium text-foreground">
          <ScanText className="size-3 text-primary" />
          {t('改动结论', 'Change Summary')}
        </span>
        <span className="text-[10px] text-muted-foreground">
          {summary.mode === 'llm' ? `AI ${summary.model ?? ''}` : t('规则摘要', 'Rule Summary')}
        </span>
      </div>
      <p className="whitespace-pre-wrap break-words text-foreground/90">{summary.core_change}</p>
      {hasRisk && (
        <div className="rounded bg-amber-500/10 px-2 py-1 text-amber-800 dark:text-amber-300">
          <b>{t('决策 / 风险：', 'Decisions / Risks: ')}</b>
          {summary.decisions_and_risks}
        </div>
      )}
      {summary.impact_and_people && (
        <p className="break-words text-muted-foreground">{summary.impact_and_people}</p>
      )}
      {evictNote && (
        <p className="border-t pt-1.5 text-[10px] text-muted-foreground">{evictNote}</p>
      )}
    </div>
  );
}

export function VersionHistoryRail({
  versions,
  siblings = [],
  selectedTargetId,
  selectedBaseId,
  compareSiblingId,
  loading,
  sharepointReady,
  error,
  summary,
  evictNote,
  onSelectVersion,
  onCompareSibling,
  onConfigureSharePoint,
}: VersionHistoryRailProps) {
  const { locale, t, tf } = useI18n();
  const [customCompare, setCustomCompare] = useState(false);
  const [showSiblings, setShowSiblings] = useState(false);

  const grouped = useMemo(() => {
    const groups: Array<{ label: string; items: Array<{ v: CloudFileVersion; idx: number }> }> = [];
    versions.forEach((v, idx) => {
      const label = formatDayGroup(v.created_at, locale);
      const last = groups[groups.length - 1];
      if (last && last.label === label) {
        last.items.push({ v, idx });
      } else {
        groups.push({ label, items: [{ v, idx }] });
      }
    });
    return groups;
  }, [versions, locale]);

  return (
    <aside className="flex w-72 shrink-0 flex-col border-l bg-muted/15 xl:w-80">
      {/* Rail Header */}
      <div className="flex shrink-0 items-center justify-between border-b px-3.5 py-2.5">
        <div className="flex items-center gap-1.5 text-xs font-semibold">
          <History className="size-3.5 text-primary" />
          <span>{t('版本历史', 'Version History')}</span>
          {versions.length > 0 && (
            <Badge variant="secondary" className="h-4 px-1.5 text-[10px] tabular-nums">
              {versions.length}
            </Badge>
          )}
        </div>
        {loading && <LoaderCircle className="size-3.5 animate-spin text-muted-foreground" />}
      </div>

      {/* Rail Body */}
      <div className="min-h-0 flex-1 overflow-y-auto px-2.5 py-2.5">
        {error && (
          <div className="mb-2.5 space-y-2 rounded-lg border border-red-500/30 bg-red-500/10 p-2.5 text-xs text-red-700 dark:text-red-300">
            <p>{error}</p>
            <Button size="xs" variant="outline" className="h-6" onClick={onConfigureSharePoint}>
              {t('更新凭证', 'Update Credentials')}
            </Button>
          </div>
        )}

        {versions.length > 0 ? (
          <div className="space-y-4">
            {grouped.map((group) => (
              <div key={group.label} className="space-y-1">
                <div className="px-2 text-[11px] font-medium text-muted-foreground">
                  {group.label}
                </div>
                <div className="space-y-1">
                  {group.items.map(({ v, idx }) => {
                    const isSelected = compareSiblingId === null && v.id === selectedTargetId;
                    const isBase = compareSiblingId === null && v.id === selectedBaseId;
                    const prevVersion = versions[idx + 1];
                    const activeBaseVersion = selectedBaseId
                      ? versions.find((x) => x.id === selectedBaseId)
                      : undefined;
                    return (
                      <div
                        key={v.id}
                        className={cn(
                          'rounded-lg border transition-colors',
                          isSelected
                            ? 'border-primary/40 bg-primary/8 shadow-2xs'
                            : isBase
                              ? 'border-dashed border-sky-500/40 bg-sky-500/5'
                              : 'border-transparent hover:bg-muted/60',
                        )}
                      >
                        <button
                          type="button"
                          disabled={loading}
                          onClick={() => {
                            setCustomCompare(false);
                            onSelectVersion(v.id, prevVersion?.id ?? '');
                          }}
                          className="flex w-full items-start gap-2.5 px-2.5 py-2 text-left disabled:opacity-60 cursor-pointer"
                        >
                          <span
                            className={cn(
                              'mt-1.5 size-2 shrink-0 rounded-full',
                              isSelected
                                ? 'bg-primary ring-2 ring-primary/25'
                                : isBase
                                  ? 'bg-sky-500'
                                  : 'border border-muted-foreground/50 bg-background',
                            )}
                          />
                          <div className="min-w-0 flex-1">
                            <div className="flex items-center justify-between gap-1.5">
                              <span className="flex items-center gap-1.5 text-xs font-medium">
                                <span className="font-mono">v{v.version_label}</span>
                                {v.is_current && (
                                  <Badge
                                    variant="info"
                                    className="h-4 px-1 text-[10px] font-normal"
                                  >
                                    {t('当前', 'Current')}
                                  </Badge>
                                )}
                                {isBase && !isSelected && (
                                  <span className="text-[10px] font-normal text-sky-600 dark:text-sky-400">
                                    {t('对比基准', 'Baseline')}
                                  </span>
                                )}
                              </span>
                              <span className="font-mono text-[11px] tabular-nums text-muted-foreground">
                                {formatClock(v.created_at)}
                              </span>
                            </div>
                            <div className="mt-0.5 flex items-center justify-between gap-2 text-[11px] text-muted-foreground">
                              <span className="truncate">
                                {v.modified_by || t('未知修改人', 'Unknown author')}
                              </span>
                              {v.size > 0 && (
                                <span className="shrink-0 tabular-nums">
                                  {formatBytes(v.size)}
                                </span>
                              )}
                            </div>
                            {isSelected && (
                              <div className="mt-1 text-[10px] text-primary/80">
                                {activeBaseVersion
                                  ? tf('对比 v{from} → v{to}', 'Diff v{from} → v{to}', {
                                      from: activeBaseVersion.version_label,
                                      to: v.version_label,
                                    })
                                  : t(
                                      '云端仅此 1 个版本（无更早历史）',
                                      'Only 1 cloud version (no earlier history)',
                                    )}
                              </div>
                            )}
                          </div>
                        </button>
                        {isSelected && summary && (
                          <div className="px-2.5 pb-2.5">
                            <SummaryBlock summary={summary} evictNote={evictNote} />
                          </div>
                        )}
                      </div>
                    );
                  })}
                </div>
              </div>
            ))}

            {/* When cloud only has v1.0 (e.g. saved as V2.pptx), highlight same-folder siblings for instant V1 vs V2 diff */}
            {siblings.length > 0 && (versions.length <= 1 || compareSiblingId !== null || showSiblings) && (
              <div className="space-y-1.5 border-t pt-3">
                <div className="flex items-center justify-between px-1.5">
                  <span className="flex items-center gap-1 text-[11px] font-medium text-foreground">
                    <FileDiff className="size-3.5 text-primary" />
                    {t('与同目录其他文件对比', 'Compare with another file')}
                  </span>
                  {versions.length > 1 && compareSiblingId === null && (
                    <button
                      type="button"
                      className="text-[10px] text-muted-foreground hover:text-foreground cursor-pointer"
                      onClick={() => setShowSiblings(false)}
                    >
                      {t('收起', 'Collapse')}
                    </button>
                  )}
                </div>
                <p className="px-1.5 text-[10px] text-muted-foreground">
                  {t(
                    '适用于另存为 V1 / V2 或归档副本的跨文件左右对比：',
                    'Side-by-side diff for V1 / V2 copies or archived files in the same folder:',
                  )}
                </p>
                <div className="space-y-1">
                  {siblings.slice(0, 8).map((s) => {
                    const active = compareSiblingId === s.id;
                    return (
                      <div
                        key={s.id}
                        className={cn(
                          'rounded-lg border transition-colors',
                          active
                            ? 'border-primary/40 bg-primary/8 shadow-2xs'
                            : 'border-transparent hover:bg-muted/60',
                        )}
                      >
                        <button
                          type="button"
                          disabled={loading}
                          onClick={() => onCompareSibling(s.id)}
                          className="flex w-full items-start gap-2 px-2.5 py-1.5 text-left disabled:opacity-60 cursor-pointer"
                        >
                          <div className="min-w-0 flex-1">
                            <div className="truncate text-xs font-medium" title={s.name}>
                              {s.name}
                            </div>
                            <div className="mt-0.5 flex items-center justify-between gap-2 text-[10px] text-muted-foreground">
                              <span className="truncate">{s.modified_by || s.ext.toUpperCase()}</span>
                              <span className="shrink-0 tabular-nums">{formatBytes(s.size)}</span>
                            </div>
                          </div>
                        </button>
                        {active && summary && (
                          <div className="px-2.5 pb-2.5">
                            <SummaryBlock summary={summary} evictNote={evictNote} />
                          </div>
                        )}
                      </div>
                    );
                  })}
                </div>
              </div>
            )}
          </div>
        ) : (
          <div className="space-y-3 px-1 py-2">
            {summary && <SummaryBlock summary={summary} evictNote={evictNote} />}
            {!sharepointReady && (
              <div className="space-y-2 rounded-lg border border-dashed bg-background/70 p-3 text-xs text-muted-foreground">
                <div className="flex items-center gap-1.5 font-medium text-foreground">
                  <Cloud className="size-3.5 text-sky-500" />
                  {t('开启云端时间轴', 'Enable Cloud Timeline')}
                </div>
                <p className="leading-relaxed">
                  {t(
                    '配置 SharePoint 登录会话后，此处将像 Google Docs 一样列出该文件的全部历史版本，点击任意时间点即可直出左右改动对比。',
                    'Configure a SharePoint session to list all cloud versions here like Google Docs — click any point in time for an instant side-by-side diff.',
                  )}
                </p>
                <Button
                  size="xs"
                  variant="outline"
                  className="h-7 w-full"
                  onClick={onConfigureSharePoint}
                >
                  <Settings2 className="size-3.5" />
                  {t('前往配置 SharePoint', 'Configure SharePoint')}
                </Button>
              </div>
            )}
          </div>
        )}
      </div>

      {/* Subtle footer for custom non-adjacent comparison or cross-file diff */}
      {(versions.length > 2 || (siblings.length > 0 && versions.length > 1 && !showSiblings)) && (
        <div className="shrink-0 space-y-1 border-t bg-background/60 p-2.5">
          {siblings.length > 0 && versions.length > 1 && !showSiblings && (
            <Button
              size="xs"
              variant="ghost"
              className="h-7 w-full justify-start text-xs text-muted-foreground"
              onClick={() => setShowSiblings(true)}
            >
              <FileDiff className="size-3.5" />
              {tf('与同目录其他文件对比 ({n})', 'Compare with another file ({n})', {
                n: siblings.length,
              })}
            </Button>
          )}
          {versions.length > 2 && (!customCompare ? (
            <Button
              size="xs"
              variant="ghost"
              className="h-7 w-full justify-start text-xs text-muted-foreground"
              onClick={() => setCustomCompare(true)}
            >
              <GitCompareArrows className="size-3.5" />
              {t('自定义跨版本对比...', 'Custom version compare...')}
            </Button>
          ) : (
            <div className="space-y-2 text-xs">
              <div className="flex items-center justify-between">
                <span className="font-medium">{t('跨版本对比', 'Custom Version Compare')}</span>
                <button
                  type="button"
                  className="text-[11px] text-muted-foreground hover:text-foreground cursor-pointer"
                  onClick={() => setCustomCompare(false)}
                >
                  {t('收起', 'Collapse')}
                </button>
              </div>
              <div className="space-y-1.5">
                <Select
                  value={selectedBaseId}
                  disabled={loading}
                  onValueChange={(base) => {
                    if (base && selectedTargetId && base !== selectedTargetId) {
                      onSelectVersion(selectedTargetId, base);
                    }
                  }}
                >
                  <SelectTrigger className="h-7 text-xs">
                    <SelectValue placeholder={t('左侧基准版本', 'Left baseline version')} />
                  </SelectTrigger>
                  <SelectContent>
                    {versions.map((v) => (
                      <SelectItem key={`cb-${v.id}`} value={v.id}>
                        {tf('旧：v{ver} · {author}', 'Old: v{ver} · {author}', {
                          ver: v.version_label,
                          author: v.modified_by || t('未知', 'Unknown'),
                        })}
                      </SelectItem>
                    ))}
                  </SelectContent>
                </Select>
                <Select
                  value={selectedTargetId}
                  disabled={loading}
                  onValueChange={(target) => {
                    if (selectedBaseId && target && selectedBaseId !== target) {
                      onSelectVersion(target, selectedBaseId);
                    }
                  }}
                >
                  <SelectTrigger className="h-7 text-xs">
                    <SelectValue placeholder={t('右侧目标版本', 'Right target version')} />
                  </SelectTrigger>
                  <SelectContent>
                    {versions.map((v) => (
                      <SelectItem key={`ct-${v.id}`} value={v.id}>
                        {tf('新：v{ver}{current} · {author}', 'New: v{ver}{current} · {author}', {
                          ver: v.version_label,
                          current: v.is_current ? t(' (当前)', ' (Current)') : '',
                          author: v.modified_by || t('未知', 'Unknown'),
                        })}
                      </SelectItem>
                    ))}
                  </SelectContent>
                </Select>
              </div>
            </div>
          ))}
        </div>
      )}
    </aside>
  );
}
