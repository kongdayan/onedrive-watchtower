import { useCallback, useEffect, useMemo, useState } from 'react';
import {
  ArrowUp,
  Check,
  Database,
  Eye,
  EyeOff,
  File,
  Folder,
  FolderOpen,
  HardDrive,
  LoaderCircle,
} from 'lucide-react';
import type { BrowsePathEntry, BrowsePathResponse } from '@watchtower/shared';
import { api } from '@/api/client';
import { cn } from '@/lib/utils';
import { useI18n } from '@/lib/i18n';
import { Button } from '@/components/ui/button';
import {
  Dialog,
  DialogContent,
  DialogDescription,
  DialogFooter,
  DialogHeader,
  DialogTitle,
} from '@/components/ui/dialog';

export interface PathPickerDialogProps {
  open: boolean;
  onOpenChange: (open: boolean) => void;
  mode: 'dir' | 'file';
  title: string;
  description?: string;
  initialPath?: string;
  exts?: string[];
  onSelect: (path: string) => void;
}

export function PathPickerDialog({
  open,
  onOpenChange,
  mode,
  title,
  description,
  initialPath,
  exts,
  onSelect,
}: PathPickerDialogProps) {
  const { t, tf } = useI18n();
  const [data, setData] = useState<BrowsePathResponse | null>(null);
  const [loading, setLoading] = useState(false);
  const [pickingNative, setPickingNative] = useState(false);
  const [error, setError] = useState('');
  const [selectedFile, setSelectedFile] = useState<string>('');
  const [showHidden, setShowHidden] = useState(false);

  const extsKey = exts?.join(',') ?? '';

  const loadDir = useCallback(
    async (targetPath?: string) => {
      setLoading(true);
      setError('');
      try {
        const res = await api.browsePath({
          path: targetPath,
          mode,
          exts: extsKey ? extsKey.split(',') : undefined,
        });
        setData(res);
        setSelectedFile('');
        // Automatically reveal hidden `.Dbfs.*.noindex` folders inside OneDrive group container
        if (/OneDriveStandaloneSuite|\/\.[^/]+/i.test(res.current)) {
          setShowHidden(true);
        }
      } catch (e) {
        setError(e instanceof Error ? e.message : '读取目录失败');
      } finally {
        setLoading(false);
      }
    },
    [mode, extsKey],
  );

  useEffect(() => {
    if (!open) return;
    setShowHidden(Boolean(initialPath && /OneDriveStandaloneSuite|\/\.[^/]+/i.test(initialPath)));
    void loadDir(initialPath || undefined);
  }, [open, initialPath, loadDir]);

  const visibleEntries = useMemo(() => {
    const entries = data?.entries ?? [];
    if (showHidden) return entries;
    return entries.filter((e) => !e.is_hidden);
  }, [data, showHidden]);

  const hiddenCount = useMemo(
    () => (data?.entries ?? []).filter((e) => e.is_hidden).length,
    [data],
  );

  async function openNativePicker() {
    setPickingNative(true);
    setError('');
    try {
      const res = await api.pickNativePath({
        mode,
        defaultPath: data?.current || initialPath || undefined,
        prompt: title,
      });
      if (res.path) {
        onSelect(res.path);
        onOpenChange(false);
      } else if (res.error) {
        setError(res.error);
      }
    } catch (e) {
      setError(e instanceof Error ? e.message : '调用系统选择器失败');
    } finally {
      setPickingNative(false);
    }
  }

  function handleEntryClick(entry: BrowsePathEntry) {
    if (entry.is_dir) {
      void loadDir(entry.path);
    } else if (mode === 'file') {
      setSelectedFile(entry.path);
    }
  }

  function handleConfirm() {
    if (mode === 'file') {
      if (!selectedFile) return;
      onSelect(selectedFile);
      onOpenChange(false);
    } else if (data?.current) {
      onSelect(data.current);
      onOpenChange(false);
    }
  }

  return (
    <Dialog open={open} onOpenChange={onOpenChange}>
      <DialogContent className="flex max-h-[85vh] w-[94vw] max-w-3xl flex-col gap-3 p-0 overflow-hidden">
        <DialogHeader className="border-b px-5 py-4">
          <DialogTitle className="flex items-center gap-2">
            <FolderOpen className="size-4 text-blue-500" />
            {title}
          </DialogTitle>
          <DialogDescription>
            {description ||
              (mode === 'dir'
                ? t(
                    '浏览本地目录并选择目标文件夹（仅读取目录名，不下载云端文件）',
                    'Browse local directories and select a folder (reads folder names only; never downloads cloud files)',
                  )
                : t(
                    '浏览并选择目标数据库文件（支持自动定位 OneDrive / SyncEngine 目录）',
                    'Browse and select a database file (auto-shortcuts to OneDrive / SyncEngine locations)',
                  ))}
          </DialogDescription>
        </DialogHeader>

        <div className="flex min-h-0 flex-1 flex-col sm:flex-row">
          {/* Quick Shortcuts Rail */}
          <aside className="flex shrink-0 flex-row gap-1 overflow-x-auto border-b bg-muted/30 p-2.5 sm:w-48 sm:flex-col sm:border-b-0 sm:border-r">
            <p className="hidden px-2 pb-1 text-[11px] font-medium text-muted-foreground sm:block">
              {t('快捷位置', 'Shortcuts')}
            </p>
            {(data?.shortcuts ?? []).map((s) => {
              const active = data?.current === s.path;
              return (
                <button
                  key={s.path}
                  type="button"
                  onClick={() => void loadDir(s.path)}
                  className={cn(
                    'flex shrink-0 items-center gap-2 rounded-md px-2.5 py-1.5 text-left text-xs transition-colors hover:bg-accent',
                    active && 'bg-card font-medium text-foreground shadow-xs',
                  )}
                >
                  <HardDrive className="size-3.5 shrink-0 text-muted-foreground" />
                  <span className="truncate">{s.label}</span>
                </button>
              );
            })}
            {data?.can_native_pick && (
              <div className="sm:mt-auto sm:pt-2 sm:border-t">
                <Button
                  type="button"
                  size="sm"
                  variant="outline"
                  className="h-8 w-full justify-start gap-1.5 text-xs"
                  disabled={pickingNative}
                  onClick={() => void openNativePicker()}
                >
                  {pickingNative ? (
                    <LoaderCircle className="size-3.5 animate-spin" />
                  ) : (
                    <FolderOpen className="size-3.5" />
                  )}
                  {t('系统资源管理器', 'System Picker')}
                </Button>
              </div>
            )}
          </aside>

          {/* Directory Browser Pane */}
          <div className="flex min-h-[300px] min-w-0 flex-1 flex-col">
            <div className="flex items-center gap-2 border-b bg-background px-3 py-2">
              <Button
                type="button"
                size="sm"
                variant="outline"
                className="h-8 shrink-0 px-2.5 text-xs"
                disabled={!data?.parent || loading}
                onClick={() => data?.parent && void loadDir(data.parent)}
              >
                <ArrowUp className="size-3.5" />
                {t('上一级', 'Up')}
              </Button>
              <div
                className="min-w-0 flex-1 truncate rounded-md border bg-muted/40 px-2.5 py-1 font-mono text-[11px] text-foreground"
                title={data?.current}
              >
                {data?.current || t('正在加载…', 'Loading…')}
              </div>
              {hiddenCount > 0 && (
                <Button
                  type="button"
                  size="sm"
                  variant="ghost"
                  className="h-8 shrink-0 px-2 text-xs text-muted-foreground"
                  onClick={() => setShowHidden((v) => !v)}
                  title={
                    showHidden
                      ? t('隐藏以 . 开头的目录', 'Hide dot-prefixed folders')
                      : t('显示隐藏目录（含 .Dbfs.*.noindex）', 'Show hidden folders (including .Dbfs.*.noindex)')
                  }
                >
                  {showHidden ? <EyeOff className="size-3.5" /> : <Eye className="size-3.5" />}
                  {showHidden ? t('隐藏', 'Hide') : tf('+{n} 隐藏', '+{n} hidden', { n: hiddenCount })}
                </Button>
              )}
            </div>

            {error && (
              <div className="border-b bg-red-500/10 px-4 py-2 text-xs text-red-600 dark:text-red-400">
                {error}
              </div>
            )}

            <div className="min-h-0 flex-1 overflow-y-auto p-2">
              {loading && !data ? (
                <div className="grid h-48 place-content-center text-xs text-muted-foreground">
                  <LoaderCircle className="mx-auto size-5 animate-spin" />
                </div>
              ) : visibleEntries.length === 0 ? (
                <div className="grid h-48 place-content-center text-center text-xs text-muted-foreground">
                  <p>
                    {mode === 'file'
                      ? t('当前目录下没有可选文件或子目录', 'No selectable files or subfolders here')
                      : t('当前目录下没有子文件夹', 'No subfolders here')}
                  </p>
                  {hiddenCount > 0 && !showHidden && (
                    <Button
                      type="button"
                      size="sm"
                      variant="link"
                      className="mt-1 h-auto text-xs"
                      onClick={() => setShowHidden(true)}
                    >
                      {tf('显示 {n} 个隐藏项', 'Show {n} hidden items', { n: hiddenCount })}
                    </Button>
                  )}
                </div>
              ) : (
                <div className="space-y-0.5">
                  {visibleEntries.map((entry) => {
                    const isSelected = !entry.is_dir && selectedFile === entry.path;
                    return (
                      <div
                        key={entry.path}
                        className={cn(
                          'group flex items-center gap-2 rounded-lg px-2.5 py-2 text-xs transition-colors hover:bg-muted',
                          isSelected && 'bg-blue-500/15 text-blue-700 dark:text-blue-300',
                        )}
                      >
                        <button
                          type="button"
                          className="flex min-w-0 flex-1 items-center gap-2 text-left"
                          onClick={() => handleEntryClick(entry)}
                          onDoubleClick={() => {
                            if (!entry.is_dir && mode === 'file') {
                              onSelect(entry.path);
                              onOpenChange(false);
                            }
                          }}
                        >
                          {entry.is_dir ? (
                            <Folder
                              className={cn(
                                'size-4 shrink-0 text-blue-500',
                                entry.is_hidden && 'opacity-65',
                              )}
                            />
                          ) : entry.name.endsWith('.db') ? (
                            <Database className="size-4 shrink-0 text-emerald-500" />
                          ) : (
                            <File className="size-4 shrink-0 text-muted-foreground" />
                          )}
                          <span
                            className={cn(
                              'truncate',
                              entry.is_hidden && 'text-muted-foreground',
                              isSelected && 'font-medium',
                            )}
                          >
                            {entry.name}
                          </span>
                        </button>
                        {entry.is_dir && mode === 'dir' && (
                          <Button
                            type="button"
                            size="sm"
                            variant="outline"
                            className="h-7 shrink-0 px-2 text-[11px] opacity-0 transition-opacity group-hover:opacity-100 focus:opacity-100"
                            onClick={() => {
                              onSelect(entry.path);
                              onOpenChange(false);
                            }}
                          >
                            {t('选此目录', 'Select')}
                          </Button>
                        )}
                        {isSelected && <Check className="size-3.5 shrink-0 text-blue-500" />}
                      </div>
                    );
                  })}
                </div>
              )}
            </div>
          </div>
        </div>

        <DialogFooter className="flex-row items-center justify-between gap-3 border-t bg-muted/20 px-5 py-3 sm:justify-between">
          <div className="min-w-0 flex-1 truncate font-mono text-[11px] text-muted-foreground">
            {mode === 'file'
              ? selectedFile || t('请点击选择一个文件', 'Click a file to select')
              : data?.current || ''}
          </div>
          <div className="flex shrink-0 items-center gap-2">
            <Button type="button" variant="outline" size="sm" onClick={() => onOpenChange(false)}>
              {t('取消', 'Cancel')}
            </Button>
            <Button
              type="button"
              size="sm"
              disabled={mode === 'file' ? !selectedFile : !data?.current}
              onClick={handleConfirm}
            >
              <Check className="size-3.5" />
              {mode === 'file' ? t('选择此文件', 'Select File') : t('选择当前目录', 'Select Folder')}
            </Button>
          </div>
        </DialogFooter>
      </DialogContent>
    </Dialog>
  );
}
