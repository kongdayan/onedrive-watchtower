import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import {
  Activity,
  AlertTriangle,
  Grid2X2,
  Zap,
  NotebookText,
  FolderTree,
  Globe,
  Keyboard,
  Star,
  Settings2,
  PanelLeft,
  Search,
  RadioTower,
  Database,
  Video,
  X,
} from 'lucide-react';
import type { TeamsMeetingRecord } from '@watchtower/shared';
import { api } from './api/client';
import { useAppDispatch, useAppSelector } from './store/hooks';
import { connect } from './store/live';
import {
  dismissSharePointBanner,
  openDiff,
  openSettings,
  openWatch,
  setActiveView,
  setSearchOpen,
  setSettingsSection,
  toast,
  type SettingsSection,
  type View,
} from './store/appSlice';
import { jumpToPath, openDrive, openTagDrive, smartSearch } from './store/finderSlice';
import { openTeamsMeeting } from './store/teamsSlice';
import { setFilters } from './store/updatesSlice';
import { setTagFilter } from './store/watchlistSlice';
import { groupScopesByDrive } from './lib/drives';
import { collectTagSuggestions, getTagDotColor } from './lib/tags';
import { buildAppUrl, parseAppUrl } from './lib/urlState';
import { formatSharePointStatusMessage, useI18n } from './lib/i18n';
import { cn, formatBytes, formatCount, formatTimeShort } from './lib/utils';
import { Button } from './components/ui/button';
import { Badge } from './components/ui/badge';
import { Card } from './components/ui/card';
import { Separator } from './components/ui/separator';
import { Notifications, NotificationOverlay } from './components/NotificationOverlay';
import { DocDiffSheet } from './components/DocDiffSheet';
import { GlobalSearchDialog } from './components/GlobalSearchDialog';
import { KeyboardShortcutsDialog } from './components/KeyboardShortcutsDialog';
import { TeamsTranscriptDialog } from './components/TeamsTranscriptDialog';
import { TeamsTagDialog } from './components/TeamsTagDialog';
import { WatchDialog } from './components/WatchDialog';
import { TagPulseView } from './views/TagPulseView';
import { TeamMatrixView } from './views/TeamMatrixView';
import { LiveUpdatesView } from './views/LiveUpdatesView';
import { TagDigestView } from './views/TagDigestView';
import { VirtualFinderView } from './views/VirtualFinderView';
import { TeamsMeetingsView } from './views/TeamsMeetingsView';
import { WatchlistView } from './views/WatchlistView';
import { SettingsView } from './views/SettingsView';
const pages = {
  pulse: ['业务脉搏', 'Tag Pulse', Activity, TagPulseView],
  matrix: ['团队热力矩阵', 'Team Matrix', Grid2X2, TeamMatrixView],
  updates: ['实时更新流', 'Live Feed', Zap, LiveUpdatesView],
  digest: ['周报 / 简报', 'Digest', NotebookText, TagDigestView],
  finder: ['OneDrive 云盘', 'Drive Explorer', FolderTree, VirtualFinderView],
  teams: ['Teams 会议', 'Teams Meetings', Video, TeamsMeetingsView],
  watchlist: ['已关注列表', 'Watchlist', Star, WatchlistView],
  settings: ['数据源与配置', 'Settings', Settings2, SettingsView],
} as const;

const GO_CHORDS: Record<string, View> = {
  p: 'pulse',
  m: 'matrix',
  u: 'updates',
  d: 'digest',
  f: 'finder',
  t: 'teams',
  w: 'watchlist',
  s: 'settings',
};

const SETTINGS_TITLES: Record<SettingsSection, [string, string]> = {
  sources: ['设置 · 数据源（OneDrive / SharePoint）', 'Settings · Sources (OneDrive / SharePoint)'],
  teams: ['设置 · Teams 会议', 'Settings · Teams Meetings'],
  automation: ['设置 · 推送与自动化', 'Settings · Automation & Webhooks'],
  general: ['设置 · 系统常规', 'Settings · General'],
};

const EMPTY_TEAMS: TeamsMeetingRecord[] = [];

function isEditableTarget(target: EventTarget | null): boolean {
  if (!(target instanceof HTMLElement)) return false;
  if (target.isContentEditable) return true;
  const tag = target.tagName;
  return tag === 'INPUT' || tag === 'TEXTAREA' || tag === 'SELECT';
}
export function App() {
  const d = useAppDispatch();
  const { locale, isEn, t, tf, toggleLocale } = useI18n();
  const [collapsed, set] = useState(
    () => typeof window !== 'undefined' && window.innerWidth > 0 && window.innerWidth < 1024,
  );
  useEffect(() => {
    if (typeof window === 'undefined' || typeof window.matchMedia !== 'function') return;
    const mq = window.matchMedia('(max-width: 1023px)');
    const onChange = (e: MediaQueryListEvent) => set(e.matches);
    mq.addEventListener('change', onChange);
    return () => mq.removeEventListener('change', onChange);
  }, []);
  const {
    activeView,
    settingsSection,
    scopes,
    watcher,
    sseConnected,
    perf,
    unreadWatched,
    sharepointStatus,
    spBannerDismissedKey,
    searchOpen,
    activeDiffItemId,
    activeDiffItemPath,
    activeDiffTab,
  } = useAppSelector((s) => s.app);
  const {
    selectedItem: finderSelectedItem,
    activeScopeKey: finderScopeKey,
    activeTag: finderActiveTag,
    smartMode: finderSmartMode,
  } = useAppSelector((s) => s.finder);
  const {
    watchedOnly: updatesWatchedOnly,
    tag: updatesTag,
    modifiedBy: updatesModifiedBy,
    action: updatesAction,
  } = useAppSelector((s) => s.updates);
  const activeMeetingId = useAppSelector((s) => s.teams.activeMeetingId);
  const teamsItems = useAppSelector((s) => s.teams.data?.items ?? EMPTY_TEAMS);
  const watches = useAppSelector((s) => s.watchlist.items);
  const count = watches.length;
  const sidebarTags = useMemo(
    () =>
      collectTagSuggestions([
        ...watches,
        ...teamsItems.map((m) => ({ tags: m.tags ?? [] })),
      ]),
    [watches, teamsItems],
  );
  const drives = useMemo(() => groupScopesByDrive(scopes), [scopes]);
  const teamsCount = useAppSelector((s) => s.teams.data?.total ?? 0);
  const [baseZh, baseEn, , Page] = pages[activeView];
  const baseTitle = isEn ? baseEn : baseZh;
  const title =
    activeView === 'finder' && finderActiveTag
      ? tf('标签盘 · {tag}', 'Tag Drive · {tag}', { tag: finderActiveTag })
      : activeView === 'settings'
        ? t(SETTINGS_TITLES[settingsSection][0], SETTINGS_TITLES[settingsSection][1])
        : baseTitle;
  const files = scopes.reduce((n, x) => n + x.total_files, 0);
  const bytes = scopes.reduce((n, x) => n + x.total_size, 0);
  const cloud = scopes.reduce((n, x) => n + x.cloud_only_files, 0);
  const online = sseConnected && watcher?.online;
  const spAlertState =
    sharepointStatus?.state === 'expired' || sharepointStatus?.state === 'expiring_soon'
      ? sharepointStatus.state
      : null;
  const spDismissKey = sharepointStatus
    ? `${sharepointStatus.state}:${sharepointStatus.expires_at ?? 0}`
    : '';
  const showSpBanner = Boolean(spAlertState && spBannerDismissedKey !== spDismissKey);
  const [urlHydrated, setUrlHydrated] = useState(false);
  const [shortcutsOpen, setShortcutsOpen] = useState(false);
  const [goPending, setGoPending] = useState(false);
  const goTimerRef = useRef<number | undefined>(undefined);
  const hydrateSeq = useRef(0);

  const navigateView = useCallback(
    (next: View) => {
      d(openDiff(null));
      d(openTeamsMeeting(null));
      d(openWatch(null));
      d(setSearchOpen(false));
      if (next === 'finder' && finderActiveTag && drives[0]) {
        d(
          openDrive({
            source_id: drives[0].source_id,
            label: drives[0].label,
            fallbackScope: drives[0].hasExplicitSource ? undefined : drives[0].scopes[0],
          }),
        );
      }
      d(setActiveView(next));
    },
    [d, finderActiveTag, drives],
  );

  const navigateTagDrive = useCallback(
    (tag: string) => {
      d(openDiff(null));
      d(openTeamsMeeting(null));
      d(openWatch(null));
      d(setSearchOpen(false));
      void d(openTagDrive(tag));
    },
    [d],
  );

  const hydrateFromLocation = useCallback(async () => {
    if (typeof window === 'undefined') {
      setUrlHydrated(true);
      return;
    }
    const seq = ++hydrateSeq.current;
    const parsed = parseAppUrl(window.location);

    if (parsed.view) {
      d(setActiveView(parsed.view));
    }
    if (parsed.settingsSection) {
      d(setSettingsSection(parsed.settingsSection));
    }
    if (Object.keys(parsed.updatesFilters).length > 0) {
      d(setFilters(parsed.updatesFilters));
    }

    const pending: Promise<unknown>[] = [];

    if (parsed.smartMode) {
      d(setActiveView('finder'));
      pending.push(d(smartSearch({ mode: parsed.smartMode })));
    } else if (parsed.finderTag) {
      pending.push(d(openTagDrive(parsed.finderTag)));
    } else if (parsed.path) {
      pending.push(
        d(jumpToPath(parsed.path)).catch(() => {
          /* Handled cleanly via toast; keep page rendering smoothly. */
        }),
      );
    }

    if (parsed.diff) {
      if (/^\d+$/.test(parsed.diff)) {
        d(openDiff({ id: Number(parsed.diff), tab: parsed.diffTab }));
      } else {
        pending.push(
          api
            .itemByPath(parsed.diff)
            .then((detail) => {
              if (seq !== hydrateSeq.current) return;
              d(
                openDiff({
                  id: detail.item.id,
                  tab: parsed.diffTab,
                  path: detail.item.path ?? parsed.diff,
                }),
              );
            })
            .catch(() => {
              if (seq === hydrateSeq.current) {
                d(toast(`未在当前云盘索引中找到对比文件：${parsed.diff}`));
              }
            }),
        );
      }
    }

    if (parsed.meetingId) {
      d(openTeamsMeeting(parsed.meetingId));
    }

    await Promise.allSettled(pending);
    if (seq === hydrateSeq.current) setUrlHydrated(true);
  }, [d]);

  useEffect(connect, []);

  useEffect(() => {
    void hydrateFromLocation();
    if (typeof window === 'undefined') return;
    const onPopState = () => {
      setUrlHydrated(false);
      void hydrateFromLocation();
    };
    window.addEventListener('popstate', onPopState);
    return () => window.removeEventListener('popstate', onPopState);
  }, [hydrateFromLocation]);

  const activeScope = scopes.find((s) => s.scope_key === finderScopeKey);
  const finderUrlPath =
    finderSelectedItem?.path ?? (!finderActiveTag && activeScope ? '/' + activeScope.display_name : '');

  // Passively reflect current view, OneDrive path, Tag drive, diff file path, and Teams meeting into browser URL
  useEffect(() => {
    if (!urlHydrated || typeof window === 'undefined') return;
    const nextUrl = buildAppUrl({
      view: activeView,
      settingsSection,
      finderPath: finderUrlPath,
      finderTag: finderActiveTag,
      smartMode: finderSmartMode,
      diffId: activeDiffItemId,
      diffPath: activeDiffItemPath,
      diffTab: activeDiffTab,
      meetingId: activeMeetingId,
      updatesFilters: {
        watchedOnly: updatesWatchedOnly,
        tag: updatesTag,
        modifiedBy: updatesModifiedBy,
        action: updatesAction,
      },
    });
    const currentUrl = window.location.pathname + window.location.search;
    if (currentUrl !== nextUrl) {
      try {
        window.history.replaceState(null, '', nextUrl);
      } catch {
        /* Ignore history restrictions in embedded/sandboxed frames. */
      }
    }
  }, [
    urlHydrated,
    activeView,
    settingsSection,
    finderUrlPath,
    finderActiveTag,
    finderSmartMode,
    activeDiffItemId,
    activeDiffItemPath,
    activeDiffTab,
    activeMeetingId,
    updatesWatchedOnly,
    updatesTag,
    updatesModifiedBy,
    updatesAction,
  ]);
  function openSearch() {
    d(setSearchOpen(true));
  }
  useEffect(() => {
    function clearGoChord() {
      setGoPending(false);
      if (goTimerRef.current !== undefined) {
        window.clearTimeout(goTimerRef.current);
        goTimerRef.current = undefined;
      }
    }
    function key(e: KeyboardEvent) {
      if ((e.metaKey || e.ctrlKey) && e.key.toLowerCase() === 'k') {
        e.preventDefault();
        clearGoChord();
        setShortcutsOpen(false);
        d(setSearchOpen(!searchOpen));
        return;
      }
      if (e.metaKey || e.ctrlKey || e.altKey) return;
      if (isEditableTarget(e.target)) return;

      const lower = e.key.toLowerCase();
      if (goPending) {
        clearGoChord();
        const target = GO_CHORDS[lower];
        if (target) {
          e.preventDefault();
          navigateView(target);
        }
        return;
      }

      if (document.querySelector('[role="dialog"]')) return;

      if (e.key === '/') {
        e.preventDefault();
        d(setSearchOpen(true));
      } else if (e.key === '?' || (e.shiftKey && lower === '/')) {
        e.preventDefault();
        setShortcutsOpen((v) => !v);
      } else if (e.key === '[') {
        e.preventDefault();
        set((v) => !v);
      } else if (lower === 'g' && !e.shiftKey) {
        e.preventDefault();
        setGoPending(true);
        goTimerRef.current = window.setTimeout(() => {
          setGoPending(false);
          goTimerRef.current = undefined;
        }, 1200);
      }
    }
    window.addEventListener('keydown', key);
    return () => {
      window.removeEventListener('keydown', key);
      if (goTimerRef.current !== undefined) window.clearTimeout(goTimerRef.current);
    };
  }, [d, searchOpen, goPending, navigateView]);
  return (
    <div className="fixed inset-0 flex overflow-hidden bg-background text-[13px] tabular-nums">
      <a
        href="#main-content"
        className="sr-only focus:not-sr-only focus:fixed focus:left-3 focus:top-3 focus:z-[70] focus:rounded-md focus:bg-primary focus:px-3 focus:py-1.5 focus:text-xs focus:font-medium focus:text-primary-foreground"
      >
        {t('跳至正文内容', 'Skip to main content')}
      </a>
      <aside
        aria-label={t('主导航栏', 'Primary sidebar')}
        className={cn(
          'flex h-full min-h-0 shrink-0 flex-col border-r bg-muted/50 px-2 py-2.5 transition-[width] duration-150',
          collapsed ? 'w-14' : 'w-52',
        )}
      >
        <div
          className={cn(
            'mb-3 flex h-9 shrink-0 items-center gap-2 px-1.5 text-base font-semibold tracking-tight',
            collapsed && 'justify-center px-0',
          )}
        >
          <span className="grid size-8 shrink-0 place-content-center rounded-lg bg-primary text-primary-foreground">
            <RadioTower size={18} />
          </span>
          {!collapsed && 'Watchtower'}
        </div>
        <nav aria-label={t('主功能导航', 'Main navigation')} className="min-h-0 flex-1 space-y-0.5 overflow-y-auto px-0.5 py-0.5">
          {(Object.keys(pages) as View[]).map((k) => {
            const [nameZh, nameEn, Icon] = pages[k];
            const name = isEn ? nameEn : nameZh;
            const isActive = activeView === k && !(k === 'finder' && finderActiveTag);
            return (
              <div key={k}>
                {k === 'finder' && <Separator className="my-2.5" />}
                {k === 'settings' && sidebarTags.length > 0 && (
                  <>
                    <Separator className="my-2.5" />
                    {!collapsed && (
                      <p className="mx-2 mb-1.5 mt-0.5 text-[11px] font-medium text-muted-foreground">
                        {t('标签盘', 'Tag Drives')}
                      </p>
                    )}
                    <div className="space-y-0.5">
                      {sidebarTags.slice(0, 6).map(({ tag, count: tagCount }) => {
                        const tagActive = activeView === 'finder' && finderActiveTag === tag;
                        return (
                          <button
                            key={tag}
                            type="button"
                            title={
                              collapsed
                                ? tf('标签盘：{tag}', 'Tag Drive: {tag}', { tag })
                                : tf(
                                    '查看「{tag}」下的关注文件夹与关联会议',
                                    'View watched folders and meetings under "{tag}"',
                                    { tag },
                                  )
                            }
                            aria-current={tagActive ? 'page' : undefined}
                            onClick={() => navigateTagDrive(tag)}
                            className={cn(
                              'flex w-full items-center gap-2.5 rounded-lg border border-transparent px-2.5 py-1.5 text-left text-[13px] font-medium text-muted-foreground transition-colors hover:bg-accent hover:text-foreground focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-inset focus-visible:ring-ring/60',
                              collapsed && 'justify-center px-0',
                              tagActive && 'border-border bg-card text-foreground shadow-xs',
                            )}
                          >
                            <span
                              className={cn('size-2.5 shrink-0 rounded-full', getTagDotColor(tag))}
                            />
                            {!collapsed && (
                              <>
                                <span className="min-w-0 flex-1 truncate">{tag}</span>
                                {tagCount != null && (
                                  <span className="text-[11px] text-muted-foreground">
                                    {tagCount}
                                  </span>
                                )}
                              </>
                            )}
                          </button>
                        );
                      })}
                      {!collapsed && sidebarTags.length > 6 && (
                        <button
                          type="button"
                          onClick={() => {
                            d(setTagFilter(''));
                            navigateView('watchlist');
                          }}
                          className="w-full rounded-lg px-2.5 py-1 text-left text-[11px] text-muted-foreground hover:bg-accent hover:text-foreground"
                        >
                          {tf('查看全部 {n} 个标签…', 'View all {n} tags…', {
                            n: sidebarTags.length,
                          })}
                        </button>
                      )}
                    </div>
                  </>
                )}
                {k === 'settings' && <Separator className="my-2.5" />}
                {!collapsed && (k === 'pulse' || k === 'finder') && (
                  <p className="mx-2 mb-1.5 mt-0.5 text-[11px] font-medium text-muted-foreground">
                    {k === 'pulse' ? t('业务洞察', 'Intelligence') : t('云盘与会议', 'Drives & Meetings')}
                  </p>
                )}
                <button
                  type="button"
                  title={collapsed ? name : undefined}
                  aria-current={isActive ? 'page' : undefined}
                  onClick={() => navigateView(k)}
                  className={cn(
                    'flex w-full items-center gap-2.5 rounded-lg border border-transparent px-2.5 py-2 text-left text-[13px] font-medium text-muted-foreground transition-colors hover:bg-accent hover:text-foreground focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-inset focus-visible:ring-ring/60',
                    collapsed && 'justify-center px-0',
                    isActive && 'border-border bg-card text-foreground shadow-xs',
                  )}
                >
                  <Icon className={cn('size-4 shrink-0', isActive && 'text-blue-500')} />
                  {!collapsed && (
                    <>
                      <div className="min-w-0 flex-1 leading-tight">
                        <span className="block truncate">{name}</span>
                        {k === 'finder' && (
                          <p className="mt-0.5 truncate text-[10px] font-normal text-muted-foreground">
                            {tf('{files} 文件 · {size}', '{files} files · {size}', {
                              files: formatCount(files),
                              size: formatBytes(bytes),
                            })}
                          </p>
                        )}
                      </div>
                      {k === 'updates' &&
                        (unreadWatched ? (
                          <Badge className="h-5 rounded-full bg-red-500 px-1.5 text-[11px] text-white">
                            {unreadWatched > 999 ? '999+' : unreadWatched}
                          </Badge>
                        ) : (
                          <Badge
                            variant={online ? 'success' : 'secondary'}
                            className="h-5 rounded-full px-1.5 text-[10px]"
                          >
                            {t('实时', 'LIVE')}
                          </Badge>
                        ))}
                      {k === 'teams' && teamsCount > 0 && (
                        <Badge
                          variant="secondary"
                          className="h-5 min-w-6 justify-center rounded-full px-1.5 text-[11px]"
                        >
                          {teamsCount}
                        </Badge>
                      )}
                      {k === 'watchlist' && (
                        <Badge
                          variant="secondary"
                          className="h-5 min-w-6 justify-center rounded-full px-1.5 text-[11px]"
                        >
                          {count}
                        </Badge>
                      )}
                      {k === 'settings' && spAlertState && (
                        <span
                          className={cn(
                            'size-2 shrink-0 rounded-full',
                            spAlertState === 'expired' ? 'bg-red-500' : 'bg-amber-500',
                          )}
                          title={
                            sharepointStatus
                              ? formatSharePointStatusMessage(sharepointStatus, locale)
                              : undefined
                          }
                        />
                      )}
                    </>
                  )}
                </button>
              </div>
            );
          })}
        </nav>
        {!collapsed && (
          <Card className="mt-2.5 shrink-0 space-y-1.5 p-3 text-xs">
            <div className="flex items-center justify-between gap-2 font-medium">
              <span className="flex items-center gap-2">
                <Database size={14} />
                {t('云盘概览', 'Index Overview')}
              </span>
              <button
                type="button"
                aria-label={t('查看键盘快捷键', 'Keyboard shortcuts')}
                title={t('键盘快捷键指南 (?)', 'Keyboard shortcuts (?)')}
                onClick={() => setShortcutsOpen(true)}
                className="rounded p-1 text-muted-foreground transition-colors hover:bg-accent hover:text-foreground"
              >
                <Keyboard size={13} />
              </button>
            </div>
            {[
              [t('已收录项目', 'Indexed items'), formatCount(perf?.indexed_nodes)],
              [t('仅云端', 'Cloud-only'), files ? ((100 * cloud) / files).toFixed(1) + '%' : '—'],
              [t('关注项目', 'Watched'), formatCount(count)],
            ].map(([key, value]) => (
              <div className="flex justify-between" key={key}>
                <span className="text-muted-foreground">{key}</span>
                {value}
              </div>
            ))}
          </Card>
        )}
      </aside>
      <main className="flex h-full min-h-0 min-w-0 flex-1 flex-col overflow-hidden">
        <header className="flex h-12 shrink-0 items-center gap-2.5 border-b bg-card px-4 xl:px-5">
          <Button
            variant="ghost"
            size="icon"
            aria-label={t('切换导航', 'Toggle sidebar')}
            title={t('展开或收起侧边栏 ([)', 'Collapse or expand sidebar ([)')}
            onClick={() => set(!collapsed)}
          >
            <PanelLeft />
          </Button>
          <Separator orientation="vertical" className="h-4" />
          <h1 className="truncate whitespace-nowrap text-sm font-semibold">{title}</h1>
          <Button
            size="sm"
            variant="outline"
            onClick={openSearch}
            className="mx-auto w-44 justify-start bg-background text-muted-foreground sm:w-64 lg:w-80 xl:w-96"
          >
            <Search />
            <span className="truncate">
              {t('搜索云盘文件、Teams 会议…', 'Search cloud files & Teams meetings…')}
            </span>
            <kbd className="ml-auto hidden sm:inline">⌘ K</kbd>
          </Button>
          <Badge
            role="status"
            aria-live="polite"
            title={
              !sseConnected
                ? t('实时同步通道已断开，正在尝试重连', 'Live sync disconnected — reconnecting')
                : online
                  ? t('云盘与 Teams 实时同步通道正常', 'Cloud drives & Teams live sync healthy')
                  : t('同步服务连接中，等待本地同步信号', 'Connecting to local watcher')
            }
            variant={!sseConnected ? 'destructive' : online ? 'success' : 'warning'}
          >
            <span className="size-1.5 rounded-full bg-current" />
            {!sseConnected
              ? t('同步已断开', 'Offline')
              : online
                ? t('实时同步中', 'Live Sync')
                : t('同步连接中', 'Connecting')}
          </Badge>
          <Button
            variant="ghost"
            size="xs"
            aria-label={t('切换界面语言', 'Switch language')}
            title={t('切换为 English', 'Switch to 简体中文')}
            onClick={toggleLocale}
            className="h-7 gap-1 px-2 text-xs font-medium text-muted-foreground hover:text-foreground"
          >
            <Globe className="size-3.5" />
            <span>{isEn ? '中文' : 'EN'}</span>
          </Button>
          <Button
            variant="ghost"
            size="icon"
            aria-label={t('快捷键指南', 'Keyboard shortcuts')}
            title={t('键盘快捷键 (?)', 'Keyboard shortcuts (?)')}
            onClick={() => setShortcutsOpen(true)}
          >
            <Keyboard className="size-4" />
          </Button>
          <Notifications />
        </header>
        {showSpBanner && sharepointStatus && (
          <div
            role="alert"
            className={cn(
              'flex shrink-0 flex-wrap items-center justify-between gap-2 border-b px-4 py-1.5 text-xs xl:px-5',
              spAlertState === 'expired'
                ? 'border-red-500/25 bg-red-500/10 text-red-700 dark:text-red-300'
                : 'border-amber-500/30 bg-amber-500/10 text-amber-800 dark:text-amber-300',
            )}
          >
            <div className="flex min-w-0 flex-1 items-center gap-2">
              <AlertTriangle className="size-3.5 shrink-0" />
              <span className="shrink-0 font-semibold">
                {spAlertState === 'expired'
                  ? t('SharePoint 登录态已过期', 'SharePoint Session Expired')
                  : t('SharePoint 登录态即将过期', 'SharePoint Session Expiring Soon')}
              </span>
              <span className="min-w-0 truncate opacity-90">
                {formatSharePointStatusMessage(sharepointStatus, locale)}
              </span>
              {sharepointStatus.expires_at && (
                <span className="hidden shrink-0 opacity-75 sm:inline">
                  · {t('到期', 'Expires')} {formatTimeShort(sharepointStatus.expires_at)}
                </span>
              )}
            </div>
            <div className="flex shrink-0 items-center gap-1.5">
              <Button
                type="button"
                size="xs"
                variant={spAlertState === 'expired' ? 'destructive' : 'outline'}
                onClick={() => {
                  d(openDiff(null));
                  d(openTeamsMeeting(null));
                  d(openWatch(null));
                  d(setSearchOpen(false));
                  d(openSettings('sources'));
                }}
              >
                {t('前往更新 Cookie', 'Update Cookie')}
              </Button>
              <Button
                type="button"
                size="icon"
                variant="ghost"
                aria-label={t('忽略 SharePoint 提醒', 'Dismiss SharePoint alert')}
                className="size-6 opacity-70 hover:opacity-100"
                onClick={() => d(dismissSharePointBanner())}
              >
                <X className="size-3.5" />
              </Button>
            </div>
          </div>
        )}
        <div
          id="main-content"
          tabIndex={-1}
          key={activeView}
          className="relative min-h-0 flex-1 overflow-y-auto overflow-x-hidden overscroll-contain outline-none"
        >
          <Page />
        </div>
      </main>
      {goPending && (
        <div
          role="status"
          aria-live="polite"
          className="pointer-events-none fixed bottom-5 left-1/2 z-[65] -translate-x-1/2 rounded-full border bg-popover/95 px-4 py-1.5 text-xs shadow-lg backdrop-blur"
        >
          <span className="font-medium text-primary">G</span> {t('+ 按键跳转：', '+ key to jump:')}
          <span className="ml-1.5 text-muted-foreground">
            {t(
              'P 脉搏 · M 矩阵 · U 更新流 · D 周报 · F 云盘 · T 会议 · W 关注 · S 配置',
              'P Pulse · M Matrix · U Feed · D Digest · F Drive · T Meetings · W Watchlist · S Settings',
            )}
          </span>
        </div>
      )}
      <NotificationOverlay />
      <WatchDialog />
      <DocDiffSheet />
      <TeamsTranscriptDialog />
      <TeamsTagDialog />
      <GlobalSearchDialog />
      <KeyboardShortcutsDialog open={shortcutsOpen} onOpenChange={setShortcutsOpen} />
    </div>
  );
}
