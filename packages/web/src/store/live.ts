import { api } from '@/api/client';
import type {
  SharePointAuthStatus,
  SseEventEnrichedPayload,
  SseUpdatePayload,
  WatcherStatus,
} from '@watchtower/shared';
import { formatSharePointStatusMessage, getLocale, pickText } from '@/lib/i18n';
import { store } from './index';
import {
  fetchRoots,
  setConnected,
  setWatcher,
  setUnread,
  setSharePointStatus,
  notify,
  enrichAlertEvent,
  setPerf,
  fetchAlerts,
  toast,
} from './appSlice';
import { fetchWatchlist } from './watchlistSlice';
import { fetchSettings } from './settingsSlice';
import { fetchTeamsMeetings } from './teamsSlice';
import { fetchTagPulse, fetchTeamMatrix } from './pulseSlice';
import {
  enrichUpdateEvent,
  fetchUpdateFilters,
  fetchUpdatesInitial,
  prependLiveEvents,
} from './updatesSlice';
import { refreshColumns, resetFinder } from './finderSlice';
export function connect() {
  const d = store.dispatch;
  const stream = api.events();
  let timer: number | undefined;
  let treeTimer: number | undefined;
  let pendingTree: SseUpdatePayload | undefined;
  let refreshing = false;
  // Coalesce bursts without losing a parent when a second event arrives mid-refresh.
  function flushTree() {
    treeTimer = undefined;
    const { finder } = store.getState();
    if (!pendingTree || closed) return;
    if (refreshing || finder.loading || finder.columns.some((c) => c.pending)) {
      treeTimer = window.setTimeout(flushTree, 150);
      return;
    }
    refreshing = true;
    void d(refreshColumns(pendingTree)).finally(() => {
      refreshing = false;
    });
    pendingTree = undefined;
  }
  let closed = false,
    opened = false;
  function reload() {
    d(fetchRoots());
    d(fetchWatchlist());
    d(fetchAlerts());
  }
  function analytics() {
    const view = store.getState().app.activeView;
    if (view === 'pulse') d(fetchTagPulse());
    if (view === 'matrix') d(fetchTeamMatrix());
    if (view === 'updates') d(fetchUpdateFilters());
    if (view === 'watchlist') d(fetchWatchlist());
  }
  function listen<T>(name: string, fn: (data: T) => void) {
    stream.addEventListener(name, (e) => {
      if (!closed) fn(JSON.parse((e as MessageEvent<string>).data));
    });
  }
  reload();
  d(fetchSettings());
  d(fetchTeamsMeetings());
  stream.onopen = () => {
    if (closed) return;
    d(setConnected(true));
    if (opened) {
      reload();
      analytics();
      d(refreshColumns());
      if (store.getState().app.activeView === 'updates') d(fetchUpdatesInitial());
    }
    opened = true;
  };
  stream.onerror = () => d(setConnected(false));
  listen<WatcherStatus>('watcher_status', (p) => d(setWatcher(p)));
  listen<{ unread_watched: number }>('unread_changed', (p) => d(setUnread(p.unread_watched)));
  listen<SseUpdatePayload>('update', (p) => {
    d(prependLiveEvents(p.events));
    d(setUnread(p.unread_watched));
    d(notify(p.watched_alerts));
    if (p.tree_changed && store.getState().finder.columns.length) {
      pendingTree = pendingTree
        ? {
            ...p,
            events: [...pendingTree.events, ...p.events],
            affected_parent_ids: [
              ...new Set([...pendingTree.affected_parent_ids, ...p.affected_parent_ids]),
            ],
            deleted_ids: [...new Set([...pendingTree.deleted_ids, ...p.deleted_ids])],
          }
        : p;
      if (!treeTimer) treeTimer = window.setTimeout(flushTree, 150);
    }
    if (!timer)
      timer = window.setTimeout(() => {
        timer = undefined;
        analytics();
      }, 800);
  });
  listen<SseEventEnrichedPayload>('event_enriched', (p) => {
    d(enrichAlertEvent(p));
    d(enrichUpdateEvent(p));
  });
  listen('watchlist_changed', () => {
    d(fetchWatchlist());
    d(refreshColumns());
    analytics();
  });
  listen('teams_updated', () => {
    d(fetchTeamsMeetings());
    analytics();
  });
  listen<SharePointAuthStatus>('sharepoint_auth_changed', (p) => {
    const prev = store.getState().app.sharepointStatus;
    d(setSharePointStatus(p));
    if (prev?.state !== p.state && (p.state === 'expired' || p.state === 'expiring_soon')) {
      const locale = getLocale();
      d(
        toast(
          p.state === 'expired'
            ? pickText(
                locale,
                'SharePoint 登录态已过期，请前往「数据源与配置」更新 Cookie',
                'SharePoint session expired — update your Cookie in Settings',
              )
            : pickText(
                locale,
                `SharePoint 登录态预警：${formatSharePointStatusMessage(p, locale)}`,
                `SharePoint auth alert: ${formatSharePointStatusMessage(p, locale)}`,
              ),
        ),
      );
    }
  });
  listen('snapshot_rebuilt', () => {
    pendingTree = undefined;
    d(resetFinder());
    reload();
    analytics();
    if (store.getState().app.activeView === 'updates') d(fetchUpdatesInitial());
  });
  const poll = window.setInterval(() => {
    if (document.hidden) return;
    void Promise.allSettled([api.status(), api.perf()]).then(([w, p]) => {
      if (closed) return;
      if (w.status === 'fulfilled') d(setWatcher(w.value));
      if (p.status === 'fulfilled') d(setPerf(p.value));
    });
  }, 30000);
  return () => {
    closed = true;
    stream.close();
    clearTimeout(timer);
    clearTimeout(treeTimer);
    clearInterval(poll);
  };
}
