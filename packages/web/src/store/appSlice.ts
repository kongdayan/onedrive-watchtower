import {
  createAsyncThunk,
  createSlice,
  isRejected,
  nanoid,
  type PayloadAction,
} from '@reduxjs/toolkit';
import { api } from '@/api/client';
import type {
  DriveSourceSyncStatus,
  RootsResponse,
  SharePointAuthStatus,
  SseEventEnrichedPayload,
  UpdateEvent,
  WatcherStatus,
  PerfMetrics,
} from '@watchtower/shared';
export type View =
  | 'pulse'
  | 'matrix'
  | 'updates'
  | 'digest'
  | 'finder'
  | 'teams'
  | 'watchlist'
  | 'settings';
export type SettingsSection = 'sources' | 'teams' | 'automation' | 'general';
export interface Target {
  item_id: number;
  name: string;
  is_folder: boolean;
}
interface Toast {
  id: string;
  message?: string;
  alert?: UpdateEvent;
}
export type DiffModalTab = 'diff' | 'preview' | 'summary';
export type OpenDiffPayload = number | null | { id: number; tab?: DiffModalTab; path?: string };
interface AppState extends Pick<RootsResponse, 'scopes' | 'meta'> {
  activeView: View;
  settingsSection: SettingsSection;
  sseConnected: boolean;
  watcher: WatcherStatus | null;
  perf: PerfMetrics | null;
  unreadWatched: number;
  toasts: Toast[];
  alerts: UpdateEvent[];
  activeDiffItemId: number | null;
  activeDiffItemPath: string | null;
  activeDiffTab: DiffModalTab;
  watchDialogTarget: Target | null;
  searchOpen: boolean;
  sourceStatuses: DriveSourceSyncStatus[];
  sharepointStatus: SharePointAuthStatus | null;
  spBannerDismissedKey: string;
  ready: boolean;
}
const initialState: AppState = {
  activeView: 'pulse',
  settingsSection: 'sources',
  sseConnected: false,
  watcher: null,
  perf: null,
  scopes: [],
  meta: {},
  unreadWatched: 0,
  toasts: [],
  alerts: [],
  activeDiffItemId: null,
  activeDiffItemPath: null,
  activeDiffTab: 'diff',
  watchDialogTarget: null,
  searchOpen: false,
  sourceStatuses: [],
  sharepointStatus: null,
  spBannerDismissedKey: '',
  ready: false,
};
export const fetchRoots = createAsyncThunk('app/roots', api.roots);
export const fetchAlerts = createAsyncThunk(
  'app/alerts',
  async () => (await api.updates({ watchedOnly: true, modifiedBy: '', action: '', tag: '' })).items,
);
export const markRead = createAsyncThunk('app/read', (ids?: number[]) => api.read(ids));
function mergeAlerts(state: AppState, events: UpdateEvent[]) {
  state.alerts = [...new Map([...events, ...state.alerts].map((e) => [e.id, e])).values()]
    .sort((a, b) => b.id - a.id)
    .slice(0, 12);
}
const appSlice = createSlice({
  name: 'app',
  initialState,
  reducers: {
    setActiveView(s, a: PayloadAction<View>) {
      s.activeView = a.payload;
    },
    setSettingsSection(s, a: PayloadAction<SettingsSection>) {
      s.settingsSection = a.payload;
    },
    openSettings(s, a: PayloadAction<SettingsSection | undefined>) {
      s.activeView = 'settings';
      if (a.payload) s.settingsSection = a.payload;
    },
    setConnected(s, a: PayloadAction<boolean>) {
      s.sseConnected = a.payload;
    },
    setWatcher(s, a: PayloadAction<WatcherStatus>) {
      s.watcher = a.payload;
    },
    setPerf(s, a: PayloadAction<PerfMetrics>) {
      s.perf = a.payload;
    },
    setUnread(s, a: PayloadAction<number>) {
      s.unreadWatched = a.payload;
    },
    setSharePointStatus(s, a: PayloadAction<SharePointAuthStatus>) {
      const prev = s.sharepointStatus;
      s.sharepointStatus = a.payload;
      if (
        prev?.state !== a.payload.state &&
        (a.payload.state === 'expired' || a.payload.state === 'expiring_soon')
      ) {
        s.spBannerDismissedKey = '';
      }
    },
    dismissSharePointBanner(s) {
      if (s.sharepointStatus) {
        s.spBannerDismissedKey = `${s.sharepointStatus.state}:${s.sharepointStatus.expires_at ?? 0}`;
      }
    },
    openDiff(s, a: PayloadAction<OpenDiffPayload>) {
      if (a.payload === null) {
        s.activeDiffItemId = null;
        s.activeDiffItemPath = null;
        return;
      }
      if (typeof a.payload === 'number') {
        if (s.activeDiffItemId !== a.payload) s.activeDiffItemPath = null;
        s.activeDiffItemId = a.payload;
        s.activeDiffTab = 'diff';
        return;
      }
      if (s.activeDiffItemId !== a.payload.id) {
        s.activeDiffItemPath = a.payload.path ?? null;
      } else if (a.payload.path) {
        s.activeDiffItemPath = a.payload.path;
      }
      s.activeDiffItemId = a.payload.id;
      s.activeDiffTab = a.payload.tab ?? 'diff';
    },
    openPreview(s, a: PayloadAction<number>) {
      if (s.activeDiffItemId !== a.payload) s.activeDiffItemPath = null;
      s.activeDiffItemId = a.payload;
      s.activeDiffTab = 'preview';
    },
    setActiveDiffMeta(
      s,
      a: PayloadAction<{ id: number; path?: string; tab?: DiffModalTab }>,
    ) {
      if (s.activeDiffItemId !== a.payload.id) return;
      if (a.payload.path) s.activeDiffItemPath = a.payload.path;
      if (a.payload.tab) s.activeDiffTab = a.payload.tab;
    },
    openWatch(s, a: PayloadAction<Target | null>) {
      s.watchDialogTarget = a.payload;
    },
    setSearchOpen(s, a: PayloadAction<boolean>) {
      s.searchOpen = a.payload;
    },
    toast: {
      prepare: (message: string) => ({ payload: { id: nanoid(), message } }),
      reducer(s, a: PayloadAction<Toast>) {
        s.toasts = [a.payload, ...s.toasts].slice(0, 5);
      },
    },
    notify(s, a: PayloadAction<UpdateEvent[]>) {
      const fresh = a.payload.filter((e) => !s.alerts.some((old) => old.id === e.id));
      s.toasts = [...fresh.map((alert) => ({ id: 'event' + alert.id, alert })), ...s.toasts].slice(
        0,
        5,
      );
      mergeAlerts(s, a.payload);
    },
    dismiss(s, a: PayloadAction<string>) {
      s.toasts = s.toasts.filter((t) => t.id !== a.payload);
    },
    enrichAlertEvent(s, a: PayloadAction<SseEventEnrichedPayload>) {
      const { event_id, diff_summary, diff_risk, diff_mode } = a.payload;
      for (const e of s.alerts) {
        if (e.id === event_id) {
          e.diff_summary = diff_summary;
          e.diff_risk = diff_risk || undefined;
          e.diff_mode = diff_mode;
        }
      }
      for (const t of s.toasts) {
        if (t.alert && t.alert.id === event_id) {
          t.alert.diff_summary = diff_summary;
          t.alert.diff_risk = diff_risk || undefined;
          t.alert.diff_mode = diff_mode;
        }
      }
    },
  },
  extraReducers: (b) => {
    b.addCase(fetchRoots.fulfilled, (s, { payload: p }) => {
      s.scopes = p.scopes;
      s.meta = p.meta;
      s.watcher = p.watcher;
      s.perf = p.perf;
      s.unreadWatched = p.unread_watched;
      if (p.source_statuses) s.sourceStatuses = p.source_statuses;
      if (p.sharepoint_status) s.sharepointStatus = p.sharepoint_status;
      s.ready = true;
    })
      .addCase(fetchAlerts.fulfilled, (s, a) => mergeAlerts(s, a.payload))
      .addCase(markRead.fulfilled, (s, a) => {
        s.unreadWatched = a.payload.unread_watched;
        const ids = a.meta.arg;
        if (ids?.length) {
          const target = new Set(ids);
          s.alerts.forEach((e) => {
            if (target.has(e.id)) e.is_read = true;
          });
          s.toasts = s.toasts.filter((t) => !t.alert || !target.has(t.alert.id));
        } else {
          s.alerts.forEach((e) => {
            e.is_read = true;
          });
          s.toasts = s.toasts.filter((t) => !t.alert);
        }
      })
      .addMatcher(isRejected, (s, a) => {
        if (!a.meta.aborted && !a.meta.condition)
          s.toasts = [
            { id: a.meta.requestId, message: a.error.message || '加载失败，请重试' },
            ...s.toasts,
          ].slice(0, 5);
      });
  },
});
export const {
  setActiveView,
  setSettingsSection,
  openSettings,
  setConnected,
  setWatcher,
  setPerf,
  setUnread,
  setSharePointStatus,
  dismissSharePointBanner,
  openDiff,
  openPreview,
  setActiveDiffMeta,
  openWatch,
  setSearchOpen,
  toast,
  notify,
  dismiss,
  enrichAlertEvent,
} = appSlice.actions;
export default appSlice.reducer;
