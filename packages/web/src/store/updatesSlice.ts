import { createAsyncThunk, createSlice, isAnyOf, type PayloadAction } from '@reduxjs/toolkit';
import {
  getPrimaryAction,
  UNTAGGED_LABEL,
  type SseEventEnrichedPayload,
  type UpdateEvent,
  type UpdateFilterOptionsResponse,
} from '@watchtower/shared';
import { api, type Filters } from '@/api/client';
import { markRead } from './appSlice';

interface Updates extends Filters {
  items: UpdateEvent[];
  total: number;
  liveCount: number;
  hasMore: boolean;
  loading: boolean;
  loadingMore: boolean;
  filterOptions: UpdateFilterOptionsResponse;
  request?: string;
  failed: boolean;
}
export const defaultFilters: Filters = { watchedOnly: false, modifiedBy: '', action: '', tag: '' };
const initialState: Updates = {
  ...defaultFilters,
  items: [],
  total: 0,
  liveCount: 0,
  hasMore: false,
  loading: false,
  loadingMore: false,
  filterOptions: { modifiers: [], actions: [] },
  failed: false,
};
const thunk = createAsyncThunk.withTypes<{ state: { updates: Updates } }>();
export const fetchUpdatesInitial = thunk('updates/load', (_, ctx) =>
  api.updates(ctx.getState().updates),
);
export const fetchUpdatesMore = thunk(
  'updates/more',
  (_, ctx) => {
    const s = ctx.getState().updates;
    return api.updates(s, s.items.length);
  },
  {
    condition: (_, ctx) => {
      const s = ctx.getState().updates;
      return s.hasMore && !s.loading && !s.loadingMore;
    },
  },
);
export const fetchUpdateFilters = createAsyncThunk('updates/filters', api.filters);
function unique(events: UpdateEvent[], existing: UpdateEvent[]) {
  const ids = new Set(existing.map((e) => e.id));
  return events.filter((e) => {
    if (ids.has(e.id)) return false;
    ids.add(e.id);
    return true;
  });
}
const updatesSlice = createSlice({
  name: 'updates',
  initialState,
  reducers: {
    setFilters(s, a: PayloadAction<Partial<Filters>>) {
      if (Object.entries(a.payload).some(([k, v]) => s[k as keyof Filters] !== v))
        return {
          ...initialState,
          filterOptions: s.filterOptions,
          watchedOnly: s.watchedOnly,
          modifiedBy: s.modifiedBy,
          action: s.action,
          tag: s.tag,
          ...a.payload,
        };
    },
    prependLiveEvents(s, a: PayloadAction<UpdateEvent[]>) {
      const events = unique(
        a.payload.filter(
          (e) =>
            (!s.watchedOnly || e.is_watched) &&
            (!s.modifiedBy || s.modifiedBy === e.modified_by) &&
            (!s.action || getPrimaryAction(e.actions) === s.action) &&
            (!s.tag ||
              (s.tag === UNTAGGED_LABEL
                ? e.matched_watches.some((w) => w.tags.length === 0)
                : e.matched_watches.some((w) => w.tags.includes(s.tag)))),
        ),
        s.items,
      );
      if (!events.length) return;
      // The server replaces a historical snapshot row on the first live update for that item.
      const ids = new Set(events.map((e) => e.item_id));
      const retained = s.items.filter((e) => e.source !== 'snapshot' || !ids.has(e.item_id));
      s.total += events.length - (s.items.length - retained.length);
      s.items = [...events, ...retained];
      s.liveCount += events.length;
    },
    enrichUpdateEvent(s, a: PayloadAction<SseEventEnrichedPayload>) {
      const { event_id, diff_summary, diff_risk, diff_mode } = a.payload;
      for (const item of s.items) {
        if (item.id === event_id) {
          item.diff_summary = diff_summary;
          item.diff_risk = diff_risk || undefined;
          item.diff_mode = diff_mode;
        }
      }
    },
  },
  extraReducers: (b) => {
    b.addCase(fetchUpdatesInitial.pending, (s, a) => {
      s.request = a.meta.requestId;
      s.loading = true;
      s.loadingMore = false;
      s.items = [];
      s.total = 0;
      s.liveCount = 0;
      s.hasMore = false;
      s.failed = false;
    })
      .addCase(fetchUpdatesMore.pending, (s, a) => {
        s.request = a.meta.requestId;
        s.loadingMore = true;
        s.failed = false;
      })
      .addCase(fetchUpdateFilters.fulfilled, (s, a) => {
        s.filterOptions = a.payload;
      })
      .addCase(markRead.fulfilled, (s, a) => {
        const ids = a.meta.arg;
        const target = ids?.length ? new Set(ids) : null;
        s.items.forEach((e) => {
          if (e.is_watched && (!target || target.has(e.id))) e.is_read = true;
        });
      })
      .addMatcher(isAnyOf(fetchUpdatesInitial.fulfilled, fetchUpdatesMore.fulfilled), (s, a) => {
        if (a.meta.requestId !== s.request) return;
        const p = a.payload;
        const liveItems = new Set(
          s.items.filter((e) => e.source !== 'snapshot').map((e) => e.item_id),
        );
        const added = unique(p.items, s.items).filter(
          (e) => e.source !== 'snapshot' || !liveItems.has(e.item_id),
        );
        const ahead = s.loading ? unique(s.items, p.items).length : 0;
        const replaced = p.items.filter(
          (e) => e.source === 'snapshot' && liveItems.has(e.item_id),
        ).length;
        s.items.push(...added);
        s.total = Math.max(p.total + ahead - replaced, s.items.length);
        s.liveCount = Math.max(s.liveCount, p.live_count + ahead);
        s.hasMore = p.has_more && p.items.length > 0 && s.items.length < s.total;
        s.loading = s.loadingMore = false;
      })
      .addMatcher(isAnyOf(fetchUpdatesInitial.rejected, fetchUpdatesMore.rejected), (s, a) => {
        if (s.request === a.meta.requestId) {
          s.loading = s.loadingMore = false;
          s.failed = true;
        }
      });
  },
});
export const { setFilters, prependLiveEvents, enrichUpdateEvent } = updatesSlice.actions;
export default updatesSlice.reducer;
