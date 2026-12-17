import { createSlice, createAsyncThunk, type PayloadAction } from '@reduxjs/toolkit';
import { api } from '@/api/client';
import type { WatchItem } from '@watchtower/shared';
export const fetchWatchlist = createAsyncThunk('watchlist/load', api.watches);
export const saveWatch = createAsyncThunk('watchlist/save', api.save);
export const removeWatch = createAsyncThunk('watchlist/remove', async (id: number) => {
  await api.remove(id);
  return id;
});
interface Watches {
  items: WatchItem[];
  tagFilter: string;
  request?: string;
  ready: boolean;
}
const initialState: Watches = { items: [], tagFilter: '', ready: false };
const watchlistSlice = createSlice({
  name: 'watchlist',
  initialState,
  reducers: {
    setTagFilter(s, a: PayloadAction<string>) {
      s.tagFilter = a.payload;
    },
  },
  extraReducers: (b) => {
    b.addCase(fetchWatchlist.pending, (s, a) => {
      s.request = a.meta.requestId;
    })
      .addCase(fetchWatchlist.fulfilled, (s, a) => {
        if (s.request === a.meta.requestId) {
          s.items = a.payload.items;
          s.ready = true;
        }
      })
      .addCase(saveWatch.fulfilled, (s, { payload: { watch } }) => {
        s.request = undefined;
        s.items = [watch, ...s.items.filter((w) => w.item_id !== watch.item_id)];
        s.tagFilter = '';
      })
      .addCase(removeWatch.fulfilled, (s, a) => {
        s.request = undefined;
        s.items = s.items.filter((w) => w.item_id !== a.payload);
        s.tagFilter = '';
      });
  },
});
export const { setTagFilter } = watchlistSlice.actions;
export default watchlistSlice.reducer;
