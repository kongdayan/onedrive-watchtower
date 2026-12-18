import { createSlice, createAsyncThunk } from '@reduxjs/toolkit';
import type { AppSettings, DiscoveredDriveSource } from '@watchtower/shared';
import { api } from '@/api/client';
export const fetchSettings = createAsyncThunk('settings/load', api.settings);
export const updateSettings = createAsyncThunk('settings/save', api.updateSettings);
export const discoverSources = createAsyncThunk('settings/discover', api.discover);
export const rebuildSnapshot = createAsyncThunk('settings/rebuild', async () => {
  const result = await api.rebuild();
  if (!result.ok) throw new Error('同步失败');
  return result;
});
export const rebuildSourceSnapshot = createAsyncThunk(
  'settings/rebuildSource',
  async (sourceId: string) => {
    const result = await api.rebuildSource(sourceId);
    if (!result.ok) throw new Error('同步该云盘失败');
    return result;
  },
);
interface Settings {
  settings: AppSettings | null;
  discovered: DiscoveredDriveSource[];
  rebuilding: boolean;
  rebuildingSourceIds: string[];
  saving: boolean;
  discovering: boolean;
  result?: Awaited<ReturnType<typeof api.rebuild>>;
  sourceResults: Record<string, { duration_ms: number; source_nodes: number; synced_at: number }>;
}
const initialState: Settings = {
  settings: null,
  discovered: [],
  rebuilding: false,
  rebuildingSourceIds: [],
  saving: false,
  discovering: false,
  sourceResults: {},
};
const settingsSlice = createSlice({
  name: 'settings',
  initialState,
  reducers: {},
  extraReducers: (b) => {
    b.addCase(fetchSettings.fulfilled, (s, a) => {
      s.settings = a.payload;
    })
      .addCase(updateSettings.pending, (s) => {
        s.saving = true;
      })
      .addCase(updateSettings.fulfilled, (s, a) => {
        s.settings = a.payload;
        s.saving = false;
      })
      .addCase(updateSettings.rejected, (s) => {
        s.saving = false;
      })
      .addCase(discoverSources.pending, (s) => {
        s.discovering = true;
      })
      .addCase(discoverSources.fulfilled, (s, a) => {
        s.discovered = a.payload.sources;
        s.discovering = false;
      })
      .addCase(discoverSources.rejected, (s) => {
        s.discovering = false;
      })
      .addCase(rebuildSnapshot.pending, (s) => {
        s.rebuilding = true;
        s.result = undefined;
      })
      .addCase(rebuildSnapshot.fulfilled, (s, a) => {
        s.rebuilding = false;
        s.result = a.payload;
      })
      .addCase(rebuildSnapshot.rejected, (s) => {
        s.rebuilding = false;
      })
      .addCase(rebuildSourceSnapshot.pending, (s, a) => {
        if (!s.rebuildingSourceIds.includes(a.meta.arg)) {
          s.rebuildingSourceIds.push(a.meta.arg);
        }
      })
      .addCase(rebuildSourceSnapshot.fulfilled, (s, a) => {
        s.rebuildingSourceIds = s.rebuildingSourceIds.filter((id) => id !== a.meta.arg);
        s.sourceResults[a.payload.source_id] = {
          duration_ms: a.payload.duration_ms,
          source_nodes: a.payload.source_nodes,
          synced_at: a.payload.synced_at,
        };
      })
      .addCase(rebuildSourceSnapshot.rejected, (s, a) => {
        s.rebuildingSourceIds = s.rebuildingSourceIds.filter((id) => id !== a.meta.arg);
      });
  },
});
export default settingsSlice.reducer;
