import { createAsyncThunk, createSlice, type PayloadAction } from '@reduxjs/toolkit';
import type { TagPulseResponse, TeamMatrixResponse } from '@watchtower/shared';
import { api } from '@/api/client';
interface Pulse {
  windowDays: 7 | 30;
  hotspotScope: 'watched' | 'all';
  matrixDays: 7 | 30 | 90;
  pulseData: TagPulseResponse | null;
  matrixData: TeamMatrixResponse | null;
  loading: boolean;
  matrixLoading: boolean;
  pulseId?: string;
  matrixId?: string;
}
const initialState: Pulse = {
  windowDays: 7,
  hotspotScope: 'watched',
  matrixDays: 7,
  pulseData: null,
  matrixData: null,
  loading: false,
  matrixLoading: false,
};
const thunk = createAsyncThunk.withTypes<{ state: { pulse: Pulse } }>();
export const fetchTagPulse = thunk('pulse/load', (_, ctx) => {
  const { windowDays, hotspotScope } = ctx.getState().pulse;
  return api.pulse(windowDays, hotspotScope);
});
export const fetchTeamMatrix = thunk('pulse/matrix', (_, ctx) =>
  api.matrix(ctx.getState().pulse.matrixDays),
);
const pulseSlice = createSlice({
  name: 'pulse',
  initialState,
  reducers: {
    setWindowDays(s, a: PayloadAction<Pulse['windowDays']>) {
      s.windowDays = a.payload;
      s.pulseData = null;
    },
    setHotspotScope(s, a: PayloadAction<Pulse['hotspotScope']>) {
      s.hotspotScope = a.payload;
    },
    setMatrixDays(s, a: PayloadAction<Pulse['matrixDays']>) {
      s.matrixDays = a.payload;
      s.matrixData = null;
    },
  },
  extraReducers: (b) => {
    b.addCase(fetchTagPulse.pending, (s, a) => {
      s.loading = true;
      s.pulseId = a.meta.requestId;
    })
      .addCase(fetchTagPulse.fulfilled, (s, a) => {
        if (s.pulseId === a.meta.requestId) {
          s.loading = false;
          if (a.payload.window_days === s.windowDays) s.pulseData = a.payload;
        }
      })
      .addCase(fetchTagPulse.rejected, (s, a) => {
        if (s.pulseId === a.meta.requestId) s.loading = false;
      })
      .addCase(fetchTeamMatrix.pending, (s, a) => {
        s.matrixLoading = true;
        s.matrixId = a.meta.requestId;
      })
      .addCase(fetchTeamMatrix.fulfilled, (s, a) => {
        if (s.matrixId === a.meta.requestId) {
          s.matrixLoading = false;
          if (a.payload.window_days === s.matrixDays) s.matrixData = a.payload;
        }
      })
      .addCase(fetchTeamMatrix.rejected, (s, a) => {
        if (s.matrixId === a.meta.requestId) s.matrixLoading = false;
      });
  },
});
export const { setWindowDays, setHotspotScope, setMatrixDays } = pulseSlice.actions;
export default pulseSlice.reducer;
