import { createAsyncThunk, createSlice, type PayloadAction } from '@reduxjs/toolkit';
import type { TeamsMeetingsResponse } from '@watchtower/shared';
import { api } from '@/api/client';

interface TeamsState {
  data: TeamsMeetingsResponse | null;
  loading: boolean;
  scanning: boolean;
  activeMeetingId: string | null;
}

const initialState: TeamsState = {
  data: null,
  loading: false,
  scanning: false,
  activeMeetingId: null,
};

export const fetchTeamsMeetings = createAsyncThunk('teams/load', () => api.teamsMeetings());
export const scanTeamsMeetings = createAsyncThunk('teams/scan', (indexedDbPath?: string) =>
  api.scanTeams(indexedDbPath),
);

const teamsSlice = createSlice({
  name: 'teams',
  initialState,
  reducers: {
    openTeamsMeeting(s, a: PayloadAction<string | null>) {
      s.activeMeetingId = a.payload;
    },
    markMeetingInterpreted(
      s,
      a: PayloadAction<{ id: string; updatedAt: number; overview: string }>,
    ) {
      if (!s.data) return;
      const target = s.data.items.find((m) => m.id === a.payload.id);
      if (!target) return;
      const wasLocal = target.has_local_transcript;
      target.has_local_transcript = true;
      target.transcript_updated_at = a.payload.updatedAt;
      target.transcript_summary_preview = a.payload.overview;
      if (!wasLocal) s.data.stats.local_interpreted += 1;
    },
  },
  extraReducers: (b) => {
    b.addCase(fetchTeamsMeetings.pending, (s) => {
      s.loading = true;
    })
      .addCase(fetchTeamsMeetings.fulfilled, (s, a) => {
        s.loading = false;
        s.data = a.payload;
      })
      .addCase(fetchTeamsMeetings.rejected, (s) => {
        s.loading = false;
      })
      .addCase(scanTeamsMeetings.pending, (s) => {
        s.scanning = true;
      })
      .addCase(scanTeamsMeetings.fulfilled, (s, a) => {
        s.scanning = false;
        s.data = a.payload;
      })
      .addCase(scanTeamsMeetings.rejected, (s) => {
        s.scanning = false;
      });
  },
});

export const { openTeamsMeeting, markMeetingInterpreted } = teamsSlice.actions;
export default teamsSlice.reducer;
