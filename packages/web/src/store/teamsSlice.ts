import { createAsyncThunk, createSlice, type PayloadAction } from '@reduxjs/toolkit';
import type { TeamsMeetingsResponse } from '@watchtower/shared';
import { api } from '@/api/client';

interface TeamsState {
  data: TeamsMeetingsResponse | null;
  loading: boolean;
  scanning: boolean;
  activeMeetingId: string | null;
  tagDialogMeetingId: string | null;
}

const initialState: TeamsState = {
  data: null,
  loading: false,
  scanning: false,
  activeMeetingId: null,
  tagDialogMeetingId: null,
};

export const fetchTeamsMeetings = createAsyncThunk('teams/load', () => api.teamsMeetings());
export const scanTeamsMeetings = createAsyncThunk('teams/scan', (indexedDbPath?: string) =>
  api.scanTeams(indexedDbPath),
);
export const saveTeamsMeetingTags = createAsyncThunk(
  'teams/saveTags',
  async (input: { id: string; tags: string[]; apply_to_series: boolean }, { dispatch }) => {
    const res = await api.updateTeamsTags(input.id, {
      tags: input.tags,
      apply_to_series: input.apply_to_series,
    });
    void dispatch(fetchTeamsMeetings());
    return res;
  },
);

const teamsSlice = createSlice({
  name: 'teams',
  initialState,
  reducers: {
    openTeamsMeeting(s, a: PayloadAction<string | null>) {
      s.activeMeetingId = a.payload;
    },
    openTeamsTagDialog(s, a: PayloadAction<string | null>) {
      s.tagDialogMeetingId = a.payload;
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
      })
      .addCase(saveTeamsMeetingTags.fulfilled, (s, a) => {
        if (!s.data) return;
        const { meeting, tags, apply_to_series, series_key } = a.payload;
        for (const item of s.data.items) {
          if (item.id === meeting.id) {
            item.tags = tags;
            item.inherited_series_tags = meeting.inherited_series_tags;
          } else if (apply_to_series && item.series_key && item.series_key === series_key) {
            const ownOnly = (item.tags ?? []).filter(
              (t) => !(item.inherited_series_tags ?? []).includes(t),
            );
            item.inherited_series_tags = tags;
            const seen = new Set(tags.map((t) => t.toLowerCase()));
            const merged = [...tags];
            for (const o of ownOnly) {
              if (!seen.has(o.toLowerCase())) {
                seen.add(o.toLowerCase());
                merged.push(o);
              }
            }
            item.tags = merged;
          }
        }
      });
  },
});

export const { openTeamsMeeting, openTeamsTagDialog, markMeetingInterpreted } = teamsSlice.actions;
export default teamsSlice.reducer;
