import { configureStore } from '@reduxjs/toolkit';
import app from './appSlice';
import finder from './finderSlice';
import pulse from './pulseSlice';
import settings from './settingsSlice';
import teams from './teamsSlice';
import updates from './updatesSlice';
import watchlist from './watchlistSlice';
export const store = configureStore({
  reducer: { app, finder, pulse, settings, teams, updates, watchlist },
  devTools: false,
});
export type RootState = ReturnType<typeof store.getState>;
export type AppDispatch = typeof store.dispatch;
