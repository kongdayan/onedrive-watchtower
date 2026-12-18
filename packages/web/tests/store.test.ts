import { describe, it, expect } from 'vitest';
import { UNTAGGED_LABEL, type UpdateEvent, type WatchItem, type WatcherStatus } from '@watchtower/shared';
import app, {
  openDiff,
  openPreview,
  openWatch,
  setActiveView,
  notify,
  dismiss,
  markRead,
} from '@/store/appSlice';
import pulse, { setHotspotScope, setWindowDays, setMatrixDays } from '@/store/pulseSlice';
import updates, {
  setFilters,
  prependLiveEvents,
  fetchUpdatesInitial,
  fetchUpdatesMore,
} from '@/store/updatesSlice';
import watches, { setTagFilter, saveWatch, removeWatch } from '@/store/watchlistSlice';
import {
  formatBytes,
  formatCount,
  formatTimeShort,
  formatTimestamp,
  canDiff,
  splitList,
} from '@/lib/utils';
import { buildClientSplitRows, diffInlineTokens } from '@/lib/textDiff';

const watch: WatchItem = {
  id: 2,
  item_id: 4,
  scope_key: 'a',
  is_folder: true,
  name: 'Project',
  path: '/Project',
  tags: ['design'],
  description: 'brief',
  include_subfolders: true,
  silent_days: 7,
  created_at: 1,
  updated_at: 2,
};
const event: UpdateEvent = {
  id: 3,
  anchor: 1,
  item_id: 8,
  scope_key: 'a',
  is_folder: false,
  name: 'report.md',
  ext: 'md',
  path: '/Project/report.md',
  old_path: '',
  actions: ['内容变更'],
  size: 42,
  materialized: false,
  modified_by: 'Alice',
  mtime: 1,
  synced_at: 1,
  content_hash: '',
  matched_watches: [{ ...watch, watch_id: watch.id }],
  is_watched: true,
  is_read: false,
  source: 'live',
  received_at: 1,
};
const watcher: WatcherStatus = {
  connected: true,
  online: true,
  last_heartbeat: 1,
  anchor: 1,
  pid: null,
  mode: null,
  sse_clients: 1,
};
const page = {
  items: [event],
  offset: 0,
  limit: 100,
  total: 2,
  has_more: true,
  live_count: 2,
  unread_watched: 1,
  watcher,
};
describe('application', () => {
  it('defaults to pulse and allows both global dialogs from other views', () => {
    expect(app(undefined, { type: 'init' }).activeView).toBe('pulse');
    let state = app(undefined, setActiveView('matrix'));
    state = app(state, openDiff(8));
    expect(state.activeDiffItemId).toBe(8);
    state = app(state, openWatch(watch));
    expect(state.watchDialogTarget?.item_id).toBe(4);
    expect(app(state, openDiff(null)).activeView).toBe('matrix');
  });
  it('keeps alert history after dismissing a banner, supports per-item read state, and ignores replays', () => {
    const second = { ...event, id: 9 };
    const state = app(app(undefined, notify([event, second])), notify([event]));
    expect(state.toasts).toHaveLength(2);
    const dismissed = app(state, dismiss('event3'));
    expect(dismissed.toasts).toHaveLength(1);
    expect(dismissed.alerts).toHaveLength(2);
    const partialRead = app(
      dismissed,
      markRead.fulfilled({ ok: true, unread_watched: 1 }, 'r1', [9]),
    );
    expect(partialRead.alerts.find((a) => a.id === 9)?.is_read).toBe(true);
    expect(partialRead.alerts.find((a) => a.id === 3)?.is_read).toBe(false);
    expect(partialRead.unreadWatched).toBe(1);
  });
  it('tracks independent analytics windows and hotspot scope', () => {
    const state = pulse(
      pulse(pulse(undefined, setWindowDays(30)), setMatrixDays(90)),
      setHotspotScope('all'),
    );
    expect(state).toMatchObject({ windowDays: 30, matrixDays: 90, hotspotScope: 'all' });
  });
  it('upserts a watch by item_id then removes just that watch', () => {
    const saved = watches(undefined, saveWatch.fulfilled({ ok: true, watch }, 'a', watch));
    const updated = watches(
      saved,
      saveWatch.fulfilled({ ok: true, watch: { ...watch, silent_days: 9 } }, 'b', watch),
    );
    expect(updated.items.map((w) => w.silent_days)).toEqual([9]);
    expect(watches(updated, setTagFilter('design')).tagFilter).toBe('design');
    expect(watches(updated, removeWatch.fulfilled(4, 'c', 4)).items).toEqual([]);
  });
});
describe('updates', () => {
  it('requires every active filter and ignores replayed ids inside and across batches', () => {
    const filtered = updates(
      undefined,
      setFilters({ watchedOnly: true, modifiedBy: 'Alice', action: '内容变更', tag: 'design' }),
    );
    const first = updates(
      filtered,
      prependLiveEvents([
        event,
        event,
        { ...event, id: 4, is_watched: false },
        { ...event, id: 5, modified_by: 'Bob' },
        { ...event, id: 6, actions: ['新建'] },
        { ...event, id: 61, actions: ['新建', '内容变更'] },
        { ...event, id: 62, actions: ['移动', '内容变更'] },
        { ...event, id: 7, matched_watches: [] },
      ]),
    );
    const state = updates(first, prependLiveEvents([{ ...event, id: 8 }, event]));
    expect(state.items.map((e) => e.id)).toEqual([8, 3]);
    expect(state.total).toBe(2);
    expect(state.liveCount).toBe(2);

    const untagged = updates(
      updates(undefined, setFilters({ tag: UNTAGGED_LABEL })),
      prependLiveEvents([
        event,
        {
          ...event,
          id: 99,
          matched_watches: [{ ...watch, watch_id: watch.id, tags: [] }],
        },
      ]),
    );
    expect(untagged.items.map((e) => e.id)).toEqual([99]);
  });
  it('preserves incoming events while loading, then appends overlapping pages once', () => {
    let state = updates(undefined, fetchUpdatesInitial.pending('r', undefined));
    state = updates(state, prependLiveEvents([{ ...event, id: 4 }]));
    state = updates(state, fetchUpdatesInitial.fulfilled(page, 'r', undefined));
    expect(state.total).toBe(3);
    state = updates(state, fetchUpdatesMore.pending('next', undefined));
    state = updates(
      state,
      fetchUpdatesMore.fulfilled(
        { ...page, total: 3, items: [event, { ...event, id: 1 }], has_more: false },
        'next',
        undefined,
      ),
    );
    expect(state.items.map((i) => i.id)).toEqual([4, 3, 1]);
    expect(state.hasMore).toBe(false);
  });
  it('discards responses from superseded filters', () => {
    const pending = updates(undefined, fetchUpdatesInitial.pending('old', undefined));
    const filtered = updates(pending, setFilters({ tag: 'other' }));
    expect(updates(filtered, fetchUpdatesInitial.fulfilled(page, 'old', undefined)).items).toEqual(
      [],
    );
  });
});
describe('formatters and metadata', () => {
  it('formats byte ranges and missing dates', () => {
    expect(formatBytes(-1)).toBe('0 B');
    expect(formatBytes(12 * 1024 ** 2)).toBe('12.0 MB');
    expect(formatCount(123456)).toBe('123,456');
    expect(formatTimestamp(null)).toBe('—');
    expect(formatTimeShort(0)).toBe('刚刚');
    const ts = new Date(2025, 0, 2, 3, 4, 5).getTime() / 1000;
    expect(formatTimestamp(ts)).toBe('2025-01-02 03:04');
    expect(formatTimeShort(ts)).toBe('01-02 03:04:05');
  });
  it('normalizes tags and checks format, folder and size before offering Diff', () => {
    expect(splitList('A, B，A, ')).toEqual(['A', 'B']);
    expect(canDiff(event)).toBe(true);
    expect(canDiff({ ...event, ext: 'exe' })).toBe(false);
    expect(canDiff({ ...event, size: 20 * 1024 ** 2 })).toBe(false);
    expect(canDiff({ ...event, is_folder: true })).toBe(false);
  });
});

it('replaces a snapshot row once while retaining distinct live edits of the same item', () => {
  const snapshot = { ...event, id: -event.item_id, source: 'snapshot' };
  let s = updates(undefined, fetchUpdatesInitial.pending('r', undefined));
  s = updates(
    s,
    fetchUpdatesInitial.fulfilled({ ...page, items: [snapshot], live_count: 0 }, 'r', undefined),
  );
  s = updates(s, prependLiveEvents([event]));
  expect(s.items).toEqual([event]);
  expect(s.total).toBe(2);
  s = updates(s, prependLiveEvents([{ ...event, id: 4 }]));
  expect(s.items.map((e) => e.id)).toEqual([4, 3]);
  expect(s.total).toBe(3);
});

describe('split diff helpers and preview modal state', () => {
  it('highlights inline token changes and builds aligned side-by-side rows', () => {
    const inline = diffInlineTokens('Budget: 120000 USD', 'Budget: 150000 USD');
    expect(inline.oldParts.some((p) => p.changed && p.text.includes('120000'))).toBe(true);
    expect(inline.newParts.some((p) => p.changed && p.text.includes('150000'))).toBe(true);

    const split = buildClientSplitRows('a\nold\nc', 'a\nnew\nc\nd', { collapseContext: false });
    expect(split.added).toBe(2);
    expect(split.removed).toBe(1);
    expect(split.rows.find((r) => r.type === 'modified')).toMatchObject({
      old_line: 2,
      new_line: 2,
      old_text: 'old',
      new_text: 'new',
    });
    expect(split.rows.find((r) => r.type === 'added')).toMatchObject({
      old_line: null,
      new_line: 4,
      new_text: 'd',
    });
  });

  it('switches diff modal between preview and split-diff tabs', () => {
    const p = app(undefined, openPreview(42));
    expect(p.activeDiffItemId).toBe(42);
    expect(p.activeDiffTab).toBe('preview');
    const d = app(p, openDiff({ id: 99, tab: 'diff' }));
    expect(d.activeDiffItemId).toBe(99);
    expect(d.activeDiffTab).toBe('diff');
  });
});
