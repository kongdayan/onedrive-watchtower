import { configureStore } from '@reduxjs/toolkit';
import { it, expect, vi } from 'vitest';
import finder, { jumpToItem, loadMore, refreshColumns } from '@/store/finderSlice';
import app from '@/store/appSlice';
import { api } from '@/api/client';
import type { TreeItem, SseUpdatePayload } from '@watchtower/shared';
const file: TreeItem = {
  id: 500,
  parent_id: 2,
  scope_key: 'a',
  is_folder: 0,
  name: 'test.md',
  ext: 'md',
  size: 1024,
  direct_children: 0,
  total_files: 0,
  total_folders: 0,
  cloud_only_files: 0,
  materialized: 0,
  ctime: 1,
  mtime: 1,
  last_change: 1,
  last_action: '新建',
  uti: '',
  content_hash: '',
  etag: '',
  modified_by: 'Ana',
  created_by: 'Ana',
  shared_item: 0,
  irm_encrypted: 0,
  media_width: null,
  media_height: null,
  media_duration: null,
};
const folder = { ...file, is_folder: 1, name: 'folder', parent_id: 1, id: 2 };
it('pins a distant file, keeps server offsets, deduplicates pages and clears a deleted selection', async () => {
  const store = configureStore({ reducer: { app, finder } });
  let deleted = false;
  const detail = vi
    .spyOn(api, 'item')
    .mockResolvedValue({ item: file, ancestors: [folder], inherited_watches: [] });
  const children = vi
    .spyOn(api, 'children')
    .mockImplementation(async (parent_id, _ordering, offset = 0) => {
      if (parent_id === 1) return { parent_id, total: 1, offset, items: [folder], has_more: false };
      const items = offset
        ? deleted
          ? []
          : [file]
        : Array.from({ length: 300 }, (_, i) => ({ ...file, id: i + 10 }));
      return {
        parent_id,
        total: deleted ? 300 : 301,
        offset,
        items,
        has_more: !deleted && !offset,
      };
    });
  try {
    await store.dispatch(jumpToItem(500)).unwrap();
    const state = () => store.getState().finder;
    expect(state().columns[1]?.items[0]?.id).toBe(500);
    expect(state().columns[1]?.offset).toBe(300);
    await store.dispatch(loadMore(1)).unwrap();
    expect(children).toHaveBeenLastCalledWith(2, expect.objectContaining({ filter: 'all' }), 300);
    expect(state().columns[1]?.items).toHaveLength(301);
    expect(state().columns[1]?.more).toBe(false);
    deleted = true;
    children.mockClear();
    const update: SseUpdatePayload = {
      events: [],
      watched_alerts: [],
      tree_changed: true,
      deleted_ids: [500],
      affected_parent_ids: [2],
      pushed_at: 1,
      unread_watched: 0,
    };
    await store.dispatch(refreshColumns(update)).unwrap();
    expect(children).toHaveBeenCalledTimes(1);
    expect(state().selectedItem).toBeNull();
    expect(state().columns[1]?.items).toHaveLength(300);
  } finally {
    children.mockRestore();
    detail.mockRestore();
  }
});
