import { createSlice, createAsyncThunk, isAnyOf, type PayloadAction } from '@reduxjs/toolkit';
import type {
  ItemDetailResponse,
  ScopeSummary,
  TreeItem,
  WatchItem,
  SseUpdatePayload,
} from '@watchtower/shared';
import { api, type Ordering } from '@/api/client';
import { setActiveView, toast } from './appSlice';

export interface Column {
  parent: number;
  sourceId?: string;
  tag?: string;
  title: string;
  items: TreeItem[];
  selected?: number;
  total: number;
  more: boolean;
  offset: number;
  pending?: string;
}
type Mode = 'search' | 'recent' | 'large';
interface Finder extends Ordering {
  activeSourceId: string;
  activeScopeKey: string;
  activeTag: string | null;
  columns: Column[];
  focusedColIndex: number;
  selectedItem: TreeItem | null;
  inheritedWatches: WatchItem[];
  searchQuery: string;
  searchResults: TreeItem[];
  smartMode: Mode | null;
  request?: string;
  loading: boolean;
  refreshId?: string;
}
const initialState: Finder = {
  activeSourceId: '',
  activeScopeKey: '',
  activeTag: null,
  columns: [],
  focusedColIndex: 0,
  selectedItem: null,
  inheritedWatches: [],
  sort: 'name',
  order: 'asc',
  filter: 'all',
  searchQuery: '',
  searchResults: [],
  smartMode: null,
  loading: false,
};
type State = { finder: Finder; app: { scopes: ScopeSummary[] } };
const thunk = createAsyncThunk.withTypes<{ state: State }>();
async function column(
  parent: number,
  title: string,
  order: Ordering,
  selected?: TreeItem,
  depth = 300,
  extra?: { sourceId?: string; tag?: string },
): Promise<Column> {
  const items: TreeItem[] = [];
  let page;
  do {
    page = extra?.sourceId || extra?.tag
      ? await api.children(parent, order, items.length, extra)
      : await api.children(parent, order, items.length);
    items.push(...page.items);
  } while (page.has_more && items.length < depth && page.items.length);
  const offset = items.length;
  // Preserve a jump target outside the loaded page without skewing the next offset.
  if (selected && !items.some((i) => i.id === selected.id)) items.unshift(selected);
  return {
    parent,
    sourceId: extra?.sourceId,
    tag: extra?.tag,
    title,
    selected: selected?.id,
    items,
    total: page.total,
    more: page.has_more,
    offset,
  };
}
export const openDrive = thunk(
  'finder/drive',
  async (drive: { source_id: string; label: string; fallbackScope?: ScopeSummary }, ctx) => {
    const col =
      drive.fallbackScope && !drive.fallbackScope.source_id
        ? await column(drive.fallbackScope.root_id, drive.fallbackScope.display_name, ctx.getState().finder)
        : await column(0, drive.label, ctx.getState().finder, undefined, 300, {
            sourceId: drive.source_id,
          });
    return {
      columns: [col],
      activeSourceId: drive.source_id,
      activeScopeKey: drive.fallbackScope?.scope_key ?? '',
      activeTag: null,
      focusedColIndex: 0,
      selectedItem: null,
      inheritedWatches: [],
    };
  },
);
export const openTagDrive = thunk('finder/tagDrive', async (tag: string, ctx) => {
  ctx.dispatch(setActiveView('finder'));
  const col = await column(-1, tag, ctx.getState().finder, undefined, 300, { tag });
  return {
    columns: [col],
    activeSourceId: '',
    activeScopeKey: '',
    activeTag: tag,
    focusedColIndex: 0,
    selectedItem: null,
    inheritedWatches: [],
  };
});
export const openScope = thunk('finder/scope', async (scope: ScopeSummary, ctx) => {
  const columns = [await column(scope.root_id, scope.display_name, ctx.getState().finder)];
  return {
    columns,
    activeSourceId: scope.source_id ?? '',
    activeScopeKey: scope.scope_key,
    activeTag: null,
    focusedColIndex: 0,
    selectedItem: null,
    inheritedWatches: [],
  };
});
export const selectRow = thunk(
  'finder/select',
  async ({ index, item }: { index: number; item: TreeItem }, ctx) => {
    const s = ctx.getState().finder;
    const columns = s.columns.slice(0, index + 1);
    const current = columns[index];
    if (!current) throw new Error('请重新选择目录');
    columns[index] = { ...current, selected: item.id, pending: undefined };
    const [detail, next] = await Promise.all([
      api.item(item.id),
      item.is_folder ? column(item.id, item.name, s) : null,
    ]);
    if (next) columns.push(next);
    return {
      columns,
      focusedColIndex: index,
      selectedItem: detail.item,
      inheritedWatches: detail.inherited_watches,
    };
  },
);
async function buildJumpState(detail: ItemDetailResponse, state: State) {
  const { item, ancestors, inherited_watches } = detail;
  const { app, finder } = state;
  const scope = app.scopes.find((s) => s.scope_key === item.scope_key);
  const scopeRootAncestor = ancestors.find((a) => a.parent_id === 0);
  const rootId = scope?.root_id ?? (item.parent_id === 0 ? item.id : scopeRootAncestor?.id);
  const rootName =
    scope?.display_name ??
    (item.parent_id === 0 ? item.name : (scopeRootAncestor?.name ?? item.scope_key));
  const driveSourceId = scope?.source_id;
  const driveLabel = scope?.source_label ?? driveSourceId ?? rootName;

  if (driveSourceId) {
    const chain = ancestors.filter((a) => a.id !== item.id);
    if (chain[0]?.id === item.parent_id && chain.length > 1) chain.reverse();
    chain.push(item);

    const colSpecs: Array<{
      parent: number;
      title: string;
      selected?: TreeItem;
      extra?: { sourceId?: string };
    }> = [
      {
        parent: 0,
        title: driveLabel,
        selected: chain[0],
        extra: { sourceId: driveSourceId },
      },
    ];
    for (let i = 0; i < chain.length; i += 1) {
      const node = chain[i];
      if (!node?.is_folder) break;
      colSpecs.push({
        parent: node.id,
        title: node.name,
        selected: chain[i + 1],
      });
    }
    const columns = await Promise.all(
      colSpecs.map((spec) => column(spec.parent, spec.title, finder, spec.selected, 300, spec.extra)),
    );
    return {
      columns,
      activeSourceId: driveSourceId,
      activeScopeKey: item.scope_key,
      activeTag: null,
      focusedColIndex: chain.length - 1,
      selectedItem: item,
      inheritedWatches: inherited_watches,
    };
  }

  if (rootId === item.id) {
    return {
      columns: [await column(item.id, rootName, finder)],
      activeSourceId: '',
      activeScopeKey: item.scope_key,
      activeTag: null,
      focusedColIndex: 0,
      selectedItem: item,
      inheritedWatches: inherited_watches,
    };
  }
  const path = ancestors.filter((a) => a.id !== item.id && a.id !== rootId);
  if (path[0]?.id === item.parent_id) path.reverse();
  path.push(item);
  const parents = [
    {
      id: rootId ?? path[0]?.parent_id ?? item.parent_id,
      name: rootName,
    },
    ...path.filter((a) => a.is_folder),
  ];
  const columns = await Promise.all(parents.map((p, i) => column(p.id, p.name, finder, path[i])));
  return {
    columns,
    activeSourceId: '',
    activeScopeKey: item.scope_key,
    activeTag: null,
    focusedColIndex: path.length - 1,
    selectedItem: item,
    inheritedWatches: inherited_watches,
  };
}
export const jumpToItem = thunk('finder/jump', async (id: number, ctx) => {
  ctx.dispatch(setActiveView('finder'));
  const detail = await api.item(id);
  return buildJumpState(detail, ctx.getState());
});
export const jumpToPath = thunk('finder/jumpPath', async (rawPath: string, ctx) => {
  ctx.dispatch(setActiveView('finder'));
  const detail = await api.itemByPath(rawPath, true);
  if (!detail.exact) {
    ctx.dispatch(toast(`原目标已移动或不存在，已定位至最近父目录：${detail.item.path ?? detail.item.name}`));
  }
  return buildJumpState(detail, ctx.getState());
});
export const loadMore = thunk(
  'finder/more',
  async (index: number, ctx) => {
    const s = ctx.getState().finder;
    const c = s.columns[index];
    if (!c) throw new Error('目录已经切换');
    return c.sourceId || c.tag
      ? api.children(c.parent, s, c.offset, { sourceId: c.sourceId, tag: c.tag })
      : api.children(c.parent, s, c.offset);
  },
  {
    condition: (index, ctx) => {
      const col = ctx.getState().finder.columns[index];
      return !!col?.more && !col.pending;
    },
  },
);
export const smartSearch = thunk(
  'finder/search',
  async ({ mode, q = '' }: { mode: Mode; q?: string }) => {
    const result = await (mode === 'search' ? api.search(q) : api[mode]());
    return result.items;
  },
);
export const refreshColumns = thunk(
  'finder/refresh',
  async (p: SseUpdatePayload | undefined, ctx) => {
    const s = ctx.getState().finder;
    const deleted = new Set(p?.deleted_ids);
    // A moved row no longer belongs in the selected chain under its old parent.
    for (const event of p?.events ?? []) {
      if (
        event.parent_id != null &&
        s.columns.some((c) => c.selected === event.item_id && c.parent !== event.parent_id)
      ) {
        deleted.add(event.item_id);
      }
    }
    const stop = s.columns.findIndex((c) => c.selected != null && deleted.has(c.selected));
    const visible = s.columns.slice(0, stop < 0 ? undefined : stop + 1);
    const columns = await Promise.all(
      visible.map((c, i) => {
        if (p && !c.tag && !p.affected_parent_ids.includes(c.parent) && i !== stop) return c;
        return column(
          c.parent,
          c.title,
          s,
          i === stop ? undefined : c.items.find((it) => it.id === c.selected),
          c.offset,
          { sourceId: c.sourceId, tag: c.tag },
        );
      }),
    );
    const detail = stop < 0 && s.selectedItem ? await api.item(s.selectedItem.id) : null;
    return {
      columns,
      selectedItem: detail?.item ?? null,
      inheritedWatches: detail?.inherited_watches ?? [],
      focusedColIndex: stop < 0 ? s.focusedColIndex : stop,
    };
  },
);
const finderSlice = createSlice({
  name: 'finder',
  initialState,
  reducers: {
    setOrdering(s, a: PayloadAction<Partial<Ordering>>) {
      Object.assign(s, a.payload);
      s.request = undefined;
      s.loading = false;
      s.refreshId = undefined;
    },
    setSearchQuery(s, a: PayloadAction<string>) {
      s.searchQuery = a.payload;
      s.smartMode = null;
      s.request = undefined;
      s.loading = false;
    },
    resetFinder() {
      return initialState;
    },
  },
  extraReducers: (b) => {
    b.addCase(loadMore.pending, (s, a) => {
      const c = s.columns[a.meta.arg];
      if (c) {
        c.pending = a.meta.requestId;
        s.refreshId = undefined;
      }
    })
      .addCase(loadMore.fulfilled, (s, a) => {
        const c = s.columns[a.meta.arg];
        if (c?.pending !== a.meta.requestId) return;
        const ids = new Set(c.items.map((i) => i.id));
        c.items.push(...a.payload.items.filter((i) => !ids.has(i.id)));
        c.offset += a.payload.items.length;
        c.more = a.payload.has_more && !!a.payload.items.length;
        c.pending = undefined;
      })
      .addCase(loadMore.rejected, (s, a) => {
        const c = s.columns[a.meta.arg];
        if (c?.pending === a.meta.requestId) c.pending = undefined;
      })
      .addCase(refreshColumns.pending, (s, a) => {
        s.refreshId = a.meta.requestId;
      })
      .addCase(refreshColumns.fulfilled, (s, a) => {
        if (s.refreshId === a.meta.requestId && !s.loading) Object.assign(s, a.payload);
      })
      .addCase(smartSearch.fulfilled, (s, a) => {
        if (s.request === a.meta.requestId) {
          s.searchResults = a.payload;
          s.loading = false;
        }
      })
      .addMatcher(
        isAnyOf(
          openDrive.pending,
          openTagDrive.pending,
          openScope.pending,
          jumpToItem.pending,
          jumpToPath.pending,
          selectRow.pending,
          smartSearch.pending,
        ),
        (s, a) => {
          s.loading = true;
          s.request = a.meta.requestId;
          s.refreshId = undefined;
          s.searchResults = [];
          if (smartSearch.pending.match(a)) {
            s.smartMode = a.meta.arg.mode;
            s.searchQuery = a.meta.arg.q ?? '';
          } else {
            s.smartMode = null;
            s.searchQuery = '';
          }
        },
      )
      .addMatcher(
        isAnyOf(
          openDrive.fulfilled,
          openTagDrive.fulfilled,
          openScope.fulfilled,
          jumpToItem.fulfilled,
          jumpToPath.fulfilled,
          selectRow.fulfilled,
        ),
        (s, a) => {
          if (s.request === a.meta.requestId) {
            Object.assign(s, a.payload);
            s.loading = false;
          }
        },
      )
      .addMatcher(
        isAnyOf(
          openDrive.rejected,
          openTagDrive.rejected,
          openScope.rejected,
          jumpToItem.rejected,
          jumpToPath.rejected,
          selectRow.rejected,
          smartSearch.rejected,
        ),
        (s, a) => {
          if (s.request === a.meta.requestId) s.loading = false;
        },
      );
  },
});
export const { setOrdering, setSearchQuery, resetFinder } = finderSlice.actions;
export default finderSlice.reducer;
