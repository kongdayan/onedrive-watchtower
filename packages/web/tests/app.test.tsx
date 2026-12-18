import { act } from 'react';
import { createRoot } from 'react-dom/client';
import { Provider } from 'react-redux';
import { it, expect, vi } from 'vitest';
import { App } from '@/App';
import { store } from '@/store';
const file = {
  item_id: 5,
  id: 5,
  parent_id: 1,
  scope_key: 'a',
  name: 'report.md',
  path: '/report.md',
  ext: 'md',
  is_folder: 0,
  actions: ['内容变更'],
  size: 100,
  modified_by: 'Ada',
};
const watch = {
  id: 2,
  item_id: 5,
  name: file.name,
  path: file.path,
  tags: ['设计'],
  is_folder: false,
  description: '验收',
  silent_days: 7,
};
const scope = {
  scope_key: 'a',
  root_id: 1,
  display_name: '团队云盘',
  total_files: 1,
  total_size: 100,
  cloud_only_files: 1,
};
const settings = {
  driveSources: [],
  defaultSilentDays: 7,
  hotspotWindowHours: 48,
  hotspotMinEdits: 3,
  maxDiffFileSizeMb: 20,
  llm: { enabled: false, baseUrl: '', model: '', apiKey: '' },
  webhook: { enabled: false, url: '', provider: 'generic' },
  autoEvictAfterDiff: true,
};
const event = { ...file, id: 100, is_watched: true, matched_watches: [{ ...watch, watch_id: 2 }] };
const responses: Record<string, unknown> = {
  '/api/roots': { scopes: [scope], meta: {}, unread_watched: 0, watcher: { online: true } },
  '/api/settings': settings,
  '/api/settings/discover': {
    sources: [
      {
        id: 'one',
        adapter: 'generic-filesystem',
        label: 'Business1',
        mountRootPath: '/data',
        status: 'ready',
        detectedRootFolders: [],
      },
    ],
  },
  '/api/watchlist': { items: [watch] },
  '/api/analytics/tag-pulse': {
    window_days: 7,
    summary: { total_watched_items: 1 },
    tags: [
      {
        tag: '设计',
        watched_names: [file.name],
        active_members: ['Ada'],
        recent_files: [file],
        window_changes: 1,
        window_edits: 1,
        window_creates: 0,
      },
    ],
    hotspots: [],
    silent_alerts: [],
  },
  '/api/analytics/team-matrix': {
    window_days: 7,
    members: [{ name: 'Ada', total_changes: 1 }],
    tags: ['设计'],
    cells: [{ member: 'Ada', tag: '设计', change_count: 1, file_count: 1, top_files: [file] }],
  },
  '/api/updates': { items: [event], total: 1, live_count: 1, has_more: false },
  '/api/updates/filters': { actions: [], modifiers: [] },
  '/api/diff/5': { supported: true, result: null },
  '/api/diff/5/analyze': {
    ...file,
    summary: { mode: 'heuristic', core_change: '补充范围' },
    diff_lines: [{ type: 'added', text: '新行' }],
    evicted_after_read: true,
  },
  '/api/children': { items: [file], total: 1, has_more: false },
  '/api/item': { item: file, ancestors: [], inherited_watches: [] },
  '/api/digest/generate': {
    title: '简报',
    markdown: '# 团队简报\n\n- **AI\\_at\\_SJ.xlsx** · Ada',
    stats: { tags_covered: 1, total_changes: 1, contributors: 1, silent_alerts: 0 },
  },
};
it('navigates the seven views, gates analysis, handles SSE and sends the expected requests', async () => {
  const requests: string[] = [];
  const bodies = new Map<string, unknown>();
  const stream = new EventTarget();
  vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true);
  vi.stubGlobal(
    'ResizeObserver',
    class {
      observe() {}
      disconnect() {}
      unobserve() {}
    },
  );
  vi.stubGlobal(
    'EventSource',
    class {
      addEventListener = stream.addEventListener.bind(stream);
      close() {}
    },
  );
  vi.stubGlobal('fetch', async (url: string, options: RequestInit) => {
    requests.push((options.method ?? 'GET') + ' ' + url);
    const path = url.split('?')[0] ?? '';
    if (typeof options.body === 'string') bodies.set(path, JSON.parse(options.body));
    if (path === '/api/updates/push')
      return { ok: true, json: async () => ({ ok: true, inserted: 1, watched_matches: 1 }) };
    return { ok: true, json: async () => responses[path] };
  });
  const el = document.createElement('div');
  document.body.append(el);
  const root = createRoot(el);
  async function click(selector: string, text = '') {
    const button = [...document.querySelectorAll<HTMLButtonElement>(selector)].find((b) =>
      b.textContent?.includes(text),
    );
    if (!button) throw new Error('Missing ' + selector + ' ' + text);
    await act(async () => button.click());
  }
  try {
    await act(async () =>
      root.render(
        <Provider store={store}>
          <App />
        </Provider>,
      ),
    );
    expect(el.textContent).toContain('Tag 业务脉搏');
    await click('main button', 'report.md');
    expect(requests).toContain('GET /api/diff/5');
    expect(requests).not.toContain('POST /api/diff/5/analyze');
    await click('[role=dialog] button', '按需读取');
    expect(document.body.textContent).toContain('补充范围');
    await click('[role=dialog] button', '关闭');
    await click('main button', '查看该 Tag');
    expect(requests.some((r) => r.includes('tag=' + encodeURIComponent('设计')))).toBe(true);
    await act(async () => {
      const e = { ...event, id: 101 };
      stream.dispatchEvent(
        new MessageEvent('update', {
          data: JSON.stringify({ events: [e], watched_alerts: [e], unread_watched: 1 }),
        }),
      );
    });
    expect(store.getState().updates.items).toHaveLength(2);
    expect(el.textContent).toContain('验收');
    await click('tbody button', 'report.md');
    expect(el.textContent).toContain('内容哈希');
    await click('main button', '编辑关注');
    expect(document.querySelector('textarea')?.value).toBe('验收');
    await click('[role=dialog] button', '取消');
    await click('nav button', '团队热力矩阵');
    await click('tbody button', '1');
    expect(document.querySelector('[role=dialog]')?.textContent).toContain('report.md');
    await click('[role=dialog] button', '关闭');
    await click('nav button', '周报');
    await click('main button', '生成简报');
    expect(el.textContent).toContain('团队简报');
    expect(el.textContent).toContain('AI_at_SJ.xlsx');
    expect(el.textContent).not.toContain('AI\\_at\\_SJ');
    await click('nav button', '已关注列表');
    expect(el.textContent).toContain('7 天无更新告警');
    await click('nav button', '数据源与配置');
    await click('main button', '测试通知');
    expect(bodies.get('/api/updates/push')).toMatchObject({
      source: 'simulate',
      events: [{ item_id: 5 }],
    });
    await click('main button', '自动探测');
    await click('main button', '应用此配置');
    expect(document.querySelector('input[value="/data"]')).toBeTruthy();
    await click('main button', '保存配置');
    expect(requests).toContain('PUT /api/settings');
    expect(bodies.get('/api/settings')).toMatchObject({
      driveSources: [{ id: 'one', mountRootPath: '/data', enabled: true }],
    });
  } finally {
    await act(async () => root.unmount());
    el.remove();
    vi.unstubAllGlobals();
  }
});

it('observes the fiftieth row from the end and appends the next hundred without resetting scroll', async () => {
  const el = document.createElement('div');
  document.body.append(el);
  const root = createRoot(el);
  const { LiveUpdatesView } = await import('@/views/LiveUpdatesView');
  const offsets: number[] = [];
  let intersect: () => void = () => {
    throw new Error('No observer');
  };
  let observed: Element | undefined;
  vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true);
  vi.stubGlobal(
    'IntersectionObserver',
    class {
      constructor(callback: (entries: { isIntersecting: boolean }[]) => void) {
        intersect = () => callback([{ isIntersecting: true }]);
      }
      observe(row: Element) {
        observed = row;
      }
      disconnect() {}
    },
  );
  const rect = vi
    .spyOn(HTMLTableRowElement.prototype, 'getBoundingClientRect')
    .mockReturnValue(new DOMRect(0, 500, 100, 40));
  vi.stubGlobal('fetch', async (url: string) => {
    if (url === '/api/updates/filters') return { ok: true, json: async () => responses[url] };
    const offset = Number(new URL(url, 'https://test.invalid').searchParams.get('offset'));
    offsets.push(offset);
    return {
      ok: true,
      json: async () => ({
        items: Array.from({ length: 100 }, (_, i) => ({ ...event, id: i + offset })),
        total: 200,
        live_count: 200,
        has_more: offset === 0,
      }),
    };
  });
  try {
    await act(async () =>
      root.render(
        <Provider store={store}>
          <LiveUpdatesView />
        </Provider>,
      ),
    );
    const rows = el.querySelectorAll('tbody tr');
    expect(rows).toHaveLength(100);
    expect(observed).toBe(rows[50]);
    const scroll = el.querySelector('table')!.parentElement!;
    scroll.scrollTop = 320;
    await act(async () => {
      intersect();
      intersect();
    });
    expect(offsets).toEqual([0, 100]);
    expect(el.querySelectorAll('tbody tr')).toHaveLength(200);
    expect(scroll.scrollTop).toBe(320);
  } finally {
    await act(async () => root.unmount());
    el.remove();
    rect.mockRestore();
    vi.unstubAllGlobals();
  }
});
