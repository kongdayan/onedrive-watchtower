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
  '/api/automation/status': {
    last_digest_run_at: null,
    last_digest_date_key: '',
    last_digest_ok: null,
    last_digest_message: '',
    auto_diff_queue_size: 0,
    auto_diff_completed: 2,
    auto_diff_failed: 0,
  },
  '/api/settings/discover': {
    sources: [
      {
        id: 'one',
        adapter: 'generic-filesystem',
        label: 'Business1',
        mountRootPath: '/data',
        status: 'ready',
        detectedRootFolders: ['Alpha Docs', 'Beta Lab'],
      },
    ],
  },
  '/api/settings/inspect-source': {
    rootFolders: ['Alpha Docs', 'Beta Lab'],
    itemCountEstimate: 42,
    sourceUsed: 'filesystem',
  },
  '/api/settings/browse': {
    current: '/data',
    parent: '/',
    entries: [{ name: 'Alpha Docs', path: '/data/Alpha Docs', is_dir: true, is_hidden: false }],
    shortcuts: [{ label: '主目录 (~)', path: '/data' }],
    can_native_pick: false,
  },
  '/api/snapshot/rebuild/one': {
    ok: true,
    source_id: 'one',
    duration_ms: 42,
    source_nodes: 12,
    synced_at: 1796371400,
    total_nodes: 12,
    scopes: [scope],
  },
  '/api/search': {
    items: [file],
    truncated: false,
    elapsed_ms: 4.2,
  },
  '/api/teams/search': {
    items: [
      {
        id: 'm1',
        title: 'weekly project sync',
        file_title: 'weekly project sync-20261204.mp4',
        conv_topic: 'project sync',
        timestamp: '2026-12-04T08:02:38Z',
        timestamp_ms: Date.parse('2026-12-04T08:02:38Z'),
        duration: '1:28:18',
        duration_sec: 5298,
        content_types: 'Recording+Transcript',
        transcript_status: 'available',
        organizer: 'Alex Chen',
        organizer_id: 'org1',
        initiator: 'Alex Chen',
        storage_owner: 'Alex Chen',
        storage_type: 'MeetingOrganizerOneDrive',
        storage_bucket: 'OtherUserOneDrive',
        tenant_label: '',
        recording_share_url: 'https://contoso-my.sharepoint.com/:v:/p/alex_chen/IQ1',
        recording_web_url: '',
        teams_recap_url: 'https://teams.microsoft.com/l/meetingrecap?driveId=b1&driveItemId=m1',
        transcript_api_url: 'https://contoso-my.sharepoint.com/personal/a/_api/v2.1/content',
        transcript_list_api_url: '',
        transcript_id: 'tr1',
        notes_url: '',
        meeting_join_url: '',
        drive_id: 'b1',
        drive_item_id: 'm1',
        call_id: 'c1',
        ical_uid: '',
        conversation_id: '',
        sources: ['replychains-2'],
        has_local_transcript: false,
      },
    ],
    elapsed_ms: 1.5,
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
  '/api/diff/5': { supported: true, result: null, item: file },
  '/api/diff/5/analyze': {
    ...file,
    summary: { mode: 'heuristic', core_change: '补充范围' },
    diff_lines: [{ type: 'added', text: '新行' }],
    evicted_after_read: true,
  },
  '/api/children': { items: [file], total: 1, has_more: false },
  '/api/item': { item: file, ancestors: [], inherited_watches: [] },
  '/api/item/by-path': { item: file, ancestors: [], inherited_watches: [], exact: true },
  '/api/digest/generate': {
    title: '简报',
    markdown: '# 团队简报\n\n- **Team\\_Plan\\_Q1.xlsx** · Ada',
    stats: { tags_covered: 1, total_changes: 1, contributors: 1, silent_alerts: 0 },
  },
  '/api/teams/meetings': {
    items: [
      {
        id: 'm1',
        title: 'weekly project sync',
        file_title: 'weekly project sync-20261204.mp4',
        conv_topic: 'project sync',
        timestamp: '2026-12-04T08:02:38Z',
        timestamp_ms: Date.parse('2026-12-04T08:02:38Z'),
        duration: '1:28:18',
        duration_sec: 5298,
        content_types: 'Recording+Transcript',
        transcript_status: 'available',
        organizer: 'Alex Chen',
        organizer_id: 'org1',
        initiator: 'Alex Chen',
        storage_owner: 'Alex Chen',
        storage_type: 'MeetingOrganizerOneDrive',
        storage_bucket: 'OtherUserOneDrive',
        tenant_label: '',
        recording_share_url: 'https://contoso-my.sharepoint.com/:v:/p/alex_chen/IQ1',
        recording_web_url: '',
        teams_recap_url: 'https://teams.microsoft.com/l/meetingrecap?driveId=b1&driveItemId=m1',
        transcript_api_url: 'https://contoso-my.sharepoint.com/personal/a/_api/v2.1/content',
        transcript_list_api_url: '',
        transcript_id: 'tr1',
        notes_url: '',
        meeting_join_url: '',
        drive_id: 'b1',
        drive_item_id: 'm1',
        call_id: 'c1',
        ical_uid: '',
        conversation_id: '',
        sources: ['replychains-2'],
        has_local_transcript: false,
      },
    ],
    total: 1,
    last_scanned_at: 1796371358,
    indexed_db_path: '/mock/teams',
    detected_path: '/mock/teams',
    stats: {
      total: 1,
      with_recording: 1,
      available_transcripts: 1,
      recap_pending: 0,
      recording_only: 0,
      local_interpreted: 0,
      by_bucket: { OtherUserOneDrive: 1 },
    },
  },
  '/api/teams/meetings/m1/transcript': {
    meeting: {
      id: 'm1',
      title: 'weekly project sync',
      file_title: 'weekly project sync-20261204.mp4',
      conv_topic: 'project sync',
      timestamp: '2026-12-04T08:02:38Z',
      timestamp_ms: Date.parse('2026-12-04T08:02:38Z'),
      duration: '1:28:18',
      duration_sec: 5298,
      content_types: 'Recording+Transcript',
      transcript_status: 'available',
      organizer: 'Alex Chen',
      organizer_id: 'org1',
      initiator: 'Alex Chen',
      storage_owner: 'Alex Chen',
      storage_type: 'MeetingOrganizerOneDrive',
      storage_bucket: 'OtherUserOneDrive',
      tenant_label: '',
      recording_share_url: 'https://contoso-my.sharepoint.com/:v:/p/alex_chen/IQ1',
      recording_web_url: '',
      teams_recap_url: 'https://teams.microsoft.com/l/meetingrecap?driveId=b1&driveItemId=m1',
      transcript_api_url: 'https://contoso-my.sharepoint.com/personal/a/_api/v2.1/content',
      transcript_list_api_url: '',
      transcript_id: 'tr1',
      notes_url: '',
      meeting_join_url: '',
      drive_id: 'b1',
      drive_item_id: 'm1',
      call_id: 'c1',
      ical_uid: '',
      conversation_id: '',
      sources: ['replychains-2'],
      has_local_transcript: false,
    },
    transcript: null,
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
  let openStream: (() => void) | undefined;
  vi.stubGlobal(
    'EventSource',
    class {
      addEventListener = stream.addEventListener.bind(stream);
      set onopen(fn: () => void) {
        openStream = fn;
      }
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
    await act(async () => openStream?.());
    expect(el.textContent).toContain('实时同步中');
    expect(el.textContent).not.toContain('监听在线');
    await click('main button', 'report.md');
    expect(requests).toContain('GET /api/diff/5');
    expect(requests).not.toContain('POST /api/diff/5/analyze');
    expect(window.location.search).toContain('diff=/report.md');
    // Pressing Cmd+K while a file diff is open and picking a Teams meeting must close the old diff
    await act(async () => {
      window.dispatchEvent(new KeyboardEvent('keydown', { key: 'k', metaKey: true, bubbles: true }));
    });
    const stackedInput = document.querySelector<HTMLInputElement>('#command-search-input');
    expect(stackedInput).toBeTruthy();
    await act(async () => {
      const setter = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')?.set;
      setter?.call(stackedInput, 'weekly');
      stackedInput?.dispatchEvent(new Event('input', { bubbles: true }));
    });
    await act(async () => {
      await new Promise((r) => setTimeout(r, 200));
    });
    const meetingOpt = [...document.querySelectorAll<HTMLElement>('[role=option]')].find((n) =>
      n.textContent?.includes('weekly project sync'),
    );
    expect(meetingOpt).toBeTruthy();
    await act(async () => meetingOpt?.click());
    expect(store.getState().app.activeDiffItemId).toBeNull();
    expect(store.getState().teams.activeMeetingId).toBe('m1');
    // Press Cmd+K again while Teams dialog is open and jump to file -> closes Teams dialog cleanly
    await act(async () => {
      window.dispatchEvent(new KeyboardEvent('keydown', { key: 'k', metaKey: true, bubbles: true }));
    });
    await act(async () => {
      await new Promise((r) => setTimeout(r, 200));
    });
    const fileOpt = [...document.querySelectorAll<HTMLElement>('[role=option]')].find((n) =>
      n.textContent?.includes('report.md'),
    );
    expect(fileOpt).toBeTruthy();
    await act(async () => fileOpt?.click());
    expect(store.getState().teams.activeMeetingId).toBeNull();
    expect(store.getState().app.activeView).toBe('finder');

    // Return to pulse via keyboard chord G + P and verify analyze flow
    await act(async () => {
      window.dispatchEvent(new KeyboardEvent('keydown', { key: 'g', bubbles: true }));
    });
    await act(async () => {
      window.dispatchEvent(new KeyboardEvent('keydown', { key: 'p', bubbles: true }));
    });
    expect(store.getState().app.activeView).toBe('pulse');
    await click('main button', 'report.md');
    await click('[role=dialog] button', '按需读取');
    expect(document.body.textContent).toContain('补充范围');
    await click('[role=dialog] button', '关闭');
    expect(window.location.search).not.toContain('diff=');
    await click('main button', '查看该 Tag');
    expect(requests.some((r) => r.includes('tag=' + encodeURIComponent('设计')))).toBe(true);
    expect(window.location.pathname).toBe('/updates');
    await act(async () => {
      const e = { ...event, id: 101 };
      stream.dispatchEvent(
        new MessageEvent('update', {
          data: JSON.stringify({ events: [e], watched_alerts: [e], unread_watched: 1 }),
        }),
      );
      stream.dispatchEvent(
        new MessageEvent('event_enriched', {
          data: JSON.stringify({
            event_id: 101,
            item_id: 5,
            diff_summary: '新增 Q1 预算评审结论并将发布顺延一周',
            diff_risk: '交付日期顺延 7 天',
            diff_mode: 'llm',
          }),
        }),
      );
    });
    expect(el.textContent).toContain('新增 Q1 预算评审结论并将发布顺延一周');
    expect(el.textContent).toContain('交付日期顺延 7 天');
    expect(store.getState().updates.items).toHaveLength(2);
    expect(el.textContent).toContain('验收');
    await click('tbody button', 'report.md');
    expect(el.textContent).toContain('内容哈希');
    expect(window.location.pathname).toBe('/finder');
    expect(window.location.search).toContain('path=/report.md');
    // Finder no longer duplicates the global search input
    expect(document.querySelector('#global-search')).toBeNull();
    // Header unified command search opens without switching away and searches both OneDrive + Teams
    await click('header button', '搜索云盘文件');
    const cmdInput = document.querySelector<HTMLInputElement>('#command-search-input');
    expect(cmdInput).toBeTruthy();
    await act(async () => {
      const setter = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')?.set;
      setter?.call(cmdInput, 'weekly');
      cmdInput?.dispatchEvent(new Event('input', { bubbles: true }));
    });
    await act(async () => {
      await new Promise((r) => setTimeout(r, 220));
    });
    const searchDialogText = document.querySelector('[role=dialog]')?.textContent ?? '';
    expect(searchDialogText).toContain('report.md');
    expect(searchDialogText).toContain('weekly project sync');
    await click('[role=dialog] button', '关闭');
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
    expect(el.textContent).toContain('Team_Plan_Q1.xlsx');
    expect(el.textContent).not.toContain('Team\\_Plan\\_Q1');
    await click('nav button', 'Teams 会议');
    expect(el.textContent).toContain('weekly project sync');
    expect(el.textContent).toContain('有 Transcript');
    await click('main button', '解读 / 详情');
    expect(document.querySelector('[role=dialog]')?.textContent).toContain('打开 SharePoint 在线回放页');
    await click('[role=dialog] button', '关闭');
    await click('nav button', '已关注列表');
    expect(el.textContent).toContain('7 天无更新告警');
    // Single-key `U` inside Watchlist jumps straight to Live Updates (watchedOnly)
    await act(async () => {
      window.dispatchEvent(new KeyboardEvent('keydown', { key: 'u', bubbles: true }));
    });
    expect(store.getState().app.activeView).toBe('updates');
    expect(store.getState().updates.watchedOnly).toBe(true);
    // `?` opens keyboard shortcuts guide
    await act(async () => {
      window.dispatchEvent(new KeyboardEvent('keydown', { key: '?', bubbles: true }));
    });
    expect(document.querySelector('[role=dialog]')?.textContent).toContain('键盘快捷键指南');
    await click('[role=dialog] button', '关闭');
    await click('nav button', '数据源与配置');
    // Settings defaults to Sources sub-page (/settings/sources) and never uses <form> or type="password"
    expect(window.location.pathname).toBe('/settings/sources');
    expect(document.querySelector('form')).toBeNull();
    expect(document.querySelector('input[type="password"]')).toBeNull();
    expect(el.textContent).toContain('SharePoint 云端历史版本');
    await click('main button', '自动探测');
    await click('main button', '应用此配置');
    expect(document.querySelector('input[value="/data"]')).toBeTruthy();
    await act(async () => {
      await new Promise((r) => setTimeout(r, 180));
    });
    await click('main button', 'Alpha Docs');
    await click('main button', '同步此云盘');
    expect(requests).toContain('PUT /api/settings');
    expect(requests).toContain('POST /api/snapshot/rebuild/one');
    expect(bodies.get('/api/settings')).toMatchObject({
      driveSources: [
        {
          id: 'one',
          mountRootPath: '/data',
          enabled: true,
          includeRootFolders: ['Alpha Docs'],
        },
      ],
    });
    // Switch across the remaining independent Settings pages: Teams, Automation, General
    await click('main nav button', 'Teams 会议');
    expect(window.location.pathname).toBe('/settings/teams');
    expect(el.textContent).toContain('Teams 本地会议缓存');
    await click('main nav button', '推送自动化');
    expect(window.location.pathname).toBe('/settings/automation');
    expect(el.textContent).toContain('自动化智能与定时推送');
    expect(document.querySelector('form')).toBeNull();
    expect(document.querySelector('input[type="password"]')).toBeNull();
    await click('main nav button', '系统常规');
    expect(window.location.pathname).toBe('/settings/general');
    expect(el.textContent).toContain('分析与内容 Diff 规则');
    await click('main button', '测试通知');
    expect(bodies.get('/api/updates/push')).toMatchObject({
      source: 'simulate',
      events: [{ item_id: 5 }],
    });
    // Left sidebar macOS-style Tag Drive quick-switch
    await click('nav button', '设计');
    expect(store.getState().app.activeView).toBe('finder');
    expect(store.getState().finder.activeTag).toBe('设计');
    expect(window.location.search).toContain('tag=' + encodeURIComponent('设计'));

    // SharePoint auth expiry SSE triggers top alert bar + bell popover card -> 1-click to /settings/sources
    await act(async () => {
      stream.dispatchEvent(
        new MessageEvent('sharepoint_auth_changed', {
          data: JSON.stringify({
            state: 'expired',
            auth_mode: 'cookie',
            expires_at: 1797600000,
            expires_source: 'fedauth_xml',
            remaining_sec: 0,
            last_checked_at: 1797600100,
            last_renewed_at: null,
            message: 'SharePoint 登录态已过期，请重新复制 Cookie',
          }),
        }),
      );
    });
    const spAlert = el.querySelector('[role="alert"]');
    expect(spAlert?.textContent).toContain('SharePoint 登录态已过期');
    // Check bell notification center also surfaces SharePoint alert card
    await click('header button[aria-label="通知"]');
    expect(document.body.textContent).toContain('立即更新 Cookie');
    await click('[role="alert"] button', '前往更新 Cookie');
    expect(store.getState().app.activeView).toBe('settings');
    expect(store.getState().app.settingsSection).toBe('sources');
    expect(window.location.pathname).toBe('/settings/sources');
    expect(el.textContent).toContain('立即巡检');

    // Toggle UI language live from Simplified Chinese -> English -> back to Chinese
    await click('header button[aria-label="切换界面语言"]');
    expect(el.textContent).toContain('Tag Pulse');
    expect(el.textContent).toContain('Drive Explorer');
    expect(el.textContent).toContain('Teams Meetings');
    expect(el.textContent).toContain('Live Sync');
    await click('header button[aria-label="Switch language"]');
    expect(el.textContent).toContain('业务脉搏');
    expect(el.textContent).toContain('实时同步中');
  } finally {
    await act(async () => root.unmount());
    el.remove();
    window.history.replaceState(null, '', '/');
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

it('renders PPTX non-text structural changes banner in SplitDiffViewer', async () => {
  const { SplitDiffViewer } = await import('@/components/SplitDiffViewer');
  const el = document.createElement('div');
  document.body.append(el);
  const root = createRoot(el);
  vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true);
  try {
    await act(async () =>
      root.render(
        <SplitDiffViewer
          fileName="org.pptx"
          splitRows={[
            {
              type: 'context',
              old_line: 1,
              new_line: 1,
              old_text: 'Same Title',
              new_text: 'Same Title',
            },
          ]}
          addedLines={0}
          removedLines={0}
          hasPreviousSnapshot={true}
          structuralChanges={[
            {
              category: 'label',
              label: '密级标签变更',
              detail: 'Microsoft Purview 密级标签已更新（启用 / 重新打标）',
            },
          ]}
        />,
      ),
    );
    expect(el.textContent).toContain('检测到 1 项非文本 / 结构变更');
    expect(el.textContent).toContain('密级标签变更');
    expect(el.textContent).toContain('Microsoft Purview');
  } finally {
    await act(async () => root.unmount());
    el.remove();
    vi.unstubAllGlobals();
  }
});
