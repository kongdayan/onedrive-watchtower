import type {
  AppSettings,
  AutomationStatus,
  BrowsePathResponse,
  ChildrenResponse,
  CloudVersionsResponse,
  DigestRequest,
  DigestResponse,
  DiscoveredDriveSource,
  DocDiffResult,
  DocPreviewResult,
  DriveSourceConfig,
  DriveSourceSyncStatus,
  InspectSourceResponse,
  ItemDetailResponse,
  LlmConfig,
  NativePickResponse,
  PerfMetrics,
  RootsResponse,
  ScopeSummary,
  SearchResponse,
  SharePointAuthConfig,
  SharePointAuthStatus,
  TagPulseResponse,
  TeamMatrixResponse,
  TeamsMeetingRecord,
  TeamsMeetingsResponse,
  TeamsSearchResponse,
  TeamsTranscriptRecord,
  TreeItem,
  UpdateEvent,
  UpdateFilterOptionsResponse,
  UpdatesPageResponse,
  WatcherStatus,
  WatchItem,
  WebhookConfig,
} from '@watchtower/shared';

export type WatchInput = Pick<
  WatchItem,
  'item_id' | 'tags' | 'description' | 'include_subfolders' | 'silent_days'
>;
export interface Ordering {
  sort: 'name' | 'mtime' | 'size';
  order: 'asc' | 'desc';
  filter: 'all' | 'cloud' | 'local';
}
export interface Filters {
  watchedOnly: boolean;
  modifiedBy: string;
  action: string;
  tag: string;
}
async function request<T>(path: string, method = 'GET', body?: unknown): Promise<T> {
  const response = await fetch('/api/' + path, {
    method,
    headers: body ? { 'Content-Type': 'application/json' } : undefined,
    body: JSON.stringify(body),
  });
  const data = await response.json().catch(() => null);
  if (!response.ok || data == null)
    throw new Error(data?.message || data?.error || '请求失败 (' + response.status + ')');
  return data;
}
function query(path: string, params: Record<string, string | number>) {
  const q = new URLSearchParams();
  for (const [k, v] of Object.entries(params)) q.set(k, String(v));
  return path + '?' + q;
}
export const api = {
  roots: () => request<RootsResponse>('roots'),
  children: (
    parent_id: number,
    { sort, order, filter }: Ordering,
    offset = 0,
    extra?: { sourceId?: string; tag?: string },
  ) => {
    const params: Record<string, string | number> = {
      parent_id,
      sort,
      order,
      filter,
      offset,
      limit: 300,
    };
    if (extra?.sourceId) params.source_id = extra.sourceId;
    if (extra?.tag) params.tag = extra.tag;
    return request<ChildrenResponse>(query('children', params));
  },
  item: (id: number) => request<ItemDetailResponse>('item?id=' + id),
  itemByPath: (path: string, fallbackParent = false) =>
    request<ItemDetailResponse & { exact: boolean }>(
      query('item/by-path', { path, ...(fallbackParent ? { fallback_parent: 1 } : {}) }),
    ),
  search: (q: string, limit = 120) => request<SearchResponse>(query('search', { q, limit })),
  recent: () => request<{ items: TreeItem[] }>('recent?hours=72&limit=120'),
  large: () => request<{ items: TreeItem[] }>('large?min_mb=50&limit=120'),
  watches: () => request<{ items: WatchItem[]; total: number }>('watchlist'),
  save: (body: WatchInput) => request<{ ok: true; watch: WatchItem }>('watchlist', 'POST', body),
  remove: (id: number) => request<{ ok: true }>('watchlist?item_id=' + id, 'DELETE'),
  updates: ({ watchedOnly, modifiedBy, action, tag }: Filters, offset = 0) =>
    request<UpdatesPageResponse>(
      query('updates', {
        offset,
        limit: 100,
        watched_only: +watchedOnly,
        modified_by: modifiedBy,
        action,
        tag,
      }),
    ),
  filters: () => request<UpdateFilterOptionsResponse>('updates/filters'),
  push: (events: (Partial<UpdateEvent> & Pick<UpdateEvent, 'item_id' | 'name' | 'actions'>)[]) =>
    request<{ ok: boolean; inserted: number; watched_matches: number }>('updates/push', 'POST', {
      source: 'simulate',
      events,
    }),
  read: (ids?: number[]) =>
    request<{ ok: true; unread_watched: number }>(
      'updates/read',
      'POST',
      ids ? { ids } : { all: true },
    ),
  status: () => request<WatcherStatus>('watcher/status'),
  perf: () => request<PerfMetrics>('perf'),
  events: () => new EventSource('/api/events'),
  pulse: (days: number, hotspotScope: 'watched' | 'all' = 'watched') =>
    request<TagPulseResponse>(
      query('analytics/tag-pulse', { window_days: days, hotspot_scope: hotspotScope }),
    ),
  matrix: (days: number) =>
    request<TeamMatrixResponse>('analytics/team-matrix?window_days=' + days),
  diff: (id: number) =>
    request<{
      result: DocDiffResult | null;
      supported: boolean;
      reason?: string;
      item?: {
        id: number;
        name: string;
        path: string;
        ext: string;
        size: number;
        modified_by: string;
        materialized: boolean;
        mtime: number;
      };
      has_snapshot?: boolean;
      snapshot_updated_at?: number | null;
      sharepoint_ready?: boolean;
      sharepoint_site_url?: string;
      siblings?: Array<{
        id: number;
        name: string;
        ext: string;
        size: number;
        modified_by: string;
        mtime: number;
      }>;
    }>('diff/' + id),
  versions: (id: number) => request<CloudVersionsResponse>('diff/' + id + '/versions'),
  preview: (id: number) => request<DocPreviewResult>('preview/' + id, 'POST'),
  analyze: (
    id: number,
    body?: {
      mode?: 'auto' | 'sharepoint' | 'local';
      base_version_id?: string;
      target_version_id?: string;
      compare_item_id?: number;
    },
  ) => request<DocDiffResult>('diff/' + id + '/analyze', 'POST', body),
  digest: (body: DigestRequest) => request<DigestResponse>('digest/generate', 'POST', body),
  send: ({ title, markdown }: DigestResponse) =>
    request<{ ok: boolean; status?: number; message: string }>('digest/send-webhook', 'POST', {
      title,
      markdown,
    }),
  automationStatus: () => request<AutomationStatus>('automation/status'),
  runDigestNow: () =>
    request<{
      ok: boolean;
      status?: number;
      message: string;
      title?: string;
      stats?: DigestResponse['stats'];
      automation_status?: AutomationStatus;
    }>('automation/run-digest-now', 'POST', {}),
  settings: () => request<AppSettings>('settings'),
  updateSettings: (body: Partial<AppSettings>) => request<AppSettings>('settings', 'PUT', body),
  testSharePoint: (body: { siteUrl?: string; sharepoint?: Partial<SharePointAuthConfig> }) =>
    request<{
      ok: boolean;
      auth_failed?: boolean;
      site_title?: string;
      user_title?: string;
      user_email?: string;
      message: string;
    }>('settings/sharepoint/test', 'POST', body),
  sharepointStatus: () => request<SharePointAuthStatus>('settings/sharepoint/status'),
  checkSharePoint: () => request<SharePointAuthStatus>('settings/sharepoint/check', 'POST', {}),
  testLlm: (body: { llm?: Partial<LlmConfig> }) =>
    request<{ ok: boolean; message: string; latency_ms?: number }>('settings/llm/test', 'POST', body),
  testWebhook: (body: { webhook?: Partial<WebhookConfig> }) =>
    request<{ ok: boolean; status?: number; message: string }>(
      'settings/webhook/test',
      'POST',
      body,
    ),
  discover: () => request<{ sources: DiscoveredDriveSource[] }>('settings/discover'),
  inspectSource: (source: Partial<DriveSourceConfig>) =>
    request<InspectSourceResponse>('settings/inspect-source', 'POST', source),
  browsePath: (params: { path?: string; mode?: 'dir' | 'file'; exts?: string[] }) => {
    const q: Record<string, string> = {};
    if (params.path) q.path = params.path;
    if (params.mode) q.mode = params.mode;
    if (params.exts?.length) q.exts = params.exts.join(',');
    return request<BrowsePathResponse>(
      Object.keys(q).length ? query('settings/browse', q) : 'settings/browse',
    );
  },
  pickNativePath: (body: { mode: 'dir' | 'file'; defaultPath?: string; prompt?: string }) =>
    request<NativePickResponse>('settings/pick-native', 'POST', body),
  sourceStatuses: () => request<{ sources: DriveSourceSyncStatus[] }>('settings/sources/status'),
  rebuild: () =>
    request<{ ok: boolean; duration_ms: number; total_nodes: number; scopes: ScopeSummary[] }>(
      'snapshot/rebuild',
      'POST',
    ),
  rebuildSource: (sourceId: string) =>
    request<{
      ok: boolean;
      source_id: string;
      duration_ms: number;
      source_nodes: number;
      synced_at: number;
      total_nodes: number;
      scopes: ScopeSummary[];
    }>('snapshot/rebuild/' + encodeURIComponent(sourceId), 'POST'),
  teamsMeetings: () => request<TeamsMeetingsResponse>('teams/meetings'),
  searchTeams: (q: string, limit = 30) =>
    request<TeamsSearchResponse>(query('teams/search', { q, limit })),
  scanTeams: (indexedDbPath?: string) =>
    request<TeamsMeetingsResponse>(
      'teams/scan',
      'POST',
      indexedDbPath ? { indexedDbPath } : {},
    ),
  updateTeamsTags: (id: string, body: { tags: string[]; apply_to_series?: boolean }) =>
    request<{
      ok: true;
      meeting: TeamsMeetingRecord;
      tags: string[];
      apply_to_series: boolean;
      series_key: string;
      affected_count: number;
    }>('teams/meetings/' + encodeURIComponent(id) + '/tags', 'PUT', body),
  teamsTranscript: (id: string) =>
    request<{ meeting: TeamsMeetingRecord; transcript: TeamsTranscriptRecord | null }>(
      'teams/meetings/' + encodeURIComponent(id) + '/transcript',
    ),
  importTeamsTranscript: (
    id: string,
    body: { content: string; format?: 'vtt' | 'text'; source?: 'import' | 'paste' },
  ) =>
    request<{ ok: true; transcript: TeamsTranscriptRecord }>(
      'teams/meetings/' + encodeURIComponent(id) + '/transcript',
      'POST',
      body,
    ),
  fetchTeamsTranscript: (id: string) =>
    request<{ ok: true; transcript: TeamsTranscriptRecord }>(
      'teams/meetings/' + encodeURIComponent(id) + '/transcript/fetch',
      'POST',
      {},
    ),
  summarizeTeamsTranscript: (id: string) =>
    request<{ ok: true; transcript: TeamsTranscriptRecord }>(
      'teams/meetings/' + encodeURIComponent(id) + '/transcript/summarize',
      'POST',
      {},
    ),
};
