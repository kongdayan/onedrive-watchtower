export const UNTAGGED_LABEL = '未分类';

export type DriveAdapterType =
  | 'macos-onedrive-dbfs'
  | 'sync-engine-only'
  | 'generic-filesystem';

export interface DriveSourceConfig {
  id: string;
  label: string;
  adapter: DriveAdapterType;
  enabled: boolean;
  /** macOS OneDrive dbfs.db absolute path (for macos-onedrive-dbfs) */
  dbfsPath?: string;
  /** OneDrive SyncEngineDatabase.db absolute path (optional metadata enrichment or sync-engine-only) */
  syncDbPath?: string;
  /** Local cloud mount / folder path (for on-demand diff reading or generic-filesystem adapter) */
  mountRootPath?: string;
  /** Optional list of top-level folder names to index (empty = index all top-level scopes) */
  includeRootFolders?: string[];
  pollIntervalMs?: number;
}

export interface DiscoveredDriveSource {
  id: string;
  label: string;
  adapter: DriveAdapterType;
  dbfsPath?: string;
  syncDbPath?: string;
  mountRootPath?: string;
  detectedRootFolders: string[];
  itemCountEstimate?: number;
  status: 'ready' | 'partial' | 'locked';
  notes: string;
}

export interface InspectSourceResponse {
  rootFolders: string[];
  itemCountEstimate?: number;
  sourceUsed: 'dbfs' | 'sync' | 'filesystem' | 'none';
  note?: string;
}

export interface BrowsePathEntry {
  name: string;
  path: string;
  is_dir: boolean;
  is_hidden: boolean;
}

export interface BrowsePathShortcut {
  label: string;
  path: string;
  hint?: string;
}

export interface BrowsePathResponse {
  current: string;
  parent: string | null;
  entries: BrowsePathEntry[];
  shortcuts: BrowsePathShortcut[];
  can_native_pick: boolean;
}

export interface NativePickResponse {
  path: string | null;
  cancelled: boolean;
  error?: string;
}

export interface TeamsSearchResponse {
  items: TeamsMeetingRecord[];
  elapsed_ms: number;
}

export interface LlmConfig {
  enabled: boolean;
  baseUrl: string;
  model: string;
  apiKey: string;
}

export interface WebhookConfig {
  enabled: boolean;
  url: string;
  provider: 'teams' | 'generic';
}

export interface SharePointAuthConfig {
  enabled: boolean;
  authMode: 'cookie' | 'bearer';
  /** User-supplied SharePoint Cookie header (FedAuth/rtFa) or OAuth Bearer token */
  credential: string;
}

export type SharePointHealthState =
  | 'disabled'
  | 'unconfigured'
  | 'valid'
  | 'expiring_soon'
  | 'expired'
  | 'error';

export interface SharePointAuthStatus {
  state: SharePointHealthState;
  auth_mode: 'cookie' | 'bearer';
  expires_at: number | null;
  expires_source?: 'cookie_json' | 'fedauth_xml' | 'jwt_exp' | 'unknown';
  remaining_sec: number | null;
  last_checked_at: number | null;
  last_renewed_at: number | null;
  site_title?: string;
  user_title?: string;
  user_email?: string;
  message: string;
}

export interface TeamsConfig {
  enabled: boolean;
  /** Optional custom path to https_teams.microsoft.com_0.indexeddb.leveldb (blank = auto-detect) */
  indexedDbPath: string;
}

export interface AutomationConfig {
  /** Automatically run background pre-diff on watched file changes */
  autoPreDiffEnabled: boolean;
  /** Max file size in MB for background auto pre-diff */
  autoPreDiffMaxMb: number;
  /** Send an instant 1-card Webhook push when auto pre-diff finishes */
  instantWebhookAlert: boolean;
  /** Enable scheduled daily/weekly Tag Digest webhook push */
  digestScheduleEnabled: boolean;
  /** Local wall-clock HH:MM (e.g. "09:00") */
  digestScheduleTime: string;
  /** Weekdays to run (0=Sun .. 6=Sat) */
  digestScheduleDays: number[];
  /** Lookback window in days for scheduled digest (1 or 7) */
  digestWindowDays: number;
  /** Optional Tag filter; empty = all Tags */
  digestTags: string[];
}

export interface AutomationStatus {
  last_digest_run_at: number | null;
  last_digest_date_key: string;
  last_digest_ok: boolean | null;
  last_digest_message: string;
  auto_diff_queue_size: number;
  auto_diff_completed: number;
  auto_diff_failed: number;
}

export interface AppSettings {
  driveSources: DriveSourceConfig[];
  defaultSilentDays: number;
  hotspotWindowHours: number;
  hotspotMinEdits: number;
  maxDiffFileSizeMb: number;
  autoEvictAfterDiff: boolean;
  llm: LlmConfig;
  webhook: WebhookConfig;
  sharepoint?: SharePointAuthConfig;
  teams?: TeamsConfig;
  automation?: AutomationConfig;
}

export interface ScopeSummary {
  scope_key: string;
  root_id: number;
  display_name: string;
  web_url: string;
  total_files: number;
  total_folders: number;
  total_size: number;
  cloud_only_files: number;
  downloaded_files: number;
  latest_mtime: number;
  source_id?: string;
  source_label?: string;
}

export interface DriveSourceSyncStatus {
  source_id: string;
  label: string;
  enabled: boolean;
  online: boolean;
  last_synced_at: number | null;
  indexed_nodes: number;
  scope_count: number;
  total_files: number;
  total_size: number;
  last_error?: string;
}

export interface WatchRef {
  id: number;
  tags: string[];
  description: string;
  silent_days?: number;
}

export interface TreeItem {
  id: number;
  parent_id: number;
  scope_key: string;
  is_folder: number; // 1 = folder, 0 = file
  name: string;
  ext: string;
  size: number;
  direct_children: number;
  total_files: number;
  total_folders: number;
  cloud_only_files: number;
  materialized: number; // 1 = cached locally, 0 = cloud-only
  ctime: number;
  mtime: number;
  last_change: number;
  last_action: string;
  uti: string;
  content_hash: string;
  etag: string;
  modified_by: string;
  created_by: string;
  shared_item: number;
  irm_encrypted: number;
  media_width: number | null;
  media_height: number | null;
  media_duration: number | null;
  path?: string;
  parent_path?: string;
  watch?: WatchRef | null;
}

export interface WatchItem {
  id: number;
  item_id: number;
  scope_key: string;
  is_folder: boolean;
  name: string;
  path: string;
  tags: string[];
  description: string;
  include_subfolders: boolean;
  silent_days: number;
  created_at: number;
  updated_at: number;
  update_count?: number;
  recent_7d_count?: number;
  unread_count?: number;
  latest_update_at?: number;
  size?: number;
  total_files?: number;
  total_folders?: number;
  cloud_only_files?: number;
  materialized?: boolean;
  mtime?: number;
  modified_by?: string;
  ext?: string;
}

export interface MatchedWatch {
  watch_id: number;
  item_id: number;
  name: string;
  path: string;
  is_folder: boolean;
  tags: string[];
  description: string;
}

export interface UpdateEvent {
  id: number;
  anchor: number;
  item_id: number;
  parent_id?: number;
  old_parent_id?: number;
  scope_key: string;
  is_folder: boolean;
  tombstoned?: boolean;
  name: string;
  ext: string;
  path: string;
  old_path: string;
  actions: string[];
  size: number;
  materialized: boolean;
  modified_by: string;
  created_by?: string;
  ctime?: number;
  mtime: number;
  synced_at: number;
  uti?: string;
  content_hash: string;
  matched_watches: MatchedWatch[];
  is_watched: boolean;
  is_read: boolean;
  source: string;
  received_at: number;
  diff_summary?: string;
  diff_risk?: string;
  diff_mode?: 'llm' | 'heuristic';
}

export interface WatcherStatus {
  connected: boolean;
  online: boolean;
  last_heartbeat: number;
  anchor: number | null;
  pid: number | null;
  mode: string | null;
  sse_clients: number;
  active_adapters?: string[];
  sources?: Record<string, { online: boolean; last_poll_at: number; last_error?: string }>;
}

export interface PerfMetrics {
  uptime_sec: number;
  rss_mb: number;
  heap_used_mb: number;
  total_requests: number;
  query_p50_ms: number;
  query_p95_ms: number;
  avg_query_ms: number;
  last_snapshot_ms: number | null;
  indexed_nodes: number;
  sse_clients: number;
  storage?: {
    meta_db_mb: number;
    state_db_mb: number;
    total_db_mb: number;
    update_events_rows: number;
    diff_cache_rows: number;
    teams_meetings_rows: number;
  };
}

export interface RootsResponse {
  scopes: ScopeSummary[];
  meta: Record<string, string>;
  watch_count: number;
  unread_watched: number;
  total_updates: number;
  watcher: WatcherStatus;
  perf: PerfMetrics;
  source_statuses?: DriveSourceSyncStatus[];
  sharepoint_status?: SharePointAuthStatus;
}

export interface ChildrenResponse {
  parent_id: number;
  total: number;
  offset: number;
  has_more: boolean;
  items: TreeItem[];
}

export interface ItemDetailResponse {
  item: TreeItem;
  ancestors: TreeItem[];
  inherited_watches: WatchItem[];
}

export interface SearchResponse {
  items: TreeItem[];
  truncated: boolean;
  elapsed_ms: number;
}

export interface UpdateFilterModifier {
  name: string;
  count: number;
  latest: number;
  live_hits: number;
}

export interface UpdateFilterAction {
  name: string;
  live_count: number;
}

export interface UpdateFilterOptionsResponse {
  modifiers: UpdateFilterModifier[];
  actions: UpdateFilterAction[];
}

export interface UpdatesPageResponse {
  items: UpdateEvent[];
  offset: number;
  limit: number;
  total: number;
  has_more: boolean;
  live_count: number;
  unread_watched: number;
  watcher: WatcherStatus;
}

export interface HotspotFile {
  item_id: number;
  name: string;
  path: string;
  ext: string;
  size: number;
  materialized: boolean;
  edit_count: number;
  modifiers: string[];
  tags: string[];
  latest_at: number;
}

export interface SilentAlert {
  watch_id: number;
  item_id: number;
  name: string;
  path: string;
  tags: string[];
  description: string;
  silent_days_threshold: number;
  days_since_last_change: number;
  last_change_at: number;
  severity: 'warning' | 'critical';
}

export interface TagPulseMeeting {
  id: string;
  title: string;
  timestamp_ms: number;
  duration: string;
  organizer: string;
  transcript_status: TeamsTranscriptStatus;
  has_local_transcript: boolean;
  summary_overview?: string;
  key_decisions?: string[];
  action_items?: string[];
}

export interface TagPulseCard {
  tag: string;
  watch_count: number;
  watched_names: string[];
  today_changes: number;
  window_changes: number;
  window_creates: number;
  window_edits: number;
  window_meetings?: number;
  active_members: string[];
  latest_change_at: number;
  days_since_last_change: number;
  is_silent: boolean;
  hotspot_count: number;
  recent_files: Array<{
    item_id: number;
    name: string;
    path: string;
    actions: string[];
    modified_by: string;
    synced_at: number;
    size: number;
    materialized: boolean;
  }>;
  recent_meetings?: TagPulseMeeting[];
}

export interface TagPulseResponse {
  window_days: number;
  generated_at: number;
  summary: {
    total_tags: number;
    total_watched_items: number;
    today_changes: number;
    window_changes: number;
    window_meetings?: number;
    hotspot_count: number;
    silent_alert_count: number;
    active_member_count: number;
  };
  tags: TagPulseCard[];
  hotspots: HotspotFile[];
  silent_alerts: SilentAlert[];
  perf: PerfMetrics;
}

export interface TeamMatrixCell {
  member: string;
  tag: string;
  change_count: number;
  file_count: number;
  latest_at: number;
  top_files: Array<{
    item_id: number;
    name: string;
    path: string;
    actions: string[];
    synced_at: number;
    size: number;
  }>;
}

export interface TeamMatrixResponse {
  window_days: number;
  members: Array<{ name: string; total_changes: number; tag_count: number }>;
  tags: string[];
  cells: TeamMatrixCell[];
}

export interface DiffStructuredSummary {
  core_change: string;
  decisions_and_risks: string;
  impact_and_people: string;
  mode: 'llm' | 'heuristic';
  model?: string;
}

export interface DiffLine {
  type: 'context' | 'added' | 'removed';
  text: string;
}

export interface SplitDiffRow {
  type: 'context' | 'added' | 'removed' | 'modified' | 'hunk';
  old_line: number | null;
  new_line: number | null;
  old_text: string;
  new_text: string;
}

export interface PreviewSheet {
  name: string;
  headers: string[];
  rows: string[][];
  total_rows: number;
  truncated: boolean;
}

export interface SheetCellChange {
  row: number;
  col: number;
  cell_ref: string;
  col_header: string;
  row_label: string;
  old_value: string;
  new_value: string;
}

export interface SheetDiffCell {
  col: number;
  old_value: string;
  new_value: string;
  changed: boolean;
}

export interface SheetDiffRow {
  type: 'context' | 'added' | 'removed' | 'modified' | 'hunk';
  old_row: number | null;
  new_row: number | null;
  cells: SheetDiffCell[];
  hunk_label?: string;
}

export interface SheetDiff {
  name: string;
  status: 'modified' | 'added' | 'removed' | 'unchanged';
  col_count: number;
  headers: string[];
  changed_cells: number;
  added_rows: number;
  removed_rows: number;
  modified_rows: number;
  cell_changes: SheetCellChange[];
  rows: SheetDiffRow[];
}

export interface CloudFileVersion {
  id: string;
  version_label: string;
  is_current: boolean;
  created_at: number;
  size: number;
  modified_by: string;
  comment: string;
  url?: string;
}

export interface CloudVersionsResponse {
  supported: boolean;
  configured: boolean;
  site_url: string;
  file_guid: string;
  versions: CloudFileVersion[];
  error?: string;
}

export interface DocStructuralChange {
  category: 'slides' | 'media' | 'layout' | 'label' | 'notes' | 'comments' | 'metadata';
  label: string;
  detail: string;
}

export interface DocDiffResult {
  item_id: number;
  name: string;
  path: string;
  ext: string;
  size: number;
  modified_by: string;
  analyzed_at: number;
  source?: 'local' | 'sharepoint';
  left_version_label?: string;
  right_version_label?: string;
  available_versions?: CloudFileVersion[];
  previous_analyzed_at?: number | null;
  previous_modified_by?: string;
  has_previous_snapshot: boolean;
  added_lines: number;
  removed_lines: number;
  diff_lines: DiffLine[];
  split_rows?: SplitDiffRow[];
  old_text?: string;
  new_text?: string;
  sheets?: PreviewSheet[];
  sheet_diffs?: SheetDiff[];
  structural_changes?: DocStructuralChange[];
  excerpt: string;
  summary: DiffStructuredSummary;
  was_cloud_only: boolean;
  evicted_after_read: boolean;
  evict_note: string;
}

export interface DocPreviewResult {
  item_id: number;
  name: string;
  path: string;
  ext: string;
  size: number;
  modified_by: string;
  previewed_at: number;
  source?: 'local' | 'sharepoint';
  content: string;
  line_count: number;
  truncated: boolean;
  sheets?: PreviewSheet[];
  has_previous_snapshot: boolean;
  previous_analyzed_at: number | null;
  previous_modified_by: string;
  live_diff?: {
    added_lines: number;
    removed_lines: number;
    diff_lines: DiffLine[];
    split_rows: SplitDiffRow[];
    old_text: string;
  };
  was_cloud_only: boolean;
  evicted_after_read: boolean;
  evict_note: string;
}

export interface DigestRequest {
  window_days: number;
  tags?: string[];
  include_silent?: boolean;
  include_diffs?: boolean;
  include_meetings?: boolean;
  auto_analyze?: boolean;
}

export interface DigestResponse {
  title: string;
  window_days: number;
  generated_at: string;
  markdown: string;
  stats: {
    tags_covered: number;
    total_changes: number;
    contributors: number;
    silent_alerts: number;
    analyzed_diffs?: number;
    meetings_covered?: number;
  };
}

export interface SseUpdatePayload {
  events: UpdateEvent[];
  watched_alerts: UpdateEvent[];
  unread_watched: number;
  tree_changed: boolean;
  affected_parent_ids: number[];
  deleted_ids: number[];
  pushed_at: number;
}

export interface SseEventEnrichedPayload {
  event_id: number;
  item_id: number;
  diff_summary: string;
  diff_risk: string;
  diff_mode: 'llm' | 'heuristic';
}

export type TeamsStorageBucket =
  | 'MyOneDrive'
  | 'OtherUserOneDrive'
  | 'SharePointTeamSite'
  | 'ExternalTenant'
  | 'ShortChunk';

/**
 * Accurate transcript availability based purely on SharePoint/ODSP metadata
 * (never trusting Teams XML's hardcoded placeholder `amsTranscript`).
 */
export type TeamsTranscriptStatus =
  | 'available'
  | 'recap_pending'
  | 'recording_only'
  | 'short_chunk';

export interface TeamsMeetingRecord {
  id: string;
  title: string;
  file_title: string;
  conv_topic: string;
  timestamp: string;
  timestamp_ms: number;
  duration: string;
  duration_sec: number;
  content_types: string;
  transcript_status: TeamsTranscriptStatus;
  organizer: string;
  organizer_id: string;
  initiator: string;
  storage_owner: string;
  storage_type: string;
  storage_bucket: TeamsStorageBucket;
  tenant_label: string;
  recording_share_url: string;
  recording_web_url: string;
  teams_recap_url: string;
  transcript_api_url: string;
  transcript_list_api_url: string;
  transcript_id: string;
  notes_url: string;
  meeting_join_url: string;
  drive_id: string;
  drive_item_id: string;
  call_id: string;
  ical_uid: string;
  conversation_id: string;
  sources: string[];
  has_local_transcript: boolean;
  transcript_updated_at?: number | null;
  transcript_summary_preview?: string;
  series_key?: string;
  series_count?: number;
  tags?: string[];
  inherited_series_tags?: string[];
}

export interface TeamsTranscriptCue {
  start: string;
  end: string;
  start_sec: number;
  speaker: string;
  text: string;
}

export interface TeamsMeetingSummary {
  overview: string;
  key_decisions: string[];
  action_items: string[];
  risks_and_followups: string[];
  speakers: Array<{ name: string; segments: number; words: number }>;
  mode: 'llm' | 'heuristic';
  model?: string;
}

export interface TeamsTranscriptRecord {
  meeting_id: string;
  format: 'vtt' | 'text';
  raw_content: string;
  cues: TeamsTranscriptCue[];
  summary: TeamsMeetingSummary;
  source: 'sharepoint_api' | 'import' | 'paste';
  updated_at: number;
}

export interface TeamsMeetingsResponse {
  items: TeamsMeetingRecord[];
  total: number;
  last_scanned_at: number | null;
  indexed_db_path: string;
  detected_path: string | null;
  stats: {
    total: number;
    with_recording: number;
    available_transcripts: number;
    recap_pending: number;
    recording_only: number;
    local_interpreted: number;
    by_bucket: Record<string, number>;
  };
}
