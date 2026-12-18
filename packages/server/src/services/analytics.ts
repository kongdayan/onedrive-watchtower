import type { DatabaseSync } from 'node:sqlite';
import {
  UNTAGGED_LABEL,
  type AppSettings,
  type HotspotFile,
  type PerfMetrics,
  type SilentAlert,
  type TagPulseCard,
  type TagPulseMeeting,
  type TagPulseResponse,
  type TeamMatrixCell,
  type TeamMatrixResponse,
  type WatchItem,
} from '@watchtower/shared';
import { listTaggedTeamsMeetingsWithSummaries } from './teams-meetings.js';

const DAY = 86400;
type Watch = Pick<
  WatchItem,
  | 'id'
  | 'item_id'
  | 'scope_key'
  | 'path'
  | 'name'
  | 'tags'
  | 'description'
  | 'silent_days'
  | 'created_at'
  | 'is_folder'
  | 'include_subfolders'
> & { groupTags: string[]; latest: number };
type FileChange = TagPulseCard['recent_files'][number];
type Change = FileChange & { tags: Set<string>; folder: boolean };
type Options = {
  windowDays?: number;
  settings: AppSettings;
  perf: PerfMetrics;
  tags?: string[];
  hotspotScope?: 'watched' | 'all';
};

function stringList(json: unknown): string[] {
  try {
    const values: unknown = JSON.parse(String(json));
    return Array.isArray(values)
      ? [
          ...new Set(
            values
              .filter((v): v is string => typeof v === 'string')
              .map((s) => s.trim())
              .filter(Boolean),
          ),
        ]
      : [];
  } catch {
    return [];
  }
}

function loadWatches(db: DatabaseSync, defaultDays: number, tags?: string[]) {
  const selected = tags && new Set(tags);
  const watches: Watch[] = [];
  // Older watchlists have no silent_days column (undefined -> fallback to defaultDays);
  // explicit 0 means silent alerts are turned off for that watch.
  for (const row of db.prepare('SELECT * FROM watchlist ORDER BY id').iterate()) {
    const labels = stringList(row.tags_json);
    const groupTags = labels.length ? labels : [UNTAGGED_LABEL];
    if (selected && !groupTags.some((t) => selected.has(t))) continue;
    const rawSilent = row.silent_days;
    const silentDays =
      rawSilent === undefined || rawSilent === null
        ? defaultDays
        : Math.max(0, Number(rawSilent) || 0);
    watches.push({
      id: Number(row.id),
      item_id: Number(row.item_id),
      scope_key: String(row.scope_key ?? ''),
      path: String(row.path),
      name: String(row.name),
      description: String(row.description ?? ''),
      is_folder: Boolean(row.is_folder),
      tags: labels,
      groupTags,
      include_subfolders: Boolean(row.include_subfolders),
      created_at: Number(row.created_at) || 0,
      silent_days: silentDays,
      latest: 0,
    });
  }
  return watches;
}

const normalize = (path: string) => path.replace(/\/+$/, '');
function watchMatcher(watches: Watch[]) {
  const ids = new Map(watches.map((w) => [w.item_id, w]));
  const paths = new Map<string, Watch[]>();
  for (const watch of watches) {
    if (!watch.path) continue;
    const path = normalize(watch.path);
    const group = paths.get(path) ?? [];
    group.push(watch);
    paths.set(path, group);
  }
  return (itemId: number, path: string, oldPath: string, scope: string) => {
    const matched = new Set<Watch>();
    const exact = ids.get(itemId);
    if (exact) matched.add(exact);
    for (const raw of [path, oldPath]) {
      if (!raw) continue;
      let key = normalize(raw);
      for (let depth = 0; ; depth++) {
        for (const watch of paths.get(key) ?? []) {
          // A move may originate in a different scope from the new path.
          if (raw === path && scope && watch.scope_key && scope !== watch.scope_key) continue;
          if (!depth || (watch.is_folder && watch.include_subfolders)) matched.add(watch);
        }
        const slash = key.lastIndexOf('/');
        if (slash < 0) break;
        key = key.slice(0, slash);
      }
    }
    return matched;
  };
}

// Only descend from watched roots. Paths are reconstructed from the stored watch path
// because the metadata index stores parent IDs, not absolute paths.
const SUBTREE = `
  WITH RECURSIVE tree(watch_id,id,path,recurse,depth) AS (
    SELECT value->>'$.id', value->>'$.item_id', value->>'$.path', value->>'$.recursive', 0
    FROM json_each(?)
    UNION ALL
    SELECT t.watch_id, i.id, rtrim(t.path,'/') || '/' || i.name, i.is_folder, t.depth+1
    FROM tree t JOIN items i ON i.parent_id=t.id
    WHERE t.recurse=1 AND i.id<>t.id AND t.depth<512
  )
  SELECT t.watch_id, t.path, i.id, i.name, i.last_change, i.last_action,
         i.size, i.materialized, i.modified_by
  FROM tree t JOIN items i ON i.id=t.id
  WHERE i.is_folder=0 AND i.last_change>=?
  UNION ALL
  SELECT t.watch_id, NULL, NULL, NULL, max(i.last_change), NULL, NULL, NULL, NULL
  FROM tree t JOIN items i ON i.id=t.id
  WHERE ? AND (i.is_folder=1 OR i.last_change<?)
  GROUP BY t.watch_id
`;

const isCreate = (a: string) => /新建|创建|新增|上传|create|add|upload/i.test(a);
const isEdit = (a: string) =>
  /编辑|修改|更新|变更|同步|内容|edit|modif|update|change|write|sync/i.test(a);

function collect(
  stateDb: DatabaseSync,
  metaDb: DatabaseSync,
  windowDays: number,
  settings?: AppSettings,
  selected?: string[],
  hotspotScope?: 'watched' | 'all',
) {
  const now = Math.floor(Date.now() / 1000);
  const since = now - windowDays * DAY;
  const hotSince = now - (settings?.hotspotWindowHours || 48) * 3600;
  const watches = loadWatches(stateDb, settings?.defaultSilentDays || 7, selected);
  const restrictHotspots =
    hotspotScope === 'watched' || (hotspotScope === undefined && watches.length > 0);
  const byId = new Map(watches.map((w) => [w.id, w]));
  const match = watchMatcher(watches);
  const changes: Change[] = [];
  const live = new Set<number>();
  const hot = new Map<
    number,
    { file: HotspotFile; watched: boolean; people: Set<string>; tags: Set<string> }
  >();
  const cutoff = settings ? Math.min(since, hotSince) : since;
  const events =
    stateDb.prepare(`SELECT item_id, scope_key, name, path, old_path, is_folder, ext, size, materialized,
    modified_by, actions_json, coalesce(nullif(synced_at,0),nullif(mtime,0),received_at) AS ts
    FROM update_events WHERE synced_at>=? OR synced_at=0 ORDER BY ts DESC,id DESC`);
  for (const row of events.iterate(cutoff)) {
    const id = Number(row.item_id);
    const ts = Number(row.ts);
    const path = String(row.path);
    const matches = match(id, path, String(row.old_path ?? ''), String(row.scope_key ?? ''));
    for (const w of matches) w.latest = Math.max(ts, w.latest);
    if (ts < cutoff || (!matches.size && (!settings || ts < hotSince || restrictHotspots)))
      continue;
    const groupTags = new Set([...matches].flatMap((w) => w.groupTags));
    const displayTags = new Set([...matches].flatMap((w) => w.tags));
    const actions = stringList(row.actions_json);
    const file: FileChange = {
      item_id: id,
      name: String(row.name),
      path,
      actions,
      modified_by: String(row.modified_by ?? '').trim(),
      synced_at: ts,
      size: Number(row.size),
      materialized: Boolean(row.materialized),
    };
    if (matches.size && ts >= since) {
      live.add(id);
      changes.push({ ...file, tags: groupTags, folder: Boolean(row.is_folder) });
    }
    if (!settings || ts < hotSince || row.is_folder || (actions.length && !actions.some(isEdit)))
      continue;
    let entry = hot.get(id);
    if (!entry) {
      entry = {
        watched: false,
        people: new Set(),
        tags: new Set(),
        file: {
          item_id: id,
          name: file.name,
          path,
          ext: String(row.ext),
          size: file.size,
          materialized: file.materialized,
          latest_at: ts,
          edit_count: 0,
          modifiers: [],
          tags: [],
        },
      };
      hot.set(id, entry);
    }
    entry.file.edit_count++;
    entry.watched ||= matches.size > 0;
    if (file.modified_by) entry.people.add(file.modified_by);
    for (const tag of displayTags) entry.tags.add(tag);
  }
  const roots = watches.map((w) => ({
    id: w.id,
    item_id: w.item_id,
    path: w.path,
    recursive: Number(w.is_folder && w.include_subfolders),
  }));
  const metadata = new Map<number, Change>();
  for (const row of metaDb
    .prepare(SUBTREE)
    .iterate(JSON.stringify(roots), since, Number(Boolean(settings)), since)) {
    const watch = byId.get(Number(row.watch_id));
    if (!watch) continue;
    const ts = Number(row.last_change);
    watch.latest = Math.max(watch.latest, ts);
    const id = Number(row.id);
    // Keep every live edit but never count the index's copy of that file again.
    if (row.id === null || live.has(id)) continue;
    let change = metadata.get(id);
    if (!change) {
      change = {
        item_id: id,
        name: String(row.name),
        path: String(row.path),
        actions: String(row.last_action ?? '').trim()
          ? String(row.last_action).split('+').filter(Boolean)
          : ['云端同步'],
        modified_by: String(row.modified_by ?? '').trim(),
        synced_at: ts,
        size: Number(row.size),
        materialized: Boolean(row.materialized),
        folder: false,
        tags: new Set(),
      };
      metadata.set(id, change);
      changes.push(change);
    }
    for (const tag of watch.groupTags) change.tags.add(tag);
  }
  // Older events only matter for quiet watches with silent alerting enabled.
  if (settings && watches.some((w) => w.silent_days > 0 && w.latest < cutoff)) {
    const history = stateDb.prepare(`SELECT item_id,scope_key,path,old_path,synced_at
      FROM update_events WHERE synced_at>0 AND synced_at<? ORDER BY synced_at DESC`);
    const monitored = watches.filter((w) => w.silent_days > 0);
    let oldest = monitored.reduce((ts, w) => Math.min(ts, w.latest), cutoff);
    for (const row of history.iterate(cutoff)) {
      const ts = Number(row.synced_at);
      if (ts <= oldest) break;
      for (const w of match(
        Number(row.item_id),
        String(row.path),
        String(row.old_path ?? ''),
        String(row.scope_key ?? ''),
      )) {
        if (w.silent_days <= 0 || ts <= w.latest) continue;
        const wasOldest = w.latest === oldest;
        w.latest = ts;
        if (wasOldest) oldest = monitored.reduce((min, watch) => Math.min(min, watch.latest), ts);
      }
    }
  }
  changes.sort((a, b) => b.synced_at - a.synced_at);
  const hotspots = [...hot.values()]
    .filter(
      (h) =>
        h.file.edit_count >= (settings?.hotspotMinEdits || 2) &&
        (!selected || h.watched) &&
        (!restrictHotspots || h.watched),
    )
    .sort(
      (a, b) =>
        Number(b.watched) - Number(a.watched) ||
        b.file.edit_count - a.file.edit_count ||
        b.file.latest_at - a.file.latest_at,
    )
    .map((h) => ({ ...h.file, modifiers: [...h.people], tags: [...h.tags] }));
  return { now, watches, changes, hotspots };
}

function groupByKey<T>(rows: T[], keys: (row: T) => Iterable<string>) {
  const result = new Map<string, T[]>();
  for (const row of rows)
    for (const tag of keys(row)) {
      const list = result.get(tag) ?? [];
      list.push(row);
      result.set(tag, list);
    }
  return result;
}

function groupByTag<T extends { tags: Iterable<string> }>(rows: T[]) {
  return groupByKey(rows, (row) => row.tags);
}

function members(changes: Change[]) {
  const counts = new Map<string, number>();
  for (const { modified_by: name } of changes)
    if (name) counts.set(name, (counts.get(name) ?? 0) + 1);
  return [...counts.keys()].sort(
    (a, b) => (counts.get(b) ?? 0) - (counts.get(a) ?? 0) || a.localeCompare(b),
  );
}

function recentFiles(changes: Change[], limit: number) {
  const seen = new Set<number>();
  const files: FileChange[] = [];
  for (const { folder, tags: _tags, ...file } of changes) {
    if (folder || seen.has(file.item_id)) continue;
    seen.add(file.item_id);
    files.push(file);
    if (files.length === limit) break;
  }
  return files;
}

export function computeTagPulse(
  stateDb: DatabaseSync,
  metaDb: DatabaseSync,
  options: Options,
): TagPulseResponse {
  const windowDays = options.windowDays || 7;
  const { now, watches, changes, hotspots } = collect(
    stateDb,
    metaDb,
    windowDays,
    options.settings,
    options.tags,
    options.hotspotScope,
  );
  const midnight = new Date(now * 1000).setHours(0, 0, 0, 0) / 1000;
  const today = (c: Change) => c.synced_at >= midnight;
  const age = (ts: number) => (ts ? Math.max(0, Math.floor((now - ts) / DAY)) : 0);
  const silent = (w: Watch) => w.silent_days > 0 && age(w.latest || w.created_at) >= w.silent_days;
  const alerts: SilentAlert[] = watches
    .filter(silent)
    .map((w): SilentAlert => {
      const days = age(w.latest || w.created_at);
      return {
        watch_id: w.id,
        item_id: w.item_id,
        name: w.name,
        path: w.path,
        tags: w.tags,
        description: w.description,
        silent_days_threshold: w.silent_days,
        days_since_last_change: days,
        last_change_at: w.latest,
        severity: days >= 2 * w.silent_days ? 'critical' : 'warning',
      };
    })
    .sort(
      (a, b) =>
        Number(b.severity === 'critical') - Number(a.severity === 'critical') ||
        b.days_since_last_change - a.days_since_last_change,
    );
  const activity = groupByTag(changes);
  const hot = groupByTag(hotspots);
  const sinceMs = (now - windowDays * DAY) * 1000;
  let taggedMeetings: ReturnType<typeof listTaggedTeamsMeetingsWithSummaries> = [];
  try {
    taggedMeetings = listTaggedTeamsMeetingsWithSummaries(stateDb);
  } catch {
    taggedMeetings = [];
  }
  const meetingsByTag = new Map<string, TagPulseMeeting[]>();
  const windowMeetingIds = new Set<string>();
  const allMeetingTags = new Set<string>();
  for (const entry of taggedMeetings) {
    for (const tag of entry.tags) {
      if (options.tags && !options.tags.includes(tag)) continue;
      allMeetingTags.add(tag);
      if (entry.meeting.timestamp_ms < sinceMs) continue;
      windowMeetingIds.add(entry.meeting.id);
      const list = meetingsByTag.get(tag) ?? [];
      list.push({
        id: entry.meeting.id,
        title: entry.meeting.title,
        timestamp_ms: entry.meeting.timestamp_ms,
        duration: entry.meeting.duration,
        organizer: entry.meeting.organizer || entry.meeting.storage_owner,
        transcript_status: entry.meeting.transcript_status,
        has_local_transcript: entry.meeting.has_local_transcript,
        summary_overview: entry.summary?.overview || entry.meeting.transcript_summary_preview,
        key_decisions: entry.summary?.key_decisions?.slice(0, 3),
        action_items: entry.summary?.action_items?.slice(0, 3),
      });
      meetingsByTag.set(tag, list);
    }
  }

  const watchesByTag = groupByKey(watches, (w) => w.groupTags);
  const tagKeys = new Set<string>([...watchesByTag.keys(), ...allMeetingTags]);
  const cards: TagPulseCard[] = [];
  for (const tag of tagKeys) {
    if (options.tags && !options.tags.includes(tag)) continue;
    const group = watchesByTag.get(tag) ?? [];
    const events = activity.get(tag) ?? [];
    const tagMeetings = (meetingsByTag.get(tag) ?? []).sort(
      (a, b) => b.timestamp_ms - a.timestamp_ms,
    );
    const latestFile = group.reduce((ts, w) => Math.max(ts, w.latest), 0);
    const latestMeeting = tagMeetings[0]?.timestamp_ms
      ? Math.floor(tagMeetings[0].timestamp_ms / 1000)
      : 0;
    const latest = Math.max(latestFile, latestMeeting);
    const monitored = group.filter((w) => w.silent_days > 0);
    const activeMembers = members(events);
    for (const m of tagMeetings) {
      if (m.organizer && !activeMembers.includes(m.organizer)) activeMembers.push(m.organizer);
    }
    cards.push({
      tag,
      watch_count: group.length,
      watched_names: group.map((w) => w.name),
      today_changes: events.filter(today).length,
      window_changes: events.length,
      window_creates: events.filter((e) => e.actions.some(isCreate)).length,
      window_edits: events.filter((e) => e.actions.some(isEdit)).length,
      ...(tagMeetings.length > 0
        ? { window_meetings: tagMeetings.length, recent_meetings: tagMeetings.slice(0, 4) }
        : {}),
      active_members: activeMembers,
      latest_change_at: latest,
      days_since_last_change: age(
        latest || (group.length ? Math.max(...group.map((w) => w.created_at)) : now),
      ),
      is_silent: monitored.length > 0 && monitored.every(silent),
      hotspot_count: hot.get(tag)?.length ?? 0,
      recent_files: recentFiles(events, 6),
    });
  }
  cards.sort(
    (a, b) =>
      Number(a.tag === UNTAGGED_LABEL) - Number(b.tag === UNTAGGED_LABEL) ||
      b.window_changes + (b.window_meetings ?? 0) * 2 - (a.window_changes + (a.window_meetings ?? 0) * 2) ||
      Number(b.is_silent) - Number(a.is_silent) ||
      a.tag.localeCompare(b.tag),
  );
  const allActiveMembers = new Set(members(changes));
  for (const list of meetingsByTag.values()) {
    for (const m of list) {
      if (m.organizer) allActiveMembers.add(m.organizer);
    }
  }
  return {
    window_days: windowDays,
    generated_at: now,
    perf: options.perf,
    tags: cards,
    hotspots,
    silent_alerts: alerts,
    summary: {
      total_tags: cards.length,
      total_watched_items: watches.length,
      today_changes: changes.filter(today).length,
      window_changes: changes.length,
      ...(windowMeetingIds.size > 0 ? { window_meetings: windowMeetingIds.size } : {}),
      hotspot_count: hotspots.length,
      silent_alert_count: alerts.length,
      active_member_count: allActiveMembers.size,
    },
  };
}

export function computeTeamFocusMatrix(
  stateDb: DatabaseSync,
  metaDb: DatabaseSync,
  { windowDays = 7 }: { windowDays?: number } = {},
): TeamMatrixResponse {
  const days = [7, 30, 90].includes(windowDays) ? windowDays : 7;
  const { watches, changes } = collect(stateDb, metaDb, days);
  const rows = new Map<string, Change[]>();
  for (const change of changes) {
    if (!change.modified_by || !change.tags.size) continue;
    const list = rows.get(change.modified_by) ?? [];
    list.push(change);
    rows.set(change.modified_by, list);
  }
  const cells: TeamMatrixCell[] = [];
  const contributors: TeamMatrixResponse['members'] = [];
  for (const [member, events] of rows) {
    const groups = groupByTag(events);
    contributors.push({ name: member, total_changes: events.length, tag_count: groups.size });
    for (const [tag, list] of groups) {
      cells.push({
        member,
        tag,
        change_count: list.length,
        file_count: new Set(list.filter((c) => !c.folder).map((c) => c.item_id)).size,
        latest_at: list[0]?.synced_at ?? 0,
        top_files: recentFiles(list, 15).map(
          ({ modified_by: _member, materialized: _materialized, ...file }) => file,
        ),
      });
    }
  }
  contributors.sort((a, b) => b.total_changes - a.total_changes || a.name.localeCompare(b.name));
  return {
    window_days: days,
    members: contributors,
    tags: [...groupByKey(watches, (w) => w.groupTags).keys()].sort(
      (a, b) => Number(a === UNTAGGED_LABEL) - Number(b === UNTAGGED_LABEL) || a.localeCompare(b),
    ),
    cells,
  };
}
