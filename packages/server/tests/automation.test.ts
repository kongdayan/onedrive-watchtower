import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import type { AutomationConfig, UpdateEvent } from '@watchtower/shared';
import {
  ensureMetaSchema,
  initStateDb,
  openMetaDb,
  openStateDb,
  withMetaDb,
  withStateDb,
} from '../src/db/database.js';
import { queryInfiniteUpdates, upsertWatchItem } from '../src/db/queries.js';
import { itemWriter, makeItem, saveScope } from '../src/db/tree.js';
import {
  AutoIntelligenceService,
  buildInstantAlertMarkdown,
  isMeaningfulRisk,
  loadDigestScheduleState,
  shouldRunScheduledDigest,
} from '../src/services/automation.js';
import { saveSettings } from '../src/services/settings.js';
import { SseHub } from '../src/services/sse-hub.js';
import { saveAndInterpretTeamsTranscript, updateTeamsMeetingTags } from '../src/services/teams-meetings.js';
import { ingestPushEvents } from '../src/services/tree-sync.js';

describe('AutoIntelligenceService, background pre-diff, and scheduled digest push', () => {
  let dir: string;
  let metaPath: string;
  let statePath: string;
  let mountDir: string;
  let hub: SseHub;

  beforeEach(() => {
    dir = fs.mkdtempSync(path.join(os.tmpdir(), 'watchtower-auto-'));
    metaPath = path.join(dir, 'meta.sqlite');
    statePath = path.join(dir, 'state.sqlite');
    mountDir = path.join(dir, 'drive');
    fs.mkdirSync(mountDir, { recursive: true });
    initStateDb(statePath);
    ensureMetaSchema(metaPath);
    hub = new SseHub();
  });

  afterEach(() => {
    vi.restoreAllMocks();
    vi.unstubAllGlobals();
    fs.rmSync(dir, { recursive: true, force: true });
  });

  it('evaluates scheduled digest triggers accurately across weekdays, HH:MM boundaries, and once-per-day dedup', () => {
    const cfg: AutomationConfig = {
      autoPreDiffEnabled: true,
      autoPreDiffMaxMb: 10,
      instantWebhookAlert: false,
      digestScheduleEnabled: true,
      digestScheduleTime: '09:00',
      digestScheduleDays: [1, 2, 3, 4, 5],
      digestWindowDays: 1,
      digestTags: [],
    };
    // Friday 2026-12-18 08:59 -> before target time
    expect(shouldRunScheduledDigest(new Date(2026, 11, 18, 8, 59), cfg, '')).toBe(false);
    // Friday 2026-12-18 09:00 -> exact match
    expect(shouldRunScheduledDigest(new Date(2026, 11, 18, 9, 0), cfg, '')).toBe(true);
    // Already ran on 2026-12-18 -> deduped
    expect(shouldRunScheduledDigest(new Date(2026, 11, 18, 10, 30), cfg, '2026-12-18')).toBe(false);
    // Saturday 2026-12-19 09:30 -> weekend excluded
    expect(shouldRunScheduledDigest(new Date(2026, 11, 19, 9, 30), cfg, '2026-12-18')).toBe(false);
    // Monday 2026-12-21 09:05 -> next workday runs cleanly
    expect(shouldRunScheduledDigest(new Date(2026, 11, 21, 9, 5), cfg, '2026-12-18')).toBe(true);
    // Disabled -> never runs
    expect(
      shouldRunScheduledDigest(new Date(2026, 11, 18, 9, 5), { ...cfg, digestScheduleEnabled: false }, ''),
    ).toBe(false);

    expect(isMeaningfulRisk('未发现明显风险')).toBe(false);
    expect(isMeaningfulRisk('交付日期顺延 3 天，需确认下游影响')).toBe(true);

    const sampleEvent: UpdateEvent = {
      id: 1,
      anchor: 1,
      item_id: 2,
      scope_key: 'root',
      is_folder: false,
      name: 'roadmap.md',
      ext: 'md',
      path: '/Docs/roadmap.md',
      old_path: '',
      actions: ['内容变更'],
      size: 120,
      materialized: true,
      modified_by: 'Alice',
      mtime: 100,
      synced_at: 100,
      content_hash: 'h1',
      matched_watches: [
        {
          watch_id: 1,
          item_id: 1,
          name: 'Docs',
          path: '/Docs',
          is_folder: true,
          tags: ['核心项目'],
          description: '',
        },
      ],
      is_watched: true,
      is_read: false,
      source: 'watcher',
      received_at: 100,
    };
    const alert = buildInstantAlertMarkdown(sampleEvent, {
      core_change: '新增 Q1 里程碑计划并调整预算边界。',
      decisions_and_risks: '交付顺延至下周五',
      impact_and_people: '请确认前端联调窗口',
      mode: 'llm',
    });
    expect(alert.title).toContain('[核心项目]');
    expect(alert.title).toContain('roadmap.md');
    expect(alert.markdown).toContain('AI 解读');
    expect(alert.markdown).toContain('交付顺延至下周五');
  });

  it('auto pre-diffs watched file changes, broadcasts event_enriched SSE, persists summary, and pushes instant webhook + scheduled digest', async () => {
    const filePath = path.join(mountDir, 'plan.md');
    fs.writeFileSync(filePath, '# Q1 Plan\n- 交付日期调整为下周五\n- 风险：接口权限待审批\n', 'utf8');

    withMetaDb(
      metaPath,
      (metaDb) => {
        const write = itemWriter(metaDb, true);
        const root = makeItem({
          id: 10,
          parent_id: 0,
          scope_key: 'drive-main',
          is_folder: 1,
          name: 'drive',
          total_files: 1,
        });
        const file = makeItem({
          id: 11,
          parent_id: 10,
          scope_key: 'drive-main',
          is_folder: 0,
          name: 'plan.md',
          ext: 'md',
          size: fs.statSync(filePath).size,
          materialized: 1,
          modified_by: 'Alice',
          content_hash: 'v1',
        });
        write(root);
        write(file);
        saveScope(metaDb, root);
        metaDb
          .prepare("INSERT OR REPLACE INTO meta_info(key,value) VALUES ('source:drive-main','src-local')")
          .run();
      },
      false,
    );

    const webhookCalls: Array<{ url: string; body: Record<string, unknown> }> = [];
    vi.stubGlobal(
      'fetch',
      vi.fn(async (input: string | URL, init?: RequestInit) => {
        const url = String(input);
        const body = JSON.parse(String(init?.body ?? '{}')) as Record<string, unknown>;
        webhookCalls.push({ url, body });
        return new Response(JSON.stringify({ code: 0 }), { status: 200 });
      }),
    );

    withStateDb(statePath, (stateDb) => {
      saveSettings(stateDb, {
        driveSources: [
          {
            id: 'src-local',
            label: 'Local Drive',
            adapter: 'generic-filesystem',
            enabled: true,
            mountRootPath: mountDir,
          },
        ],
        webhook: {
          enabled: true,
          provider: 'feishu',
          url: 'https://open.feishu.cn/open-apis/bot/v2/hook/test-hook',
        },
        automation: {
          autoPreDiffEnabled: true,
          autoPreDiffMaxMb: 10,
          instantWebhookAlert: true,
          digestScheduleEnabled: true,
          digestScheduleTime: '09:00',
          digestScheduleDays: [1, 2, 3, 4, 5],
          digestWindowDays: 7,
          digestTags: [],
        },
      });
    });

    const metaDb = openMetaDb(metaPath, true);
    const stateDb = openStateDb(statePath, false);
    try {
      upsertWatchItem(stateDb, metaDb, {
        item_id: 10,
        tags: ['核心项目'],
        description: '主计划目录',
        include_subfolders: true,
      });

      // Also store a tagged & interpreted Teams meeting under the same Tag
      const nowMs = Date.now();
      const meeting = {
        id: 'M_AUTO_1',
        title: '核心项目周会',
        file_title: '核心项目周会.mp4',
        conv_topic: '核心项目周会',
        timestamp: new Date(nowMs - 3600_000).toISOString(),
        timestamp_ms: nowMs - 3600_000,
        duration: '0:30:00',
        duration_sec: 1800,
        content_types: 'Recording+Transcript',
        transcript_status: 'available' as const,
        organizer: 'Bob',
        organizer_id: 'b1',
        initiator: 'Bob',
        storage_owner: 'Bob',
        storage_type: 'MeetingOrganizerOneDrive',
        storage_bucket: 'OtherUserOneDrive' as const,
        tenant_label: '',
        recording_share_url: '',
        recording_web_url: '',
        teams_recap_url: '',
        transcript_api_url: '',
        transcript_list_api_url: '',
        transcript_id: '',
        notes_url: '',
        meeting_join_url: '',
        drive_id: 'b!1',
        drive_item_id: 'M_AUTO_1',
        call_id: 'c1',
        ical_uid: '',
        conversation_id: '',
        sources: ['replychains-2'],
        has_local_transcript: false,
      };
      stateDb
        .prepare('INSERT INTO teams_meetings VALUES (?, ?, ?, ?)')
        .run(meeting.id, meeting.timestamp_ms, JSON.stringify(meeting), 100);
      updateTeamsMeetingTags(stateDb, meeting.id, { tags: ['核心项目'], apply_to_series: true });
      await saveAndInterpretTeamsTranscript(
        stateDb,
        meeting,
        {
          content: 'WEBVTT\n\n00:00:01.000 --> 00:00:06.000\n<v Bob>决定明天完成联调验收并同步周报。</v>\n',
          format: 'vtt',
          source: 'import',
        },
        {
          driveSources: [],
          defaultSilentDays: 7,
          hotspotWindowHours: 48,
          hotspotMinEdits: 2,
          maxDiffFileSizeMb: 20,
          autoEvictAfterDiff: true,
          llm: { enabled: false, baseUrl: '', model: '', apiKey: '' },
          webhook: { enabled: false, url: '', provider: 'generic' },
        },
      );
    } finally {
      stateDb.close();
      metaDb.close();
    }

    const broadcastSpy = vi.spyOn(hub, 'broadcast');
    const autoIntel = new AutoIntelligenceService(statePath, metaPath, hub);

    const pushed = ingestPushEvents(statePath, metaPath, hub, {
      source: 'generic-filesystem',
      sourceId: 'src-local',
      anchor: 1,
      events: [
        {
          item_id: 11,
          parent_id: 10,
          scope_key: 'drive-main',
          name: 'plan.md',
          actions: ['内容变更'],
          size: fs.statSync(filePath).size,
          materialized: true,
          modified_by: 'Alice',
          content_hash: 'v2',
        },
      ],
    });
    expect(pushed.watched_alerts).toHaveLength(1);

    expect(autoIntel.enqueueWatchedEvents(pushed.watched_alerts)).toBe(1);
    await autoIntel.waitForIdle();

    // 1. SSE event_enriched broadcast happened with real conclusion
    const enrichedCall = broadcastSpy.mock.calls.find(([evt]) => evt === 'event_enriched');
    expect(enrichedCall).toBeDefined();
    expect(enrichedCall?.[1]).toMatchObject({
      event_id: pushed.watched_alerts[0]!.id,
      item_id: 11,
      diff_mode: 'heuristic',
    });
    expect((enrichedCall?.[1] as { diff_summary: string }).diff_summary.length).toBeGreaterThan(5);

    // 2. Persisted on update_events and returned by queryInfiniteUpdates
    const updates = withMetaDb(metaPath, (m) =>
      withStateDb(statePath, (s) => queryInfiniteUpdates(s, m, { watchedOnly: true }), true),
    );
    expect(updates.items[0]?.diff_summary).toBeTruthy();

    // 3. Instant 1-card Feishu webhook alert was delivered
    expect(webhookCalls).toHaveLength(1);
    expect(JSON.stringify(webhookCalls[0]?.body)).toContain('plan.md');
    expect(JSON.stringify(webhookCalls[0]?.body)).toContain('核心项目');

    // 4. Scheduled digest check on Friday 09:05 pushes unified doc + meeting brief once per day
    const fridayMorning = new Date(2026, 11, 18, 9, 5);
    const digestRun = await autoIntel.checkScheduledDigest(fridayMorning);
    expect(digestRun?.ok).toBe(true);
    expect(digestRun?.stats?.meetings_covered).toBe(1);
    expect(webhookCalls).toHaveLength(2);
    expect(JSON.stringify(webhookCalls[1]?.body)).toContain('核心项目周会');

    // Persisted schedule state & same-day dedup
    const persisted = withStateDb(statePath, loadDigestScheduleState, true);
    expect(persisted.last_digest_date_key).toBe('2026-12-18');
    expect(persisted.last_digest_ok).toBe(true);
    expect(await autoIntel.checkScheduledDigest(new Date(2026, 11, 18, 11, 0))).toBeNull();
    expect(
      withStateDb(statePath, (db) => autoIntel.getStatus(db), true).auto_diff_completed,
    ).toBe(1);
  });
});
