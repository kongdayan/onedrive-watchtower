import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import type { DatabaseSync } from 'node:sqlite';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import type { AppSettings } from '@watchtower/shared';
import { ensureMetaSchema, initStateDb, openMetaDb, openStateDb } from '../src/db/database.js';
import { computeTagPulse } from '../src/services/analytics.js';
import { generateTagDigest } from '../src/services/digest.js';
import type { LoadedTeamsIdb } from '../src/services/teams-idb.js';
import {
  buildTeamsMeetingRecapUrl,
  deriveMeetingSeriesKey,
  extractTeamsMeetingsFromLoadedIdb,
  fetchTeamsTranscriptFromSharePointApi,
  getStoredTeamsTranscript,
  listStoredTeamsMeetings,
  parseCallRecordingXML,
  parseTranscriptContent,
  saveAndInterpretTeamsTranscript,
  searchStoredTeamsMeetings,
  updateTeamsMeetingTags,
} from '../src/services/teams-meetings.js';

const baseSettings: AppSettings = {
  driveSources: [],
  defaultSilentDays: 7,
  hotspotWindowHours: 48,
  hotspotMinEdits: 2,
  maxDiffFileSizeMb: 20,
  autoEvictAfterDiff: true,
  llm: { enabled: false, baseUrl: '', model: '', apiKey: '' },
  webhook: { enabled: false, url: '', provider: 'generic' },
  sharepoint: { enabled: true, authMode: 'cookie', credential: 'FedAuth=a; rtFa=b' },
  teams: { enabled: true, indexedDbPath: '' },
};

describe('Teams IndexedDB extraction, VTT parsing, and transcript interpretation', () => {
  let dir: string;
  let stateDb: DatabaseSync;

  beforeEach(() => {
    dir = fs.mkdtempSync(path.join(os.tmpdir(), 'watchtower-teams-'));
    const statePath = path.join(dir, 'state.sqlite');
    initStateDb(statePath);
    stateDb = openStateDb(statePath, false);
  });

  afterEach(() => {
    vi.restoreAllMocks();
    vi.unstubAllGlobals();
    stateDb.close();
    fs.rmSync(dir, { recursive: true, force: true });
  });

  it('parses CallRecording XML, classifies transcript status accurately without AMS false positives, and synthesizes Teams Recap URLs', () => {
    const tenantId = '11111111-2222-3333-4444-555555555555';
    const selfOid = 'aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee';
    const otherOid = '99999999-8888-7777-6666-555555555555';
    const extOid = '77777777-6666-5555-4444-333333333333';

    const recWithTranscriptXml = `
      <URIObject type="Video.2/CallRecording.1">
        <RecordingStatus status="Success" code="200" shortChunk="False" />
        <Title>Architecture Sync</Title>
        <a href="https://acme-my.sharepoint.com/:v:/g/personal/alice_acme_com/IQ123">Play</a>
        <OriginalName v="Architecture Sync-20261215-Meeting Recording.mp4" />
        <MeetingOrganizerId value="8:orgid:${otherOid}" />
        <RecordingStorage type="MeetingOrganizerOneDrive" userId="${otherOid}" />
        <ICalUid value="ICAL-ARCH-1" />
        <Identifiers>
          <Id type="callId" value="call-arch-1" />
          <Id type="chunkIndex" value="0" />
          <Id type="AMSDocumentID" value="0-ams-1" />
        </Identifiers>
        <RecordingContent contentTypes="Recording+Transcript" timestamp="2026-12-15T08:00:00Z" duration="1:15:30.50">
          <item type="amsTranscript" uri="https://as-prod.asyncgw.teams.microsoft.com/v1/objects/0-ams-1/views/transcript" />
          <item type="onedriveForBusinessVideo" uri="https://acme-my.sharepoint.com/:v:/g/personal/alice_acme_com/IQ123" driveId="b!drv1" driveItemId="ITEM_WITH_TR" />
          <item type="onedriveForBusinessTranscript" uri="https://acme-my.sharepoint.com/personal/alice_acme_com/_api/v2.1/drives/b!drv1/items/ITEM_WITH_TR/versions/current/media/transcripts/tr-1/content" id="tr-1" driveId="b!drv1" driveItemId="ITEM_WITH_TR" />
        </RecordingContent>
      </URIObject>
    `;

    // 1:1 call with NO transcript, even though Teams XML includes placeholder amsTranscript!
    const recOnlyXml = `
      <URIObject type="Video.2/CallRecording.1">
        <RecordingStatus status="Success" code="200" shortChunk="False" />
        <Title>Quick 1:1 Call</Title>
        <a href="https://acme-my.sharepoint.com/:v:/g/personal/me_acme_com/IQ999">Play</a>
        <MeetingOrganizerId value="8:orgid:${selfOid}" />
        <RecordingStorage type="MeetingOrganizerOneDrive" userId="${selfOid}" />
        <Identifiers>
          <Id type="callId" value="call-rec-only" />
          <Id type="AMSDocumentID" value="0-ams-2" />
        </Identifiers>
        <RecordingContent contentTypes="Recording" timestamp="2026-12-16T08:00:00Z" duration="0:12:00">
          <item type="amsTranscript" uri="https://as-prod.asyncgw.teams.microsoft.com/v1/objects/0-ams-2/views/transcript" />
          <item type="onedriveForBusinessVideo" uri="https://acme-my.sharepoint.com/:v:/g/personal/me_acme_com/IQ999" driveId="b!myDrv" driveItemId="ITEM_REC_ONLY" />
        </RecordingContent>
      </URIObject>
    `;

    // External tenant meeting (Partner)
    const externalXml = `
      <URIObject type="Video.2/CallRecording.1">
        <RecordingStatus status="Success" code="200" shortChunk="False" />
        <Title>Partner Workshop</Title>
        <MeetingOrganizerId value="8:orgid:${extOid}" />
        <RecordingStorage type="MeetingOrganizerOneDrive" userId="${extOid}" />
        <Identifiers><Id type="callId" value="call-ext" /></Identifiers>
        <RecordingContent contentTypes="Recording+Transcript" timestamp="2026-12-17T02:00:00Z" duration="2:00:00">
          <item type="onedriveForBusinessVideo" uri="https://microsoft-my.sharepoint.com/:v:/g/personal/partner_example_com/IQEXT" driveId="b!ext" driveItemId="ITEM_EXT" />
          <item type="onedriveForBusinessTranscript" uri="https://microsoft-my.sharepoint.com/personal/partner_example_com/_api/v2.1/drives/b!ext/items/ITEM_EXT/versions/current/media/transcripts/tr-ext/content" id="tr-ext" driveId="b!ext" driveItemId="ITEM_EXT" />
        </RecordingContent>
      </URIObject>
    `;

    const parsed = parseCallRecordingXML(recWithTranscriptXml);
    expect(parsed.title).toBe('Architecture Sync');
    expect(parsed.items.onedriveForBusinessTranscript?.id).toBe('tr-1');

    const loaded: LoadedTeamsIdb = {
      liveEntryCount: 10,
      skippedBlobs: 0,
      dbNames: new Map([
        [101, `Teams:profiles:react-web-client:${tenantId}:${selfOid}:en-us`],
        [202, `Teams:replychain-manager:react-web-client:${tenantId}:${selfOid}:en-us`],
        [303, `Teams:artifacts-manager:react-web-client:${tenantId}:${selfOid}:en-us`],
      ]),
      osNames: new Map([
        ['101:1', 'profiles'],
        ['202:5', 'replychains-2'],
        ['303:2', 'artifacts-manager'],
      ]),
      stores: new Map([
        [
          '101:1',
          {
            dbId: 101,
            dbName: `Teams:profiles:react-web-client:${tenantId}:${selfOid}:en-us`,
            osId: 1,
            osName: 'profiles',
            records: [
              {
                key: selfOid,
                value: { mri: `8:orgid:${selfOid}`, displayName: 'Self User', email: 'me@acme.com' },
                fromBlob: false,
              },
              {
                key: otherOid,
                value: { mri: `8:orgid:${otherOid}`, displayName: 'Alice', email: 'alice@acme.com' },
                fromBlob: false,
              },
              {
                key: extOid,
                value: { mri: `8:orgid:${extOid}`, displayName: 'External Speaker', email: 'partner@example.com' },
                fromBlob: false,
              },
            ],
          },
        ],
        [
          '202:5',
          {
            dbId: 202,
            dbName: `Teams:replychain-manager:react-web-client:${tenantId}:${selfOid}:en-us`,
            osId: 5,
            osName: 'replychains-2',
            records: [
              {
                key: ['19:meeting_arch@thread.v2', '1'],
                fromBlob: true,
                blobRelPath: 'ca/01/1d3',
                value: {
                  conversationId: '19:meeting_arch@thread.v2',
                  messageMap: {
                    m1: { messageType: 'RichText/Media_CallRecording', content: recWithTranscriptXml },
                    m2: { messageType: 'RichText/Media_CallRecording', content: recOnlyXml },
                    m3: { messageType: 'RichText/Media_CallRecording', content: externalXml },
                    m4: {
                      messageType: 'RichText/Html',
                      imDisplayName: 'Bob',
                      originalArrivalTime: '2026-12-14T10:00:00Z',
                      content:
                        '<a href="https://teams.microsoft.com/l/meetingrecap?driveId=b!fwd&amp;driveItemId=ITEM_FWD&amp;sitePath=https%3A%2F%2Facme-my.sharepoint.com%2F%3Av%3A%2Fg%2Fpersonal%2Fbob_acme_com%2FIQFWD&amp;threadId=19%3Ameeting_fwd%40thread.v2&amp;callId=call-fwd">Recap</a>',
                    },
                  },
                },
              },
            ],
          },
        ],
        [
          '303:2',
          {
            dbId: 303,
            dbName: `Teams:artifacts-manager:react-web-client:${tenantId}:${selfOid}:en-us`,
            osId: 2,
            osName: 'artifacts-manager',
            records: [
              {
                key: 'ICAL-ARCH-1',
                fromBlob: false,
                value: {
                  meetingArtifacts: {
                    resources: [
                      {
                        type: 'notes',
                        location: 'https://acme-my.sharepoint.com/:fl:/g/personal/alice_acme_com/LOOP1',
                        metadata: { iCalUid: 'ICAL-ARCH-1' },
                      },
                    ],
                  },
                },
              },
            ],
          },
        ],
      ]),
    };

    const meetings = extractTeamsMeetingsFromLoadedIdb(loaded);
    expect(meetings).toHaveLength(4);

    const arch = meetings.find((m) => m.id === 'ITEM_WITH_TR')!;
    expect(arch.transcript_status).toBe('available');
    expect(arch.storage_bucket).toBe('OtherUserOneDrive');
    expect(arch.organizer).toBe('Alice');
    expect(arch.notes_url).toContain('LOOP1');
    expect(arch.teams_recap_url).toContain('https://teams.microsoft.com/l/meetingrecap?');
    expect(arch.teams_recap_url).toContain('driveItemId=ITEM_WITH_TR');
    expect(arch.transcript_list_api_url).toContain('/items/ITEM_WITH_TR/versions/current/media/transcripts');
    expect(arch.sources).toContain('blob(ca/01/1d3)');

    // Crucial: placeholder amsTranscript on 1:1 call must NOT mark transcript as available
    const recOnly = meetings.find((m) => m.id === 'ITEM_REC_ONLY')!;
    expect(recOnly.transcript_status).toBe('recording_only');
    expect(recOnly.storage_bucket).toBe('MyOneDrive');
    expect(recOnly.transcript_api_url).toBe('');

    const ext = meetings.find((m) => m.id === 'ITEM_EXT')!;
    expect(ext.storage_bucket).toBe('ExternalTenant');
    expect(ext.tenant_label).toBe('Microsoft');

    const fwd = meetings.find((m) => m.id === 'ITEM_FWD')!;
    expect(fwd.transcript_status).toBe('recap_pending');
    expect(fwd.transcript_list_api_url).toContain('https://acme-my.sharepoint.com/personal/bob_acme_com/_api/v2.1/drives/b!fwd/items/ITEM_FWD');

    expect(
      buildTeamsMeetingRecapUrl({
        driveId: 'b!1',
        driveItemId: 'item1',
        sitePath: 'https://acme-my.sharepoint.com/:v:/g/personal/x/IQ1',
        fileUrl: '',
        threadId: '19:abc@thread.v2',
        callId: 'c1',
      }),
    ).toContain('subType=RecapSharingLink_RecapCore');
  });

  it('parses WebVTT speakers, merges adjacent same-speaker cues, interprets locally, and handles SharePoint v2.1 OAuth-only errors', async () => {
    const vtt = `WEBVTT

00:00:01.000 --> 00:00:05.000
<v Alice>今天我们确认一下 Q1 发布计划，决定下周五正式上线。</v>

00:00:06.000 --> 00:00:11.000
<v Alice>我来负责跟进测试环境，并把清单同步给大家。</v>

00:00:15.000 --> 00:00:22.000
<v Bob>有一个风险：SharePoint 接口权限可能延期两天，需要提前确认。</v>
`;

    const parsed = parseTranscriptContent(vtt);
    expect(parsed.format).toBe('vtt');
    // Alice's two adjacent cues within 12s are merged cleanly into 1 readable block
    expect(parsed.cues).toHaveLength(2);
    expect(parsed.cues[0]).toMatchObject({ speaker: 'Alice', start: '00:01', end: '00:11' });
    expect(parsed.cues[1]).toMatchObject({ speaker: 'Bob', start: '00:15' });

    const meeting = {
      id: 'ITEM_WITH_TR',
      title: 'Q1 发布评审',
      file_title: 'Q1.mp4',
      conv_topic: 'Q1',
      timestamp: '2026-12-17T08:00:00Z',
      timestamp_ms: Date.parse('2026-12-17T08:00:00Z'),
      duration: '0:30:00',
      duration_sec: 1800,
      content_types: 'Recording+Transcript',
      transcript_status: 'available' as const,
      organizer: 'Alice',
      organizer_id: 'a1',
      initiator: 'Alice',
      storage_owner: 'Alice',
      storage_type: 'MeetingOrganizerOneDrive',
      storage_bucket: 'OtherUserOneDrive' as const,
      tenant_label: '',
      recording_share_url: 'https://acme-my.sharepoint.com/:v:/g/personal/alice/IQ1',
      recording_web_url: '',
      teams_recap_url: '',
      transcript_api_url:
        'https://acme-my.sharepoint.com/personal/alice/_api/v2.1/drives/b!1/items/ITEM_WITH_TR/versions/current/media/transcripts/t1/content',
      transcript_list_api_url: '',
      transcript_id: 't1',
      notes_url: '',
      meeting_join_url: '',
      drive_id: 'b!1',
      drive_item_id: 'ITEM_WITH_TR',
      call_id: 'c1',
      ical_uid: '',
      conversation_id: '',
      sources: ['replychains-2'],
      has_local_transcript: false,
    };

    stateDb
      .prepare('INSERT INTO teams_meetings VALUES (?, ?, ?, ?)')
      .run(meeting.id, meeting.timestamp_ms, JSON.stringify(meeting), 100);

    // 403 OAuth-only error gives actionable Chinese explanation
    vi.stubGlobal(
      'fetch',
      vi.fn(async () =>
        new Response(
          JSON.stringify({
            error: {
              code: 'notAllowed',
              message: 'OAuth only flow is enabled and the call has not been issued from an app.',
            },
          }),
          { status: 403 },
        ),
      ),
    );
    await expect(
      fetchTeamsTranscriptFromSharePointApi(stateDb, meeting, baseSettings),
    ).rejects.toThrow(/OAuth Bearer/);

    // Direct import parses, summarizes, and updates stored meeting listing
    const saved = await saveAndInterpretTeamsTranscript(
      stateDb,
      meeting,
      { content: vtt, format: 'vtt', source: 'import' },
      baseSettings,
    );
    expect(saved.summary.key_decisions.length).toBeGreaterThanOrEqual(1);
    expect(saved.summary.action_items.length).toBeGreaterThanOrEqual(1);
    expect(saved.summary.risks_and_followups.length).toBeGreaterThanOrEqual(1);
    expect(saved.summary.speakers.map((s) => s.name)).toEqual(['Alice', 'Bob']);

    expect(getStoredTeamsTranscript(stateDb, meeting.id)?.cues).toHaveLength(2);
    const listed = listStoredTeamsMeetings(stateDb, baseSettings);
    expect(listed.stats.local_interpreted).toBe(1);
    expect(listed.items[0]?.has_local_transcript).toBe(true);

    // Search matches meeting title, organizer, and saved transcript full text
    expect(searchStoredTeamsMeetings(stateDb, '发布评审').items.map((m) => m.id)).toEqual([
      'ITEM_WITH_TR',
    ]);
    expect(searchStoredTeamsMeetings(stateDb, '测试环境').items.map((m) => m.id)).toEqual([
      'ITEM_WITH_TR',
    ]);
    expect(searchStoredTeamsMeetings(stateDb, '不存在的关键词').items).toEqual([]);
  });

  it('supports series-inheriting business Tags on Teams meetings and surfaces them in Tag Pulse & Tag Digest', async () => {
    const metaPath = path.join(dir, 'meta.sqlite');
    ensureMetaSchema(metaPath);
    const metaDb = openMetaDb(metaPath, false);
    try {
      const nowMs = Date.now();
      const baseMeeting = (id: string, title: string, offsetHours: number) => ({
        id,
        title,
        file_title: `${title}-20261217_090000-Meeting Recording.mp4`,
        conv_topic: title,
        timestamp: new Date(nowMs - offsetHours * 3600_000).toISOString(),
        timestamp_ms: nowMs - offsetHours * 3600_000,
        duration: '0:45:00',
        duration_sec: 2700,
        content_types: 'Recording+Transcript',
        transcript_status: 'available' as const,
        organizer: 'Alice',
        organizer_id: 'a1',
        initiator: 'Alice',
        storage_owner: 'Alice',
        storage_type: 'MeetingOrganizerOneDrive',
        storage_bucket: 'OtherUserOneDrive' as const,
        tenant_label: '',
        recording_share_url: `https://acme-my.sharepoint.com/:v:/p/alice/${id}`,
        recording_web_url: '',
        teams_recap_url: '',
        transcript_api_url: '',
        transcript_list_api_url: '',
        transcript_id: '',
        notes_url: '',
        meeting_join_url: '',
        drive_id: 'b!1',
        drive_item_id: id,
        call_id: `call-${id}`,
        ical_uid: '',
        conversation_id: '',
        sources: ['replychains-2'],
        has_local_transcript: false,
      });

      const m1 = baseMeeting('M_WEEKLY_1', '[Team] Project Alpha - Weekly Sync', 4);
      const m2 = baseMeeting('M_WEEKLY_2', '[Team] Project Alpha - Weekly Sync (1)', 28);
      const mSolo = baseMeeting('M_SOLO', 'Architecture Review', 2);

      // Series key normalizes trailing "(1)" so recurring sessions share one series key
      expect(deriveMeetingSeriesKey(m1)).toBe(deriveMeetingSeriesKey(m2));
      expect(deriveMeetingSeriesKey(m1)).not.toBe(deriveMeetingSeriesKey(mSolo));

      const insert = stateDb.prepare('INSERT INTO teams_meetings VALUES (?, ?, ?, ?)');
      insert.run(m1.id, m1.timestamp_ms, JSON.stringify(m1), 100);
      insert.run(m2.id, m2.timestamp_ms, JSON.stringify(m2), 100);
      insert.run(mSolo.id, mSolo.timestamp_ms, JSON.stringify(mSolo), 100);

      // Tag M_WEEKLY_1 with series inheritance enabled -> covers both M_WEEKLY_1 and M_WEEKLY_2
      const seriesResult = updateTeamsMeetingTags(stateDb, m1.id, {
        tags: ['Project Alpha', '周会纪要'],
        apply_to_series: true,
      });
      expect(seriesResult.apply_to_series).toBe(true);
      expect(seriesResult.affected_count).toBe(2);

      // A future occurrence of the same weekly series automatically inherits the series tags
      const m3 = baseMeeting('M_WEEKLY_3', '[Team] Project Alpha - Weekly Sync', 1);
      insert.run(m3.id, m3.timestamp_ms, JSON.stringify(m3), 101);

      // Tagging M_SOLO individually with a meeting-only Tag
      updateTeamsMeetingTags(stateDb, mSolo.id, {
        tags: ['架构评审'],
        apply_to_series: false,
      });

      // Add an interpreted transcript to M_WEEKLY_3
      await saveAndInterpretTeamsTranscript(
        stateDb,
        m3,
        {
          content: `WEBVTT

00:00:01.000 --> 00:00:08.000
<v Alice>今天决定下周完成 Project Alpha v2 里程碑发布，我来负责跟进验收清单。</v>
`,
          format: 'vtt',
          source: 'import',
        },
        baseSettings,
      );

      const listed = listStoredTeamsMeetings(stateDb, baseSettings);
      const listedM3 = listed.items.find((m) => m.id === 'M_WEEKLY_3')!;
      expect(listedM3.tags).toEqual(['Project Alpha', '周会纪要']);
      expect(listedM3.series_count).toBe(3);

      // Tag Pulse includes meeting-only Tags and recent_meetings with local summary overview
      const pulse = computeTagPulse(stateDb, metaDb, { windowDays: 7, settings: baseSettings });
      expect(pulse.summary.window_meetings).toBe(4);
      const alphaCard = pulse.tags.find((t) => t.tag === 'Project Alpha')!;
      expect(alphaCard.window_meetings).toBe(3);
      expect(alphaCard.recent_meetings?.[0]?.id).toBe('M_WEEKLY_3');
      expect(alphaCard.recent_meetings?.[0]?.has_local_transcript).toBe(true);
      expect(alphaCard.recent_meetings?.[0]?.summary_overview).toBeTruthy();
      expect(alphaCard.active_members).toContain('Alice');
      expect(pulse.tags.some((t) => t.tag === '架构评审')).toBe(true);

      // Tag Digest includes 关联会议与结论 with key decisions & action items
      const digest = generateTagDigest(
        stateDb,
        metaDb,
        { window_days: 7, tags: ['Project Alpha'], include_meetings: true },
        baseSettings,
      );
      expect(digest.stats.meetings_covered).toBe(3);
      expect(digest.stats.contributors).toBe(1);
      expect(digest.markdown).toContain('### 关联会议与结论');
      expect(digest.markdown).toContain('Project Alpha - Weekly Sync');
      expect(digest.markdown).toContain('关键决策');

      // Respects include_meetings: false
      const digestNoMeetings = generateTagDigest(
        stateDb,
        metaDb,
        { window_days: 7, tags: ['Project Alpha'], include_meetings: false },
        baseSettings,
      );
      expect(digestNoMeetings.stats.meetings_covered).toBeUndefined();
      expect(digestNoMeetings.markdown).not.toContain('### 关联会议与结论');
    } finally {
      metaDb.close();
    }
  });
});
