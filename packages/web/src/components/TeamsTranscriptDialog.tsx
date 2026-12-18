import { useEffect, useMemo, useRef, useState } from 'react';
import {
  AlertCircle,
  Check,
  CloudDownload,
  Copy,
  Download,
  ExternalLink,
  FileText,
  Link2,
  LoaderCircle,
  MessageSquareText,
  Play,
  RefreshCw,
  Search,
  Sparkles,
  Tag,
  Upload,
  Users,
  Video,
} from 'lucide-react';
import type { TeamsMeetingRecord, TeamsTranscriptRecord } from '@watchtower/shared';
import { api } from '@/api/client';
import { useAppDispatch, useAppSelector } from '@/store/hooks';
import { toast } from '@/store/appSlice';
import {
  markMeetingInterpreted,
  openTeamsMeeting,
  openTeamsTagDialog,
} from '@/store/teamsSlice';
import { Dialog, DialogContent, DialogDescription, DialogTitle } from './ui/dialog';
import { Button } from './ui/button';
import { Badge } from './ui/badge';
import { Input, Textarea } from './ui/input';
import { useI18n, type Locale } from '@/lib/i18n';
import { cn, formatTimestamp } from '@/lib/utils';

const GREASYFORK_URL = 'https://greasyfork.org/zh-CN/scripts/593870-teams-transcript-exporter';

const SPEAKER_COLORS = [
  'bg-blue-500/12 text-blue-700 border-blue-500/25 dark:text-blue-300',
  'bg-emerald-500/12 text-emerald-700 border-emerald-500/25 dark:text-emerald-300',
  'bg-violet-500/12 text-violet-700 border-violet-500/25 dark:text-violet-300',
  'bg-amber-500/12 text-amber-800 border-amber-500/25 dark:text-amber-300',
  'bg-rose-500/12 text-rose-700 border-rose-500/25 dark:text-rose-300',
  'bg-cyan-500/12 text-cyan-700 border-cyan-500/25 dark:text-cyan-300',
];

function speakerColor(name: string): string {
  let hash = 0;
  for (let i = 0; i < name.length; i++) hash = (hash * 31 + name.charCodeAt(i)) >>> 0;
  return SPEAKER_COLORS[hash % SPEAKER_COLORS.length] ?? SPEAKER_COLORS[0]!;
}

function buildSummaryMarkdown(
  meeting: TeamsMeetingRecord,
  tr: TeamsTranscriptRecord,
  locale: Locale,
): string {
  const isEn = locale === 'en';
  const s = tr.summary;
  const lines = [
    `# ${meeting.title}`,
    '',
    isEn
      ? `- **Meeting Time**: ${formatTimestamp(meeting.timestamp_ms / 1000)}${meeting.duration ? ` (Duration ${meeting.duration})` : ''}`
      : `- **会议时间**：${formatTimestamp(meeting.timestamp_ms / 1000)}${meeting.duration ? `（时长 ${meeting.duration}）` : ''}`,
    isEn
      ? `- **Organizer / Owner**: ${meeting.organizer || meeting.storage_owner || 'Unknown'}`
      : `- **组织者 / 归属**：${meeting.organizer || meeting.storage_owner || '未知'}`,
  ];
  if (meeting.recording_share_url || meeting.recording_web_url) {
    lines.push(
      isEn
        ? `- **Recording Playback**: ${meeting.recording_share_url || meeting.recording_web_url}`
        : `- **在线回放**：${meeting.recording_share_url || meeting.recording_web_url}`,
    );
  }
  lines.push('', isEn ? '## Overview' : '## 核心概览', '', s.overview);
  if (s.key_decisions.length) {
    lines.push(
      '',
      isEn ? '## Key Decisions' : '## 关键决策',
      '',
      ...s.key_decisions.map((d) => `- ${d}`),
    );
  }
  if (s.action_items.length) {
    lines.push(
      '',
      isEn ? '## Action Items' : '## 行动待办',
      '',
      ...s.action_items.map((a) => `- [ ] ${a}`),
    );
  }
  if (s.risks_and_followups.length) {
    lines.push(
      '',
      isEn ? '## Risks & Follow-ups' : '## 风险与后续跟进',
      '',
      ...s.risks_and_followups.map((r) => `- ${r}`),
    );
  }
  lines.push(
    '',
    isEn ? '## Transcript' : '## 发言逐字稿',
    '',
    ...tr.cues.map((c) =>
      isEn
        ? `- **${c.speaker}**${c.start ? ` (${c.start})` : ''}: ${c.text}`
        : `- **${c.speaker}**${c.start ? ` (${c.start})` : ''}：${c.text}`,
    ),
  );
  return lines.join('\n');
}

function downloadBlob(filename: string, content: string, mime = 'text/plain;charset=utf-8') {
  const link = document.createElement('a');
  link.href = URL.createObjectURL(new Blob([content], { type: mime }));
  link.download = filename.replace(/[/\\:*?"<>|]/g, '-');
  link.click();
  setTimeout(() => URL.revokeObjectURL(link.href), 1000);
}

function LinkRow({
  label,
  hint,
  url,
  onCopy,
}: {
  label: string;
  hint?: string;
  url: string;
  onCopy: (v: string, label: string) => void;
}) {
  const { t } = useI18n();
  if (!url) return null;
  return (
    <div className="space-y-1.5 rounded-lg border bg-card p-3">
      <div className="flex flex-wrap items-center justify-between gap-2">
        <div>
          <p className="text-xs font-semibold">{label}</p>
          {hint && <p className="text-[11px] text-muted-foreground">{hint}</p>}
        </div>
        <div className="flex items-center gap-1.5">
          <Button size="xs" variant="outline" onClick={() => onCopy(url, label)}>
            <Copy className="size-3" />
            {t('复制', 'Copy')}
          </Button>
          <a
            href={url}
            target="_blank"
            rel="noreferrer"
            className="inline-flex h-7 items-center gap-1 rounded-md border bg-primary px-2.5 text-xs font-medium text-primary-foreground transition-colors hover:bg-primary/90"
          >
            {t('打开', 'Open')}
            <ExternalLink className="size-3" />
          </a>
        </div>
      </div>
      <p className="break-all rounded bg-muted/45 px-2 py-1.5 font-mono text-[11px] text-muted-foreground">
        {url}
      </p>
    </div>
  );
}

export function TeamsTranscriptDialog() {
  const dispatch = useAppDispatch();
  const { locale, isEn, t, tf } = useI18n();
  const meetingId = useAppSelector((s) => s.teams.activeMeetingId);
  const cachedMeeting = useAppSelector((s) =>
    s.teams.data?.items.find((m) => m.id === meetingId),
  );
  const [meeting, setMeeting] = useState<TeamsMeetingRecord | null>(cachedMeeting ?? null);
  const [transcript, setTranscript] = useState<TeamsTranscriptRecord | null>(null);
  const [loading, setLoading] = useState(false);
  const [busy, setBusy] = useState<null | 'fetch' | 'import' | 'summarize'>(null);
  const [error, setError] = useState('');
  const [tab, setTab] = useState<'transcript' | 'links'>('transcript');
  const [viewRaw, setViewRaw] = useState(false);
  const [showReplace, setShowReplace] = useState(false);
  const [pasteText, setPasteText] = useState('');
  const [query, setQuery] = useState('');
  const [copiedKey, setCopiedKey] = useState('');
  const fileInputRef = useRef<HTMLInputElement>(null);

  useEffect(() => {
    if (!meetingId) {
      setMeeting(null);
      setTranscript(null);
      setError('');
      setPasteText('');
      setQuery('');
      setShowReplace(false);
      setViewRaw(false);
      return;
    }
    setMeeting(cachedMeeting ?? null);
    setTab('transcript');
    setError('');
    setLoading(true);
    let cancelled = false;
    void api
      .teamsTranscript(meetingId)
      .then((res) => {
        if (cancelled) return;
        setMeeting(res.meeting);
        setTranscript(res.transcript);
      })
      .catch((e) => {
        if (!cancelled) setError(e instanceof Error ? e.message : String(e));
      })
      .finally(() => {
        if (!cancelled) setLoading(false);
      });
    return () => {
      cancelled = true;
    };
  }, [meetingId, cachedMeeting]);

  const filteredCues = useMemo(() => {
    if (!transcript) return [];
    const q = query.trim().toLowerCase();
    if (!q) return transcript.cues;
    return transcript.cues.filter(
      (c) => c.speaker.toLowerCase().includes(q) || c.text.toLowerCase().includes(q),
    );
  }, [transcript, query]);

  if (!meetingId) return null;

  const active = cachedMeeting
    ? {
        ...(meeting ?? cachedMeeting),
        tags: cachedMeeting.tags ?? meeting?.tags,
        inherited_series_tags: cachedMeeting.inherited_series_tags ?? meeting?.inherited_series_tags,
        series_count: cachedMeeting.series_count ?? meeting?.series_count,
      }
    : meeting;
  const playUrl = active ? active.recording_share_url || active.recording_web_url : '';

  async function copyText(val: string, label: string) {
    try {
      await navigator.clipboard.writeText(val);
      setCopiedKey(label);
      dispatch(toast(tf('已复制「{label}」', 'Copied "{label}"', { label })));
      setTimeout(() => setCopiedKey(''), 1800);
    } catch {
      dispatch(
        toast(t('复制失败，请手动选中复制', 'Copy failed — please select and copy manually')),
      );
    }
  }

  async function handleImport(content: string, source: 'import' | 'paste', format?: 'vtt' | 'text') {
    if (!meetingId || !content.trim()) return;
    setBusy('import');
    setError('');
    try {
      const res = await api.importTeamsTranscript(meetingId, { content, source, format });
      setTranscript(res.transcript);
      setPasteText('');
      setShowReplace(false);
      dispatch(
        markMeetingInterpreted({
          id: meetingId,
          updatedAt: res.transcript.updated_at,
          overview: res.transcript.summary.overview,
        }),
      );
      dispatch(
        toast(t('逐字稿已解析并生成会议解读', 'Transcript parsed and meeting summary generated')),
      );
    } catch (e) {
      setError(e instanceof Error ? e.message : String(e));
    } finally {
      setBusy(null);
    }
  }

  async function handleFilePick(file?: File) {
    if (!file) return;
    const text = await file.text();
    const isVtt = /\.(vtt|srt)$/i.test(file.name);
    await handleImport(text, 'import', isVtt ? 'vtt' : undefined);
  }

  async function handleFetchApi() {
    if (!meetingId) return;
    setBusy('fetch');
    setError('');
    try {
      const res = await api.fetchTeamsTranscript(meetingId);
      setTranscript(res.transcript);
      setShowReplace(false);
      dispatch(
        markMeetingInterpreted({
          id: meetingId,
          updatedAt: res.transcript.updated_at,
          overview: res.transcript.summary.overview,
        }),
      );
      dispatch(
        toast(
          t('已从 SharePoint 拉取并完成解读', 'Fetched transcript from SharePoint and generated summary'),
        ),
      );
    } catch (e) {
      setError(e instanceof Error ? e.message : String(e));
    } finally {
      setBusy(null);
    }
  }

  async function handleResummarize() {
    if (!meetingId) return;
    setBusy('summarize');
    setError('');
    try {
      const res = await api.summarizeTeamsTranscript(meetingId);
      setTranscript(res.transcript);
      dispatch(
        markMeetingInterpreted({
          id: meetingId,
          updatedAt: res.transcript.updated_at,
          overview: res.transcript.summary.overview,
        }),
      );
      dispatch(toast(t('已重新生成会议解读', 'Regenerated meeting summary')));
    } catch (e) {
      setError(e instanceof Error ? e.message : String(e));
    } finally {
      setBusy(null);
    }
  }

  const totalSpeakerWords =
    transcript?.summary.speakers.reduce((acc, s) => acc + s.words, 0) || 1;
  const apiLinkLabel = t('Transcript API 链接', 'Transcript API Link');

  return (
    <Dialog open onOpenChange={(open) => !open && dispatch(openTeamsMeeting(null))}>
      <DialogContent className="flex h-[88vh] w-[94vw] max-w-[1360px] flex-col gap-0 overflow-hidden p-0">
        {/* Header */}
        <div className="flex shrink-0 flex-wrap items-center justify-between gap-3 border-b bg-card px-5 py-3.5 pr-12">
          <div className="min-w-0 flex-1 space-y-1">
            <div className="flex flex-wrap items-center gap-2">
              <Video className="size-4 shrink-0 text-blue-500" />
              <DialogTitle className="truncate">
                {active?.title ?? t('Teams 会议详情', 'Teams Meeting Details')}
              </DialogTitle>
              {active?.transcript_status === 'available' && (
                <Badge variant="success">{t('有 Transcript', 'Transcript Available')}</Badge>
              )}
              {active?.transcript_status === 'recap_pending' && (
                <Badge variant="info">{t('Recap 待查', 'Recap Pending')}</Badge>
              )}
              {active?.transcript_status === 'recording_only' && (
                <Badge variant="warning">{t('仅录屏 · 下音频', 'Recording Only')}</Badge>
              )}
              {active?.transcript_status === 'short_chunk' && (
                <Badge variant="secondary">{t('过短片段', 'Short Clip')}</Badge>
              )}
              {transcript && <Badge variant="purple">{t('已本地解读', 'Interpreted')}</Badge>}
            </div>
            <DialogDescription className="flex flex-wrap items-center gap-x-2 gap-y-0.5 text-xs">
              <span>
                {active?.timestamp_ms
                  ? formatTimestamp(active.timestamp_ms / 1000)
                  : t('未知时间', 'Unknown time')}
              </span>
              {active?.duration && (
                <span>
                  · {tf('时长 {duration}', 'Duration {duration}', { duration: active.duration })}
                </span>
              )}
              {(active?.organizer || active?.storage_owner) && (
                <span>· {active.organizer || active.storage_owner}</span>
              )}
              {active?.file_title && <span className="truncate">· {active.file_title}</span>}
            </DialogDescription>
            {active && (
              <div className="flex flex-wrap items-center gap-1.5 pt-1">
                {(active.tags ?? []).map((tag) => (
                  <button
                    key={tag}
                    type="button"
                    onClick={() => dispatch(openTeamsTagDialog(active.id))}
                    className="inline-flex items-center gap-1 rounded-full border border-primary/25 bg-primary/10 px-2.5 py-0.5 text-[11px] font-medium text-primary transition-colors hover:bg-primary/18"
                  >
                    <Tag className="size-2.5" />
                    <span>{tag}</span>
                  </button>
                ))}
                <button
                  type="button"
                  onClick={() => dispatch(openTeamsTagDialog(active.id))}
                  className="inline-flex items-center gap-1 rounded-full border border-dashed border-border px-2.5 py-0.5 text-[11px] text-muted-foreground transition-colors hover:border-primary/40 hover:text-primary"
                >
                  <Tag className="size-2.5" />
                  <span>
                    {(active.tags?.length ?? 0) > 0
                      ? t('编辑 Tag', 'Edit Tags')
                      : t('打业务 Tag', 'Add Tags')}
                  </span>
                </button>
              </div>
            )}
          </div>
          <div className="flex items-center gap-2">
            <div className="inline-flex rounded-lg border bg-muted/50 p-0.5">
              <button
                type="button"
                onClick={() => setTab('transcript')}
                className={cn(
                  'inline-flex items-center gap-1.5 rounded-md px-3 py-1 text-xs font-medium transition-colors',
                  tab === 'transcript'
                    ? 'bg-background text-foreground shadow-xs'
                    : 'text-muted-foreground hover:text-foreground',
                )}
              >
                <MessageSquareText className="size-3.5" />
                {t('逐字稿与解读', 'Transcript & Insights')}
              </button>
              <button
                type="button"
                onClick={() => setTab('links')}
                className={cn(
                  'inline-flex items-center gap-1.5 rounded-md px-3 py-1 text-xs font-medium transition-colors',
                  tab === 'links'
                    ? 'bg-background text-foreground shadow-xs'
                    : 'text-muted-foreground hover:text-foreground',
                )}
              >
                <Link2 className="size-3.5" />
                {t('全部链接', 'All Links')}
              </button>
            </div>
          </div>
        </div>

        {/* Body */}
        <div className="min-h-0 flex-1 overflow-hidden">
          {loading ? (
            <div className="flex h-full items-center justify-center gap-2 text-sm text-muted-foreground">
              <LoaderCircle className="size-4 animate-spin" />
              {t('正在加载会议记录…', 'Loading meeting details…')}
            </div>
          ) : tab === 'links' && active ? (
            <div className="h-full space-y-4 overflow-auto p-5">
              <div className="grid gap-3">
                <LinkRow
                  label={t(
                    'SharePoint 录屏分享链接（推荐 · 浏览器直开 Stream）',
                    'SharePoint Recording Share Link (Recommended · Opens in Stream)',
                  )}
                  hint={t(
                    '在已登录 Microsoft 365 的浏览器中直接打开，配合油猴脚本可下载音频或 .vtt 逐字稿',
                    'Open in a browser signed in to Microsoft 365; pair with the userscript to export audio or .vtt',
                  )}
                  url={active.recording_share_url}
                  onCopy={copyText}
                />
                <LinkRow
                  label={t(
                    'SharePoint 录屏直达路径（.mp4）',
                    'SharePoint Direct Recording Path (.mp4)',
                  )}
                  hint={t(
                    'OneDrive / SharePoint 原始录屏文件路径',
                    'Original recording file path in OneDrive / SharePoint',
                  )}
                  url={active.recording_web_url}
                  onCopy={copyText}
                />
                <LinkRow
                  label={t(
                    'Teams Web Meeting Recap 链接（自动组装）',
                    'Teams Web Meeting Recap URL (Auto-assembled)',
                  )}
                  hint={t(
                    '在浏览器打开 Teams Web Recap 页，支持直接触发油猴脚本导出逐字稿',
                    'Open Teams Web Recap in browser; works with the userscript to export transcripts',
                  )}
                  url={active.teams_recap_url}
                  onCopy={copyText}
                />
                <LinkRow
                  label={t(
                    'SharePoint Transcript 内容 API（永久直链）',
                    'SharePoint Transcript Content API (Permanent Link)',
                  )}
                  hint={t(
                    'SharePoint REST v2.1 永久逐字稿接口，不随 Teams AMS 过期（同源登录或 Bearer Token 可直接读取 VTT）',
                    'Permanent SharePoint REST v2.1 endpoint that outlives Teams AMS tokens (readable via session cookie or Bearer token)',
                  )}
                  url={active.transcript_api_url}
                  onCopy={copyText}
                />
                <LinkRow
                  label={t('SharePoint Transcript 列表查询 API', 'SharePoint Transcript List API')}
                  hint={t(
                    '用于检查该录屏下是否已生成转录节点（特别是转发的 Recap 链接）',
                    'Check whether transcript nodes exist for this recording (useful for forwarded Recap links)',
                  )}
                  url={active.transcript_list_api_url}
                  onCopy={copyText}
                />
                <LinkRow
                  label={t('Loop 会议纪要链接', 'Loop Meeting Notes Link')}
                  url={active.notes_url}
                  onCopy={copyText}
                />
                <LinkRow
                  label={t('Teams 会议原始入会链接', 'Original Teams Meeting Join Link')}
                  url={active.meeting_join_url}
                  onCopy={copyText}
                />
              </div>
              <div className="rounded-lg border bg-muted/25 p-4 text-xs">
                <p className="mb-2.5 font-semibold">{t('底层元数据标识', 'Underlying Metadata IDs')}</p>
                <dl className="grid gap-2 sm:grid-cols-2">
                  {[
                    ['Drive ID', active.drive_id],
                    ['Drive Item ID', active.drive_item_id],
                    ['Transcript ID', active.transcript_id],
                    ['Call ID', active.call_id],
                    ['iCalUid', active.ical_uid],
                    [t('数据来源', 'Data Sources'), active.sources.join(' · ')],
                  ].map(([k, v]) => (
                    <div key={k} className="min-w-0">
                      <dt className="text-muted-foreground">{k}</dt>
                      <dd className="mt-0.5 break-all font-mono text-[11px]">{v || '—'}</dd>
                    </div>
                  ))}
                </dl>
              </div>
            </div>
          ) : !transcript || showReplace ? (
            <div className="h-full overflow-auto p-6">
              <div className="mx-auto grid max-w-5xl gap-5 lg:grid-cols-[360px_minmax(0,1fr)]">
                {/* Step 1: Open playback / script / fetch */}
                <div className="space-y-4 rounded-xl border bg-muted/20 p-5">
                  <div className="space-y-1">
                    <h3 className="text-sm font-semibold">
                      {t('第一步 · 获取逐字稿或音频', 'Step 1 · Get Transcript or Audio')}
                    </h3>
                    {active?.storage_bucket === 'ExternalTenant' && (
                      <div className="flex items-start gap-2 rounded-lg border border-amber-500/35 bg-amber-500/10 p-2.5 text-xs text-amber-800 dark:text-amber-300">
                        <AlertCircle className="mt-0.5 size-4 shrink-0" />
                        <span className="leading-relaxed">
                          {isEn ? (
                            <>
                              This recording is hosted by an external tenant (
                              <b>{active.tenant_label || 'External org'}</b>). Opening SharePoint
                              directly may fail with <code>AADSTS50020</code> unless your account
                              has guest access — ask the organizer (
                              {active.organizer || active.storage_owner}) to share externally or
                              forward the transcript.
                            </>
                          ) : (
                            <>
                              该录屏由外部租户（<b>{active.tenant_label || '外部组织'}</b>
                              ）托管。若公司账号未被添加为对方租户访客，直开 SharePoint 会报{' '}
                              <code>AADSTS50020</code>，需联系组织者（
                              {active.organizer || active.storage_owner}）开启外部分享或转发逐字稿。
                            </>
                          )}
                        </span>
                      </div>
                    )}
                    <p className="text-xs leading-relaxed text-muted-foreground">
                      {active?.transcript_status === 'available'
                        ? t(
                            '该会议已确认存在 SharePoint 永久 Transcript，可通过浏览器回放页配合脚本一键导出 .vtt，或尝试 Bearer API 直拉。',
                            'This meeting has a permanent SharePoint transcript. Export .vtt from the playback page with the userscript, or fetch directly via Bearer API.',
                          )
                        : active?.transcript_status === 'recording_only'
                          ? t(
                              '该会议在通话时未开启转录（仅录屏）。请打开 SharePoint 录屏页下载音频后做转写，再将文本粘贴到右侧解读。',
                              'Transcription was not enabled for this meeting (recording only). Download the audio from SharePoint, transcribe it, and paste the text on the right.',
                            )
                          : active?.transcript_status === 'recap_pending'
                            ? t(
                                '该条来自聊天转发的 Recap 链接，请直接打开 Recap 或录屏页查看是否带逐字稿并导出。',
                                'This entry came from a forwarded Recap link. Open the Recap or playback page to check for a transcript and export it.',
                              )
                            : t(
                                '该条为未导出到 SharePoint 的过短片段，可直接手动粘贴记录文本进行解读。',
                                'This short clip was not exported to SharePoint. You can paste meeting notes or text directly on the right.',
                              )}
                    </p>
                  </div>

                  <div className="grid gap-2">
                    {playUrl && (
                      <a
                        href={playUrl}
                        target="_blank"
                        rel="noreferrer"
                        className="inline-flex h-9 items-center justify-center gap-2 rounded-md bg-primary px-3 text-xs font-medium text-primary-foreground transition-colors hover:bg-primary/90"
                      >
                        <Play className="size-3.5" />
                        {t('打开 SharePoint 在线回放页', 'Open SharePoint Playback')}
                        <ExternalLink className="size-3" />
                      </a>
                    )}
                    {active?.teams_recap_url && (
                      <a
                        href={active.teams_recap_url}
                        target="_blank"
                        rel="noreferrer"
                        className="inline-flex h-9 items-center justify-center gap-2 rounded-md border bg-background px-3 text-xs font-medium transition-colors hover:bg-accent"
                      >
                        <Video className="size-3.5 text-blue-500" />
                        {t('打开 Teams Web Recap 页', 'Open Teams Web Recap')}
                        <ExternalLink className="size-3" />
                      </a>
                    )}
                    {active?.transcript_api_url && (
                      <div className="grid grid-cols-2 gap-2">
                        <Button
                          type="button"
                          size="sm"
                          variant="outline"
                          disabled={busy === 'fetch'}
                          onClick={() => void handleFetchApi()}
                        >
                          {busy === 'fetch' ? (
                            <LoaderCircle className="size-3.5 animate-spin" />
                          ) : (
                            <CloudDownload className="size-3.5" />
                          )}
                          {t('API 直拉 VTT', 'Fetch VTT via API')}
                        </Button>
                        <Button
                          type="button"
                          size="sm"
                          variant="outline"
                          onClick={() => void copyText(active.transcript_api_url, apiLinkLabel)}
                        >
                          {copiedKey === apiLinkLabel ? (
                            <Check className="size-3.5 text-emerald-500" />
                          ) : (
                            <Copy className="size-3.5" />
                          )}
                          {t('复制 API 链', 'Copy API URL')}
                        </Button>
                      </div>
                    )}
                  </div>

                  <div className="rounded-lg border bg-background p-3 text-xs text-muted-foreground">
                    <p className="font-medium text-foreground">
                      {t('配合油猴脚本一键导出', 'One-Click Export via Userscript')}
                    </p>
                    <p className="mt-1 leading-relaxed">
                      {isEn ? (
                        <>
                          Install{' '}
                          <a
                            href={GREASYFORK_URL}
                            target="_blank"
                            rel="noreferrer"
                            className="inline-flex items-center gap-0.5 font-medium text-primary underline underline-offset-2"
                          >
                            Teams Transcript Exporter
                            <ExternalLink className="size-3" />
                          </a>{' '}
                          in your browser, then open the playback or Teams Recap page above to
                          download audio or <code>.vtt</code> transcripts and drop them on the
                          right.
                        </>
                      ) : (
                        <>
                          在浏览器安装{' '}
                          <a
                            href={GREASYFORK_URL}
                            target="_blank"
                            rel="noreferrer"
                            className="inline-flex items-center gap-0.5 font-medium text-primary underline underline-offset-2"
                          >
                            Teams Transcript Exporter
                            <ExternalLink className="size-3" />
                          </a>{' '}
                          后，打开上方「在线回放页」或「Teams Recap 页」即可一键下载音频或{' '}
                          <code>.vtt</code> 逐字稿，再拖入右侧自动解析解读。
                        </>
                      )}
                    </p>
                  </div>
                </div>

                {/* Step 2: Import / Paste VTT */}
                <div className="space-y-4 rounded-xl border bg-card p-5">
                  <div className="flex flex-wrap items-center justify-between gap-2">
                    <div>
                      <h3 className="text-sm font-semibold">
                        {t(
                          '第二步 · 导入或粘贴逐字稿，生成会议解读',
                          'Step 2 · Import or Paste Transcript',
                        )}
                      </h3>
                      <p className="mt-0.5 text-xs text-muted-foreground">
                        {isEn ? (
                          <>
                            Supports standard Teams WebVTT (<code>.vtt</code>), SRT, or plain-text
                            notes. Saved locally once imported.
                          </>
                        ) : (
                          <>
                            支持标准 Teams WebVTT（<code>.vtt</code>
                            ）、SRT 或纯文本发言记录，导入后持久保存在本地数据库。
                          </>
                        )}
                      </p>
                    </div>
                    {transcript && (
                      <Button size="xs" variant="ghost" onClick={() => setShowReplace(false)}>
                        {t('返回已保存解读', 'Back to Summary')}
                      </Button>
                    )}
                  </div>

                  <input
                    ref={fileInputRef}
                    type="file"
                    accept=".vtt,.txt,.srt,.md,text/vtt,text/plain"
                    className="hidden"
                    onChange={(e) => {
                      const f = e.target.files?.[0];
                      if (f) void handleFilePick(f);
                      e.target.value = '';
                    }}
                  />
                  <div
                    onDragOver={(e) => e.preventDefault()}
                    onDrop={(e) => {
                      e.preventDefault();
                      const f = e.dataTransfer.files?.[0];
                      if (f) void handleFilePick(f);
                    }}
                    className="flex flex-col items-center justify-center gap-2 rounded-lg border border-dashed bg-muted/25 px-4 py-6 text-center"
                  >
                    <Upload className="size-5 text-muted-foreground" />
                    <p className="text-xs font-medium">
                      {t('拖拽 .vtt / .txt 逐字稿文件到此处', 'Drop a .vtt / .txt transcript file here')}
                    </p>
                    <Button
                      type="button"
                      size="sm"
                      variant="outline"
                      disabled={busy === 'import'}
                      onClick={() => fileInputRef.current?.click()}
                    >
                      {t('选择本地文件导入', 'Choose Local File')}
                    </Button>
                  </div>

                  <div className="space-y-2">
                    <label className="block text-xs font-medium text-muted-foreground">
                      {t('或直接粘贴 WEBVTT / 逐字稿正文', 'Or paste WEBVTT / transcript text directly')}
                    </label>
                    <Textarea
                      rows={7}
                      className="font-mono text-xs"
                      placeholder={t(
                        'WEBVTT\n\n00:00:01.000 --> 00:00:06.200\n<v Alice>今天我们确认一下下周的发布计划...</v>',
                        'WEBVTT\n\n00:00:01.000 --> 00:00:06.200\n<v Alice>Let us confirm next week’s release plan...</v>',
                      )}
                      value={pasteText}
                      onChange={(e) => setPasteText(e.target.value)}
                    />
                  </div>

                  {error && (
                    <div className="flex items-start gap-2 rounded-lg border border-red-500/30 bg-red-500/10 p-3 text-xs text-red-700 dark:text-red-300">
                      <AlertCircle className="mt-0.5 size-4 shrink-0" />
                      <span className="leading-relaxed">{error}</span>
                    </div>
                  )}

                  <div className="flex justify-end">
                    <Button
                      type="button"
                      disabled={busy !== null || !pasteText.trim()}
                      onClick={() => void handleImport(pasteText, 'paste')}
                    >
                      {busy === 'import' ? (
                        <LoaderCircle className="size-4 animate-spin" />
                      ) : (
                        <Sparkles className="size-4" />
                      )}
                      {t('解析并生成会议解读', 'Parse & Generate Summary')}
                    </Button>
                  </div>
                </div>
              </div>
            </div>
          ) : (
            /* 2-Pane Interpreted Transcript Studio */
            <div className="flex h-full min-h-0 flex-col lg:flex-row">
              {/* Left: Searchable dialogue cues / raw VTT */}
              <div className="flex min-h-0 min-w-0 flex-1 flex-col">
                <div className="flex shrink-0 flex-wrap items-center gap-2 border-b bg-muted/20 px-4 py-2.5">
                  <div className="relative min-w-44 flex-1">
                    <Search className="absolute left-2.5 top-2 size-3.5 text-muted-foreground" />
                    <Input
                      className="h-8 pl-8 text-xs"
                      placeholder={t('搜索发言人或讨论关键词…', 'Search speakers or keywords…')}
                      value={query}
                      onChange={(e) => setQuery(e.target.value)}
                    />
                  </div>
                  <div className="inline-flex rounded-md border bg-background p-0.5">
                    <button
                      type="button"
                      onClick={() => setViewRaw(false)}
                      className={cn(
                        'rounded px-2 py-1 text-xs',
                        !viewRaw ? 'bg-primary text-primary-foreground' : 'text-muted-foreground',
                      )}
                    >
                      {tf('发言时间轴 ({count})', 'Timeline ({count})', {
                        count: filteredCues.length,
                      })}
                    </button>
                    <button
                      type="button"
                      onClick={() => setViewRaw(true)}
                      className={cn(
                        'rounded px-2 py-1 text-xs',
                        viewRaw ? 'bg-primary text-primary-foreground' : 'text-muted-foreground',
                      )}
                    >
                      {t('原始 VTT', 'Raw VTT')}
                    </button>
                  </div>
                  {active && (
                    <>
                      <Button
                        size="xs"
                        variant="outline"
                        onClick={() =>
                          downloadBlob(
                            `${active.title}-${t('会议解读', 'summary')}.md`,
                            buildSummaryMarkdown(active, transcript, locale),
                            'text/markdown;charset=utf-8',
                          )
                        }
                      >
                        <Download className="size-3" />
                        {t('导出 .md', 'Export .md')}
                      </Button>
                      <Button
                        size="xs"
                        variant="outline"
                        onClick={() =>
                          downloadBlob(
                            `${active.title}.${transcript.format === 'vtt' ? 'vtt' : 'txt'}`,
                            transcript.raw_content,
                          )
                        }
                      >
                        <FileText className="size-3" />
                        {t('原文件', 'Raw File')}
                      </Button>
                    </>
                  )}
                  <Button size="xs" variant="ghost" onClick={() => setShowReplace(true)}>
                    {t('重新导入', 'Re-import')}
                  </Button>
                </div>

                <div className="min-h-0 flex-1 overflow-auto p-4">
                  {viewRaw ? (
                    <pre className="whitespace-pre-wrap break-words rounded-lg bg-muted/35 p-4 font-mono text-xs leading-relaxed">
                      {transcript.raw_content}
                    </pre>
                  ) : (
                    <div className="space-y-3">
                      {filteredCues.map((cue, idx) => (
                        <div
                          key={idx}
                          className="rounded-lg border bg-card p-3 transition-colors hover:bg-muted/20"
                        >
                          <div className="mb-1.5 flex items-center gap-2">
                            <span
                              className={cn(
                                'inline-flex items-center rounded-full border px-2 py-0.5 text-[11px] font-medium',
                                speakerColor(cue.speaker),
                              )}
                            >
                              {cue.speaker}
                            </span>
                            {cue.start && (
                              <span className="font-mono text-[11px] text-muted-foreground">
                                {cue.start}
                                {cue.end ? ` – ${cue.end}` : ''}
                              </span>
                            )}
                          </div>
                          <p className="text-sm leading-relaxed">{cue.text}</p>
                        </div>
                      ))}
                      {!filteredCues.length && (
                        <p className="py-12 text-center text-xs text-muted-foreground">
                          {t('没有匹配的发言内容', 'No matching transcript cues')}
                        </p>
                      )}
                    </div>
                  )}
                </div>
              </div>

              {/* Right: Meeting Intelligence Interpretation Rail */}
              <aside className="flex w-full shrink-0 flex-col border-t bg-muted/15 lg:w-96 lg:border-l lg:border-t-0">
                <div className="flex shrink-0 items-center justify-between gap-2 border-b px-4 py-2.5">
                  <div className="flex items-center gap-1.5">
                    <Sparkles className="size-4 text-violet-500" />
                    <b className="text-xs">{t('会议智能解读', 'Meeting Insights')}</b>
                    <Badge variant={transcript.summary.mode === 'llm' ? 'purple' : 'secondary'}>
                      {transcript.summary.mode === 'llm'
                        ? transcript.summary.model || 'LLM'
                        : t('规则引擎', 'Heuristic')}
                    </Badge>
                  </div>
                  <div className="flex items-center gap-1">
                    <Button
                      size="xs"
                      variant="ghost"
                      disabled={busy === 'summarize'}
                      onClick={() => void handleResummarize()}
                      title={t('重新生成会议解读', 'Regenerate meeting summary')}
                    >
                      <RefreshCw className={cn('size-3', busy === 'summarize' && 'animate-spin')} />
                      {t('重算', 'Regenerate')}
                    </Button>
                    {active && (
                      <Button
                        size="xs"
                        variant="outline"
                        onClick={() =>
                          void copyText(
                            buildSummaryMarkdown(active, transcript, locale),
                            t('会议纪要', 'Meeting Summary'),
                          )
                        }
                      >
                        <Copy className="size-3" />
                        {t('复制纪要', 'Copy Summary')}
                      </Button>
                    )}
                  </div>
                </div>

                <div className="min-h-0 flex-1 space-y-4 overflow-auto p-4 text-xs">
                  {error && (
                    <div className="rounded-lg border border-red-500/30 bg-red-500/10 p-2.5 text-red-700 dark:text-red-300">
                      {error}
                    </div>
                  )}

                  <section className="space-y-1.5 rounded-lg border bg-card p-3">
                    <p className="font-semibold">{t('核心概览', 'Overview')}</p>
                    <p className="leading-relaxed text-muted-foreground">
                      {transcript.summary.overview}
                    </p>
                  </section>

                  {transcript.summary.key_decisions.length > 0 && (
                    <section className="space-y-1.5 rounded-lg border bg-card p-3">
                      <p className="font-semibold text-emerald-700 dark:text-emerald-300">
                        {tf('关键决策（{count}）', 'Key Decisions ({count})', {
                          count: transcript.summary.key_decisions.length,
                        })}
                      </p>
                      <ul className="space-y-1.5 leading-relaxed text-muted-foreground">
                        {transcript.summary.key_decisions.map((item, i) => (
                          <li key={i} className="flex gap-1.5">
                            <span>•</span>
                            <span>{item}</span>
                          </li>
                        ))}
                      </ul>
                    </section>
                  )}

                  {transcript.summary.action_items.length > 0 && (
                    <section className="space-y-1.5 rounded-lg border bg-card p-3">
                      <p className="font-semibold text-blue-700 dark:text-blue-300">
                        {tf('行动待办（{count}）', 'Action Items ({count})', {
                          count: transcript.summary.action_items.length,
                        })}
                      </p>
                      <ul className="space-y-1.5 leading-relaxed text-muted-foreground">
                        {transcript.summary.action_items.map((item, i) => (
                          <li key={i} className="flex gap-1.5">
                            <span>☐</span>
                            <span>{item}</span>
                          </li>
                        ))}
                      </ul>
                    </section>
                  )}

                  {transcript.summary.risks_and_followups.length > 0 && (
                    <section className="space-y-1.5 rounded-lg border border-amber-500/30 bg-amber-500/5 p-3">
                      <p className="font-semibold text-amber-800 dark:text-amber-300">
                        {tf('风险与后续跟进（{count}）', 'Risks & Follow-ups ({count})', {
                          count: transcript.summary.risks_and_followups.length,
                        })}
                      </p>
                      <ul className="space-y-1.5 leading-relaxed text-muted-foreground">
                        {transcript.summary.risks_and_followups.map((item, i) => (
                          <li key={i} className="flex gap-1.5">
                            <span>•</span>
                            <span>{item}</span>
                          </li>
                        ))}
                      </ul>
                    </section>
                  )}

                  {transcript.summary.speakers.length > 0 && (
                    <section className="space-y-2 rounded-lg border bg-card p-3">
                      <p className="flex items-center gap-1.5 font-semibold">
                        <Users className="size-3.5 text-muted-foreground" />
                        {tf('发言人分布（{count} 人）', 'Speakers ({count})', {
                          count: transcript.summary.speakers.length,
                        })}
                      </p>
                      <div className="space-y-2">
                        {transcript.summary.speakers.slice(0, 8).map((sp) => {
                          const pct = Math.max(4, Math.round((100 * sp.words) / totalSpeakerWords));
                          return (
                            <div key={sp.name} className="space-y-1">
                              <div className="flex items-center justify-between gap-2">
                                <span className="truncate font-medium">{sp.name}</span>
                                <span className="shrink-0 text-[11px] text-muted-foreground">
                                  {tf('{segments} 段 · {pct}%', '{segments} cues · {pct}%', {
                                    segments: sp.segments,
                                    pct,
                                  })}
                                </span>
                              </div>
                              <div className="h-1.5 overflow-hidden rounded-full bg-muted">
                                <div
                                  className="h-full rounded-full bg-blue-500/75"
                                  style={{ width: `${pct}%` }}
                                />
                              </div>
                            </div>
                          );
                        })}
                      </div>
                    </section>
                  )}
                </div>
              </aside>
            </div>
          )}
        </div>
      </DialogContent>
    </Dialog>
  );
}
