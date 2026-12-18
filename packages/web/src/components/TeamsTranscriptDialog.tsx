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

function buildSummaryMarkdown(meeting: TeamsMeetingRecord, tr: TeamsTranscriptRecord): string {
  const s = tr.summary;
  const lines = [
    `# ${meeting.title}`,
    '',
    `- **会议时间**：${formatTimestamp(meeting.timestamp_ms / 1000)}${meeting.duration ? `（时长 ${meeting.duration}）` : ''}`,
    `- **组织者 / 归属**：${meeting.organizer || meeting.storage_owner || '未知'}`,
  ];
  if (meeting.recording_share_url || meeting.recording_web_url) {
    lines.push(`- **在线回放**：${meeting.recording_share_url || meeting.recording_web_url}`);
  }
  lines.push('', '## 核心概览', '', s.overview);
  if (s.key_decisions.length) {
    lines.push('', '## 关键决策', '', ...s.key_decisions.map((d) => `- ${d}`));
  }
  if (s.action_items.length) {
    lines.push('', '## 行动待办', '', ...s.action_items.map((a) => `- [ ] ${a}`));
  }
  if (s.risks_and_followups.length) {
    lines.push('', '## 风险与后续跟进', '', ...s.risks_and_followups.map((r) => `- ${r}`));
  }
  lines.push(
    '',
    '## 发言逐字稿',
    '',
    ...tr.cues.map((c) => `- **${c.speaker}**${c.start ? ` (${c.start})` : ''}：${c.text}`),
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
            复制
          </Button>
          <a
            href={url}
            target="_blank"
            rel="noreferrer"
            className="inline-flex h-7 items-center gap-1 rounded-md border bg-primary px-2.5 text-xs font-medium text-primary-foreground transition-colors hover:bg-primary/90"
          >
            打开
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
      dispatch(toast(`已复制「${label}」`));
      setTimeout(() => setCopiedKey(''), 1800);
    } catch {
      dispatch(toast('复制失败，请手动选中复制'));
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
      dispatch(toast('逐字稿已解析并生成会议解读'));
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
      dispatch(toast('已从 SharePoint 拉取并完成解读'));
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
      dispatch(toast('已重新生成会议解读'));
    } catch (e) {
      setError(e instanceof Error ? e.message : String(e));
    } finally {
      setBusy(null);
    }
  }

  const totalSpeakerWords =
    transcript?.summary.speakers.reduce((acc, s) => acc + s.words, 0) || 1;

  return (
    <Dialog open onOpenChange={(open) => !open && dispatch(openTeamsMeeting(null))}>
      <DialogContent className="flex h-[88vh] w-[94vw] max-w-[1360px] flex-col gap-0 overflow-hidden p-0">
        {/* Header */}
        <div className="flex shrink-0 flex-wrap items-center justify-between gap-3 border-b bg-card px-5 py-3.5 pr-12">
          <div className="min-w-0 flex-1 space-y-1">
            <div className="flex flex-wrap items-center gap-2">
              <Video className="size-4 shrink-0 text-blue-500" />
              <DialogTitle className="truncate">{active?.title ?? 'Teams 会议详情'}</DialogTitle>
              {active?.transcript_status === 'available' && (
                <Badge variant="success">有 Transcript</Badge>
              )}
              {active?.transcript_status === 'recap_pending' && (
                <Badge variant="info">Recap 待查</Badge>
              )}
              {active?.transcript_status === 'recording_only' && (
                <Badge variant="warning">仅录屏 · 下音频</Badge>
              )}
              {active?.transcript_status === 'short_chunk' && (
                <Badge variant="secondary">过短片段</Badge>
              )}
              {transcript && <Badge variant="purple">已本地解读</Badge>}
            </div>
            <DialogDescription className="flex flex-wrap items-center gap-x-2 gap-y-0.5 text-xs">
              <span>
                {active?.timestamp_ms ? formatTimestamp(active.timestamp_ms / 1000) : '未知时间'}
              </span>
              {active?.duration && <span>· 时长 {active.duration}</span>}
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
                  <span>{(active.tags?.length ?? 0) > 0 ? '编辑 Tag' : '打业务 Tag'}</span>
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
                逐字稿与解读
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
                全部链接
              </button>
            </div>
          </div>
        </div>

        {/* Body */}
        <div className="min-h-0 flex-1 overflow-hidden">
          {loading ? (
            <div className="flex h-full items-center justify-center gap-2 text-sm text-muted-foreground">
              <LoaderCircle className="size-4 animate-spin" />
              正在加载会议记录…
            </div>
          ) : tab === 'links' && active ? (
            <div className="h-full space-y-4 overflow-auto p-5">
              <div className="grid gap-3">
                <LinkRow
                  label="SharePoint 录屏分享链接（推荐 · 浏览器直开 Stream）"
                  hint="在已登录 Microsoft 365 的浏览器中直接打开，配合油猴脚本可下载音频或 .vtt 逐字稿"
                  url={active.recording_share_url}
                  onCopy={copyText}
                />
                <LinkRow
                  label="SharePoint 录屏直达路径（.mp4）"
                  hint="OneDrive / SharePoint 原始录屏文件路径"
                  url={active.recording_web_url}
                  onCopy={copyText}
                />
                <LinkRow
                  label="Teams Web Meeting Recap 链接（自动组装）"
                  hint="在浏览器打开 Teams Web Recap 页，支持直接触发油猴脚本导出逐字稿"
                  url={active.teams_recap_url}
                  onCopy={copyText}
                />
                <LinkRow
                  label="SharePoint Transcript 内容 API（永久直链）"
                  hint="SharePoint REST v2.1 永久逐字稿接口，不随 Teams AMS 过期（同源登录或 Bearer Token 可直接读取 VTT）"
                  url={active.transcript_api_url}
                  onCopy={copyText}
                />
                <LinkRow
                  label="SharePoint Transcript 列表查询 API"
                  hint="用于检查该录屏下是否已生成转录节点（特别是转发的 Recap 链接）"
                  url={active.transcript_list_api_url}
                  onCopy={copyText}
                />
                <LinkRow
                  label="Loop 会议纪要链接"
                  url={active.notes_url}
                  onCopy={copyText}
                />
                <LinkRow
                  label="Teams 会议原始入会链接"
                  url={active.meeting_join_url}
                  onCopy={copyText}
                />
              </div>
              <div className="rounded-lg border bg-muted/25 p-4 text-xs">
                <p className="mb-2.5 font-semibold">底层元数据标识</p>
                <dl className="grid gap-2 sm:grid-cols-2">
                  {[
                    ['Drive ID', active.drive_id],
                    ['Drive Item ID', active.drive_item_id],
                    ['Transcript ID', active.transcript_id],
                    ['Call ID', active.call_id],
                    ['iCalUid', active.ical_uid],
                    ['数据来源', active.sources.join(' · ')],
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
                    <h3 className="text-sm font-semibold">第一步 · 获取逐字稿或音频</h3>
                    {active?.storage_bucket === 'ExternalTenant' && (
                      <div className="flex items-start gap-2 rounded-lg border border-amber-500/35 bg-amber-500/10 p-2.5 text-xs text-amber-800 dark:text-amber-300">
                        <AlertCircle className="mt-0.5 size-4 shrink-0" />
                        <span className="leading-relaxed">
                          该录屏由外部租户（<b>{active.tenant_label || '外部组织'}</b>）托管。若公司账号未被添加为对方租户访客，直开 SharePoint 会报 <code>AADSTS50020</code>，需联系组织者（{active.organizer || active.storage_owner}）开启外部分享或转发逐字稿。
                        </span>
                      </div>
                    )}
                    <p className="text-xs leading-relaxed text-muted-foreground">
                      {active?.transcript_status === 'available'
                        ? '该会议已确认存在 SharePoint 永久 Transcript，可通过浏览器回放页配合脚本一键导出 .vtt，或尝试 Bearer API 直拉。'
                        : active?.transcript_status === 'recording_only'
                          ? '该会议在通话时未开启转录（仅录屏）。请打开 SharePoint 录屏页下载音频后做转写，再将文本粘贴到右侧解读。'
                          : active?.transcript_status === 'recap_pending'
                            ? '该条来自聊天转发的 Recap 链接，请直接打开 Recap 或录屏页查看是否带逐字稿并导出。'
                            : '该条为未导出到 SharePoint 的过短片段，可直接手动粘贴记录文本进行解读。'}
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
                        打开 SharePoint 在线回放页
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
                        打开 Teams Web Recap 页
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
                          API 直拉 VTT
                        </Button>
                        <Button
                          type="button"
                          size="sm"
                          variant="outline"
                          onClick={() =>
                            void copyText(active.transcript_api_url, 'Transcript API 链接')
                          }
                        >
                          {copiedKey === 'Transcript API 链接' ? (
                            <Check className="size-3.5 text-emerald-500" />
                          ) : (
                            <Copy className="size-3.5" />
                          )}
                          复制 API 链
                        </Button>
                      </div>
                    )}
                  </div>

                  <div className="rounded-lg border bg-background p-3 text-xs text-muted-foreground">
                    <p className="font-medium text-foreground">配合油猴脚本一键导出</p>
                    <p className="mt-1 leading-relaxed">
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
                    </p>
                  </div>
                </div>

                {/* Step 2: Import / Paste VTT */}
                <div className="space-y-4 rounded-xl border bg-card p-5">
                  <div className="flex flex-wrap items-center justify-between gap-2">
                    <div>
                      <h3 className="text-sm font-semibold">第二步 · 导入或粘贴逐字稿，生成会议解读</h3>
                      <p className="mt-0.5 text-xs text-muted-foreground">
                        支持标准 Teams WebVTT（<code>.vtt</code>）、SRT 或纯文本发言记录，导入后持久保存在本地数据库。
                      </p>
                    </div>
                    {transcript && (
                      <Button size="xs" variant="ghost" onClick={() => setShowReplace(false)}>
                        返回已保存解读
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
                    <p className="text-xs font-medium">拖拽 .vtt / .txt 逐字稿文件到此处</p>
                    <Button
                      type="button"
                      size="sm"
                      variant="outline"
                      disabled={busy === 'import'}
                      onClick={() => fileInputRef.current?.click()}
                    >
                      选择本地文件导入
                    </Button>
                  </div>

                  <div className="space-y-2">
                    <label className="block text-xs font-medium text-muted-foreground">
                      或直接粘贴 WEBVTT / 逐字稿正文
                    </label>
                    <Textarea
                      rows={7}
                      className="font-mono text-xs"
                      placeholder={'WEBVTT\n\n00:00:01.000 --> 00:00:06.200\n<v Alice>今天我们确认一下下周的发布计划...</v>'}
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
                      解析并生成会议解读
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
                      placeholder="搜索发言人或讨论关键词…"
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
                      发言时间轴 ({filteredCues.length})
                    </button>
                    <button
                      type="button"
                      onClick={() => setViewRaw(true)}
                      className={cn(
                        'rounded px-2 py-1 text-xs',
                        viewRaw ? 'bg-primary text-primary-foreground' : 'text-muted-foreground',
                      )}
                    >
                      原始 VTT
                    </button>
                  </div>
                  {active && (
                    <>
                      <Button
                        size="xs"
                        variant="outline"
                        onClick={() =>
                          downloadBlob(
                            `${active.title}-会议解读.md`,
                            buildSummaryMarkdown(active, transcript),
                            'text/markdown;charset=utf-8',
                          )
                        }
                      >
                        <Download className="size-3" />
                        导出 .md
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
                        原文件
                      </Button>
                    </>
                  )}
                  <Button size="xs" variant="ghost" onClick={() => setShowReplace(true)}>
                    重新导入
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
                          没有匹配的发言内容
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
                    <b className="text-xs">会议智能解读</b>
                    <Badge variant={transcript.summary.mode === 'llm' ? 'purple' : 'secondary'}>
                      {transcript.summary.mode === 'llm'
                        ? transcript.summary.model || 'LLM'
                        : '规则引擎'}
                    </Badge>
                  </div>
                  <div className="flex items-center gap-1">
                    <Button
                      size="xs"
                      variant="ghost"
                      disabled={busy === 'summarize'}
                      onClick={() => void handleResummarize()}
                      title="重新生成会议解读"
                    >
                      <RefreshCw className={cn('size-3', busy === 'summarize' && 'animate-spin')} />
                      重算
                    </Button>
                    {active && (
                      <Button
                        size="xs"
                        variant="outline"
                        onClick={() =>
                          void copyText(buildSummaryMarkdown(active, transcript), '会议纪要')
                        }
                      >
                        <Copy className="size-3" />
                        复制纪要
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
                    <p className="font-semibold">核心概览</p>
                    <p className="leading-relaxed text-muted-foreground">
                      {transcript.summary.overview}
                    </p>
                  </section>

                  {transcript.summary.key_decisions.length > 0 && (
                    <section className="space-y-1.5 rounded-lg border bg-card p-3">
                      <p className="font-semibold text-emerald-700 dark:text-emerald-300">
                        关键决策（{transcript.summary.key_decisions.length}）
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
                        行动待办（{transcript.summary.action_items.length}）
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
                        风险与后续跟进（{transcript.summary.risks_and_followups.length}）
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
                        发言人分布（{transcript.summary.speakers.length} 人）
                      </p>
                      <div className="space-y-2">
                        {transcript.summary.speakers.slice(0, 8).map((sp) => {
                          const pct = Math.max(4, Math.round((100 * sp.words) / totalSpeakerWords));
                          return (
                            <div key={sp.name} className="space-y-1">
                              <div className="flex items-center justify-between gap-2">
                                <span className="truncate font-medium">{sp.name}</span>
                                <span className="shrink-0 text-[11px] text-muted-foreground">
                                  {sp.segments} 段 · {pct}%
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
