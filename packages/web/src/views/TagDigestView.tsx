import { useMemo, useState } from 'react';
import {
  Check,
  Clock,
  Copy,
  Download,
  LoaderCircle,
  NotebookText,
  Send,
  Settings2,
  Sparkles,
  Video,
} from 'lucide-react';
import { UNTAGGED_LABEL, type DigestResponse, type TeamsMeetingRecord } from '@watchtower/shared';
import { api } from '@/api/client';
import { useAppDispatch, useAppSelector } from '@/store/hooks';
import { openSettings, toast } from '@/store/appSlice';
import { Segments, Toggle } from '@/components/Common';
import { collectTagSuggestions } from '@/lib/tags';
import { Tabs, TabsList, TabsTrigger, TabsContent } from '@/components/ui/tabs';
import { Button } from '@/components/ui/button';
import { Card } from '@/components/ui/card';
import { Badge } from '@/components/ui/badge';
import { cn } from '@/lib/utils';

function unescapeMarkdown(text: string): string {
  return text.replace(/\\([\\*_[\]<>~`|])/g, '$1');
}

function renderInlineMarkdown(text: string) {
  const tokens: Array<{ type: 'text' | 'bold' | 'code'; value: string }> = [];
  const pattern = /(\*\*[^*]+\*\*|`[^`]+`)/g;
  let last = 0;
  for (const match of text.matchAll(pattern)) {
    const idx = match.index ?? 0;
    if (idx > last) tokens.push({ type: 'text', value: unescapeMarkdown(text.slice(last, idx)) });
    const raw = match[0];
    if (raw.startsWith('**') && raw.endsWith('**')) {
      tokens.push({ type: 'bold', value: unescapeMarkdown(raw.slice(2, -2)) });
    } else if (raw.startsWith('`') && raw.endsWith('`')) {
      tokens.push({ type: 'code', value: unescapeMarkdown(raw.slice(1, -1)) });
    }
    last = idx + raw.length;
  }
  if (last < text.length) tokens.push({ type: 'text', value: unescapeMarkdown(text.slice(last)) });
  return tokens.map((tok, i) => {
    if (tok.type === 'bold') return <strong key={i}>{tok.value}</strong>;
    if (tok.type === 'code')
      return (
        <code key={i} className="rounded bg-muted px-1 py-0.5 font-mono text-xs">
          {tok.value}
        </code>
      );
    return <span key={i}>{tok.value}</span>;
  });
}

function DigestPreview({ text }: { text: string }) {
  return (
    <article className="space-y-2 break-words text-sm leading-relaxed">
      {text.split('\n').map((line, i) => {
        if (!line.trim()) return <div key={i} className="h-1" />;
        const stripped = line.replace(/^(#+|[-*])\s+/, '');
        const body = renderInlineMarkdown(stripped);
        if (line.startsWith('# '))
          return (
            <h2 key={i} className="border-b pb-2 text-lg font-semibold">
              {body}
            </h2>
          );
        if (line.startsWith('## '))
          return (
            <h3 className="mt-4 text-base font-semibold" key={i}>
              {body}
            </h3>
          );
        if (line.startsWith('#'))
          return (
            <h4 className="mt-3 text-sm font-semibold" key={i}>
              {body}
            </h4>
          );
        if (/^[-*] /.test(line))
          return (
            <p key={i} className="flex gap-2 pl-2">
              <span className="text-muted-foreground">•</span>
              <span className="min-w-0 flex-1">{body}</span>
            </p>
          );
        return <p key={i}>{body}</p>;
      })}
    </article>
  );
}

const EMPTY_TEAMS: TeamsMeetingRecord[] = [];

export function TagDigestView() {
  const d = useAppDispatch();
  const watches = useAppSelector((s) => s.watchlist.items);
  const teamsItems = useAppSelector((s) => s.teams.data?.items ?? EMPTY_TEAMS);
  const settings = useAppSelector((s) => s.settings.settings);
  const sharepointReady = Boolean(
    settings?.sharepoint?.enabled && settings.sharepoint.credential.trim(),
  );
  const webhookReady = Boolean(settings?.webhook?.enabled && settings.webhook.url.trim());
  const tags = useMemo(() => {
    const list = collectTagSuggestions([
      ...watches,
      ...teamsItems.map((m) => ({ tags: m.tags ?? [] })),
    ]).map((s) => s.tag);
    if (watches.some((w) => !w.tags.length)) list.push(UNTAGGED_LABEL);
    return list;
  }, [watches, teamsItems]);

  const [chosen, choose] = useState<string[]>([]);
  const [days, setDays] = useState('7');
  const [silent, setSilent] = useState(true);
  const [diffs, setDiffs] = useState(true);
  const [includeMeetings, setIncludeMeetings] = useState(true);
  const [autoAnalyze, setAutoAnalyze] = useState(true);
  const [report, set] = useState<DigestResponse>();
  const [busy, start] = useState(false);

  async function run(task: () => Promise<void>) {
    start(true);
    try {
      await task();
    } catch (e) {
      d(toast(e instanceof Error ? e.message : String(e)));
    } finally {
      start(false);
    }
  }

  function download(r: DigestResponse) {
    const link = document.createElement('a');
    link.href = URL.createObjectURL(
      new Blob([r.markdown], { type: 'text/markdown;charset=utf-8' }),
    );
    link.download = r.title.replace(/[/\\:*?"<>|]/g, '-') + '.md';
    link.click();
    setTimeout(() => URL.revokeObjectURL(link.href), 1000);
  }

  function toggleTag(t: string) {
    choose((prev) => (prev.includes(t) ? prev.filter((v) => v !== t) : [...prev, t]));
  }

  return (
    <div className="page">
      <div className="heading">
        <h2>按 Tag 生成周报 / 晨会简报</h2>
        <button
          type="button"
          onClick={() => d(openSettings('automation'))}
          className="inline-flex items-center gap-1.5 rounded-full border bg-card px-3 py-1 text-xs text-muted-foreground transition-colors hover:border-primary/40 hover:text-foreground"
        >
          <Clock className="size-3.5 text-blue-500" />
          {settings?.automation?.digestScheduleEnabled ? (
            <span>
              定时推送已开启 · {settings.automation.digestScheduleTime}（近{' '}
              {settings.automation.digestWindowDays} 天）
            </span>
          ) : (
            <span>配置每日定时自动推送 →</span>
          )}
        </button>
      </div>
      <div className="grid items-start gap-5 lg:grid-cols-[320px_minmax(0,1fr)]">
        <Card className="space-y-5 p-5">
          <Segments
            value={days}
            options={[
              ['1', '今天 1 天'],
              ['7', '本周 7 天'],
              ['30', '近 30 天'],
            ]}
            onChange={setDays}
          />
          <div>
            <h3>业务 Tag</h3>
            <p className="sub my-2">不选则涵盖全部已关注 Tag</p>
            <div className="flex flex-wrap gap-1.5">
              {tags.map((t) => {
                const active = chosen.includes(t);
                return (
                  <button
                    type="button"
                    key={t}
                    aria-pressed={active}
                    onClick={() => toggleTag(t)}
                    className={cn(
                      'inline-flex max-w-full items-center gap-1 rounded-full border px-2.5 py-1 text-xs transition-colors',
                      active
                        ? 'border-primary/40 bg-primary/12 font-medium text-primary'
                        : 'border-border bg-muted/40 text-foreground/80 hover:border-primary/35 hover:bg-accent',
                    )}
                  >
                    {active && <Check className="size-3" />}
                    <span className="truncate">{t}</span>
                  </button>
                );
              })}
              {!tags.length && <span className="sub">暂无已关注 Tag</span>}
            </div>
          </div>
          <div className="space-y-3 border-t pt-4">
            <Toggle label="包含关联 Teams 会议与纪要结论" checked={includeMeetings} onChange={setIncludeMeetings} />
            <Toggle label="包含静默风险告警" checked={silent} onChange={setSilent} />
            <Toggle label="附带文件变更 Diff 摘要" checked={diffs} onChange={setDiffs} />
            {diffs && (
              <div className="space-y-1 rounded-lg border bg-muted/25 p-3">
                <Toggle
                  label="自动拉取云端未缓存文件摘要"
                  checked={sharepointReady && autoAnalyze}
                  onChange={setAutoAnalyze}
                />
                <p className="text-[11px] text-muted-foreground">
                  {sharepointReady
                    ? '开启后将自动通过 SharePoint 内存拉取近期最多 8 份未缓存文档的改动结论。'
                    : '需先在配置页启用 SharePoint 会话，未启用时仅附带本地已缓存摘要。'}
                </p>
              </div>
            )}
          </div>
          <Button
            className="w-full"
            disabled={busy}
            onClick={() =>
              run(async () =>
                set(
                  await api.digest({
                    window_days: +days,
                    tags: chosen.length ? chosen : undefined,
                    include_silent: silent,
                    include_diffs: diffs,
                    include_meetings: includeMeetings,
                    auto_analyze: diffs && sharepointReady && autoAnalyze,
                  }),
                ),
              )
            }
          >
            {busy ? <LoaderCircle className="animate-spin" /> : <NotebookText />}
            {busy ? '正在汇总并解析改动…' : '生成简报'}
          </Button>
        </Card>
        <Card className="min-w-0 space-y-5 p-5">
          {report ? (
            <>
              <div className="line">
                <Badge variant="secondary">{report.stats.tags_covered} 个 Tag</Badge>
                <Badge variant="info">{report.stats.total_changes} 次变动</Badge>
                {(report.stats.meetings_covered ?? 0) > 0 && (
                  <Badge variant="purple">
                    <Video className="size-3" />
                    {report.stats.meetings_covered} 场会议
                  </Badge>
                )}
                <Badge variant="secondary">{report.stats.contributors} 位成员</Badge>
                {report.stats.silent_alerts > 0 && (
                  <Badge variant="warning">{report.stats.silent_alerts} 个静默告警</Badge>
                )}
                {(report.stats.analyzed_diffs ?? 0) > 0 && (
                  <Badge variant="success">
                    <Sparkles className="size-3" />
                    新解析 {report.stats.analyzed_diffs} 份文档摘要
                  </Badge>
                )}
              </div>
              <div className="line">
                <Button
                  size="sm"
                  variant="outline"
                  onClick={() =>
                    run(async () => {
                      await navigator.clipboard.writeText(report.markdown);
                      d(toast('已复制 Markdown'));
                    })
                  }
                >
                  <Copy />
                  复制 Markdown
                </Button>
                <Button size="sm" variant="outline" onClick={() => download(report)}>
                  <Download />
                  下载 .md
                </Button>
                {webhookReady ? (
                  <Button
                    disabled={busy}
                    size="sm"
                    onClick={() =>
                      run(async () => {
                        const r = await api.send(report);
                        d(toast(r.message));
                      })
                    }
                  >
                    <Send />
                    推送到 Webhook（{settings?.webhook.provider === 'feishu' ? '飞书' : settings?.webhook.provider === 'teams' ? 'Teams' : 'Webhook'}）
                  </Button>
                ) : (
                  <Button
                    size="sm"
                    variant="outline"
                    className="text-muted-foreground"
                    onClick={() => d(openSettings('automation'))}
                  >
                    <Settings2 />
                    配置 Webhook 后可一键推送
                  </Button>
                )}
              </div>
              <Tabs defaultValue="preview">
                <TabsList>
                  <TabsTrigger value="preview">简报预览</TabsTrigger>
                  <TabsTrigger value="raw">Markdown 原文</TabsTrigger>
                </TabsList>
                <TabsContent value="preview" className="pt-2">
                  <DigestPreview text={report.markdown} />
                </TabsContent>
                <TabsContent value="raw" className="pt-2">
                  <pre className="whitespace-pre-wrap break-all rounded-lg bg-muted/40 p-3 font-mono text-xs">
                    {report.markdown}
                  </pre>
                </TabsContent>
              </Tabs>
            </>
          ) : (
            <div className="flex flex-col items-center gap-4 py-20 text-muted-foreground">
              <NotebookText size={32} />
              选择统计范围并生成简报，在这里预览后再分享。
            </div>
          )}
        </Card>
      </div>
    </div>
  );
}
