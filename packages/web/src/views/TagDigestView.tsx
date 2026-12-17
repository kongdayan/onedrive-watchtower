import { useState } from 'react';
import { Copy, Download, Send, NotebookText } from 'lucide-react';
import type { DigestResponse } from '@watchtower/shared';
import { api } from '@/api/client';
import { useAppDispatch, useAppSelector } from '@/store/hooks';
import { toast } from '@/store/appSlice';
import { Segments, Toggle } from '@/components/Common';
import { Tabs, TabsList, TabsTrigger, TabsContent } from '@/components/ui/tabs';
import { Button } from '@/components/ui/button';
import { Card } from '@/components/ui/card';
import { Badge } from '@/components/ui/badge';
function Preview({ text }: { text: string }) {
  return (
    <article className="space-y-2 break-words text-sm leading-relaxed">
      {text.split('\n').map((line, i) => {
        const body = line
          .replace(/^(#+|[-*])\s+/, '')
          .split('**')
          .map((s, j) => (j % 2 ? <strong key={j}>{s}</strong> : s));
        if (line.startsWith('# ')) return <h2 key={i}>{body}</h2>;
        if (line.startsWith('#'))
          return (
            <h3 className="mt-5" key={i}>
              {body}
            </h3>
          );
        if (/^[-*] /.test(line))
          return (
            <p key={i} className="pl-4">
              • {body}
            </p>
          );
        return <p key={i}>{body}</p>;
      })}
    </article>
  );
}
export function TagDigestView() {
  const d = useAppDispatch();
  const watches = useAppSelector((s) => s.watchlist.items);
  const tags = [...new Set(watches.flatMap((w) => w.tags))];
  const [chosen, choose] = useState<string[]>([]);
  const [days, setDays] = useState('7');
  const [silent, setSilent] = useState(true);
  const [diffs, setDiffs] = useState(false);
  const [report, set] = useState<DigestResponse>();
  const [busy, start] = useState(false);
  async function run(task: () => Promise<void>) {
    start(true);
    try {
      await task();
    } catch (e) {
      d(toast(String(e)));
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
  return (
    <div className="page">
      <h2>按 Tag 生成周报 / 晨会简报</h2>
      <div className="grid items-start gap-5 xl:grid-cols-[310px_minmax(0,1fr)]">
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
            <p className="sub my-2">留空将涵盖全部 Tag</p>
            <div className="line">
              {tags.map((t) => (
                <label
                  className="flex max-w-full items-center gap-1.5 rounded-md border px-2 py-1.5"
                  key={t}
                >
                  <input
                    type="checkbox"
                    checked={chosen.includes(t)}
                    onChange={(e) =>
                      choose(e.target.checked ? [...chosen, t] : chosen.filter((v) => v !== t))
                    }
                  />
                  <span className="truncate">{t}</span>
                </label>
              ))}
            </div>
          </div>
          <Toggle label="包含静默风险告警" checked={silent} onChange={setSilent} />
          <Toggle label="附带已缓存的内容 Diff 摘要" checked={diffs} onChange={setDiffs} />
          <Button
            disabled={busy}
            onClick={() =>
              run(async () =>
                set(
                  await api.digest({
                    window_days: +days,
                    tags: chosen.length ? chosen : undefined,
                    include_silent: silent,
                    include_diffs: diffs,
                  }),
                ),
              )
            }
          >
            <NotebookText />
            生成简报
          </Button>
        </Card>
        <Card className="min-w-0 space-y-5 p-5">
          {report ? (
            <>
              <div className="line">
                <Badge variant="secondary">{report.stats.tags_covered} 个 Tag</Badge>
                <Badge variant="info">{report.stats.total_changes} 次变动</Badge>
                <Badge variant="secondary">{report.stats.contributors} 位成员</Badge>
                <Badge variant="warning">{report.stats.silent_alerts} 个静默告警</Badge>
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
                  推送到 Webhook（飞书/Teams）
                </Button>
              </div>
              <Tabs defaultValue="preview">
                <TabsList>
                  <TabsTrigger value="preview">简报预览</TabsTrigger>
                  <TabsTrigger value="raw">Markdown</TabsTrigger>
                </TabsList>
                <TabsContent value="preview">
                  <Preview text={report.markdown} />
                </TabsContent>
                <TabsContent value="raw">
                  <pre className="whitespace-pre-wrap break-all text-xs">{report.markdown}</pre>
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
