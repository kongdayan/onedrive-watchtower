import { useEffect, useState } from 'react';
import { Cloud, LoaderCircle, ScanText } from 'lucide-react';
import { api } from '@/api/client';
import { useAppDispatch, useAppSelector } from '@/store/hooks';
import { openDiff } from '@/store/appSlice';
import { cn, formatBytes, formatTimestamp } from '@/lib/utils';
import { Dialog, DialogTitle, DialogContent, DialogDescription } from './ui/dialog';
import { Button } from './ui/button';
import { Badge } from './ui/badge';
import { Card } from './ui/card';
function Content({ id }: { id: number }) {
  const [data, set] = useState<Awaited<ReturnType<typeof api.diff>>>();
  const [error, fail] = useState('');
  const [busy, start] = useState(false);
  const settings = useAppSelector((s) => s.settings.settings);
  useEffect(() => {
    let current = true;
    api
      .diff(id)
      .then((r) => {
        if (current) set(r);
      })
      .catch((e: Error) => {
        if (current) fail(e.message);
      });
    return () => {
      current = false;
    };
  }, [id]);
  const r = data?.result;
  async function analyze() {
    start(true);
    fail('');
    try {
      set({ supported: true, result: await api.analyze(id) });
    } catch (e) {
      fail(String(e));
    } finally {
      start(false);
    }
  }
  return (
    <>
      <DialogTitle className="break-all pr-6 leading-snug">
        {r?.name ?? '按需查看正文 Diff'}
      </DialogTitle>
      <DialogDescription>
        {r
          ? r.path +
            ' · ' +
            formatBytes(r.size) +
            ' · ' +
            r.modified_by +
            ' · ' +
            formatTimestamp(r.analyzed_at)
          : '优先展示缓存。只有点击分析后才会按需读取文件正文。'}
      </DialogDescription>
      {!data && !error && <LoaderCircle className="size-5 animate-spin" />}
      {error && (
        <p role="alert" className="break-all text-red-500">
          {error}
        </p>
      )}
      {data?.supported === false && <p>{data.reason || '此文件不支持正文对比'}</p>}
      {r && (
        <>
          <Card className="space-y-4 p-5 text-sm">
            <div className="heading">
              <h3 className="line">
                <ScanText size={17} />
                改动摘要
              </h3>
              <Badge variant="info">
                {r.summary.mode === 'llm' ? 'AI 模型 ' + (r.summary.model ?? '') : '规则引擎'}
              </Badge>
            </div>
            {[
              ['核心改动', r.summary.core_change],
              ['关键决策与风险信号', r.summary.decisions_and_risks],
              ['影响关联', r.summary.impact_and_people],
            ].map(([title, text]) => (
              <div key={title}>
                <b>{title}</b>
                <p className="mt-1 whitespace-pre-wrap break-words leading-relaxed text-muted-foreground">
                  {text}
                </p>
              </div>
            ))}
          </Card>
          <div className="line">
            {r.evicted_after_read ? (
              <Badge variant="success">
                <Cloud size={13} />
                已释放回仅云端
              </Badge>
            ) : (
              <Badge variant="secondary">{r.was_cloud_only ? '未释放' : '原为本地缓存'}</Badge>
            )}
            <span className="sub">{r.evict_note}</span>
          </div>
        </>
      )}
      {data?.supported && (
        <div className="space-y-2">
          <p className="sub">
            {settings?.llm.enabled
              ? '已启用 AI 摘要，分析时会向配置的模型发送文档内容。'
              : '首次分析将建立对比基线。'}
          </p>
          <Button disabled={busy} onClick={analyze}>
            {busy && <LoaderCircle className="animate-spin" />}
            {r ? '重新分析改动' : '按需读取并分析改动'}
            {settings?.autoEvictAfterDiff
              ? '（阅后自动释放回云端）'
              : settings
                ? '（保留本地缓存）'
                : ''}
          </Button>
        </div>
      )}
      {r && (
        <section>
          <div className="line mb-3">
            <h3>{r.has_previous_snapshot ? '正文对比' : '首次快照'}</h3>
            <Badge variant="success">+{r.added_lines}</Badge>
            <Badge variant="destructive">−{r.removed_lines}</Badge>
          </div>
          <div className="overflow-auto rounded-lg border bg-card py-2 font-mono text-xs leading-6">
            {r.diff_lines.length ? (
              r.diff_lines.map((l, i) => (
                <div
                  key={i}
                  className={cn(
                    'whitespace-pre-wrap break-all px-4',
                    l.type === 'added' &&
                      'bg-emerald-500/10 text-emerald-700 dark:text-emerald-300',
                    l.type === 'removed' && 'bg-red-500/10 text-red-700 dark:text-red-300',
                  )}
                >
                  {l.type === 'added' ? '+ ' : l.type === 'removed' ? '- ' : '  '}
                  {l.text}
                </div>
              ))
            ) : (
              <p className="whitespace-pre-wrap break-all px-4">
                {r.has_previous_snapshot ? '未检测到正文变更' : r.excerpt}
              </p>
            )}
          </div>
        </section>
      )}
    </>
  );
}
export function DocDiffSheet() {
  const d = useAppDispatch(),
    id = useAppSelector((s) => s.app.activeDiffItemId);
  return (
    <Dialog open={id !== null} onOpenChange={() => d(openDiff(null))}>
      {id !== null && (
        <DialogContent className="left-auto right-0 top-0 flex h-dvh max-w-2xl translate-x-0 translate-y-0 flex-col overflow-auto rounded-none">
          <Content key={id} id={id} />
        </DialogContent>
      )}
    </Dialog>
  );
}
