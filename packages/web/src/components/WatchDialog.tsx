import { useId, useMemo, useState } from 'react';
import type { TeamsMeetingRecord, WatchItem } from '@watchtower/shared';
import { useAppDispatch, useAppSelector } from '@/store/hooks';
import { openWatch, toast, type Target } from '@/store/appSlice';
import { saveWatch, fetchWatchlist } from '@/store/watchlistSlice';
import { fetchTagPulse } from '@/store/pulseSlice';
import { Button } from './ui/button';
import { Input, Textarea } from './ui/input';
import { Dialog, DialogContent, DialogTitle, DialogDescription, DialogFooter } from './ui/dialog';
import { Toggle } from './Common';
import {
  collectTagSuggestions,
  mergeTags,
  parseTagTokens,
  type TagSuggestion,
} from '@/lib/tags';
import { TagInput } from './TagInput';

function WatchForm({
  target,
  existing,
  suggestions,
}: {
  target: Target;
  existing?: WatchItem;
  suggestions: TagSuggestion[];
}) {
  const d = useAppDispatch();
  const defaults = useAppSelector((s) => s.settings.settings?.defaultSilentDays);
  const tagInputId = useId();
  const [tags, setTags] = useState<string[]>(existing?.tags ?? []);
  const [tagDraft, setTagDraft] = useState('');
  const [desc, setDesc] = useState(existing?.description ?? '');
  const [recursive, setRecursive] = useState(existing?.include_subfolders ?? true);
  const [silentEnabled, setSilentEnabled] = useState((existing?.silent_days ?? 0) > 0);
  const [days, setDays] = useState(
    String((existing?.silent_days && existing.silent_days > 0 ? existing.silent_days : defaults) ?? 7),
  );
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState('');
  const folder = existing?.is_folder ?? target.is_folder;
  const knownNames = useMemo(() => suggestions.map((s) => s.tag), [suggestions]);

  return (
    <form
      className="grid gap-4"
      onSubmit={async (e) => {
        e.preventDefault();
        const finalTags = mergeTags(tags, parseTagTokens(tagDraft), knownNames);
        if (tagDraft.trim()) {
          setTags(finalTags);
          setTagDraft('');
        }
        setBusy(true);
        const result = await d(
          saveWatch({
            item_id: target.item_id,
            tags: finalTags,
            description: desc,
            include_subfolders: folder && recursive,
            silent_days: silentEnabled ? Math.max(1, Number(days) || 7) : 0,
          }),
        );
        setBusy(false);
        if (saveWatch.fulfilled.match(result)) {
          d(openWatch(null));
          d(toast('已保存关注设置'));
          d(fetchTagPulse());
        } else setError(result.error.message ?? '保存失败');
      }}
    >
      <div className="space-y-1.5">
        <label htmlFor={tagInputId} className="block text-sm font-medium">
          业务 Tag
        </label>
        <TagInput
          id={tagInputId}
          value={tags}
          onChange={setTags}
          draft={tagDraft}
          onDraftChange={setTagDraft}
          suggestions={suggestions}
        />
      </div>
      <label className="block space-y-1.5 text-sm font-medium">
        <span>备注</span>
        <Textarea className="font-normal" value={desc} onChange={(e) => setDesc(e.target.value)} />
      </label>
      {folder && <Toggle label="包含子文件夹" checked={recursive} onChange={setRecursive} />}
      <div className="space-y-2 rounded-lg border bg-muted/25 p-3">
        <Toggle
          label="启用无更新静默告警"
          checked={silentEnabled}
          onChange={setSilentEnabled}
        />
        {silentEnabled ? (
          <label className="flex items-center justify-between gap-3 pt-1 text-xs text-muted-foreground">
            <span>连续无更新天数阈值</span>
            <div className="flex items-center gap-1.5">
              <Input
                className="h-8 w-20 font-normal text-foreground"
                type="number"
                min={1}
                max={365}
                required
                value={days}
                onChange={(e) => setDays(e.target.value)}
              />
              <span>天</span>
            </div>
          </label>
        ) : (
          <p className="text-[11px] text-muted-foreground">
            默认关闭。仅适合需要定期交付更新的项目目录，参考资料或归档目录建议保持关闭。
          </p>
        )}
      </div>
      {error && (
        <p role="alert" className="text-sm text-red-500">
          {error}
        </p>
      )}
      <DialogFooter>
        <Button type="button" variant="outline" onClick={() => d(openWatch(null))}>
          取消
        </Button>
        <Button type="submit" disabled={busy}>
          {busy ? '保存中…' : '保存关注'}
        </Button>
      </DialogFooter>
    </form>
  );
}

const EMPTY_MEETINGS: TeamsMeetingRecord[] = [];

export function WatchDialog() {
  const d = useAppDispatch();
  const target = useAppSelector((s) => s.app.watchDialogTarget);
  const { items, ready } = useAppSelector((s) => s.watchlist);
  const meetings = useAppSelector((s) => s.teams.data?.items ?? EMPTY_MEETINGS);
  const suggestions = useMemo(
    () =>
      collectTagSuggestions([
        ...items,
        ...meetings.map((m) => ({ tags: m.tags ?? [] })),
      ]),
    [items, meetings],
  );
  if (!target) return null;
  const existing = items.find((w) => w.item_id === target.item_id);
  return (
    <Dialog open onOpenChange={() => d(openWatch(null))}>
      <DialogContent>
        <DialogTitle>{existing ? '编辑关注' : '添加关注'}</DialogTitle>
        <DialogDescription>{target.name}</DialogDescription>
        {ready ? (
          <WatchForm
            key={target.item_id}
            target={target}
            existing={existing}
            suggestions={suggestions}
          />
        ) : (
          <Button onClick={() => d(fetchWatchlist())}>重新加载关注设置</Button>
        )}
      </DialogContent>
    </Dialog>
  );
}
