import { useState } from 'react';
import type { WatchItem } from '@watchtower/shared';
import { useAppDispatch, useAppSelector } from '@/store/hooks';
import { openWatch, toast, type Target } from '@/store/appSlice';
import { saveWatch, fetchWatchlist } from '@/store/watchlistSlice';
import { fetchTagPulse } from '@/store/pulseSlice';
import { splitList } from '@/lib/utils';
import { Button } from './ui/button';
import { Input, Textarea } from './ui/input';
import { Dialog, DialogContent, DialogTitle, DialogDescription, DialogFooter } from './ui/dialog';
import { Toggle } from './Common';

function WatchForm({ target, existing }: { target: Target; existing?: WatchItem }) {
  const d = useAppDispatch();
  const defaults = useAppSelector((s) => s.settings.settings?.defaultSilentDays);
  const [tags, setTags] = useState(existing?.tags.join(', ') ?? '');
  const [desc, setDesc] = useState(existing?.description ?? '');
  const [recursive, setRecursive] = useState(existing?.include_subfolders ?? true);
  const [days, setDays] = useState(String(existing?.silent_days ?? defaults ?? 7));
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState('');
  const folder = existing?.is_folder ?? target.is_folder;
  return (
    <form
      className="grid gap-4"
      onSubmit={async (e) => {
        e.preventDefault();
        setBusy(true);
        const result = await d(
          saveWatch({
            item_id: target.item_id,
            tags: splitList(tags),
            description: desc,
            include_subfolders: folder && recursive,
            silent_days: Number(days),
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
      <label>
        业务 Tag
        <Input
          className="mt-1"
          value={tags}
          onChange={(e) => setTags(e.target.value)}
          placeholder="用逗号分隔多个 Tag"
        />
      </label>
      <label>
        备注
        <Textarea className="mt-1" value={desc} onChange={(e) => setDesc(e.target.value)} />
      </label>
      {folder && <Toggle label="包含子文件夹" checked={recursive} onChange={setRecursive} />}
      <label>
        连续多少天无更新时告警
        <Input
          className="mt-1"
          type="number"
          min={1}
          required
          value={days}
          onChange={(e) => setDays(e.target.value)}
        />
      </label>
      {error && (
        <p role="alert" className="text-red-500">
          {error}
        </p>
      )}
      <DialogFooter>
        <Button type="button" variant="outline" onClick={() => d(openWatch(null))}>
          取消
        </Button>
        <Button disabled={busy}>{busy ? '保存中…' : '保存关注'}</Button>
      </DialogFooter>
    </form>
  );
}
export function WatchDialog() {
  const d = useAppDispatch();
  const target = useAppSelector((s) => s.app.watchDialogTarget);
  const { items, ready } = useAppSelector((s) => s.watchlist);
  if (!target) return null;
  const existing = items.find((w) => w.item_id === target.item_id);
  return (
    <Dialog open onOpenChange={() => d(openWatch(null))}>
      <DialogContent>
        <DialogTitle>{existing ? '编辑关注' : '添加关注'}</DialogTitle>
        <DialogDescription>{target.name}</DialogDescription>
        {ready ? (
          <WatchForm key={target.item_id} target={target} existing={existing} />
        ) : (
          <Button onClick={() => d(fetchWatchlist())}>重新加载关注设置</Button>
        )}
      </DialogContent>
    </Dialog>
  );
}
