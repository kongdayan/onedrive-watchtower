import { useState, type ReactNode } from 'react';
import {
  Eye,
  FileText,
  Folder,
  GitCompareArrows,
  LocateFixed,
  Radio,
  LoaderCircle,
} from 'lucide-react';
import { getPrimaryAction, type PrimaryAction } from '@watchtower/shared';
import { api } from '@/api/client';
import { useAppDispatch, useAppSelector } from '@/store/hooks';
import { openDiff, openPreview, openWatch, toast } from '@/store/appSlice';
import { jumpToItem } from '@/store/finderSlice';
import { openTeamsMeeting } from '@/store/teamsSlice';
import { cn } from '@/lib/utils';
import { Badge } from './ui/badge';
import { Button } from './ui/button';
import { Select, SelectContent, SelectItem, SelectTrigger, SelectValue } from './ui/select';
import { Switch } from './ui/switch';
import { Tabs, TabsList, TabsTrigger } from './ui/tabs';
export function Choice({
  label,
  value,
  options,
  onChange,
  width = 'w-36',
}: {
  label: string;
  value: string;
  options: [string, string][];
  onChange: (v: string) => void;
  width?: string;
}) {
  return (
    <div className={cn('relative shrink-0', width)}>
      <Select value={'v' + value} onValueChange={(v) => onChange(v.slice(1))}>
        <SelectTrigger aria-label={label} className="w-full">
          <SelectValue />
        </SelectTrigger>
        <SelectContent>
          {options.map(([v, t]) => (
            <SelectItem key={v} value={'v' + v}>
              {t}
            </SelectItem>
          ))}
        </SelectContent>
      </Select>
    </div>
  );
}
export function Toggle({
  label,
  checked,
  onChange,
}: {
  label: string;
  checked: boolean;
  onChange: (v: boolean) => void;
}) {
  return (
    <label className="flex cursor-pointer items-center justify-between gap-3 text-[13px]">
      <span>{label}</span>
      <Switch checked={checked} onCheckedChange={onChange} />
    </label>
  );
}
export function Segments({
  value,
  options,
  onChange,
}: {
  value: string;
  options: [string, string][];
  onChange: (v: string) => void;
}) {
  return (
    <Tabs value={value} onValueChange={onChange}>
      <TabsList>
        {options.map(([v, t]) => (
          <TabsTrigger key={v} value={v}>
            {t}
          </TabsTrigger>
        ))}
      </TabsList>
    </Tabs>
  );
}
export function Empty({ children, busy = false }: { children: ReactNode; busy?: boolean }) {
  return (
    <div className="flex items-center justify-center gap-2 py-16 text-sm text-muted-foreground">
      {busy ? (
        <>
          <LoaderCircle className="size-4 animate-spin" />
          正在加载…
        </>
      ) : (
        children
      )}
    </div>
  );
}
export function FileIcon({ folder }: { folder?: boolean | number }) {
  return folder ? (
    <Folder className="size-4 shrink-0 fill-sky-200 text-sky-500" />
  ) : (
    <FileText className="size-4 shrink-0 text-muted-foreground" />
  );
}
export function Tags({ tags }: { tags: string[] }) {
  return (
    <div className="flex min-w-0 flex-wrap gap-1">
      {tags.map((t) => (
        <Badge className="max-w-full" key={t} variant="secondary">
          <span className="truncate" title={t}>
            {t}
          </span>
        </Badge>
      ))}
    </div>
  );
}
const ACTION_VARIANT: Record<
  PrimaryAction,
  'destructive' | 'purple' | 'success' | 'info' | 'secondary'
> = {
  删除: 'destructive',
  移动: 'purple',
  重命名: 'purple',
  新建: 'success',
  内容变更: 'info',
  云端同步: 'secondary',
};
export function Action({ actions }: { actions: string[] }) {
  const label = getPrimaryAction(actions);
  return (
    <Badge title={actions.join(' · ')} variant={ACTION_VARIANT[label]}>
      {label}
    </Badge>
  );
}
export function Jump({ id }: { id: number }) {
  const d = useAppDispatch();
  return (
    <Button
      size="xs"
      variant="ghost"
      onClick={() => {
        d(openDiff(null));
        d(openTeamsMeeting(null));
        d(openWatch(null));
        d(jumpToItem(id));
      }}
    >
      <LocateFixed />
      定位到云盘
    </Button>
  );
}
export function Preview({
  id,
  path,
  label = '预览',
}: {
  id: number;
  path?: string;
  label?: string;
}) {
  const d = useAppDispatch();
  return (
    <Button
      variant="ghost"
      size="xs"
      className="shrink-0 whitespace-nowrap"
      onClick={(e) => {
        e.stopPropagation();
        d(path ? openDiff({ id, tab: 'preview', path }) : openPreview(id));
      }}
    >
      <Eye />
      {label}
    </Button>
  );
}
export function Diff({
  id,
  path,
  label = '左右对比',
}: {
  id: number;
  path?: string;
  label?: string;
}) {
  const d = useAppDispatch();
  return (
    <Button
      variant="outline"
      size="xs"
      className="shrink-0 whitespace-nowrap"
      onClick={(e) => {
        e.stopPropagation();
        d(path ? openDiff({ id, tab: 'diff', path }) : openDiff(id));
      }}
    >
      <GitCompareArrows />
      {label}
    </Button>
  );
}
export function TestPush({ label = '测试通知' }: { label?: string }) {
  const watch = useAppSelector(
    (s) => s.watchlist.items.find((w) => !w.is_folder) ?? s.watchlist.items[0],
  );
  const d = useAppDispatch();
  const [busy, set] = useState(false);
  async function test() {
    if (!watch) {
      d(toast('请先在云盘目录树中关注一个项目'));
      return;
    }
    set(true);
    try {
      const child =
        watch.is_folder && watch.include_subfolders
          ? (
              await api.children(watch.item_id, { sort: 'mtime', order: 'desc', filter: 'all' })
            ).items.find((i) => !i.is_folder)
          : undefined;
      const now = Math.floor(Date.now() / 1000);
      const result = await api.push([
        {
          item_id: child?.id ?? watch.item_id,
          name: child?.name ?? watch.name,
          path: child?.path ?? watch.path,
          ext: child?.ext ?? watch.ext,
          scope_key: watch.scope_key,
          is_folder: !child && watch.is_folder,
          actions: ['内容变更'],
          modified_by: '测试通知',
          size: child?.size ?? watch.size ?? 0,
          mtime: now,
          synced_at: now,
          anchor: Date.now(),
        },
      ]);
      if (!result.watched_matches) d(toast('测试未匹配关注项目'));
    } catch {
      d(toast('未能发送测试通知'));
    } finally {
      set(false);
    }
  }
  return (
    <Button type="button" size="sm" variant="outline" disabled={busy} onClick={test}>
      <Radio />
      {label}
    </Button>
  );
}
