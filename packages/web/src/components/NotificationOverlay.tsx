import { useEffect, useState } from 'react';
import { Bell, CheckCheck, X } from 'lucide-react';
import type { UpdateEvent } from '@watchtower/shared';
import { useAppDispatch, useAppSelector } from '@/store/hooks';
import type { RootState } from '@/store';
import { dismiss, markRead } from '@/store/appSlice';
import { formatBytes, formatTimeShort } from '@/lib/utils';
import { Button } from './ui/button';
import { Popover, PopoverTrigger, PopoverContent } from './ui/popover';
import { Action, Diff, Jump, Preview, Tags } from './Common';
function Alert({ event: e }: { event: UpdateEvent }) {
  return (
    <div className="space-y-2 text-xs">
      {e.matched_watches.map((w) => (
        <div key={w.watch_id} className="space-y-1">
          <div className="flex flex-wrap items-center gap-2">
            <strong className="truncate text-amber-700 dark:text-amber-400">★ {w.name}</strong>
            <Tags tags={w.tags} />
          </div>
          <p className="line-clamp-2 break-all text-muted-foreground">{w.description}</p>
        </div>
      ))}
      <div className="flex items-center gap-2">
        <Action actions={e.actions} />
        <b className="truncate" title={e.path}>
          {e.name}
        </b>
      </div>
      <p className="truncate text-muted-foreground">
        {e.modified_by} · {formatBytes(e.size)} · {formatTimeShort(e.synced_at)}
      </p>
      {!e.tombstoned && (
        <div className="flex flex-wrap gap-2">
          <Jump id={e.item_id} />
          {!e.is_folder && <Preview id={e.item_id} />}
          {!e.is_folder && <Diff id={e.item_id} />}
        </div>
      )}
    </div>
  );
}
export function Notifications() {
  const d = useAppDispatch();
  const { alerts, unreadWatched } = useAppSelector((s) => s.app);
  const [open, set] = useState(false);
  return (
    <Popover open={open} onOpenChange={set}>
      <PopoverTrigger asChild>
        <Button variant="ghost" size="icon" aria-label="通知" className="relative">
          <Bell />
          {unreadWatched > 0 && (
            <span className="absolute top-1 right-1 size-2 rounded-full bg-red-500" />
          )}
        </Button>
      </PopoverTrigger>
      <PopoverContent className="w-96">
        <div className="flex items-center justify-between border-b px-4 py-2">
          <b>关注通知 · {unreadWatched} 未读</b>
          <Button variant="ghost" size="xs" onClick={() => d(markRead())}>
            <CheckCheck />
            全部已读
          </Button>
        </div>
        <div className="max-h-[65vh] divide-y overflow-auto">
          {!alerts.length && <p className="p-5">暂无关注通知</p>}
          {alerts.map((e) => (
            <div key={e.id} className="p-4" onClick={() => set(false)}>
              <Alert event={e} />
            </div>
          ))}
        </div>
      </PopoverContent>
    </Popover>
  );
}
function Banner({ item }: { item: RootState['app']['toasts'][number] }) {
  const d = useAppDispatch();
  useEffect(() => {
    const timer = setTimeout(() => d(dismiss(item.id)), item.alert ? 11000 : 4500);
    return () => clearTimeout(timer);
  }, [d, item]);
  return (
    <div
      className="pointer-events-auto relative rounded-xl border bg-popover p-4 pr-9 text-sm shadow-lg"
      onClick={() => d(dismiss(item.id))}
    >
      <Button variant="ghost" size="icon" className="absolute right-1 top-1" aria-label="关闭通知">
        <X />
      </Button>
      {item.alert ? <Alert event={item.alert} /> : item.message}
    </div>
  );
}
export function NotificationOverlay() {
  const items = useAppSelector((s) => s.app.toasts);
  return (
    <aside
      aria-live="polite"
      className="pointer-events-none fixed top-16 right-5 z-[60] grid max-h-[85vh] w-96 gap-2 overflow-y-auto"
    >
      {items.map((t) => (
        <Banner item={t} key={t.id} />
      ))}
    </aside>
  );
}
