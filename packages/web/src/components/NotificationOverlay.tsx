import { useEffect, useState } from 'react';
import { AlertTriangle, Bell, CheckCheck, Sparkles, X } from 'lucide-react';
import type { UpdateEvent } from '@watchtower/shared';
import { useAppDispatch, useAppSelector } from '@/store/hooks';
import type { RootState } from '@/store';
import { dismiss, markRead, openDiff, openSettings } from '@/store/appSlice';
import { cn, formatBytes, formatTimeShort } from '@/lib/utils';
import { formatSharePointStatusMessage, useI18n } from '@/lib/i18n';
import { Button } from './ui/button';
import { Popover, PopoverTrigger, PopoverContent } from './ui/popover';
import { Action, Diff, Jump, Preview, Tags } from './Common';

function Alert({ event: e, onInteract }: { event: UpdateEvent; onInteract?: () => void }) {
  const { t } = useI18n();
  return (
    <div className="space-y-2 text-xs">
      {e.matched_watches.map((w) => (
        <div key={w.watch_id} className="space-y-1">
          <div className="flex flex-wrap items-center gap-2">
            <strong className="truncate text-amber-700 dark:text-amber-400">★ {w.name}</strong>
            <Tags tags={w.tags} />
          </div>
          {w.description && (
            <p className="line-clamp-2 break-all text-muted-foreground">{w.description}</p>
          )}
        </div>
      ))}
      <div className="flex items-center gap-2">
        {!e.is_read && <span className="size-1.5 shrink-0 rounded-full bg-red-500" title={t('未读', 'Unread')} />}
        <Action actions={e.actions} />
        <b className="truncate" title={e.path}>
          {e.name}
        </b>
      </div>
      <p className="truncate text-muted-foreground">
        {e.modified_by || t('未知修改人', 'Unknown author')} · {formatBytes(e.size)} · {formatTimeShort(e.synced_at)}
      </p>
      {e.diff_summary && (
        <div className="space-y-1 rounded-lg border border-violet-500/20 bg-violet-500/[0.05] px-2.5 py-2 text-[11px] leading-relaxed">
          <div className="flex items-start gap-1.5 text-foreground">
            <Sparkles className="mt-0.5 size-3 shrink-0 text-violet-500" />
            <span className="line-clamp-3">
              <b className="mr-1 text-violet-700 dark:text-violet-300">
                {e.diff_mode === 'llm' ? t('AI 结论', 'AI Summary') : t('改动摘要', 'Diff Summary')}
              </b>
              {e.diff_summary}
            </span>
          </div>
          {e.diff_risk && (
            <div className="flex items-start gap-1.5 text-amber-700 dark:text-amber-300">
              <AlertTriangle className="mt-0.5 size-3 shrink-0" />
              <span className="line-clamp-2">{e.diff_risk}</span>
            </div>
          )}
        </div>
      )}
      {!e.tombstoned && (
        <div className="flex flex-wrap gap-2" onClick={onInteract}>
          <Jump id={e.item_id} />
          {!e.is_folder && <Preview id={e.item_id} path={e.path} />}
          {!e.is_folder && <Diff id={e.item_id} path={e.path} />}
        </div>
      )}
    </div>
  );
}

export function Notifications() {
  const d = useAppDispatch();
  const { locale, t, tf } = useI18n();
  const { alerts, unreadWatched, sharepointStatus } = useAppSelector((s) => s.app);
  const [open, set] = useState(false);
  const spAlertState =
    sharepointStatus?.state === 'expired' || sharepointStatus?.state === 'expiring_soon'
      ? sharepointStatus.state
      : null;

  function markSingleRead(e: UpdateEvent) {
    if (!e.is_read && e.id > 0) void d(markRead([e.id]));
  }

  return (
    <Popover open={open} onOpenChange={set}>
      <PopoverTrigger asChild>
        <Button variant="ghost" size="icon" aria-label={t('通知', 'Notifications')} className="relative">
          <Bell />
          {(unreadWatched > 0 || spAlertState) && (
            <span
              className={cn(
                'absolute top-1 right-1 size-2 rounded-full',
                unreadWatched > 0 || spAlertState === 'expired' ? 'bg-red-500' : 'bg-amber-500',
              )}
            />
          )}
        </Button>
      </PopoverTrigger>
      <PopoverContent className="w-96 p-0">
        <div className="flex items-center justify-between border-b px-4 py-2.5">
          <b>{tf('关注通知 · {n} 未读', 'Alerts · {n} unread', { n: unreadWatched })}</b>
          <Button
            variant="ghost"
            size="xs"
            disabled={unreadWatched === 0}
            onClick={() => d(markRead())}
          >
            <CheckCheck />
            {t('全部已读', 'Mark all read')}
          </Button>
        </div>
        <div className="max-h-[65vh] divide-y overflow-auto">
          {spAlertState && sharepointStatus && (
            <div
              className={cn(
                'space-y-2 p-3.5 text-xs',
                spAlertState === 'expired'
                  ? 'bg-red-500/[0.08] text-red-700 dark:text-red-300'
                  : 'bg-amber-500/[0.08] text-amber-800 dark:text-amber-300',
              )}
            >
              <div className="flex items-start gap-2">
                <AlertTriangle className="mt-0.5 size-3.5 shrink-0" />
                <div className="min-w-0 flex-1 space-y-0.5">
                  <p className="font-semibold">
                    {spAlertState === 'expired'
                      ? t('SharePoint 登录态已过期', 'SharePoint Session Expired')
                      : t('SharePoint 登录态即将过期', 'SharePoint Session Expiring Soon')}
                  </p>
                  <p className="leading-relaxed opacity-90">
                    {formatSharePointStatusMessage(sharepointStatus, locale)}
                  </p>
                  {sharepointStatus.expires_at && (
                    <p className="text-[11px] opacity-75">
                      {t('预计到期：', 'Expires: ')}
                      {formatTimeShort(sharepointStatus.expires_at)}
                    </p>
                  )}
                </div>
              </div>
              <Button
                type="button"
                size="xs"
                variant={spAlertState === 'expired' ? 'destructive' : 'outline'}
                onClick={() => {
                  d(openDiff(null));
                  d(openSettings('sources'));
                  set(false);
                }}
              >
                {t('立即更新 Cookie', 'Update Cookie Now')}
              </Button>
            </div>
          )}
          {!alerts.length && !spAlertState && (
            <p className="sub p-5 text-center">{t('暂无关注通知', 'No watched alerts yet')}</p>
          )}
          {alerts.map((e) => (
            <div
              key={e.id}
              className={cn(
                'p-4 transition-colors',
                e.is_read ? 'opacity-70 hover:opacity-100' : 'bg-primary/[0.03] hover:bg-primary/[0.06]',
              )}
              onClick={() => {
                markSingleRead(e);
                set(false);
              }}
            >
              <Alert event={e} onInteract={() => markSingleRead(e)} />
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
      onClick={() => {
        if (item.alert && !item.alert.is_read && item.alert.id > 0) {
          void d(markRead([item.alert.id]));
        }
        d(dismiss(item.id));
      }}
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
