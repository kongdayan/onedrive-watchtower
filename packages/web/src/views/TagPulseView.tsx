import { useEffect } from 'react';
import {
  ArrowRight,
  RefreshCw,
  Flame,
  TriangleAlert,
  Users,
  Tags as TagIcon,
  Tag,
  Activity,
  CalendarDays,
  FolderPlus,
  Folder,
  Video,
  Sparkles,
} from 'lucide-react';
import { UNTAGGED_LABEL, type TagPulseCard as Pulse } from '@watchtower/shared';
import { useAppDispatch, useAppSelector } from '@/store/hooks';
import { fetchTagPulse, setHotspotScope, setWindowDays } from '@/store/pulseSlice';
import { defaultFilters, setFilters } from '@/store/updatesSlice';
import { setTagFilter } from '@/store/watchlistSlice';
import { openTeamsMeeting } from '@/store/teamsSlice';
import { setActiveView, openDiff, openWatch } from '@/store/appSlice';
import { Action, Diff, Empty, Jump, Preview, Segments, Tags } from '@/components/Common';
import { Button } from '@/components/ui/button';
import { Badge } from '@/components/ui/badge';
import { Card } from '@/components/ui/card';
import { cn, formatCount, formatTimeShort } from '@/lib/utils';
import { useI18n } from '@/lib/i18n';

const MAX_PULSE_TAG_CARDS = 6;
const MAX_WATCHED_CHIPS = 2;

function TagPulseCard({ item, days }: { item: Pulse; days: number }) {
  const d = useAppDispatch();
  const { t, tf, isEn } = useI18n();
  const total = Math.max(1, item.window_changes);
  const shownFolders = item.watched_names.slice(0, MAX_WATCHED_CHIPS);
  const extraFolders = Math.max(0, item.watched_names.length - MAX_WATCHED_CHIPS);
  const tagLabel = item.tag === UNTAGGED_LABEL ? t(UNTAGGED_LABEL, 'Untagged') : item.tag;

  function openWatchlistForTag() {
    d(setTagFilter(item.tag));
    d(setActiveView('watchlist'));
  }

  return (
    <Card className="flex min-w-0 flex-col">
      <div className="space-y-3 p-4">
        <div className="flex items-center justify-between gap-2">
          <button
            type="button"
            onClick={openWatchlistForTag}
            title={tf(
              '在已关注列表中查看「{tag}」的全部目录',
              'View all watched folders for "{tag}" in Watchlist',
              { tag: tagLabel },
            )}
            className="inline-flex max-w-[65%] items-center gap-1.5 rounded-full border border-primary/25 bg-primary/10 px-3 py-1 text-xs font-medium text-primary transition-colors hover:bg-primary/18"
          >
            <Tag className="size-3 shrink-0" />
            <span className="truncate">{tagLabel}</span>
          </button>
          <div className="flex shrink-0 items-center gap-1.5">
            {(item.window_meetings ?? 0) > 0 && (
              <Badge variant="purple">
                {tf(
                  '{n} 场会议',
                  item.window_meetings === 1 ? '{n} meeting' : '{n} meetings',
                  { n: formatCount(item.window_meetings) },
                )}
              </Badge>
            )}
            {item.is_silent && (
              <Badge variant="warning">
                {tf('静默 {n} 天', 'Silent {n}d', { n: item.days_since_last_change })}
              </Badge>
            )}
            <Badge variant="outline">
              {tf('今日 {n}', 'Today {n}', { n: formatCount(item.today_changes) })}
            </Badge>
          </div>
        </div>
        <div className="flex flex-wrap items-center gap-1.5 text-xs">
          {shownFolders.map((name) => (
            <span
              key={name}
              title={name}
              className="inline-flex max-w-[180px] items-center gap-1 rounded-md border bg-muted/40 px-2 py-0.5 text-[11px] text-muted-foreground"
            >
              <Folder className="size-3 shrink-0 text-sky-500" />
              <span className="truncate">{name}</span>
            </span>
          ))}
          {extraFolders > 0 && (
            <button
              type="button"
              onClick={openWatchlistForTag}
              className="inline-flex items-center gap-0.5 rounded-md border border-dashed px-2 py-0.5 text-[11px] text-primary hover:bg-primary/5"
            >
              {tf('+{n} 个 · 去关注列表查看', '+{n} more · Watchlist', { n: extraFolders })}
            </button>
          )}
        </div>
        <div className="heading">
          <span className="sub">
            {tf('近 {days} 天', 'Last {days}d', { days })}{' '}
            <strong className="ml-1 text-xl text-foreground">
              {formatCount(item.window_changes)}
            </strong>
          </span>
          <div className="line text-xs">
            <span className="size-2 rounded-sm bg-emerald-500" />
            {tf('新建 {n}', 'New {n}', { n: item.window_creates })}
            <span className="size-2 rounded-sm bg-blue-500" />
            {tf('编辑 {n}', 'Edits {n}', { n: item.window_edits })}
          </div>
        </div>
        <div className="flex h-1.5 overflow-hidden rounded-full bg-muted">
          <div
            className="bg-emerald-500"
            style={{ width: (100 * item.window_creates) / total + '%' }}
          />
          <div
            className="bg-blue-500"
            style={{ width: (100 * item.window_edits) / total + '%' }}
          />
        </div>
        <div className="line">
          <Users size={14} className="text-muted-foreground" />
          <Tags tags={item.active_members.slice(0, 4)} />
          {item.active_members.length > 4 && (
            <span className="sub" title={item.active_members.slice(4).join(isEn ? ', ' : '、')}>
              +{item.active_members.length - 4}
            </span>
          )}
          {!item.active_members.length && (
            <span className="sub">{t('暂无活跃成员', 'No active members')}</span>
          )}
        </div>
      </div>
      <div className="mx-4 flex-1 border-t py-2">
        {item.recent_files.slice(0, 4).map((f, i) => (
          <button
            type="button"
            onClick={() => d(openDiff({ id: f.item_id, path: f.path }))}
            key={i}
            title={f.path + ' · ' + formatTimeShort(f.synced_at)}
            className="flex w-full items-center gap-2 rounded-md py-1.5 text-left hover:bg-muted"
          >
            <Action actions={f.actions} />
            <span className="flex-1 truncate">{f.name}</span>
            <span className="sub max-w-24 truncate">{f.modified_by}</span>
          </button>
        ))}
        {(item.recent_meetings?.length ?? 0) > 0 && (
          <div
            className={cn(item.recent_files.length > 0 && 'mt-1.5 border-t border-dashed pt-1.5')}
          >
            {item.recent_meetings!.slice(0, 3).map((m) => (
              <button
                type="button"
                key={m.id}
                onClick={() => d(openTeamsMeeting(m.id))}
                title={m.summary_overview || `${m.title} · ${m.organizer}`}
                className="flex w-full items-start gap-2 rounded-md py-1.5 text-left hover:bg-muted"
              >
                <Video className="mt-0.5 size-3.5 shrink-0 text-violet-500" />
                <div className="min-w-0 flex-1">
                  <div className="flex items-center gap-1.5">
                    <span className="truncate font-medium">{m.title}</span>
                    {m.has_local_transcript && (
                      <Sparkles className="size-3 shrink-0 text-violet-500" />
                    )}
                  </div>
                  {m.summary_overview && (
                    <p className="sub mt-0.5 line-clamp-1">{m.summary_overview}</p>
                  )}
                </div>
                <span className="sub shrink-0">
                  {m.timestamp_ms ? formatTimeShort(m.timestamp_ms / 1000) : ''}
                </span>
              </button>
            ))}
          </div>
        )}
        {!item.recent_files.length && !(item.recent_meetings?.length ?? 0) && (
          <p className="sub py-2">
            {tf('近 {days} 天暂无新动态', 'No activity in the last {days} days', { days })}
          </p>
        )}
      </div>
      <Button
        className="justify-between rounded-t-none border-t px-4 text-muted-foreground"
        size="sm"
        variant="ghost"
        onClick={() => {
          if (item.watch_count === 0 && (item.window_meetings ?? 0) > 0) {
            d(setActiveView('teams'));
          } else {
            d(setFilters({ ...defaultFilters, tag: item.tag }));
            d(setActiveView('updates'));
          }
        }}
      >
        {item.watch_count === 0 && (item.window_meetings ?? 0) > 0
          ? t('查看该 Tag 关联会议', 'View related meetings')
          : t('查看该 Tag 全部动态', 'View all tag activity')}
        <ArrowRight />
      </Button>
    </Card>
  );
}
export function TagPulseView() {
  const d = useAppDispatch();
  const { t, tf, isEn } = useI18n();
  const { windowDays: days, hotspotScope, pulseData: data, loading } = useAppSelector(
    (s) => s.pulse,
  );
  const watches = useAppSelector((s) => s.watchlist.items);
  const hours = useAppSelector((s) => s.settings.settings?.hotspotWindowHours ?? 48);
  useEffect(() => {
    void d(fetchTagPulse());
  }, [d, days, hotspotScope]);
  const s = data?.summary;
  const kpis = [
    [t('关注 Tag', 'Watched Tags'), s?.total_tags, TagIcon],
    [t('今日变动', 'Today'), s?.today_changes, Activity],
    [tf('近 {days} 天变动', 'Last {days}d', { days }), s?.window_changes, CalendarDays],
    [tf('{hours}h 热点文件', '{hours}h Hotspots', { hours }), s?.hotspot_count, Flame],
    [t('静默告警', 'Silent Alerts'), s?.silent_alert_count, TriangleAlert],
    [t('活跃成员', 'Active Members'), s?.active_member_count, Users],
  ] as const;
  return (
    <div className="page">
      <div className="heading">
        <div>
          <h2>{t('Tag 业务脉搏', 'Tag Pulse')}</h2>
          {data && (
            <p className="sub mt-1">
              {tf(
                '关注 {n} 个项目',
                (s?.total_watched_items ?? 0) === 1 ? 'Watching {n} item' : 'Watching {n} items',
                { n: s?.total_watched_items ?? 0 },
              )}
              {(s?.window_meetings ?? 0) > 0
                ? tf(
                    ' · {n} 场关联会议',
                    s?.window_meetings === 1 ? ' · {n} related meeting' : ' · {n} related meetings',
                    { n: s?.window_meetings ?? 0 },
                  )
                : ''}
              {tf(' · 更新于 {time}', ' · Updated {time}', {
                time: formatTimeShort(data.generated_at),
              })}
            </p>
          )}
        </div>
        <div className="line">
          <Segments
            value={String(days)}
            options={[
              ['7', t('7 天', '7d')],
              ['30', t('30 天', '30d')],
            ]}
            onChange={(v) => d(setWindowDays(v === '7' ? 7 : 30))}
          />
          <Button variant="outline" size="sm" onClick={() => d(fetchTagPulse())} disabled={loading}>
            <RefreshCw className={loading ? 'animate-spin' : ''} />
            {t('刷新', 'Refresh')}
          </Button>
        </div>
      </div>
      {!data ? (
        <Empty busy={loading}>
          {t('无法获取业务脉搏，请刷新重试', 'Failed to load Tag Pulse. Please refresh to try again.')}
        </Empty>
      ) : (
        <>
          <Card className="grid grid-cols-2 divide-y sm:grid-cols-3 lg:grid-cols-6 lg:divide-x lg:divide-y-0">
            {kpis.map(([title, n, Icon], i) => (
              <div className="px-5 py-4" key={title}>
                <div className="sub flex items-center gap-1.5 whitespace-nowrap">
                  <Icon
                    size={14}
                    className={i === 3 ? 'text-orange-500' : i === 4 ? 'text-amber-500' : ''}
                  />
                  {title}
                </div>
                <strong
                  className={cn(
                    'mt-2 block truncate text-2xl font-semibold tracking-tight',
                    i === 4 && n && 'text-amber-600',
                  )}
                  title={formatCount(n)}
                >
                  {formatCount(n)}
                </strong>
              </div>
            ))}
          </Card>
          {!s?.total_watched_items && !data.tags.length ? (
            <Card className="flex flex-col items-center gap-4 px-6 py-16">
              <FolderPlus className="size-10 text-blue-500" />
              <h2>{t('关注第一个项目文件夹', 'Watch your first project folder')}</h2>
              <p className="text-muted-foreground">
                {t(
                  '在 OneDrive 云盘中选中核心项目目录，点击星标打上业务 Tag，即可自动追踪动态与静默风险。',
                  'Select a key project folder in Drive Explorer and star it with a Tag to automatically track activity and silent risks.',
                )}
              </p>
              <Button onClick={() => d(setActiveView('finder'))}>
                {t('前往 OneDrive 云盘', 'Open Drive Explorer')}
                <ArrowRight />
              </Button>
            </Card>
          ) : (
            <>
              {!!data.silent_alerts.length && (
                <section className="space-y-2">
                  <h3 className="line">
                    <TriangleAlert className="size-4 text-amber-500" />
                    {t('静默告警', 'Silent Alerts')}
                  </h3>
                  {data.silent_alerts.map((a) => (
                    <div
                      key={a.watch_id}
                      className={cn(
                        'heading rounded-lg border px-4 py-3',
                        a.severity === 'critical'
                          ? 'border-red-500/30 bg-red-500/5'
                          : 'border-amber-500/30 bg-amber-500/5',
                      )}
                    >
                      <div className="line flex-1">
                        <Badge variant={a.severity === 'critical' ? 'destructive' : 'warning'}>
                          {tf('已静默 {n} 天', 'Silent {n}d', { n: a.days_since_last_change })}
                        </Badge>
                        <b title={a.path} className="max-w-full truncate">
                          {a.name}
                        </b>
                        <Tags tags={a.tags} />
                        <span className="sub">
                          {tf('阈值 {n} 天', 'Threshold {n}d', { n: a.silent_days_threshold })}
                        </span>
                      </div>
                      <div className="line">
                        <Jump id={a.item_id} />
                        <Button
                          size="xs"
                          variant="outline"
                          onClick={() =>
                            d(
                              openWatch(
                                watches.find((w) => w.item_id === a.item_id) ?? {
                                  ...a,
                                  is_folder: true,
                                },
                              ),
                            )
                          }
                        >
                          {t('编辑提醒', 'Edit Alert')}
                        </Button>
                      </div>
                    </div>
                  ))}
                </section>
              )}
              <section>
                <div className="heading mb-3">
                  <h3 className="line">
                    {t('按 Tag 查看', 'By Tag')}
                    <Badge variant="secondary">{data.tags.length}</Badge>
                  </h3>
                  <Button
                    size="sm"
                    variant="ghost"
                    className="text-muted-foreground"
                    onClick={() => {
                      d(setTagFilter(''));
                      d(setActiveView('watchlist'));
                    }}
                  >
                    {t('前往已关注列表管理', 'Manage in Watchlist')}
                    <ArrowRight />
                  </Button>
                </div>
                <div className="grid grid-cols-1 gap-4 md:grid-cols-2 2xl:grid-cols-3">
                  {data.tags.slice(0, MAX_PULSE_TAG_CARDS).map((card) => (
                    <TagPulseCard item={card} days={days} key={card.tag} />
                  ))}
                </div>
                {data.tags.length > MAX_PULSE_TAG_CARDS && (
                  <Card className="mt-3 flex flex-wrap items-center justify-between gap-3 border-dashed bg-muted/20 px-4 py-3 text-xs">
                    <span className="text-muted-foreground">
                      {tf(
                        '业务脉搏默认展示最活跃的前 {shown} 个业务 Tag，其余 {rest} 个请前往关注列表集中查看与筛选。',
                        'Showing the top {shown} most active tags. View and filter the remaining {rest} in Watchlist.',
                        { shown: MAX_PULSE_TAG_CARDS, rest: data.tags.length - MAX_PULSE_TAG_CARDS },
                      )}
                    </span>
                    <Button
                      size="sm"
                      variant="outline"
                      onClick={() => {
                        d(setTagFilter(''));
                        d(setActiveView('watchlist'));
                      }}
                    >
                      {tf('查看全部 {n} 个 Tag', 'View all {n} tags', { n: data.tags.length })}
                      <ArrowRight />
                    </Button>
                  </Card>
                )}
                {!data.tags.length && (
                  <Button variant="outline" onClick={() => d(setActiveView('watchlist'))}>
                    {t('为关注项目添加 Tag', 'Add Tags to Watched Items')}
                  </Button>
                )}
              </section>
              <section>
                <div className="heading mb-3">
                  <h3 className="line">
                    <Flame className="size-4 text-orange-500" />
                    {tf('{hours}h 热点文件', '{hours}h Hotspots', { hours })}
                  </h3>
                  <Segments
                    value={hotspotScope}
                    options={[
                      ['watched', t('仅已关注', 'Watched Only')],
                      ['all', t('全盘', 'All Drives')],
                    ]}
                    onChange={(v) => d(setHotspotScope(v === 'all' ? 'all' : 'watched'))}
                  />
                </div>
                <Card className="divide-y">
                  {data.hotspots.map((f) => (
                    <div
                      className="flex flex-wrap items-center justify-between gap-3 px-5 py-3.5 lg:grid lg:grid-cols-[minmax(0,2fr)_auto_minmax(0,1fr)_minmax(0,1fr)_auto] lg:gap-4"
                      key={f.item_id}
                    >
                      <div className="truncate" title={f.path}>
                        {f.name}
                      </div>
                      <Badge variant="warning">
                        {tf('{n} 次编辑', f.edit_count === 1 ? '{n} edit' : '{n} edits', {
                          n: f.edit_count,
                        })}
                      </Badge>
                      <span
                        className="sub truncate"
                        title={f.modifiers.join(isEn ? ', ' : '、')}
                      >
                        {f.modifiers.join(isEn ? ', ' : '、')}
                      </span>
                      <Tags tags={f.tags} />
                      <div className="flex items-center gap-1 whitespace-nowrap">
                        <Preview id={f.item_id} path={f.path} label={t('预览', 'Preview')} />
                        <Diff id={f.item_id} path={f.path} label={t('左右对比', 'Diff')} />
                      </div>
                    </div>
                  ))}
                  {!data.hotspots.length && (
                    <p className="sub p-5">
                      {hotspotScope === 'watched'
                        ? t(
                            '已关注目录内暂无反复编辑的文件',
                            'No frequently edited files in watched folders',
                          )
                        : t('暂无反复编辑的文件', 'No frequently edited files')}
                    </p>
                  )}
                </Card>
              </section>
            </>
          )}
        </>
      )}
    </div>
  );
}
