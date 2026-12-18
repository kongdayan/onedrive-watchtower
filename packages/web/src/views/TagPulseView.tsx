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
import type { TagPulseCard as Pulse } from '@watchtower/shared';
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

const MAX_PULSE_TAG_CARDS = 6;
const MAX_WATCHED_CHIPS = 2;

function TagPulseCard({ item: t, days }: { item: Pulse; days: number }) {
  const d = useAppDispatch();
  const total = Math.max(1, t.window_changes);
  const shownFolders = t.watched_names.slice(0, MAX_WATCHED_CHIPS);
  const extraFolders = Math.max(0, t.watched_names.length - MAX_WATCHED_CHIPS);

  function openWatchlistForTag() {
    d(setTagFilter(t.tag));
    d(setActiveView('watchlist'));
  }

  return (
    <Card className="flex min-w-0 flex-col">
      <div className="space-y-3 p-4">
        <div className="flex items-center justify-between gap-2">
          <button
            type="button"
            onClick={openWatchlistForTag}
            title={`在已关注列表中查看「${t.tag}」的全部目录`}
            className="inline-flex max-w-[65%] items-center gap-1.5 rounded-full border border-primary/25 bg-primary/10 px-3 py-1 text-xs font-medium text-primary transition-colors hover:bg-primary/18"
          >
            <Tag className="size-3 shrink-0" />
            <span className="truncate">{t.tag}</span>
          </button>
          <div className="flex shrink-0 items-center gap-1.5">
            {(t.window_meetings ?? 0) > 0 && (
              <Badge variant="purple">{formatCount(t.window_meetings)} 场会议</Badge>
            )}
            {t.is_silent && <Badge variant="warning">静默 {t.days_since_last_change} 天</Badge>}
            <Badge variant="outline">今日 {formatCount(t.today_changes)}</Badge>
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
              +{extraFolders} 个 · 去关注列表查看
            </button>
          )}
        </div>
        <div className="heading">
          <span className="sub">
            近 {days} 天{' '}
            <strong className="ml-1 text-xl text-foreground">
              {formatCount(t.window_changes)}
            </strong>
          </span>
          <div className="line text-xs">
            <span className="size-2 rounded-sm bg-emerald-500" />
            新建 {t.window_creates}
            <span className="size-2 rounded-sm bg-blue-500" />
            编辑 {t.window_edits}
          </div>
        </div>
        <div className="flex h-1.5 overflow-hidden rounded-full bg-muted">
          <div
            className="bg-emerald-500"
            style={{ width: (100 * t.window_creates) / total + '%' }}
          />
          <div className="bg-blue-500" style={{ width: (100 * t.window_edits) / total + '%' }} />
        </div>
        <div className="line">
          <Users size={14} className="text-muted-foreground" />
          <Tags tags={t.active_members.slice(0, 4)} />
          {t.active_members.length > 4 && (
            <span className="sub" title={t.active_members.slice(4).join('、')}>
              +{t.active_members.length - 4}
            </span>
          )}
          {!t.active_members.length && <span className="sub">暂无活跃成员</span>}
        </div>
      </div>
      <div className="mx-4 flex-1 border-t py-2">
        {t.recent_files.slice(0, 4).map((f, i) => (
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
        {(t.recent_meetings?.length ?? 0) > 0 && (
          <div className={cn(t.recent_files.length > 0 && 'mt-1.5 border-t border-dashed pt-1.5')}>
            {t.recent_meetings!.slice(0, 3).map((m) => (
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
        {!t.recent_files.length && !(t.recent_meetings?.length ?? 0) && (
          <p className="sub py-2">近 {days} 天暂无新动态</p>
        )}
      </div>
      <Button
        className="justify-between rounded-t-none border-t px-4 text-muted-foreground"
        size="sm"
        variant="ghost"
        onClick={() => {
          if (t.watch_count === 0 && (t.window_meetings ?? 0) > 0) {
            d(setActiveView('teams'));
          } else {
            d(setFilters({ ...defaultFilters, tag: t.tag }));
            d(setActiveView('updates'));
          }
        }}
      >
        {t.watch_count === 0 && (t.window_meetings ?? 0) > 0
          ? '查看该 Tag 关联会议'
          : '查看该 Tag 全部动态'}
        <ArrowRight />
      </Button>
    </Card>
  );
}
export function TagPulseView() {
  const d = useAppDispatch();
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
    ['关注 Tag', s?.total_tags, TagIcon],
    ['今日变动', s?.today_changes, Activity],
    ['近 ' + days + ' 天变动', s?.window_changes, CalendarDays],
    [hours + 'h 热点文件', s?.hotspot_count, Flame],
    ['静默告警', s?.silent_alert_count, TriangleAlert],
    ['活跃成员', s?.active_member_count, Users],
  ] as const;
  return (
    <div className="page">
      <div className="heading">
        <div>
          <h2>Tag 业务脉搏</h2>
          {data && (
            <p className="sub mt-1">
              关注 {s?.total_watched_items} 个项目
              {(s?.window_meetings ?? 0) > 0 ? ` · ${s?.window_meetings} 场关联会议` : ''} · 更新于{' '}
              {formatTimeShort(data.generated_at)}
            </p>
          )}
        </div>
        <div className="line">
          <Segments
            value={String(days)}
            options={[
              ['7', '7 天'],
              ['30', '30 天'],
            ]}
            onChange={(v) => d(setWindowDays(v === '7' ? 7 : 30))}
          />
          <Button variant="outline" size="sm" onClick={() => d(fetchTagPulse())} disabled={loading}>
            <RefreshCw className={loading ? 'animate-spin' : ''} />
            刷新
          </Button>
        </div>
      </div>
      {!data ? (
        <Empty busy={loading}>无法获取业务脉搏，请刷新重试</Empty>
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
              <h2>关注第一个项目文件夹</h2>
              <p className="text-muted-foreground">
                在 OneDrive 云盘中选中核心项目目录，点击星标打上业务 Tag，即可自动追踪动态与静默风险。
              </p>
              <Button onClick={() => d(setActiveView('finder'))}>
                前往 OneDrive 云盘
                <ArrowRight />
              </Button>
            </Card>
          ) : (
            <>
              {!!data.silent_alerts.length && (
                <section className="space-y-2">
                  <h3 className="line">
                    <TriangleAlert className="size-4 text-amber-500" />
                    静默告警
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
                          已静默 {a.days_since_last_change} 天
                        </Badge>
                        <b title={a.path} className="max-w-full truncate">
                          {a.name}
                        </b>
                        <Tags tags={a.tags} />
                        <span className="sub">阈值 {a.silent_days_threshold} 天</span>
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
                          编辑提醒
                        </Button>
                      </div>
                    </div>
                  ))}
                </section>
              )}
              <section>
                <div className="heading mb-3">
                  <h3 className="line">
                    按 Tag 查看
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
                    前往已关注列表管理
                    <ArrowRight />
                  </Button>
                </div>
                <div className="grid grid-cols-1 gap-4 md:grid-cols-2 2xl:grid-cols-3">
                  {data.tags.slice(0, MAX_PULSE_TAG_CARDS).map((t) => (
                    <TagPulseCard item={t} days={days} key={t.tag} />
                  ))}
                </div>
                {data.tags.length > MAX_PULSE_TAG_CARDS && (
                  <Card className="mt-3 flex flex-wrap items-center justify-between gap-3 border-dashed bg-muted/20 px-4 py-3 text-xs">
                    <span className="text-muted-foreground">
                      业务脉搏默认展示最活跃的前 {MAX_PULSE_TAG_CARDS} 个业务 Tag，其余{' '}
                      {data.tags.length - MAX_PULSE_TAG_CARDS} 个请前往关注列表集中查看与筛选。
                    </span>
                    <Button
                      size="sm"
                      variant="outline"
                      onClick={() => {
                        d(setTagFilter(''));
                        d(setActiveView('watchlist'));
                      }}
                    >
                      查看全部 {data.tags.length} 个 Tag
                      <ArrowRight />
                    </Button>
                  </Card>
                )}
                {!data.tags.length && (
                  <Button variant="outline" onClick={() => d(setActiveView('watchlist'))}>
                    为关注项目添加 Tag
                  </Button>
                )}
              </section>
              <section>
                <div className="heading mb-3">
                  <h3 className="line">
                    <Flame className="size-4 text-orange-500" />
                    {hours}h 热点文件
                  </h3>
                  <Segments
                    value={hotspotScope}
                    options={[
                      ['watched', '仅已关注'],
                      ['all', '全盘'],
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
                      <Badge variant="warning">{f.edit_count} 次编辑</Badge>
                      <span className="sub truncate" title={f.modifiers.join('、')}>
                        {f.modifiers.join('、')}
                      </span>
                      <Tags tags={f.tags} />
                      <div className="flex items-center gap-1 whitespace-nowrap">
                        <Preview id={f.item_id} path={f.path} label="预览" />
                        <Diff id={f.item_id} path={f.path} label="左右对比" />
                      </div>
                    </div>
                  ))}
                  {!data.hotspots.length && (
                    <p className="sub p-5">
                      {hotspotScope === 'watched'
                        ? '已关注目录内暂无反复编辑的文件'
                        : '暂无反复编辑的文件'}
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
