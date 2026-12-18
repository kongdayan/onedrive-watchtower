import { useId, useMemo, useState } from 'react';
import { Layers, Video } from 'lucide-react';
import type { TeamsMeetingRecord } from '@watchtower/shared';
import { useAppDispatch, useAppSelector } from '@/store/hooks';
import { toast } from '@/store/appSlice';
import { fetchTagPulse } from '@/store/pulseSlice';
import { openTeamsTagDialog, saveTeamsMeetingTags } from '@/store/teamsSlice';
import {
  collectTagSuggestions,
  mergeTags,
  parseTagTokens,
  type TagSuggestion,
} from '@/lib/tags';
import { useI18n } from '@/lib/i18n';
import { Toggle } from './Common';
import { TagInput } from './TagInput';
import { Badge } from './ui/badge';
import { Button } from './ui/button';
import { Dialog, DialogContent, DialogDescription, DialogFooter, DialogTitle } from './ui/dialog';

const EMPTY_MEETINGS: TeamsMeetingRecord[] = [];

function TeamsTagForm({
  meeting,
  suggestions,
}: {
  meeting: TeamsMeetingRecord;
  suggestions: TagSuggestion[];
}) {
  const d = useAppDispatch();
  const { t, tf } = useI18n();
  const tagInputId = useId();
  const supportsSeries = Boolean(meeting.series_key?.startsWith('series:'));
  const seriesCount = Math.max(1, meeting.series_count ?? 1);
  const [applyToSeries, setApplyToSeries] = useState(supportsSeries);
  const [tags, setTags] = useState<string[]>(meeting.tags ?? []);
  const [tagDraft, setTagDraft] = useState('');
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState('');
  const knownNames = useMemo(() => suggestions.map((s) => s.tag), [suggestions]);

  async function handleSave() {
    const finalTags = mergeTags(tags, parseTagTokens(tagDraft), knownNames);
    if (tagDraft.trim()) {
      setTags(finalTags);
      setTagDraft('');
    }
    setBusy(true);
    setError('');
    const result = await d(
      saveTeamsMeetingTags({
        id: meeting.id,
        tags: finalTags,
        apply_to_series: supportsSeries && applyToSeries,
      }),
    );
    setBusy(false);
    if (saveTeamsMeetingTags.fulfilled.match(result)) {
      d(openTeamsTagDialog(null));
      void d(fetchTagPulse());
      const { affected_count, apply_to_series } = result.payload;
      d(
        toast(
          apply_to_series
            ? tf(
                '已更新系列 Tag · 同步覆盖 {count} 场同主题会议',
                'Updated series tags · applied to {count} matching meetings',
                { count: affected_count },
              )
            : t('已保存当前会议业务 Tag', 'Saved meeting tags'),
        ),
      );
    } else {
      setError(result.error.message ?? t('保存失败', 'Failed to save'));
    }
  }

  return (
    <div className="grid gap-4">
      <div className="space-y-1.5">
        <label htmlFor={tagInputId} className="block text-sm font-medium">
          {t('关联业务 Tag', 'Tags')}
        </label>
        <TagInput
          id={tagInputId}
          value={tags}
          onChange={setTags}
          draft={tagDraft}
          onDraftChange={setTagDraft}
          suggestions={suggestions}
          placeholder={t(
            '选择与 OneDrive 目录相同的业务 Tag，便于在脉搏和周报中自动汇总',
            'Reuse tags from your OneDrive folders to group them in Pulse & Digest',
          )}
        />
      </div>

      {supportsSeries && (
        <div className="space-y-2 rounded-lg border bg-muted/25 p-3">
          <div className="flex items-center justify-between gap-2">
            <Toggle
              label={t('按会议主题系列自动继承', 'Apply to recurring series')}
              checked={applyToSeries}
              onChange={setApplyToSeries}
            />
            {seriesCount > 1 && (
              <Badge variant="info" className="shrink-0">
                <Layers className="size-3" />
                {tf('同系列 {count} 场', '{count} in series', { count: seriesCount })}
              </Badge>
            )}
          </div>
          <p className="text-[11px] leading-relaxed text-muted-foreground">
            {applyToSeries
              ? tf(
                  '开启后将同步应用到全部 {count} 场「{title}」同主题会议，以后新录制的同主题周会也会自动继承这些 Tag。',
                  'Applies to all {count} meetings titled "{title}", and future recordings in this series will inherit these tags automatically.',
                  { count: seriesCount, title: meeting.title },
                )
              : t(
                  '关闭后仅对本场会议单独追加或修改 Tag，不会影响同主题的其他会议。',
                  'Updates tags for this meeting only without affecting other meetings in the series.',
                )}
          </p>
        </div>
      )}

      {error && (
        <p role="alert" className="text-sm text-red-500">
          {error}
        </p>
      )}

      <DialogFooter>
        <Button type="button" variant="outline" onClick={() => d(openTeamsTagDialog(null))}>
          {t('取消', 'Cancel')}
        </Button>
        <Button type="button" disabled={busy} onClick={() => void handleSave()}>
          {busy ? t('保存中…', 'Saving…') : t('保存 Tag', 'Save Tags')}
        </Button>
      </DialogFooter>
    </div>
  );
}

export function TeamsTagDialog() {
  const d = useAppDispatch();
  const { t } = useI18n();
  const meetingId = useAppSelector((s) => s.teams.tagDialogMeetingId);
  const meetings = useAppSelector((s) => s.teams.data?.items ?? EMPTY_MEETINGS);
  const watches = useAppSelector((s) => s.watchlist.items);

  const suggestions = useMemo(
    () =>
      collectTagSuggestions([
        ...watches,
        ...meetings.map((m) => ({ tags: m.tags ?? [] })),
      ]),
    [watches, meetings],
  );

  if (!meetingId) return null;
  const meeting = meetings.find((m) => m.id === meetingId);
  if (!meeting) return null;

  return (
    <Dialog open onOpenChange={(open) => !open && d(openTeamsTagDialog(null))}>
      <DialogContent>
        <DialogTitle className="flex items-center gap-2">
          <Video className="size-4 text-blue-500" />
          {t('设置会议业务 Tag', 'Edit Meeting Tags')}
        </DialogTitle>
        <DialogDescription className="truncate" title={meeting.title}>
          {meeting.title}
        </DialogDescription>
        <TeamsTagForm key={meeting.id} meeting={meeting} suggestions={suggestions} />
      </DialogContent>
    </Dialog>
  );
}
