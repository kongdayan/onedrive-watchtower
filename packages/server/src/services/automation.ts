import { existsSync } from 'node:fs';
import type { DatabaseSync } from 'node:sqlite';
import type {
  AppSettings,
  AutomationConfig,
  AutomationStatus,
  DigestRequest,
  DigestResponse,
  DocDiffResult,
  UpdateEvent,
} from '@watchtower/shared';
import { now, openMetaDb, openStateDb, withMetaDb, withStateDb } from '../db/database.js';
import { queryItemDetail } from '../db/queries.js';
import {
  analyzeDocumentDiff,
  analyzeSharePointVersionDiff,
  isDiffSupported,
} from './diff-engine.js';
import { enrichDigestDiffs, generateTagDigest, sendDigestWebhook } from './digest.js';
import { loadSettings } from './settings.js';
import { extractSharePointGuid } from './sharepoint.js';
import type { SseHub } from './sse-hub.js';
import { resolveLocalFilePath } from './watcher.js';

const DIGEST_STATE_KEY = 'digest_schedule_state';
const MAX_AUTO_DIFF_QUEUE = 10;
const ITEM_COOLDOWN_MS = 60_000;
const FAILED_DIGEST_RETRY_MS = 30 * 60_000;

interface PersistedDigestState {
  last_digest_run_at: number | null;
  last_digest_date_key: string;
  last_digest_ok: boolean | null;
  last_digest_message: string;
}

export function formatLocalDateKey(date: Date): string {
  const y = date.getFullYear();
  const m = String(date.getMonth() + 1).padStart(2, '0');
  const d = String(date.getDate()).padStart(2, '0');
  return `${y}-${m}-${d}`;
}

export function parseTimeHHMM(raw: string): { hour: number; minute: number } | null {
  const match = /^(\d{1,2}):(\d{2})$/.exec(raw.trim());
  if (!match) return null;
  const hour = Number(match[1]);
  const minute = Number(match[2]);
  if (!Number.isInteger(hour) || !Number.isInteger(minute)) return null;
  if (hour < 0 || hour > 23 || minute < 0 || minute > 59) return null;
  return { hour, minute };
}

export function shouldRunScheduledDigest(
  nowDate: Date,
  automation: AutomationConfig | undefined,
  lastDateKey: string,
): boolean {
  if (!automation?.digestScheduleEnabled) return false;
  const parsed = parseTimeHHMM(automation.digestScheduleTime);
  if (!parsed) return false;
  const days = automation.digestScheduleDays;
  if (!Array.isArray(days) || !days.includes(nowDate.getDay())) return false;
  const todayKey = formatLocalDateKey(nowDate);
  if (lastDateKey === todayKey) return false;
  const nowMinutes = nowDate.getHours() * 60 + nowDate.getMinutes();
  const targetMinutes = parsed.hour * 60 + parsed.minute;
  return nowMinutes >= targetMinutes;
}

export function isMeaningfulRisk(risk?: string): boolean {
  const clean = risk?.trim() ?? '';
  if (!clean) return false;
  return !/^(未发现|无明显|无显著|暂无|无风险|未识别|没有明显|none\b|n\/a\b)/i.test(clean);
}

export function buildInstantAlertMarkdown(
  event: UpdateEvent,
  summary: {
    core_change: string;
    decisions_and_risks?: string;
    impact_and_people?: string;
    mode: 'llm' | 'heuristic';
  },
): { title: string; markdown: string } {
  const tags = [...new Set(event.matched_watches.flatMap((w) => w.tags))];
  const tagPrefix = tags.length ? `[${tags.join(' / ')}] ` : '';
  const title = `Watchtower 变动速报 · ${tagPrefix}${event.name}`;
  const lines = [
    `**文件**：\`${event.name}\`（${event.actions.join(' / ') || '内容变更'}）`,
    `**更新人**：${event.modified_by || '未知'}`,
    ...(tags.length ? [`**业务 Tag**：${tags.join('、')}`] : []),
    `**路径**：\`${event.path || '/' + event.name}\``,
    '',
    `**一句话结论**（${summary.mode === 'llm' ? 'AI 解读' : '规则分析'}）：${summary.core_change.trim()}`,
  ];
  if (isMeaningfulRisk(summary.decisions_and_risks)) {
    lines.push(`**风险 / 决策信号**：${summary.decisions_and_risks!.trim()}`);
  }
  if (summary.impact_and_people?.trim()) {
    lines.push(`**影响与关联**：${summary.impact_and_people.trim()}`);
  }
  return { title, markdown: lines.join('\n') };
}

export function loadDigestScheduleState(stateDb: DatabaseSync): PersistedDigestState {
  const row = stateDb
    .prepare('SELECT value_json FROM app_settings WHERE key=?')
    .get(DIGEST_STATE_KEY) as { value_json?: string } | undefined;
  if (!row?.value_json) {
    return {
      last_digest_run_at: null,
      last_digest_date_key: '',
      last_digest_ok: null,
      last_digest_message: '',
    };
  }
  try {
    const parsed = JSON.parse(row.value_json) as Partial<PersistedDigestState>;
    return {
      last_digest_run_at:
        typeof parsed.last_digest_run_at === 'number' ? parsed.last_digest_run_at : null,
      last_digest_date_key:
        typeof parsed.last_digest_date_key === 'string' ? parsed.last_digest_date_key : '',
      last_digest_ok: typeof parsed.last_digest_ok === 'boolean' ? parsed.last_digest_ok : null,
      last_digest_message:
        typeof parsed.last_digest_message === 'string' ? parsed.last_digest_message : '',
    };
  } catch {
    return {
      last_digest_run_at: null,
      last_digest_date_key: '',
      last_digest_ok: null,
      last_digest_message: '',
    };
  }
}

function saveDigestScheduleState(stateDb: DatabaseSync, state: PersistedDigestState) {
  stateDb
    .prepare(
      'INSERT OR REPLACE INTO app_settings(key, value_json, updated_at) VALUES (?, ?, ?)',
    )
    .run(DIGEST_STATE_KEY, JSON.stringify(state), now());
}

export interface RunDigestNowResult {
  ok: boolean;
  status?: number;
  message: string;
  title?: string;
  stats?: DigestResponse['stats'];
}

export async function runScheduledDigestNow(
  stateDbPath: string,
  metaDbPath: string,
  options?: { nowDate?: Date; markDateOnFailure?: boolean },
): Promise<RunDigestNowResult> {
  const currentSettings = withStateDb(stateDbPath, loadSettings, true);
  if (!currentSettings.webhook.enabled || !currentSettings.webhook.url.trim()) {
    return {
      ok: false,
      message: '请先在配置页启用并填写 Webhook 推送地址（Teams / 通用 Webhook）',
    };
  }

  const auto = currentSettings.automation;
  const windowDays = auto?.digestWindowDays && auto.digestWindowDays >= 1 ? auto.digestWindowDays : 1;
  const tags = auto?.digestTags?.length ? auto.digestTags : undefined;
  const sharepointReady = Boolean(
    currentSettings.sharepoint?.enabled && currentSettings.sharepoint.credential.trim(),
  );

  const req: DigestRequest = {
    window_days: windowDays,
    tags,
    include_silent: true,
    include_diffs: true,
    include_meetings: true,
    auto_analyze: sharepointReady,
  };

  const metaDb = openMetaDb(metaDbPath, true);
  const stateDb = openStateDb(stateDbPath, false);
  try {
    const settings = loadSettings(stateDb);
    const analyzed = sharepointReady ? await enrichDigestDiffs(stateDb, metaDb, req, settings, 8) : 0;
    const digest = generateTagDigest(stateDb, metaDb, req, settings);
    const delivery = await sendDigestWebhook(settings.webhook, digest.title, digest.markdown);
    const prev = loadDigestScheduleState(stateDb);
    const dateKey = formatLocalDateKey(options?.nowDate ?? new Date());
    saveDigestScheduleState(stateDb, {
      last_digest_run_at: now(),
      last_digest_date_key:
        delivery.ok || options?.markDateOnFailure ? dateKey : prev.last_digest_date_key,
      last_digest_ok: delivery.ok,
      last_digest_message: delivery.message,
    });
    return {
      ok: delivery.ok,
      status: delivery.status,
      message: delivery.message,
      title: digest.title,
      stats: {
        ...digest.stats,
        ...(analyzed > 0 ? { analyzed_diffs: analyzed } : {}),
      },
    };
  } finally {
    stateDb.close();
    metaDb.close();
  }
}

export class AutoIntelligenceService {
  private queue: UpdateEvent[] = [];
  private queuedItemIds = new Set<number>();
  private recentAt = new Map<number, number>();
  private running = false;
  private stopped = false;
  private completed = 0;
  private failed = 0;
  private schedulerTimer?: NodeJS.Timeout;
  private digestRunning = false;
  private lastFailedDigestAtMs = 0;
  private idleResolvers: Array<() => void> = [];

  constructor(
    private readonly stateDbPath: string,
    private readonly metaDbPath: string,
    private readonly hub: SseHub,
  ) {}

  enqueueWatchedEvents(events: UpdateEvent[], settingsOverride?: AppSettings): number {
    if (this.stopped || !events.length) return 0;
    const settings = settingsOverride ?? withStateDb(this.stateDbPath, loadSettings, true);
    if (settings.automation?.autoPreDiffEnabled === false) return 0;
    const maxMb = Math.max(1, settings.automation?.autoPreDiffMaxMb ?? 10);
    const nowMs = Date.now();
    let added = 0;

    for (const event of events) {
      if (this.queue.length >= MAX_AUTO_DIFF_QUEUE) break;
      if (!event.is_watched || event.is_folder || event.tombstoned) continue;
      if (event.actions.includes('删除')) continue;
      if (!isDiffSupported(event.ext, event.size, maxMb).supported) continue;
      if (this.queuedItemIds.has(event.item_id)) continue;
      const lastMs = this.recentAt.get(event.item_id);
      if (lastMs && nowMs - lastMs < ITEM_COOLDOWN_MS) continue;

      this.queuedItemIds.add(event.item_id);
      this.recentAt.set(event.item_id, nowMs);
      this.queue.push(event);
      added += 1;
    }

    if (added > 0 && !this.running) {
      void this.drain();
    }
    return added;
  }

  startScheduler() {
    this.stopped = false;
    if (this.schedulerTimer) clearInterval(this.schedulerTimer);
    this.schedulerTimer = setInterval(() => {
      if (this.stopped || this.digestRunning) return;
      void this.checkScheduledDigest();
    }, 60_000);
    this.schedulerTimer.unref();
  }

  stop() {
    this.stopped = true;
    if (this.schedulerTimer) clearInterval(this.schedulerTimer);
    this.schedulerTimer = undefined;
    this.queue = [];
    this.queuedItemIds.clear();
  }

  getStatus(stateDb: DatabaseSync): AutomationStatus {
    const persisted = loadDigestScheduleState(stateDb);
    return {
      ...persisted,
      auto_diff_queue_size: this.queue.length + (this.running ? 1 : 0),
      auto_diff_completed: this.completed,
      auto_diff_failed: this.failed,
    };
  }

  waitForIdle(): Promise<void> {
    if (!this.running && this.queue.length === 0) return Promise.resolve();
    return new Promise((resolve) => {
      this.idleResolvers.push(resolve);
    });
  }

  private resolveIdle() {
    const waiters = this.idleResolvers.splice(0, this.idleResolvers.length);
    for (const fn of waiters) fn();
  }

  private async drain() {
    if (this.running) return;
    this.running = true;
    try {
      while (!this.stopped && this.queue.length > 0) {
        const event = this.queue.shift();
        if (!event) break;
        this.queuedItemIds.delete(event.item_id);
        try {
          await this.processEvent(event);
        } catch {
          this.failed += 1;
        }
      }
    } finally {
      this.running = false;
      this.resolveIdle();
    }
  }

  private async processEvent(event: UpdateEvent) {
    const prepared = withMetaDb(this.metaDbPath, (metaDb) =>
      withStateDb(
        this.stateDbPath,
        (stateDb) => {
          const detail = queryItemDetail(metaDb, stateDb, event.item_id);
          if (!detail || detail.item.is_folder) return null;
          const settings = loadSettings(stateDb);
          const scopeRow = metaDb
            .prepare('SELECT web_url FROM scopes WHERE scope_key=?')
            .get(detail.item.scope_key) as { web_url?: string } | undefined;
          const siteUrl = typeof scopeRow?.web_url === 'string' ? scopeRow.web_url : '';
          const guid = extractSharePointGuid(detail.item.etag);
          const localFilePath = resolveLocalFilePath(settings, metaDb, event.item_id);
          return { item: detail.item, settings, siteUrl, guid, localFilePath };
        },
        true,
      ),
    );
    if (!prepared) return;

    const { item, settings, siteUrl, guid, localFilePath } = prepared;
    const maxMb = Math.max(1, settings.automation?.autoPreDiffMaxMb ?? 10);
    if (!isDiffSupported(item.ext, item.size, maxMb).supported) return;

    const canSharePoint = Boolean(
      settings.sharepoint?.enabled &&
        settings.sharepoint.credential.trim() &&
        siteUrl &&
        guid,
    );
    const canLocal = Boolean(
      localFilePath &&
        existsSync(localFilePath) &&
        (event.materialized || settings.autoEvictAfterDiff),
    );
    if (!canSharePoint && !canLocal) return;

    const diffItem = {
      id: item.id,
      name: item.name,
      path: item.path ?? event.path ?? '/' + item.name,
      ext: item.ext,
      size: item.size,
      modified_by: event.modified_by || item.modified_by,
      content_hash: event.content_hash || item.content_hash,
    };

    const stateDb = openStateDb(this.stateDbPath, false);
    let result: DocDiffResult | null = null;
    try {
      if (canSharePoint && guid) {
        try {
          result = await analyzeSharePointVersionDiff({
            stateDb,
            item: diffItem,
            siteUrl,
            guid,
            settings,
          });
        } catch {
          if (canLocal) {
            result = await analyzeDocumentDiff({
              stateDb,
              item: diffItem,
              localFilePath,
              settings,
            });
          } else {
            throw new Error('SharePoint pre-diff failed');
          }
        }
      } else if (canLocal) {
        result = await analyzeDocumentDiff({
          stateDb,
          item: diffItem,
          localFilePath,
          settings,
        });
      }

      if (!result?.summary.core_change?.trim()) return;
      const diffSummary = result.summary.core_change.trim();
      const diffRisk = isMeaningfulRisk(result.summary.decisions_and_risks)
        ? result.summary.decisions_and_risks.trim()
        : '';
      const diffMode = result.summary.mode;

      stateDb
        .prepare('UPDATE update_events SET diff_summary=?, diff_risk=?, diff_mode=? WHERE id=?')
        .run(diffSummary, diffRisk, diffMode, event.id);

      this.completed += 1;
      this.hub.broadcast('event_enriched', {
        event_id: event.id,
        item_id: event.item_id,
        diff_summary: diffSummary,
        diff_risk: diffRisk,
        diff_mode: diffMode,
      });

      if (
        settings.automation?.instantWebhookAlert &&
        settings.webhook.enabled &&
        settings.webhook.url.trim()
      ) {
        const alert = buildInstantAlertMarkdown(event, {
          core_change: diffSummary,
          decisions_and_risks: result.summary.decisions_and_risks,
          impact_and_people: result.summary.impact_and_people,
          mode: diffMode,
        });
        await sendDigestWebhook(settings.webhook, alert.title, alert.markdown);
      }
    } finally {
      stateDb.close();
    }
  }

  async checkScheduledDigest(nowDate = new Date()): Promise<RunDigestNowResult | null> {
    if (this.digestRunning) return null;
    if (this.lastFailedDigestAtMs && Date.now() - this.lastFailedDigestAtMs < FAILED_DIGEST_RETRY_MS) {
      return null;
    }
    const { settings, state } = withStateDb(
      this.stateDbPath,
      (db) => ({
        settings: loadSettings(db),
        state: loadDigestScheduleState(db),
      }),
      true,
    );
    if (!shouldRunScheduledDigest(nowDate, settings.automation, state.last_digest_date_key)) {
      return null;
    }
    if (!settings.webhook.enabled || !settings.webhook.url.trim()) return null;

    this.digestRunning = true;
    try {
      const res = await runScheduledDigestNow(this.stateDbPath, this.metaDbPath, { nowDate });
      if (!res.ok) this.lastFailedDigestAtMs = Date.now();
      else this.lastFailedDigestAtMs = 0;
      return res;
    } finally {
      this.digestRunning = false;
    }
  }
}
