import type { DatabaseSync } from 'node:sqlite';
import type { AppSettings, DigestRequest, DigestResponse, WebhookConfig } from '@watchtower/shared';
import { computeTagPulse } from './analytics.js';
import {
  analyzeSharePointVersionDiff,
  getCachedDiffResult,
  isDiffSupported,
} from './diff-engine.js';
import { extractSharePointGuid } from './sharepoint.js';

function inline(value: string) {
  return value
    .replace(/\s+/g, ' ')
    .trim()
    .replace(/([\\*_[\]<>~`|])/g, '\\$1');
}

const EMPTY_PERF = {
  uptime_sec: 0,
  rss_mb: 0,
  heap_used_mb: 0,
  total_requests: 0,
  query_p50_ms: 0,
  query_p95_ms: 0,
  avg_query_ms: 0,
  last_snapshot_ms: null,
  indexed_nodes: 0,
  sse_clients: 0,
};

/**
 * Optionally analyzes up to `maxFiles` uncached recent files via SharePoint RAM diff
 * so generated Manager Digests contain real change summaries even for files never opened manually.
 */
export async function enrichDigestDiffs(
  stateDb: DatabaseSync,
  metaDb: DatabaseSync,
  req: DigestRequest,
  settings: AppSettings,
  maxFiles = 8,
): Promise<number> {
  if (req.include_diffs === false || !req.auto_analyze) return 0;
  if (!settings.sharepoint?.enabled || !settings.sharepoint.credential.trim()) return 0;

  const pulse = computeTagPulse(stateDb, metaDb, {
    windowDays: req.window_days,
    tags: req.tags,
    settings,
    perf: EMPTY_PERF,
  });

  const seen = new Set<number>();
  const candidates: Array<{
    id: number;
    name: string;
    path: string;
    ext: string;
    size: number;
    modified_by: string;
    content_hash: string;
    siteUrl: string;
    guid: string;
  }> = [];

  const scopeUrlStmt = metaDb.prepare('SELECT web_url FROM scopes WHERE scope_key=?');
  const itemStmt = metaDb.prepare(
    'SELECT id, scope_key, name, ext, size, modified_by, content_hash, etag, is_folder FROM items WHERE id=?',
  );

  for (const card of pulse.tags) {
    for (const f of card.recent_files) {
      if (candidates.length >= maxFiles) break;
      if (seen.has(f.item_id)) continue;
      seen.add(f.item_id);
      if (getCachedDiffResult(stateDb, f.item_id)) continue;
      const row = itemStmt.get(f.item_id) as
        | {
            id: number;
            scope_key: string;
            name: string;
            ext: string;
            size: number;
            modified_by: string;
            content_hash: string;
            etag: string;
            is_folder: number;
          }
        | undefined;
      if (!row || row.is_folder) continue;
      if (!isDiffSupported(row.ext, row.size, settings.maxDiffFileSizeMb || 20).supported) continue;
      const guid = extractSharePointGuid(row.etag);
      const scopeRow = scopeUrlStmt.get(row.scope_key) as { web_url?: string } | undefined;
      const siteUrl = typeof scopeRow?.web_url === 'string' ? scopeRow.web_url : '';
      if (!guid || !siteUrl) continue;
      candidates.push({
        id: row.id,
        name: row.name,
        path: f.path,
        ext: row.ext,
        size: row.size,
        modified_by: row.modified_by || f.modified_by,
        content_hash: row.content_hash,
        siteUrl,
        guid,
      });
    }
    if (candidates.length >= maxFiles) break;
  }

  let analyzed = 0;
  const concurrency = 3;
  for (let i = 0; i < candidates.length; i += concurrency) {
    const batch = candidates.slice(i, i + concurrency);
    const settled = await Promise.allSettled(
      batch.map((c) =>
        analyzeSharePointVersionDiff({
          stateDb,
          item: {
            id: c.id,
            name: c.name,
            path: c.path,
            ext: c.ext,
            size: c.size,
            modified_by: c.modified_by,
            content_hash: c.content_hash,
          },
          siteUrl: c.siteUrl,
          guid: c.guid,
          settings,
        }),
      ),
    );
    for (const r of settled) {
      if (r.status === 'fulfilled') analyzed += 1;
    }
  }
  return analyzed;
}

export function generateTagDigest(
  stateDb: DatabaseSync,
  metaDb: DatabaseSync,
  req: DigestRequest,
  settings: AppSettings,
): DigestResponse {
  const pulse = computeTagPulse(stateDb, metaDb, {
    windowDays: req.window_days,
    tags: req.tags,
    settings,
    // The digest doesn't expose server telemetry.
    perf: EMPTY_PERF,
  });
  const { summary, tags, window_days } = pulse;
  const alerts = req.include_silent === false ? [] : pulse.silent_alerts;
  const includeMeetings = req.include_meetings !== false;
  const meetingsCovered = includeMeetings ? (summary.window_meetings ?? 0) : 0;
  const title = `Watchtower · 近 ${window_days} 天项目简报`;
  const lines = [
    `# ${title}`,
    '',
    `**${tags.length} 个标签** · ${summary.window_changes} 次文件变更` +
      (meetingsCovered > 0 ? ` · ${meetingsCovered} 场关联会议` : '') +
      ` · ${summary.active_member_count} 位贡献者` +
      (req.include_silent === false ? '' : ` · ${alerts.length} 项静默预警`),
  ];
  const people = new Map<string, string[]>();
  const cached = new Map<number, string>();
  for (const card of tags) {
    const tag = inline(card.tag);
    lines.push(
      '',
      `## ${tag}`,
      '',
      `- ${card.window_changes} 次变更（新建 ${card.window_creates}，编辑 ${card.window_edits}），今日 ${card.today_changes} 次`,
      `- 活跃成员：${card.active_members.map(inline).join('、') || '暂无'}`,
    );
    for (const member of card.active_members) {
      const groups = people.get(member) ?? [];
      groups.push(tag);
      people.set(member, groups);
    }
    for (const file of card.recent_files) {
      if (req.include_diffs !== false && !cached.has(file.item_id)) {
        const result = getCachedDiffResult(stateDb, file.item_id);
        cached.set(file.item_id, result?.summary.core_change.slice(0, 200) ?? '');
      }
      const excerpt = cached.get(file.item_id);
      lines.push(
        `- **${inline(file.name)}** · ${inline(file.modified_by) || '未知修改人'}${excerpt ? ' — ' + inline(excerpt) : ''}`,
      );
    }
    const hot = pulse.hotspots.filter((f) => f.tags.includes(card.tag));
    if (hot.length)
      lines.push(
        `- 🔥 ${settings.hotspotWindowHours || 48} 小时热点：${hot
          .slice(0, 5)
          .map((f) => `${inline(f.name)}（${f.edit_count} 次）`)
          .join('、')}`,
      );
    if (includeMeetings && card.recent_meetings?.length) {
      lines.push('', '### 关联会议与结论', '');
      for (const m of card.recent_meetings) {
        const dt = m.timestamp_ms
          ? new Date(m.timestamp_ms).toISOString().slice(0, 10)
          : '';
        const metaParts = [dt, m.duration, m.organizer ? inline(m.organizer) : ''].filter(Boolean);
        lines.push(
          `- **${inline(m.title)}**${metaParts.length ? `（${metaParts.join(' · ')}）` : ''}${
            m.summary_overview ? ' — ' + inline(m.summary_overview.slice(0, 220)) : ''
          }`,
        );
        if (m.key_decisions?.length) {
          lines.push(`  - 关键决策：${m.key_decisions.map(inline).join('；')}`);
        }
        if (m.action_items?.length) {
          lines.push(`  - 行动待办：${m.action_items.map(inline).join('；')}`);
        }
      }
    }
  }
  if (alerts.length) {
    lines.push('', '## ⚠️ 静默预警', '');
    for (const alert of alerts)
      lines.push(
        `- **${alert.severity === 'critical' ? '严重' : '提醒'}** · ${inline(alert.name)} 已静默 ${alert.days_since_last_change} 天（阈值 ${alert.silent_days_threshold} 天）${alert.description ? ' — ' + inline(alert.description) : ''}`,
      );
  }
  lines.push('', '## 团队贡献', '');
  if (!people.size) lines.push('本期暂无已署名的标签变更。');
  for (const [member, groups] of [...people].sort((a, b) => b[1].length - a[1].length)) {
    lines.push(`- **${inline(member)}** · ${groups.length} 个标签：${groups.join('、')}`);
  }
  return {
    title,
    window_days,
    generated_at: new Date(pulse.generated_at * 1000).toISOString(),
    markdown: lines.join('\n'),
    stats: {
      tags_covered: tags.length,
      total_changes: summary.window_changes,
      contributors: summary.active_member_count,
      silent_alerts: alerts.length,
      ...(meetingsCovered > 0 ? { meetings_covered: meetingsCovered } : {}),
    },
  };
}

function payload(provider: WebhookConfig['provider'], title: string, markdown: string) {
  switch (provider) {
    case 'feishu':
      return {
        msg_type: 'interactive',
        card: {
          header: { title: { tag: 'plain_text', content: title } },
          elements: [{ tag: 'markdown', content: markdown }],
        },
      };
    case 'teams':
      return {
        type: 'message',
        attachments: [
          {
            contentType: 'application/vnd.microsoft.card.adaptive',
            content: {
              type: 'AdaptiveCard',
              version: '1.2',
              body: [
                { type: 'TextBlock', text: title, weight: 'Bolder', wrap: true },
                { type: 'TextBlock', text: markdown, wrap: true },
              ],
            },
          },
        ],
      };
    case 'generic':
      return { title, markdown, sent_at: new Date().toISOString() };
  }
}

export async function sendDigestWebhook(
  webhook: WebhookConfig,
  title: string,
  markdown: string,
): Promise<{ ok: boolean; status?: number; message: string }> {
  if (!webhook.enabled) return { ok: false, message: 'Webhook 未启用' };
  const url = URL.parse(webhook.url);
  if (!url || !['https:', 'http:'].includes(url.protocol) || url.username || url.password)
    return { ok: false, message: 'Webhook 地址无效' };
  try {
    const body = payload(webhook.provider, title, markdown);
    if (!body) return { ok: false, message: '不支持的 Webhook 类型' };
    const response = await fetch(url.href, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(body),
      redirect: 'error',
      signal: AbortSignal.timeout(15000),
    });
    const status = response.status;
    if (!response.ok) return { ok: false, status, message: `Webhook 请求失败（HTTP ${status}）` };
    if (webhook.provider === 'feishu') {
      const result = (await response.json()) as { code?: number; StatusCode?: number };
      if ((result.code ?? result.StatusCode) !== 0)
        return { ok: false, status, message: '飞书未接受简报' };
    }
    return { ok: true, status, message: '简报已发送' };
  } catch {
    return { ok: false, message: 'Webhook 请求失败，请检查地址、网络或服务响应' };
  }
}
