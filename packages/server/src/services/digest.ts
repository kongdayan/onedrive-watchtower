import type { DatabaseSync } from 'node:sqlite';
import type { AppSettings, DigestRequest, DigestResponse, WebhookConfig } from '@watchtower/shared';
import { computeTagPulse } from './analytics.js';
import { getCachedDiffResult } from './diff-engine.js';

function inline(value: string) {
  return value
    .replace(/\s+/g, ' ')
    .trim()
    .replace(/([\\*_[\]<>~`|])/g, '\\$1');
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
    perf: {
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
    },
  });
  const { summary, tags, window_days } = pulse;
  const alerts = req.include_silent === false ? [] : pulse.silent_alerts;
  const title = `Watchtower · 近 ${window_days} 天项目简报`;
  const lines = [
    `# ${title}`,
    '',
    `**${tags.length} 个标签** · ${summary.window_changes} 次变更 · ${summary.active_member_count} 位贡献者` +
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
