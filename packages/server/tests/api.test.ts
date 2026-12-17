import { mkdtempSync, rmSync, writeFileSync, mkdirSync } from 'node:fs';
import { tmpdir } from 'node:os';
import path from 'node:path';
import { afterEach, beforeEach, describe, expect, it } from 'vitest';
import type {
  AppSettings,
  ChildrenResponse,
  DigestResponse,
  DocDiffResult,
  DocPreviewResult,
  ItemDetailResponse,
  PerfMetrics,
  RootsResponse,
  TagPulseResponse,
  TeamMatrixResponse,
  UpdateFilterOptionsResponse,
  UpdatesPageResponse,
  WatchItem,
} from '@watchtower/shared';
import { createApp, type WatchtowerApp } from '../src/app.js';

describe('Watchtower Fastify API integration', () => {
  let workDir = '';
  let driveDir = '';
  let server: WatchtowerApp;

  beforeEach(async () => {
    workDir = mkdtempSync(path.join(tmpdir(), 'watchtower-api-'));
    driveDir = path.join(workDir, 'mock-drive');
    mkdirSync(path.join(driveDir, 'ProjectAlpha'), { recursive: true });
    mkdirSync(path.join(driveDir, 'SilentProject'), { recursive: true });
    writeFileSync(
      path.join(driveDir, 'ProjectAlpha', 'roadmap.md'),
      '# Roadmap\n- Milestone 1: Core API ready\n',
      'utf8',
    );
    writeFileSync(
      path.join(driveDir, 'SilentProject', 'spec.md'),
      '# Frozen Spec\nNo recent edits.\n',
      'utf8',
    );

    server = await createApp({
      dataDir: path.join(workDir, 'data'),
      staticDir: null,
      enableWatcher: false,
    });

    const settingsRes = await server.app.inject({
      method: 'PUT',
      url: '/api/settings',
      payload: {
        driveSources: [
          {
            id: 'local-test',
            label: 'Mock Drive',
            adapter: 'generic-filesystem',
            mountRootPath: driveDir,
            enabled: true,
            includeRootFolders: ['ProjectAlpha', 'SilentProject'],
          },
        ],
        defaultSilentDays: 3,
        hotspotWindowHours: 48,
        hotspotMinEdits: 2,
        maxDiffFileSizeMb: 20,
        autoEvictAfterDiff: false,
      } satisfies Partial<AppSettings>,
    });
    expect(settingsRes.statusCode).toBe(200);

    const rebuildRes = await server.app.inject({
      method: 'POST',
      url: '/api/snapshot/rebuild',
    });
    expect(rebuildRes.statusCode).toBe(200);
    const rebuilt = rebuildRes.json() as { ok: boolean; total_nodes: number };
    expect(rebuilt.ok).toBe(true);
    expect(rebuilt.total_nodes).toBeGreaterThanOrEqual(4);
  });

  afterEach(async () => {
    await server.close();
    rmSync(workDir, { recursive: true, force: true });
  });

  it('serves roots, tree navigation, watchlist, live updates, analytics, diff, digest, and perf', async () => {
    const rootsRes = await server.app.inject({ method: 'GET', url: '/api/roots' });
    expect(rootsRes.statusCode).toBe(200);
    const roots = rootsRes.json() as RootsResponse;
    expect(roots.scopes.map((s) => s.display_name).sort()).toEqual([
      'ProjectAlpha',
      'SilentProject',
    ]);

    const alphaScope = roots.scopes.find((s) => s.display_name === 'ProjectAlpha');
    expect(alphaScope).toBeDefined();
    if (!alphaScope) return;

    const childrenRes = await server.app.inject({
      method: 'GET',
      url: `/api/children?parent_id=${alphaScope.root_id}&sort=name&order=asc&filter=all`,
    });
    expect(childrenRes.statusCode).toBe(200);
    const children = childrenRes.json() as ChildrenResponse;
    const roadmap = children.items.find((i) => i.name === 'roadmap.md');
    expect(roadmap).toBeDefined();
    if (!roadmap) return;

    const detailRes = await server.app.inject({
      method: 'GET',
      url: `/api/item?id=${roadmap.id}`,
    });
    expect(detailRes.statusCode).toBe(200);
    const detail = detailRes.json() as ItemDetailResponse;
    expect(detail.item.path).toBe('/ProjectAlpha/roadmap.md');

    // Watch ProjectAlpha folder with business tag
    const watchRes = await server.app.inject({
      method: 'POST',
      url: '/api/watchlist',
      payload: {
        item_id: alphaScope.root_id,
        tags: ['核心项目', 'Ontology'],
        description: '核心交付追踪目录',
        include_subfolders: true,
        silent_days: 5,
      },
    });
    expect(watchRes.statusCode).toBe(200);
    const savedWatch = watchRes.json() as { ok: true; watch: WatchItem };
    expect(savedWatch.watch.tags).toEqual(['核心项目', 'Ontology']);

    const listRes = await server.app.inject({ method: 'GET', url: '/api/watchlist' });
    expect(listRes.statusCode).toBe(200);
    expect((listRes.json() as { total: number }).total).toBe(1);

    // Push two live edits on roadmap.md (creates a 48h hotspot + watched alerts)
    const nowTs = Math.floor(Date.now() / 1000);
    const pushRes = await server.app.inject({
      method: 'POST',
      url: '/api/updates/push',
      payload: {
        source: 'watcher',
        anchor: 101,
        events: [
          {
            item_id: roadmap.id,
            parent_id: alphaScope.root_id,
            scope_key: alphaScope.scope_key,
            name: 'roadmap.md',
            actions: ['内容变更'],
            modified_by: 'Alice',
            size: 120,
            mtime: nowTs - 60,
            synced_at: nowTs - 60,
          },
          {
            item_id: roadmap.id,
            parent_id: alphaScope.root_id,
            scope_key: alphaScope.scope_key,
            name: 'roadmap.md',
            anchor: 102,
            actions: ['内容变更'],
            modified_by: 'Bob',
            size: 150,
            mtime: nowTs,
            synced_at: nowTs,
          },
        ],
      },
    });
    expect(pushRes.statusCode).toBe(200);
    const pushed = pushRes.json() as { ok: boolean; inserted: number; watched_matches: number };
    expect(pushed.inserted).toBe(2);
    expect(pushed.watched_matches).toBe(2);

    // Query infinite updates with modifier & tag filters
    const updatesRes = await server.app.inject({
      method: 'GET',
      url: '/api/updates?offset=0&limit=100&watched_only=1&modified_by=Bob&tag=%E6%A0%B8%E5%BF%83%E9%A1%B9%E7%9B%AE',
    });
    expect(updatesRes.statusCode).toBe(200);
    const updates = updatesRes.json() as UpdatesPageResponse;
    expect(updates.items.length).toBeGreaterThanOrEqual(1);
    expect(updates.items[0]?.modified_by).toBe('Bob');

    const filtersRes = await server.app.inject({ method: 'GET', url: '/api/updates/filters' });
    expect(filtersRes.statusCode).toBe(200);
    const filterOptions = filtersRes.json() as UpdateFilterOptionsResponse;
    expect(filterOptions.modifiers.some((m) => m.name === 'Bob')).toBe(true);

    // Mark all updates read
    const readRes = await server.app.inject({
      method: 'POST',
      url: '/api/updates/read',
      payload: { all: true },
    });
    expect(readRes.statusCode).toBe(200);
    expect((readRes.json() as { unread_watched: number }).unread_watched).toBe(0);

    // Tag Pulse analytics
    const pulseRes = await server.app.inject({
      method: 'GET',
      url: '/api/analytics/tag-pulse?window_days=7',
    });
    expect(pulseRes.statusCode).toBe(200);
    const pulse = pulseRes.json() as TagPulseResponse;
    expect(pulse.summary.total_tags).toBe(2);
    expect(pulse.hotspots.some((h) => h.item_id === roadmap.id && h.edit_count >= 2)).toBe(true);

    // Team Matrix analytics
    const matrixRes = await server.app.inject({
      method: 'GET',
      url: '/api/analytics/team-matrix?window_days=7',
    });
    expect(matrixRes.statusCode).toBe(200);
    const matrix = matrixRes.json() as TeamMatrixResponse;
    expect(matrix.members.map((m) => m.name).sort()).toEqual(['Alice', 'Bob']);

    // On-demand Diff (baseline snapshot + modified second run)
    const diffStatusRes = await server.app.inject({
      method: 'GET',
      url: `/api/diff/${roadmap.id}`,
    });
    expect(diffStatusRes.statusCode).toBe(200);
    expect((diffStatusRes.json() as { supported: boolean }).supported).toBe(true);

    const diff1Res = await server.app.inject({
      method: 'POST',
      url: `/api/diff/${roadmap.id}/analyze`,
    });
    expect(diff1Res.statusCode).toBe(200);
    const diff1 = diff1Res.json() as DocDiffResult;
    expect(diff1.has_previous_snapshot).toBe(false);

    writeFileSync(
      path.join(driveDir, 'ProjectAlpha', 'roadmap.md'),
      '# Roadmap\n- Milestone 1: Core API ready\n- 风险: 上线日期推迟至下周三\n',
      'utf8',
    );

    // Non-destructive preview sees latest content + live split diff without overwriting baseline
    const previewRes = await server.app.inject({
      method: 'POST',
      url: `/api/preview/${roadmap.id}`,
    });
    expect(previewRes.statusCode).toBe(200);
    const preview = previewRes.json() as DocPreviewResult;
    expect(preview.content).toContain('上线日期推迟至下周三');
    expect(preview.has_previous_snapshot).toBe(true);
    expect(preview.live_diff?.added_lines).toBeGreaterThanOrEqual(1);
    expect(preview.live_diff?.split_rows.some((r) => r.type === 'added')).toBe(true);

    const diff2Res = await server.app.inject({
      method: 'POST',
      url: `/api/diff/${roadmap.id}/analyze`,
    });
    expect(diff2Res.statusCode).toBe(200);
    const diff2 = diff2Res.json() as DocDiffResult;
    expect(diff2.has_previous_snapshot).toBe(true);
    expect(diff2.added_lines).toBeGreaterThanOrEqual(1);
    expect(diff2.split_rows?.some((r) => r.type === 'added')).toBe(true);
    expect(diff2.old_text).toContain('Milestone 1');
    expect(diff2.new_text).toContain('上线日期推迟至下周三');
    expect(diff2.summary.core_change.length).toBeGreaterThan(0);

    // Tag Digest generation
    const digestRes = await server.app.inject({
      method: 'POST',
      url: '/api/digest/generate',
      payload: { window_days: 7, tags: ['核心项目'], include_silent: true, include_diffs: true },
    });
    expect(digestRes.statusCode).toBe(200);
    const digest = digestRes.json() as DigestResponse;
    expect(digest.markdown).toContain('## 核心项目');
    expect(digest.markdown).toContain('roadmap.md');

    // Performance metrics & discovery
    const perfRes = await server.app.inject({ method: 'GET', url: '/api/perf' });
    expect(perfRes.statusCode).toBe(200);
    const perf = perfRes.json() as PerfMetrics;
    expect(perf.total_requests).toBeGreaterThan(5);
    expect(perf.indexed_nodes).toBeGreaterThanOrEqual(4);

    // Delete watch
    const delRes = await server.app.inject({
      method: 'DELETE',
      url: `/api/watchlist?item_id=${alphaScope.root_id}`,
    });
    expect(delRes.statusCode).toBe(200);
    expect((delRes.json() as { deleted: boolean }).deleted).toBe(true);
  });
});
