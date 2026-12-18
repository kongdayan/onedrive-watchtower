import { enabledSources, publish, publishSingleSource } from '../adapters/common.js';
import { getAdapter } from '../adapters/index.js';
import { withStateDb } from '../db/database.js';
import { loadSettings } from './settings.js';
import type { SseHub } from './sse-hub.js';

export async function rebuildSnapshotFromSettings(
  stateDbPath: string,
  metaDbPath: string,
  hub: SseHub,
) {
  const start = performance.now();
  const sources = enabledSources(withStateDb(stateDbPath, loadSettings, true).driveSources);
  if (!sources.length) throw new Error('没有已启用的云盘数据源，请先启用至少一个数据源');
  const scans = [];
  for (const source of sources) {
    const adapter = getAdapter(source.adapter);
    scans.push({ source, scan: await adapter.scan(source) });
  }
  const snapshot = publish(metaDbPath, scans);
  const duration_ms = Math.round(performance.now() - start);
  hub.recordSnapshot(duration_ms, snapshot.total_nodes);
  const result = { ok: true, duration_ms, ...snapshot };
  hub.broadcast('snapshot_rebuilt', result);
  return result;
}

export async function rebuildSingleSourceSnapshot(
  stateDbPath: string,
  metaDbPath: string,
  hub: SseHub,
  sourceId: string,
) {
  const start = performance.now();
  const settings = withStateDb(stateDbPath, loadSettings, true);
  const activeSources = enabledSources(settings.driveSources);
  const source = activeSources.find((s) => s.id === sourceId);
  if (!source) {
    const exists = settings.driveSources.find((s) => s.id === sourceId);
    throw new Error(
      exists ? `请先启用数据源「${exists.label}」后再单独同步` : `未找到数据源：${sourceId}`,
    );
  }
  const adapter = getAdapter(source.adapter);
  const scan = await adapter.scan(source);
  const snapshot = publishSingleSource(metaDbPath, source, scan);
  const duration_ms = Math.round(performance.now() - start);
  hub.recordSnapshot(duration_ms, snapshot.total_nodes);
  const result = {
    ok: true,
    source_id: source.id,
    duration_ms,
    ...snapshot,
  };
  hub.broadcast('snapshot_rebuilt', {
    total_nodes: snapshot.total_nodes,
    duration_ms,
    scopes: snapshot.scopes,
  });
  return result;
}
