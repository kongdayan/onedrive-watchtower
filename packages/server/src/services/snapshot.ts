import { enabledSources, publish } from '../adapters/common.js';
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
  if (!sources.length) throw new Error('No enabled drive sources');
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
