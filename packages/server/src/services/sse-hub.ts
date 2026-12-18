import type { ServerResponse } from 'node:http';
import type {
  PerfMetrics,
  ScopeSummary,
  SharePointAuthStatus,
  SseEventEnrichedPayload,
  SseUpdatePayload,
  WatcherStatus,
} from '@watchtower/shared';
import { now } from '../db/database.js';

export function offlineStatus(): WatcherStatus {
  return {
    connected: false,
    online: false,
    last_heartbeat: 0,
    anchor: null,
    pid: null,
    mode: null,
    sse_clients: 0,
    active_adapters: [],
  };
}
interface Events {
  watcher_status: WatcherStatus;
  update: SseUpdatePayload;
  event_enriched: SseEventEnrichedPayload;
  watchlist_changed: { watch_count?: number; item_id?: number; changed_at?: number };
  unread_changed: { unread_watched: number };
  snapshot_rebuilt: { total_nodes: number; duration_ms: number; scopes: ScopeSummary[] };
  teams_updated: { total: number; last_scanned_at: number | null };
  sharepoint_auth_changed: SharePointAuthStatus;
}
export class SseHub {
  private clients = new Set<ServerResponse>();
  private status = offlineStatus();
  private samples: number[] = [];
  private requests = 0;
  private snapshotMs: number | null = null;
  private nodes = 0;

  addClient(res: ServerResponse) {
    if (!res.headersSent)
      res.writeHead(200, {
        'Content-Type': 'text/event-stream',
        'Cache-Control': 'no-cache, no-transform',
        'X-Accel-Buffering': 'no',
      });
    this.clients.add(res);
    const remove = () => this.removeClient(res);
    res.once('close', remove);
    res.once('error', remove);
    this.send(
      res,
      'event: watcher_status\ndata: ' + JSON.stringify(this.getWatcherStatus()) + '\n\n',
    );
    return remove;
  }
  removeClient(res: ServerResponse) {
    this.clients.delete(res);
  }
  private send(res: ServerResponse, message: string) {
    try {
      if (!res.destroyed && !res.writableEnded && res.writableLength < 1024 * 1024) {
        res.write(message);
        return;
      }
      this.removeClient(res);
      res.end();
    } catch {
      this.removeClient(res);
    }
  }
  broadcast<K extends keyof Events>(event: K, data: Events[K]) {
    const message = 'event: ' + event + '\ndata: ' + JSON.stringify(data) + '\n\n';
    for (const res of this.clients) this.send(res, message);
  }
  getWatcherStatus(): WatcherStatus {
    return { ...this.status, sse_clients: this.clients.size };
  }
  updateWatcherStatus(patch: Partial<WatcherStatus>) {
    this.status = { ...this.status, ...patch };
    this.broadcast('watcher_status', this.getWatcherStatus());
  }
  heartbeat(patch: Partial<WatcherStatus> = {}) {
    this.updateWatcherStatus({ connected: true, online: true, last_heartbeat: now(), ...patch });
  }
  recordQuery(ms: number) {
    if (Number.isFinite(ms) && ms >= 0) this.samples[this.requests++ % 500] = ms;
  }
  recordRequest(ms: number) {
    this.recordQuery(ms);
  }
  recordSnapshot(ms: number, nodes: number) {
    this.snapshotMs = ms;
    this.nodes = nodes;
  }
  setIndexedNodes(nodes: number) {
    this.nodes = nodes;
  }
  getPerfMetrics(indexedNodes = this.nodes): PerfMetrics {
    const sorted = [...this.samples].sort((a, b) => a - b);
    const percentile = (p: number) => sorted[Math.ceil(sorted.length * p) - 1] ?? 0;
    const memory = process.memoryUsage();
    return {
      uptime_sec: Math.floor(process.uptime()),
      rss_mb: memory.rss / 1048576,
      heap_used_mb: memory.heapUsed / 1048576,
      total_requests: this.requests,
      query_p50_ms: percentile(0.5),
      query_p95_ms: percentile(0.95),
      avg_query_ms: sorted.reduce((a, b) => a + b, 0) / (sorted.length || 1),
      last_snapshot_ms: this.snapshotMs,
      indexed_nodes: indexedNodes,
      sse_clients: this.clients.size,
    };
  }
}
