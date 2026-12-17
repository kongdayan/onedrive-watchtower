import type {
  DriveAdapterType,
  DriveSourceConfig,
  ScopeSummary,
  TreeItem,
} from '@watchtower/shared';
import type { PushEvent } from '../services/tree-sync.js';

export interface PollOptions {
  metaDbPath?: string;
}
export interface SnapshotResult {
  total_nodes: number;
  scopes: ScopeSummary[];
}
export interface DriveAdapter {
  readonly type: DriveAdapterType;
  buildSnapshot(source: DriveSourceConfig, metaDbPath: string): Promise<SnapshotResult>;
  pollChanges(
    source: DriveSourceConfig,
    cursor: number | null,
    options?: PollOptions,
  ): Promise<{ maxAnchor: number; events: PushEvent[] }>;
  getLatestCursor(source: DriveSourceConfig): Promise<number>;
  testSource(
    source: DriveSourceConfig,
  ): Promise<{ ok: boolean; message: string; itemCountEstimate?: number }>;
}
export interface Scan {
  items: TreeItem[];
  urls?: Map<number, string>;
  cursor: number;
}
