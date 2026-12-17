import type { DriveAdapterType } from '@watchtower/shared';
import { GenericFilesystemAdapter } from './filesystem-generic.js';
import { MacosOneDriveDbfsAdapter } from './macos-onedrive-dbfs.js';
import { SyncEngineOnlyAdapter } from './sync-engine-only.js';

export function getAdapter(type: DriveAdapterType) {
  switch (type) {
    case 'generic-filesystem':
      return new GenericFilesystemAdapter();
    case 'macos-onedrive-dbfs':
      return new MacosOneDriveDbfsAdapter();
    case 'sync-engine-only':
      return new SyncEngineOnlyAdapter();
    default:
      throw new Error('Unknown adapter');
  }
}
export { discoverLocalDriveSources } from './discovery.js';
export type { DriveAdapter } from './types.js';
