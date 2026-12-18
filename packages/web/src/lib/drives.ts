import type { ScopeSummary } from '@watchtower/shared';

export interface DriveGroup {
  source_id: string;
  label: string;
  hasExplicitSource: boolean;
  scopes: ScopeSummary[];
  total_files: number;
  total_folders: number;
  total_size: number;
  cloud_only_files: number;
}

export function groupScopesByDrive(scopes: ScopeSummary[]): DriveGroup[] {
  const map = new Map<string, DriveGroup>();
  for (const s of scopes) {
    const hasExplicitSource = Boolean(s.source_id);
    const source_id = s.source_id || 'default';
    const label = s.source_label || (s.source_id ? s.source_id : s.display_name || 'OneDrive 云盘');
    let group = map.get(source_id);
    if (!group) {
      group = {
        source_id,
        label,
        hasExplicitSource,
        scopes: [],
        total_files: 0,
        total_folders: 0,
        total_size: 0,
        cloud_only_files: 0,
      };
      map.set(source_id, group);
    }
    group.scopes.push(s);
    group.total_files += s.total_files ?? 0;
    group.total_folders += s.total_folders ?? 0;
    group.total_size += s.total_size ?? 0;
    group.cloud_only_files += s.cloud_only_files ?? 0;
  }
  return [...map.values()];
}
