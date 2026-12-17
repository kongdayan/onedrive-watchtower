export type PrimaryAction = '删除' | '移动' | '重命名' | '新建' | '内容变更' | '云端同步';

export const PRIMARY_ACTION_ORDER: readonly PrimaryAction[] = [
  '内容变更',
  '新建',
  '移动',
  '重命名',
  '删除',
  '云端同步',
];

export function getPrimaryAction(actions: readonly string[]): PrimaryAction {
  const joined = actions.join(' ').toLowerCase();
  if (/删除|delete|removed/.test(joined)) return '删除';
  if (/移动|move/.test(joined)) return '移动';
  if (/重命名|rename/.test(joined)) return '重命名';
  if (/新建|创建|create|add/.test(joined)) return '新建';
  if (/内容|修改|编辑|edit|change|modify|modified|update/.test(joined)) return '内容变更';
  return '云端同步';
}
