import { Keyboard } from 'lucide-react';
import {
  Dialog,
  DialogContent,
  DialogDescription,
  DialogHeader,
  DialogTitle,
} from '@/components/ui/dialog';
import { useI18n } from '@/lib/i18n';

const GROUPS: Array<{
  titleZh: string;
  titleEn: string;
  items: Array<{ keys: string[]; zh: string; en: string }>;
}> = [
  {
    titleZh: '全局快速操作',
    titleEn: 'Global Actions',
    items: [
      { keys: ['⌘', 'K'], zh: '打开全局搜索（云盘文件、Teams 会议与页面跳转）', en: 'Open global search (files, Teams meetings & views)' },
      { keys: ['/'], zh: '快速聚焦全局搜索', en: 'Focus global search' },
      { keys: ['['], zh: '展开 / 收起左侧导航栏', en: 'Collapse / expand sidebar' },
      { keys: ['?'], zh: '打开或关闭快捷键指南', en: 'Toggle keyboard shortcuts guide' },
      { keys: ['Esc'], zh: '关闭当前弹窗或返回', en: 'Close active dialog' },
    ],
  },
  {
    titleZh: '页面直达（先按 G，再按目标键）',
    titleEn: 'Navigation Chords (Press G, then key)',
    items: [
      { keys: ['G', 'P'], zh: '前往 业务脉搏', en: 'Go to Tag Pulse' },
      { keys: ['G', 'M'], zh: '前往 团队热力矩阵', en: 'Go to Team Matrix' },
      { keys: ['G', 'U'], zh: '前往 实时更新流', en: 'Go to Live Feed' },
      { keys: ['G', 'D'], zh: '前往 周报 / 简报', en: 'Go to Digest' },
      { keys: ['G', 'F'], zh: '前往 OneDrive 云盘', en: 'Go to Drive Explorer' },
      { keys: ['G', 'T'], zh: '前往 Teams 会议', en: 'Go to Teams Meetings' },
      { keys: ['G', 'W'], zh: '前往 已关注列表', en: 'Go to Watchlist' },
      { keys: ['G', 'S'], zh: '前往 数据源与配置', en: 'Go to Settings' },
    ],
  },
  {
    titleZh: '当前页面快捷操控',
    titleEn: 'Context Shortcuts',
    items: [
      { keys: ['U'], zh: '在「已关注列表」中一键跳转至「实时更新流」（保留当前 Tag 筛选）', en: 'Jump from Watchlist to Live Feed (preserving active Tag filter)' },
      { keys: ['↑', '↓', '←', '→'], zh: '在「OneDrive 云盘」多级分栏中切换目录与文件', en: 'Navigate columns & items in Drive Explorer' },
      { keys: ['↑', '↓', '↵'], zh: '在全局搜索浮窗中上下移动并打开选中项', en: 'Move & open results in Global Search' },
    ],
  },
];

export function KeyboardShortcutsDialog({
  open,
  onOpenChange,
}: {
  open: boolean;
  onOpenChange: (open: boolean) => void;
}) {
  const { isEn, t } = useI18n();
  return (
    <Dialog open={open} onOpenChange={onOpenChange}>
      <DialogContent className="max-h-[85vh] w-[92vw] max-w-xl overflow-y-auto">
        <DialogHeader>
          <DialogTitle className="flex items-center gap-2">
            <Keyboard className="size-4 text-blue-500" />
            {t('键盘快捷键指南', 'Keyboard Shortcuts')}
          </DialogTitle>
          <DialogDescription>
            {t(
              '全站支持纯键盘导航与无障碍操控，输入框聚焦时自动让行不冲突。',
              'Full keyboard navigation across all views; shortcuts automatically pause while typing in inputs.',
            )}
          </DialogDescription>
        </DialogHeader>
        <div className="space-y-5 pt-1">
          {GROUPS.map((group) => (
            <section key={group.titleEn} className="space-y-2">
              <h3 className="text-xs font-semibold text-muted-foreground">
                {isEn ? group.titleEn : group.titleZh}
              </h3>
              <div className="divide-y rounded-lg border bg-card">
                {group.items.map((item) => (
                  <div
                    key={item.en}
                    className="flex items-center justify-between gap-4 px-3.5 py-2.5 text-xs"
                  >
                    <span className="text-foreground">{isEn ? item.en : item.zh}</span>
                    <span className="flex shrink-0 items-center gap-1">
                      {item.keys.map((k, idx) => (
                        <kbd
                          key={`${k}-${idx}`}
                          className="inline-flex min-w-6 items-center justify-center rounded border bg-muted px-1.5 py-0.5 font-mono text-[11px] font-medium text-foreground shadow-2xs"
                        >
                          {k}
                        </kbd>
                      ))}
                    </span>
                  </div>
                ))}
              </div>
            </section>
          ))}
        </div>
      </DialogContent>
    </Dialog>
  );
}
