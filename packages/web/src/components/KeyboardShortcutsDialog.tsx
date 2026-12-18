import { Keyboard } from 'lucide-react';
import {
  Dialog,
  DialogContent,
  DialogDescription,
  DialogHeader,
  DialogTitle,
} from '@/components/ui/dialog';

const GROUPS: Array<{
  title: string;
  items: Array<{ keys: string[]; label: string }>;
}> = [
  {
    title: '全局快速操作',
    items: [
      { keys: ['⌘', 'K'], label: '打开全局搜索（云盘文件、Teams 会议与页面跳转）' },
      { keys: ['/'], label: '快速聚焦全局搜索' },
      { keys: ['['], label: '展开 / 收起左侧导航栏' },
      { keys: ['?'], label: '打开或关闭快捷键指南' },
      { keys: ['Esc'], label: '关闭当前弹窗或返回' },
    ],
  },
  {
    title: '页面直达（先按 G，再按目标键）',
    items: [
      { keys: ['G', 'P'], label: '前往 业务脉搏' },
      { keys: ['G', 'M'], label: '前往 团队热力矩阵' },
      { keys: ['G', 'U'], label: '前往 实时更新流' },
      { keys: ['G', 'D'], label: '前往 周报 / 简报' },
      { keys: ['G', 'F'], label: '前往 OneDrive 云盘' },
      { keys: ['G', 'T'], label: '前往 Teams 会议' },
      { keys: ['G', 'W'], label: '前往 已关注列表' },
      { keys: ['G', 'S'], label: '前往 数据源与配置' },
    ],
  },
  {
    title: '当前页面快捷操控',
    items: [
      { keys: ['U'], label: '在「已关注列表」中一键跳转至「实时更新流」（保留当前 Tag 筛选）' },
      { keys: ['↑', '↓', '←', '→'], label: '在「OneDrive 云盘」多级分栏中切换目录与文件' },
      { keys: ['↑', '↓', '↵'], label: '在全局搜索浮窗中上下移动并打开选中项' },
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
  return (
    <Dialog open={open} onOpenChange={onOpenChange}>
      <DialogContent className="max-h-[85vh] w-[92vw] max-w-xl overflow-y-auto">
        <DialogHeader>
          <DialogTitle className="flex items-center gap-2">
            <Keyboard className="size-4 text-blue-500" />
            键盘快捷键指南
          </DialogTitle>
          <DialogDescription>
            全站支持纯键盘导航与无障碍操控，输入框聚焦时自动让行不冲突。
          </DialogDescription>
        </DialogHeader>
        <div className="space-y-5 pt-1">
          {GROUPS.map((group) => (
            <section key={group.title} className="space-y-2">
              <h3 className="text-xs font-semibold text-muted-foreground">{group.title}</h3>
              <div className="divide-y rounded-lg border bg-card">
                {group.items.map((item) => (
                  <div
                    key={item.label}
                    className="flex items-center justify-between gap-4 px-3.5 py-2.5 text-xs"
                  >
                    <span className="text-foreground">{item.label}</span>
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
