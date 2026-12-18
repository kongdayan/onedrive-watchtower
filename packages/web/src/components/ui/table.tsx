import * as React from 'react';
import { cn } from '@/lib/utils';

export const Table = React.forwardRef<HTMLTableElement, React.HTMLAttributes<HTMLTableElement>>(
  ({ className, ...props }, ref) => (
    <table ref={ref} className={cn('w-full caption-bottom text-[13px]', className)} {...props} />
  ),
);
Table.displayName = 'Table';

export function TableColGroup({
  columns,
}: {
  columns: Array<{ key: string; width?: number; minWidth?: number }>;
}) {
  return (
    <colgroup>
      {columns.map((c) => (
        <col
          key={c.key}
          style={c.width != null ? { width: `${c.width}px` } : { minWidth: `${c.minWidth ?? 200}px` }}
        />
      ))}
    </colgroup>
  );
}

export const TableHeader = React.forwardRef<
  HTMLTableSectionElement,
  React.HTMLAttributes<HTMLTableSectionElement>
>(({ className, ...props }, ref) => (
  <thead ref={ref} className={cn('bg-muted/55 [&_tr]:border-b', className)} {...props} />
));
TableHeader.displayName = 'TableHeader';

export const TableBody = React.forwardRef<
  HTMLTableSectionElement,
  React.HTMLAttributes<HTMLTableSectionElement>
>(({ className, ...props }, ref) => (
  <tbody ref={ref} className={cn('[&_tr:last-child]:border-0', className)} {...props} />
));
TableBody.displayName = 'TableBody';

export const TableRow = React.forwardRef<
  HTMLTableRowElement,
  React.HTMLAttributes<HTMLTableRowElement>
>(({ className, ...props }, ref) => (
  <tr
    ref={ref}
    className={cn('border-b border-border/70 transition-colors hover:bg-muted/40', className)}
    {...props}
  />
));
TableRow.displayName = 'TableRow';

export interface TableHeadProps extends React.ThHTMLAttributes<HTMLTableCellElement> {
  resizable?: boolean;
  minWidth?: number;
  maxWidth?: number;
  onResizeWidth?: (width: number) => void;
  onResetWidth?: () => void;
}

export const TableHead = React.forwardRef<HTMLTableCellElement, TableHeadProps>(
  (
    {
      className,
      children,
      resizable = false,
      minWidth = 72,
      maxWidth = 1200,
      onResizeWidth,
      onResetWidth,
      ...props
    },
    ref,
  ) => {
    const localRef = React.useRef<HTMLTableCellElement | null>(null);
    const dragRef = React.useRef<{ startX: number; startW: number } | null>(null);
    const [dragging, setDragging] = React.useState(false);

    const setRefs = React.useCallback(
      (node: HTMLTableCellElement | null) => {
        localRef.current = node;
        if (typeof ref === 'function') ref(node);
        else if (ref) ref.current = node;
      },
      [ref],
    );

    return (
      <th
        ref={setRefs}
        className={cn(
          'relative h-10 select-none border-r border-border/60 px-4 text-left align-middle text-xs font-medium text-muted-foreground whitespace-nowrap first:pl-5 last:border-r-0 last:pr-5',
          className,
        )}
        {...props}
      >
        <div className="min-w-0 truncate">{children}</div>
        {resizable && onResizeWidth && (
          <div
            role="separator"
            aria-orientation="vertical"
            aria-label="拖动调整列宽"
            title="拖动调整列宽，双击恢复默认"
            onClick={(e) => e.stopPropagation()}
            onDoubleClick={(e) => {
              e.stopPropagation();
              onResetWidth?.();
            }}
            onPointerDown={(e) => {
              e.preventDefault();
              e.stopPropagation();
              const th = localRef.current;
              const startW = th ? th.getBoundingClientRect().width : minWidth;
              dragRef.current = { startX: e.clientX, startW };
              setDragging(true);
              if (e.currentTarget.setPointerCapture) {
                try {
                  e.currentTarget.setPointerCapture(e.pointerId);
                } catch {
                  /* Ignore synthetic events without active pointerId. */
                }
              }
            }}
            onPointerMove={(e) => {
              const state = dragRef.current;
              if (!state) return;
              const next = Math.max(
                minWidth,
                Math.min(maxWidth, Math.round(state.startW + (e.clientX - state.startX))),
              );
              onResizeWidth(next);
            }}
            onPointerUp={(e) => {
              if (!dragRef.current) return;
              dragRef.current = null;
              setDragging(false);
              if (e.currentTarget.releasePointerCapture) {
                try {
                  e.currentTarget.releasePointerCapture(e.pointerId);
                } catch {
                  /* Ignore release if capture already ended. */
                }
              }
            }}
            onPointerCancel={() => {
              dragRef.current = null;
              setDragging(false);
            }}
            className="group/colresizer absolute inset-y-0 -right-1.5 z-20 flex w-3 cursor-col-resize touch-none items-stretch justify-center"
          >
            <span
              className={cn(
                'my-1.5 w-[2px] rounded-full transition-colors',
                dragging
                  ? 'bg-blue-500'
                  : 'bg-transparent group-hover/colresizer:bg-blue-500/80',
              )}
            />
          </div>
        )}
      </th>
    );
  },
);
TableHead.displayName = 'TableHead';

export const TableCell = React.forwardRef<
  HTMLTableCellElement,
  React.TdHTMLAttributes<HTMLTableCellElement>
>(({ className, ...props }, ref) => (
  <td
    ref={ref}
    className={cn(
      'overflow-hidden border-r border-border/35 px-4 py-3 align-middle first:pl-5 last:border-r-0 last:pr-5',
      className,
    )}
    {...props}
  />
));
TableCell.displayName = 'TableCell';
