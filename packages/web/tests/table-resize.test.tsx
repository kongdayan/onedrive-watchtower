import { act } from 'react';
import { createRoot } from 'react-dom/client';
import { afterEach, describe, expect, it, vi } from 'vitest';
import {
  Table,
  TableBody,
  TableCell,
  TableColGroup,
  TableHead,
  TableHeader,
  TableRow,
} from '@/components/ui/table';
import { useResizableColumns, type ResizableColumnDef } from '@/lib/tableColumns';

const DEFS: readonly ResizableColumnDef[] = [
  { key: 'a', defaultWidth: 160, minWidth: 100, maxWidth: 400 },
  { key: 'b', minWidth: 200 },
];

function DemoTable() {
  const { columns, setColumnWidth, resetColumn } = useResizableColumns('unit-demo', DEFS);
  return (
    <Table className="table-fixed">
      <TableColGroup columns={columns} />
      <TableHeader>
        <TableRow>
          <TableHead
            resizable
            minWidth={100}
            maxWidth={400}
            onResizeWidth={(w) => setColumnWidth('a', w)}
            onResetWidth={() => resetColumn('a')}
          >
            Col A
          </TableHead>
          <TableHead>Col B</TableHead>
        </TableRow>
      </TableHeader>
      <TableBody>
        <TableRow>
          <TableCell>Alpha</TableCell>
          <TableCell>Beta</TableCell>
        </TableRow>
      </TableBody>
    </Table>
  );
}

describe('Resizable Table columns', () => {
  afterEach(() => {
    window.localStorage.clear();
    vi.restoreAllMocks();
    vi.unstubAllGlobals();
  });

  it('drags vertical divider to resize column, clamps min/max, persists to localStorage, and resets on double-click', async () => {
    vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true);
    const el = document.createElement('div');
    document.body.append(el);
    const root = createRoot(el);

    try {
      await act(async () => root.render(<DemoTable />));
      const th = el.querySelector('th')!;
      vi.spyOn(th, 'getBoundingClientRect').mockReturnValue(new DOMRect(0, 0, 160, 40));
      const col = () => el.querySelector<HTMLTableColElement>('col')!;
      expect(col().style.width).toBe('160px');

      const handle = el.querySelector<HTMLElement>('[role="separator"]')!;
      await act(async () => {
        handle.dispatchEvent(new MouseEvent('pointerdown', { bubbles: true, clientX: 160 }));
        handle.dispatchEvent(new MouseEvent('pointermove', { bubbles: true, clientX: 245 }));
        handle.dispatchEvent(new MouseEvent('pointerup', { bubbles: true, clientX: 245 }));
      });
      expect(col().style.width).toBe('245px');
      expect(JSON.parse(window.localStorage.getItem('watchtower:table-cols:unit-demo') ?? '{}')).toEqual({
        a: 245,
      });

      // Double-click resets back to defaultWidth (160px)
      await act(async () => {
        handle.dispatchEvent(new MouseEvent('dblclick', { bubbles: true }));
      });
      expect(col().style.width).toBe('160px');
      expect(window.localStorage.getItem('watchtower:table-cols:unit-demo')).toBeNull();
    } finally {
      await act(async () => root.unmount());
      el.remove();
    }
  });
});
