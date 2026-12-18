import { useCallback, useState } from 'react';

export interface ResizableColumnDef {
  key: string;
  /** Explicit default pixel width; omit for flexible column that absorbs remaining space */
  defaultWidth?: number;
  minWidth?: number;
  maxWidth?: number;
}

const STORAGE_PREFIX = 'watchtower:table-cols:';

function readSavedWidths(storageKey: string): Record<string, number> {
  try {
    if (typeof window === 'undefined' || !window.localStorage) return {};
    const raw = window.localStorage.getItem(STORAGE_PREFIX + storageKey);
    if (!raw) return {};
    const parsed: unknown = JSON.parse(raw);
    if (!parsed || typeof parsed !== 'object') return {};
    const clean: Record<string, number> = {};
    for (const [k, v] of Object.entries(parsed as Record<string, unknown>)) {
      if (typeof v === 'number' && Number.isFinite(v) && v >= 56 && v <= 1400) {
        clean[k] = Math.round(v);
      }
    }
    return clean;
  } catch {
    return {};
  }
}

function writeSavedWidths(storageKey: string, widths: Record<string, number>) {
  try {
    if (typeof window === 'undefined' || !window.localStorage) return;
    if (!Object.keys(widths).length) {
      window.localStorage.removeItem(STORAGE_PREFIX + storageKey);
    } else {
      window.localStorage.setItem(STORAGE_PREFIX + storageKey, JSON.stringify(widths));
    }
  } catch {
    /* Ignore storage quota or private-mode errors. */
  }
}

export function useResizableColumns(storageKey: string, defs: readonly ResizableColumnDef[]) {
  const [overrides, setOverrides] = useState<Record<string, number>>(() =>
    readSavedWidths(storageKey),
  );

  const setColumnWidth = useCallback(
    (key: string, width: number) => {
      const def = defs.find((d) => d.key === key);
      const min = def?.minWidth ?? 72;
      const max = def?.maxWidth ?? 1200;
      const clamped = Math.max(min, Math.min(max, Math.round(width)));
      setOverrides((prev) => {
        if (prev[key] === clamped) return prev;
        const next = { ...prev, [key]: clamped };
        writeSavedWidths(storageKey, next);
        return next;
      });
    },
    [defs, storageKey],
  );

  const resetColumn = useCallback(
    (key: string) => {
      setOverrides((prev) => {
        if (!(key in prev)) return prev;
        const next = { ...prev };
        delete next[key];
        writeSavedWidths(storageKey, next);
        return next;
      });
    },
    [storageKey],
  );

  const resolved = defs.map((d) => ({
    key: d.key,
    width: overrides[d.key] ?? d.defaultWidth,
    minWidth: d.minWidth ?? 72,
    maxWidth: d.maxWidth ?? 1200,
  }));

  const minTableWidth = resolved.reduce((sum, c) => sum + (c.width ?? Math.max(240, c.minWidth)), 0);

  return {
    columns: resolved,
    minTableWidth,
    setColumnWidth,
    resetColumn,
  };
}
