import { diffArrays } from 'diff';
import type {
  PreviewSheet,
  SheetCellChange,
  SheetDiff,
  SheetDiffCell,
  SheetDiffRow,
} from '@watchtower/shared';

export interface ParsedSheetRow {
  rowNum: number;
  cells: string[];
}

export interface ParsedSheet extends PreviewSheet {
  allRows: ParsedSheetRow[];
}

export function colLetter(index: number): string {
  let n = index + 1;
  let out = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out;
}

function rowFingerprint(cells: string[]): string {
  let end = cells.length;
  while (end > 0 && !(cells[end - 1] ?? '').trim()) end--;
  return cells.slice(0, end).join('\u001f');
}

function firstNonEmpty(cells: string[]): string {
  for (const c of cells) {
    const trimmed = c.trim();
    if (trimmed) return trimmed.slice(0, 48);
  }
  return '';
}

function padCells(cells: string[], colCount: number): string[] {
  return Array.from({ length: colCount }, (_, i) => cells[i] ?? '');
}

/**
 * Reconstruct ParsedSheet[] from cached tab-separated extracted text (`--- Sheet: Name ---`)
 * so local-snapshot diffs (which only store text_content) also support grid diffs.
 */
export function parseSheetsFromText(text: string): ParsedSheet[] {
  const sections = text.split(/^--- (?:Sheet:\s*(.+?)|Sheet (\d+)) ---$/m);
  if (sections.length <= 1) return [];
  const sheets: ParsedSheet[] = [];
  for (let i = 1; i < sections.length; i += 3) {
    const name = (sections[i] ?? '').trim() || `Sheet ${sections[i + 1] ?? sheets.length + 1}`;
    const body = (sections[i + 2] ?? '').replace(/^\n/, '').replace(/\n$/, '');
    const lines = body ? body.split('\n') : [];
    const allRows: ParsedSheetRow[] = lines.map((line, idx) => ({
      rowNum: idx + 1,
      cells: line.split('\t'),
    }));
    const colCount = Math.min(
      50,
      allRows.reduce((m, r) => Math.max(m, r.cells.length), 0),
    );
    const first = allRows[0]?.cells ?? [];
    const headers = first.some((c) => c.trim())
      ? padCells(first, colCount)
      : Array.from({ length: colCount }, (_, idx) => colLetter(idx));
    sheets.push({
      name,
      headers,
      rows: allRows.slice(1).map((r) => padCells(r.cells, colCount)),
      allRows,
      total_rows: allRows.length,
      truncated: false,
    });
  }
  return sheets;
}

function rowSimilarity(a: ParsedSheetRow, b: ParsedSheetRow, colCount: number): number {
  let score = 0;
  for (let c = 0; c < colCount; c++) {
    const va = (a.cells[c] ?? '').trim();
    const vb = (b.cells[c] ?? '').trim();
    if (va && va === vb) {
      score += c === 0 ? 3 : 1;
    }
  }
  return score;
}

type RowPair =
  | { kind: 'modified'; oRow: ParsedSheetRow; nRow: ParsedSheetRow }
  | { kind: 'removed'; oRow: ParsedSheetRow }
  | { kind: 'added'; nRow: ParsedSheetRow };

/**
 * Order-preserving maximum-similarity alignment for adjacent removed/added Excel row blocks.
 * Prevents inserted rows from misaligning against modified rows below them.
 */
function alignChangedRowBlock(
  remSlice: ParsedSheetRow[],
  addSlice: ParsedSheetRow[],
  colCount: number,
): RowPair[] {
  const m = remSlice.length;
  const n = addSlice.length;
  if (m * n > 4000) {
    const out: RowPair[] = [];
    const paired = Math.max(m, n);
    for (let k = 0; k < paired; k++) {
      const oRow = remSlice[k];
      const nRow = addSlice[k];
      if (oRow && nRow) out.push({ kind: 'modified', oRow, nRow });
      else if (oRow) out.push({ kind: 'removed', oRow });
      else if (nRow) out.push({ kind: 'added', nRow });
    }
    return out;
  }

  const cols = n + 1;
  const dp = new Int32Array((m + 1) * cols);
  const choice = new Uint8Array((m + 1) * cols); // 1=pair, 2=remove, 3=add
  for (let i = m - 1; i >= 0; i--) {
    for (let j = n - 1; j >= 0; j--) {
      const oRow = remSlice[i];
      const nRow = addSlice[j];
      const sim = oRow && nRow ? rowSimilarity(oRow, nRow, colCount) : 0;
      const skipRem = dp[(i + 1) * cols + j] ?? 0;
      const skipAdd = dp[i * cols + (j + 1)] ?? 0;
      let best = skipRem;
      let pick = 2;
      if (skipAdd > best) {
        best = skipAdd;
        pick = 3;
      }
      if (sim > 0) {
        const pairScore = sim * 100 + 1 + (dp[(i + 1) * cols + (j + 1)] ?? 0);
        if (pairScore >= best) {
          best = pairScore;
          pick = 1;
        }
      }
      dp[i * cols + j] = best;
      choice[i * cols + j] = pick;
    }
  }

  const out: RowPair[] = [];
  let i = 0;
  let j = 0;
  while (i < m && j < n) {
    const c = choice[i * cols + j];
    if (c === 1) {
      const oRow = remSlice[i++];
      const nRow = addSlice[j++];
      if (oRow && nRow) out.push({ kind: 'modified', oRow, nRow });
    } else if (c === 2) {
      const oRow = remSlice[i++];
      if (oRow) out.push({ kind: 'removed', oRow });
    } else {
      const nRow = addSlice[j++];
      if (nRow) out.push({ kind: 'added', nRow });
    }
  }
  while (i < m) {
    const oRow = remSlice[i++];
    if (oRow) out.push({ kind: 'removed', oRow });
  }
  while (j < n) {
    const nRow = addSlice[j++];
    if (nRow) out.push({ kind: 'added', nRow });
  }
  return out;
}

function diffSingleSheet(
  name: string,
  oldSheet: ParsedSheet | undefined,
  newSheet: ParsedSheet | undefined,
  { context = 2, maxRows = 500, maxChanges = 300 } = {},
): SheetDiff {
  const oldRows = oldSheet?.allRows ?? [];
  const newRows = newSheet?.allRows ?? [];
  const colCount = Math.min(
    50,
    Math.max(
      oldSheet?.headers.length ?? 0,
      newSheet?.headers.length ?? 0,
      oldRows.reduce((m, r) => Math.max(m, r.cells.length), 0),
      newRows.reduce((m, r) => Math.max(m, r.cells.length), 0),
    ),
  );
  const rawHeaders = newSheet?.headers.length
    ? newSheet.headers
    : oldSheet?.headers.length
      ? oldSheet.headers
      : Array.from({ length: colCount }, (_, i) => colLetter(i));
  const headers = Array.from({ length: colCount }, (_, i) => rawHeaders[i]?.trim() || colLetter(i));

  const oldKeys = oldRows.map((r) => rowFingerprint(r.cells));
  const newKeys = newRows.map((r) => rowFingerprint(r.cells));
  const changes = diffArrays(oldKeys, newKeys, { timeout: 750 }) ?? [
    { value: oldKeys, removed: true, added: false, count: oldKeys.length },
    { value: newKeys, removed: false, added: true, count: newKeys.length },
  ];

  const fullRows: SheetDiffRow[] = [];
  const cellChanges: SheetCellChange[] = [];
  let addedRows = 0;
  let removedRows = 0;
  let modifiedRows = 0;
  let oldIdx = 0;
  let newIdx = 0;

  for (let i = 0; i < changes.length; i++) {
    const part = changes[i];
    if (!part) continue;
    const len = part.value.length;
    const next = changes[i + 1];

    if (part.removed && next?.added) {
      const remSlice = oldRows.slice(oldIdx, oldIdx + len);
      const addSlice = newRows.slice(newIdx, newIdx + next.value.length);
      oldIdx += len;
      newIdx += next.value.length;
      const aligned = alignChangedRowBlock(remSlice, addSlice, colCount);
      for (const item of aligned) {
        if (item.kind === 'modified') {
          const { oRow, nRow } = item;
          modifiedRows++;
          const cells: SheetDiffCell[] = [];
          const rowLabel = firstNonEmpty(nRow.cells) || firstNonEmpty(oRow.cells);
          for (let c = 0; c < colCount; c++) {
            const ov = oRow.cells[c] ?? '';
            const nv = nRow.cells[c] ?? '';
            const changed = ov !== nv;
            cells.push({ col: c, old_value: ov, new_value: nv, changed });
            if (changed && cellChanges.length < maxChanges) {
              cellChanges.push({
                row: nRow.rowNum,
                col: c,
                cell_ref: `${colLetter(c)}${nRow.rowNum}`,
                col_header: headers[c] ?? colLetter(c),
                row_label: rowLabel,
                old_value: ov,
                new_value: nv,
              });
            }
          }
          fullRows.push({
            type: 'modified',
            old_row: oRow.rowNum,
            new_row: nRow.rowNum,
            cells,
          });
        } else if (item.kind === 'removed') {
          const { oRow } = item;
          removedRows++;
          const cells: SheetDiffCell[] = Array.from({ length: colCount }, (_, c) => {
            const ov = oRow.cells[c] ?? '';
            return { col: c, old_value: ov, new_value: '', changed: ov.length > 0 };
          });
          const rowLabel = firstNonEmpty(oRow.cells);
          if (rowLabel && cellChanges.length < maxChanges) {
            cellChanges.push({
              row: oRow.rowNum,
              col: 0,
              cell_ref: `行 ${oRow.rowNum}`,
              col_header: '整行删除',
              row_label: rowLabel,
              old_value: oRow.cells.filter(Boolean).join(' | ').slice(0, 140),
              new_value: '',
            });
          }
          fullRows.push({
            type: 'removed',
            old_row: oRow.rowNum,
            new_row: null,
            cells,
          });
        } else {
          const { nRow } = item;
          addedRows++;
          const cells: SheetDiffCell[] = Array.from({ length: colCount }, (_, c) => {
            const nv = nRow.cells[c] ?? '';
            return { col: c, old_value: '', new_value: nv, changed: nv.length > 0 };
          });
          const rowLabel = firstNonEmpty(nRow.cells);
          if (rowLabel && cellChanges.length < maxChanges) {
            cellChanges.push({
              row: nRow.rowNum,
              col: 0,
              cell_ref: `行 ${nRow.rowNum}`,
              col_header: '整行新增',
              row_label: rowLabel,
              old_value: '',
              new_value: nRow.cells.filter(Boolean).join(' | ').slice(0, 140),
            });
          }
          fullRows.push({
            type: 'added',
            old_row: null,
            new_row: nRow.rowNum,
            cells,
          });
        }
      }
      i++;
      continue;
    }

    if (part.removed) {
      for (const oRow of oldRows.slice(oldIdx, oldIdx + len)) {
        removedRows++;
        const cells: SheetDiffCell[] = Array.from({ length: colCount }, (_, c) => {
          const ov = oRow.cells[c] ?? '';
          return { col: c, old_value: ov, new_value: '', changed: ov.length > 0 };
        });
        const rowLabel = firstNonEmpty(oRow.cells);
        if (rowLabel && cellChanges.length < maxChanges) {
          cellChanges.push({
            row: oRow.rowNum,
            col: 0,
            cell_ref: `行 ${oRow.rowNum}`,
            col_header: '整行删除',
            row_label: rowLabel,
            old_value: oRow.cells.filter(Boolean).join(' | ').slice(0, 140),
            new_value: '',
          });
        }
        fullRows.push({ type: 'removed', old_row: oRow.rowNum, new_row: null, cells });
      }
      oldIdx += len;
    } else if (part.added) {
      for (const nRow of newRows.slice(newIdx, newIdx + len)) {
        addedRows++;
        const cells: SheetDiffCell[] = Array.from({ length: colCount }, (_, c) => {
          const nv = nRow.cells[c] ?? '';
          return { col: c, old_value: '', new_value: nv, changed: nv.length > 0 };
        });
        const rowLabel = firstNonEmpty(nRow.cells);
        if (rowLabel && cellChanges.length < maxChanges) {
          cellChanges.push({
            row: nRow.rowNum,
            col: 0,
            cell_ref: `行 ${nRow.rowNum}`,
            col_header: '整行新增',
            row_label: rowLabel,
            old_value: '',
            new_value: nRow.cells.filter(Boolean).join(' | ').slice(0, 140),
          });
        }
        fullRows.push({ type: 'added', old_row: null, new_row: nRow.rowNum, cells });
      }
      newIdx += len;
    } else {
      for (let k = 0; k < len; k++) {
        const oRow = oldRows[oldIdx + k];
        const nRow = newRows[newIdx + k];
        if (!oRow || !nRow) continue;
        fullRows.push({
          type: 'context',
          old_row: oRow.rowNum,
          new_row: nRow.rowNum,
          cells: Array.from({ length: colCount }, (_, c) => {
            const val = nRow.cells[c] ?? '';
            return { col: c, old_value: val, new_value: val, changed: false };
          }),
        });
      }
      oldIdx += len;
      newIdx += len;
    }
  }

  const changedCount = cellChanges.length;
  const status: SheetDiff['status'] = !oldSheet
    ? 'added'
    : !newSheet
      ? 'removed'
      : addedRows || removedRows || modifiedRows
        ? 'modified'
        : 'unchanged';

  // Keep context rows around changes (+ always preserve row 1 if it's the sheet header) so the table is super readable.
  let rows: SheetDiffRow[];
  if (status === 'unchanged') {
    rows = fullRows.slice(0, 60);
    if (fullRows.length > 60) {
      rows.push({
        type: 'hunk',
        old_row: null,
        new_row: null,
        cells: [],
        hunk_label: `… 其余 ${fullRows.length - 60} 行均无变化 …`,
      });
    }
  } else {
    const keep = new Uint8Array(fullRows.length);
    if (fullRows[0]) keep[0] = 1;
    fullRows.forEach((r, idx) => {
      if (r.type !== 'context') {
        const from = Math.max(0, idx - context);
        const to = Math.min(fullRows.length - 1, idx + context);
        for (let j = from; j <= to; j++) keep[j] = 1;
      }
    });
    rows = [];
    let hidden = 0;
    for (let idx = 0; idx < fullRows.length; idx++) {
      if (keep[idx]) {
        if (hidden > 0 && rows.length < maxRows) {
          rows.push({
            type: 'hunk',
            old_row: null,
            new_row: null,
            cells: [],
            hunk_label: `… 省略 ${hidden} 行未变更 …`,
          });
          hidden = 0;
        }
        const row = fullRows[idx];
        if (row && rows.length < maxRows) rows.push(row);
      } else {
        hidden++;
      }
    }
    if (hidden > 0 && rows.length < maxRows) {
      rows.push({
        type: 'hunk',
        old_row: null,
        new_row: null,
        cells: [],
        hunk_label: `… 省略 ${hidden} 行未变更 …`,
      });
    }
  }

  return {
    name,
    status,
    col_count: colCount,
    headers,
    changed_cells: changedCount,
    added_rows: addedRows,
    removed_rows: removedRows,
    modified_rows: modifiedRows,
    cell_changes: cellChanges,
    rows,
  };
}

export function computeSheetDiffs(
  oldSheets: ParsedSheet[] | undefined,
  newSheets: ParsedSheet[] | undefined,
): SheetDiff[] | undefined {
  if (!oldSheets?.length && !newSheets?.length) return undefined;
  const oldByName = new Map((oldSheets ?? []).map((s) => [s.name, s]));
  const newByName = new Map((newSheets ?? []).map((s) => [s.name, s]));
  const orderedNames = [...new Set([...(newSheets ?? []).map((s) => s.name), ...(oldSheets ?? []).map((s) => s.name)])];
  return orderedNames.map((name) => diffSingleSheet(name, oldByName.get(name), newByName.get(name)));
}
