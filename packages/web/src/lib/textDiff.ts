import type { SplitDiffRow } from '@watchtower/shared';

export interface InlineSegment {
  text: string;
  changed: boolean;
}

function tokenize(line: string): string[] {
  return line.match(/[A-Za-z0-9_]+|\s+|[\u4e00-\u9fff]|[^\sA-Za-z0-9_\u4e00-\u9fff]+/g) ?? [];
}

function mergeSegments(segments: InlineSegment[]): InlineSegment[] {
  const out: InlineSegment[] = [];
  for (const seg of segments) {
    if (!seg.text) continue;
    const prev = out[out.length - 1];
    if (prev && prev.changed === seg.changed) {
      prev.text += seg.text;
    } else {
      out.push({ ...seg });
    }
  }
  return out;
}

/**
 * Fast bounded token-level inline diff for paired modified lines.
 * Highlights exact changed words, numbers, Chinese chars, or symbols.
 */
export function diffInlineTokens(
  oldLine: string,
  newLine: string,
): { oldParts: InlineSegment[]; newParts: InlineSegment[] } {
  if (oldLine === newLine) {
    return {
      oldParts: oldLine ? [{ text: oldLine, changed: false }] : [],
      newParts: newLine ? [{ text: newLine, changed: false }] : [],
    };
  }
  const a = tokenize(oldLine);
  const b = tokenize(newLine);
  let prefix = 0;
  while (prefix < a.length && prefix < b.length && a[prefix] === b[prefix]) prefix++;
  let suffix = 0;
  while (
    suffix < a.length - prefix &&
    suffix < b.length - prefix &&
    a[a.length - 1 - suffix] === b[b.length - 1 - suffix]
  ) {
    suffix++;
  }

  const midA = a.slice(prefix, a.length - suffix);
  const midB = b.slice(prefix, b.length - suffix);
  const preText = a.slice(0, prefix).join('');
  const sufText = suffix > 0 ? a.slice(a.length - suffix).join('') : '';

  const oldParts: InlineSegment[] = [];
  const newParts: InlineSegment[] = [];
  if (preText) {
    oldParts.push({ text: preText, changed: false });
    newParts.push({ text: preText, changed: false });
  }

  // Use exact LCS for moderate token counts; fall back to middle highlight for huge lines.
  if (midA.length * midB.length <= 16_000 && midA.length > 0 && midB.length > 0) {
    const m = midA.length;
    const n = midB.length;
    const dp = new Uint16Array((m + 1) * (n + 1));
    const cols = n + 1;
    for (let i = m - 1; i >= 0; i--) {
      for (let j = n - 1; j >= 0; j--) {
        dp[i * cols + j] =
          midA[i] === midB[j]
            ? (dp[(i + 1) * cols + (j + 1)] ?? 0) + 1
            : Math.max(dp[(i + 1) * cols + j] ?? 0, dp[i * cols + (j + 1)] ?? 0);
      }
    }
    let i = 0;
    let j = 0;
    while (i < m && j < n) {
      if (midA[i] === midB[j]) {
        const tok = midA[i] ?? '';
        oldParts.push({ text: tok, changed: false });
        newParts.push({ text: tok, changed: false });
        i++;
        j++;
      } else if ((dp[(i + 1) * cols + j] ?? 0) >= (dp[i * cols + (j + 1)] ?? 0)) {
        oldParts.push({ text: midA[i++] ?? '', changed: true });
      } else {
        newParts.push({ text: midB[j++] ?? '', changed: true });
      }
    }
    while (i < m) oldParts.push({ text: midA[i++] ?? '', changed: true });
    while (j < n) newParts.push({ text: midB[j++] ?? '', changed: true });
  } else {
    if (midA.length) oldParts.push({ text: midA.join(''), changed: true });
    if (midB.length) newParts.push({ text: midB.join(''), changed: true });
  }

  if (sufText) {
    oldParts.push({ text: sufText, changed: false });
    newParts.push({ text: sufText, changed: false });
  }

  return { oldParts: mergeSegments(oldParts), newParts: mergeSegments(newParts) };
}

/**
 * Lightweight line-level split-diff builder for client-side "full text" or custom pasted comparison.
 */
export function buildClientSplitRows(
  oldText: string,
  newText: string,
  options: { collapseContext?: boolean; context?: number; maxRows?: number } = {},
): { rows: SplitDiffRow[]; added: number; removed: number } {
  const { collapseContext = false, context = 3, maxRows = 1200 } = options;
  const a = oldText ? oldText.replace(/\r\n?/g, '\n').split('\n') : [];
  const b = newText ? newText.replace(/\r\n?/g, '\n').split('\n') : [];

  type Op = { kind: 'same' | 'del' | 'add'; text: string };
  const ops: Op[] = [];

  let prefix = 0;
  while (prefix < a.length && prefix < b.length && a[prefix] === b[prefix]) {
    ops.push({ kind: 'same', text: a[prefix] ?? '' });
    prefix++;
  }
  let suffix = 0;
  while (
    suffix < a.length - prefix &&
    suffix < b.length - prefix &&
    a[a.length - 1 - suffix] === b[b.length - 1 - suffix]
  ) {
    suffix++;
  }

  const midA = a.slice(prefix, a.length - suffix);
  const midB = b.slice(prefix, b.length - suffix);

  if (midA.length * midB.length <= 250_000) {
    const m = midA.length;
    const n = midB.length;
    const dp = new Int32Array((m + 1) * (n + 1));
    const cols = n + 1;
    for (let i = m - 1; i >= 0; i--) {
      for (let j = n - 1; j >= 0; j--) {
        dp[i * cols + j] =
          midA[i] === midB[j]
            ? (dp[(i + 1) * cols + (j + 1)] ?? 0) + 1
            : Math.max(dp[(i + 1) * cols + j] ?? 0, dp[i * cols + (j + 1)] ?? 0);
      }
    }
    let i = 0;
    let j = 0;
    while (i < m && j < n) {
      if (midA[i] === midB[j]) {
        ops.push({ kind: 'same', text: midA[i] ?? '' });
        i++;
        j++;
      } else if ((dp[(i + 1) * cols + j] ?? 0) >= (dp[i * cols + (j + 1)] ?? 0)) {
        ops.push({ kind: 'del', text: midA[i++] ?? '' });
      } else {
        ops.push({ kind: 'add', text: midB[j++] ?? '' });
      }
    }
    while (i < m) ops.push({ kind: 'del', text: midA[i++] ?? '' });
    while (j < n) ops.push({ kind: 'add', text: midB[j++] ?? '' });
  } else {
    for (const line of midA) ops.push({ kind: 'del', text: line });
    for (const line of midB) ops.push({ kind: 'add', text: line });
  }

  for (let s = a.length - suffix; s < a.length; s++) {
    ops.push({ kind: 'same', text: a[s] ?? '' });
  }

  const rawRows: SplitDiffRow[] = [];
  let oldNo = 1;
  let newNo = 1;
  let added = 0;
  let removed = 0;

  let idx = 0;
  while (idx < ops.length) {
    const op = ops[idx];
    if (!op) break;
    if (op.kind === 'same') {
      rawRows.push({
        type: 'context',
        old_line: oldNo++,
        new_line: newNo++,
        old_text: op.text,
        new_text: op.text,
      });
      idx++;
      continue;
    }
    const dels: string[] = [];
    const adds: string[] = [];
    while (idx < ops.length && ops[idx]?.kind !== 'same') {
      const cur = ops[idx++];
      if (cur?.kind === 'del') dels.push(cur.text);
      else if (cur?.kind === 'add') adds.push(cur.text);
    }
    removed += dels.length;
    added += adds.length;
    const len = Math.max(dels.length, adds.length);
    for (let k = 0; k < len; k++) {
      const hasDel = k < dels.length;
      const hasAdd = k < adds.length;
      if (hasDel && hasAdd) {
        rawRows.push({
          type: 'modified',
          old_line: oldNo++,
          new_line: newNo++,
          old_text: dels[k] ?? '',
          new_text: adds[k] ?? '',
        });
      } else if (hasDel) {
        rawRows.push({
          type: 'removed',
          old_line: oldNo++,
          new_line: null,
          old_text: dels[k] ?? '',
          new_text: '',
        });
      } else {
        rawRows.push({
          type: 'added',
          old_line: null,
          new_line: newNo++,
          old_text: '',
          new_text: adds[k] ?? '',
        });
      }
    }
  }

  if (!collapseContext) {
    const sliced = rawRows.slice(0, maxRows);
    if (rawRows.length > maxRows) {
      const rest = rawRows.length - maxRows;
      sliced.push({
        type: 'hunk',
        old_line: null,
        new_line: null,
        old_text: `… 为保障渲染流畅，已截断剩余 ${rest} 行 …`,
        new_text: `… 为保障渲染流畅，已截断剩余 ${rest} 行 …`,
      });
    }
    return { rows: sliced, added, removed };
  }

  const changedIndices: number[] = [];
  rawRows.forEach((r, i) => {
    if (r.type !== 'context') changedIndices.push(i);
  });
  if (!changedIndices.length) {
    const shown = rawRows.slice(0, 120);
    if (rawRows.length > 120) {
      shown.push({
        type: 'hunk',
        old_line: null,
        new_line: null,
        old_text: `… 其余 ${rawRows.length - 120} 行均未变化 …`,
        new_text: `… 其余 ${rawRows.length - 120} 行均未变化 …`,
      });
    }
    return { rows: shown, added, removed };
  }

  const keep = new Uint8Array(rawRows.length);
  for (const ci of changedIndices) {
    const from = Math.max(0, ci - context);
    const to = Math.min(rawRows.length - 1, ci + context);
    for (let k = from; k <= to; k++) keep[k] = 1;
  }

  const collapsed: SplitDiffRow[] = [];
  let hidden = 0;
  for (let i = 0; i < rawRows.length; i++) {
    if (keep[i]) {
      if (hidden > 0) {
        const note = `… 省略 ${hidden} 行未变更内容 …`;
        collapsed.push({
          type: 'hunk',
          old_line: null,
          new_line: null,
          old_text: note,
          new_text: note,
        });
        hidden = 0;
      }
      const row = rawRows[i];
      if (row && collapsed.length < maxRows) collapsed.push(row);
    } else {
      hidden++;
    }
  }
  if (hidden > 0 && collapsed.length < maxRows) {
    const note = `… 省略 ${hidden} 行未变更内容 …`;
    collapsed.push({
      type: 'hunk',
      old_line: null,
      new_line: null,
      old_text: note,
      new_text: note,
    });
  }
  return { rows: collapsed, added, removed };
}
