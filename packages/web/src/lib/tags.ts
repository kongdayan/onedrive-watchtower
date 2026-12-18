export interface TagSuggestion {
  tag: string;
  count?: number;
}

export const PRESET_TAG_SUGGESTIONS: TagSuggestion[] = [
  { tag: '核心项目' },
  { tag: '高优跟踪' },
  { tag: '周会纪要' },
  { tag: '交付物' },
];

export function parseTagTokens(raw: string): string[] {
  return raw
    .split(/[,，\n\r]+/)
    .map((s) => s.trim())
    .filter(Boolean);
}

/**
 * Merges incoming tag tokens into existing tags with case-insensitive deduplication,
 * preferring canonical casing from `knownTags` when a case-only match exists.
 */
export function mergeTags(
  current: string[],
  incoming: string[],
  knownTags: string[] = [],
): string[] {
  const canonical = new Map<string, string>();
  for (const tag of knownTags) {
    const clean = tag.trim();
    if (clean && !canonical.has(clean.toLowerCase())) canonical.set(clean.toLowerCase(), clean);
  }
  const seen = new Set(current.map((t) => t.toLowerCase()));
  const next = [...current];
  for (const raw of incoming) {
    const clean = raw.trim();
    if (!clean) continue;
    const key = clean.toLowerCase();
    if (seen.has(key)) continue;
    seen.add(key);
    next.push(canonical.get(key) ?? clean);
  }
  return next;
}

export function collectTagSuggestions(items: Array<{ tags: string[] }>): TagSuggestion[] {
  const counts = new Map<string, { tag: string; count: number }>();
  for (const item of items) {
    for (const raw of item.tags) {
      const clean = raw.trim();
      if (!clean) continue;
      const key = clean.toLowerCase();
      const prev = counts.get(key);
      if (prev) prev.count += 1;
      else counts.set(key, { tag: clean, count: 1 });
    }
  }
  return [...counts.values()].sort(
    (a, b) => b.count - a.count || a.tag.localeCompare(b.tag, 'zh-CN'),
  );
}
