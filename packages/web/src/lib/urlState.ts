import type { DiffModalTab, SettingsSection, View } from '@/store/appSlice';

export const VALID_VIEWS: readonly View[] = [
  'pulse',
  'matrix',
  'updates',
  'digest',
  'finder',
  'teams',
  'watchlist',
  'settings',
];

export const VALID_SETTINGS_SECTIONS: readonly SettingsSection[] = [
  'sources',
  'teams',
  'automation',
  'general',
];

const VIEW_SET = new Set<string>(VALID_VIEWS);
const SETTINGS_SECTION_SET = new Set<string>(VALID_SETTINGS_SECTIONS);

export function isValidView(value: string | null | undefined): value is View {
  return Boolean(value && VIEW_SET.has(value));
}

export function isValidSettingsSection(
  value: string | null | undefined,
): value is SettingsSection {
  return Boolean(value && SETTINGS_SECTION_SET.has(value));
}

export function normalizeDrivePath(raw: string): string {
  const cleaned = raw
    .replace(/\\/g, '/')
    .split('/')
    .map((s) => s.trim())
    .filter(Boolean);
  return cleaned.length ? '/' + cleaned.join('/') : '';
}

/**
 * Encodes a OneDrive path for use in URL query parameters while preserving `/` separators
 * so the address bar remains human-readable and easy to inspect or share.
 */
export function encodeReadablePath(rawPath: string): string {
  const normalized = normalizeDrivePath(rawPath);
  if (!normalized) return '';
  return (
    '/' +
    normalized
      .slice(1)
      .split('/')
      .map((seg) => encodeURIComponent(seg))
      .join('/')
  );
}

export interface ParsedAppUrl {
  view: View | null;
  settingsSection: SettingsSection | null;
  path: string;
  finderTag: string;
  smartMode: 'recent' | 'large' | null;
  diff: string;
  diffTab: 'diff' | 'preview';
  meetingId: string;
  updatesFilters: {
    watchedOnly?: boolean;
    tag?: string;
    modifiedBy?: string;
    action?: string;
  };
}

export function parseAppUrl(loc: { pathname: string; search: string }): ParsedAppUrl {
  const params = new URLSearchParams(loc.search);
  const segments = loc.pathname.replace(/^\/+/, '').split('/').filter(Boolean);
  const firstSegment = segments[0] ?? '';
  const secondSegment = segments[1] ?? '';
  const queryView = params.get('view');

  let view: View | null = isValidView(firstSegment)
    ? firstSegment
    : isValidView(queryView)
      ? queryView
      : null;

  const querySection = params.get('section');
  const settingsSection: SettingsSection | null =
    view === 'settings'
      ? isValidSettingsSection(secondSegment)
        ? secondSegment
        : isValidSettingsSection(querySection)
          ? querySection
          : null
      : null;

  const path = normalizeDrivePath(params.get('path') ?? '');
  const rawMode = params.get('mode');
  const smartMode = rawMode === 'recent' || rawMode === 'large' ? rawMode : null;
  const tagParam = (params.get('tag') ?? '').trim();
  const finderTag = view === 'finder' ? tagParam : '';

  if (!view && (path || smartMode)) {
    view = 'finder';
  }

  const rawDiff = (params.get('diff') ?? '').trim();
  let diff = '';
  if (rawDiff === '1' || rawDiff === 'true') {
    diff = path;
  } else if (/^\d+$/.test(rawDiff)) {
    diff = rawDiff;
  } else if (rawDiff) {
    diff = normalizeDrivePath(rawDiff);
  }

  const diffTab: 'diff' | 'preview' = params.get('tab') === 'preview' ? 'preview' : 'diff';
  const meetingId = (params.get('meeting') ?? '').trim();

  const watchedParam = params.get('watched');
  const updatesFilters: ParsedAppUrl['updatesFilters'] = {};
  if (watchedParam === '1' || watchedParam === 'true') updatesFilters.watchedOnly = true;
  if (tagParam && view !== 'finder') updatesFilters.tag = tagParam;
  const modifiedBy = (params.get('by') ?? '').trim();
  if (modifiedBy) updatesFilters.modifiedBy = modifiedBy;
  const action = (params.get('action') ?? '').trim();
  if (action) updatesFilters.action = action;

  return {
    view,
    settingsSection,
    path,
    finderTag,
    smartMode,
    diff,
    diffTab,
    meetingId,
    updatesFilters,
  };
}

export interface UrlSyncSnapshot {
  view: View;
  settingsSection?: SettingsSection;
  finderPath?: string;
  finderTag?: string | null;
  smartMode?: 'search' | 'recent' | 'large' | null;
  diffId?: number | null;
  diffPath?: string | null;
  diffTab?: DiffModalTab;
  meetingId?: string | null;
  updatesFilters?: {
    watchedOnly: boolean;
    tag: string;
    modifiedBy: string;
    action: string;
  };
}

export function buildAppUrl(snapshot: UrlSyncSnapshot): string {
  const parts: string[] = [];
  const finderPath = snapshot.finderPath ? normalizeDrivePath(snapshot.finderPath) : '';
  const diffPath = snapshot.diffPath ? normalizeDrivePath(snapshot.diffPath) : '';

  if (snapshot.view === 'finder') {
    if (snapshot.smartMode === 'recent' || snapshot.smartMode === 'large') {
      parts.push(`mode=${snapshot.smartMode}`);
    } else if (snapshot.finderTag) {
      parts.push(`tag=${encodeURIComponent(snapshot.finderTag)}`);
      if (finderPath) parts.push(`path=${encodeReadablePath(finderPath)}`);
    } else if (finderPath) {
      parts.push(`path=${encodeReadablePath(finderPath)}`);
    }
  } else if (snapshot.view === 'updates' && snapshot.updatesFilters) {
    const f = snapshot.updatesFilters;
    if (f.watchedOnly) parts.push('watched=1');
    if (f.tag) parts.push(`tag=${encodeURIComponent(f.tag)}`);
    if (f.modifiedBy) parts.push(`by=${encodeURIComponent(f.modifiedBy)}`);
    if (f.action) parts.push(`action=${encodeURIComponent(f.action)}`);
  }

  if (snapshot.diffId != null || diffPath) {
    if (snapshot.view === 'finder' && diffPath && diffPath === finderPath) {
      parts.push('diff=1');
    } else if (diffPath) {
      parts.push(`diff=${encodeReadablePath(diffPath)}`);
    } else if (snapshot.diffId != null) {
      parts.push(`diff=${snapshot.diffId}`);
    }
    if (snapshot.diffTab === 'preview') {
      parts.push('tab=preview');
    }
  }

  if (snapshot.meetingId) {
    parts.push(`meeting=${encodeURIComponent(snapshot.meetingId)}`);
  }

  const pathname =
    snapshot.view === 'settings' && snapshot.settingsSection
      ? `/settings/${snapshot.settingsSection}`
      : `/${snapshot.view}`;
  return parts.length ? `${pathname}?${parts.join('&')}` : pathname;
}

export function buildShareableUrl(snapshot: UrlSyncSnapshot): string {
  const relative = buildAppUrl(snapshot);
  if (typeof window === 'undefined' || !window.location?.origin || window.location.origin === 'null') {
    return relative;
  }
  return `${window.location.origin}${relative}`;
}
