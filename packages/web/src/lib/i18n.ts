import { useSyncExternalStore } from 'react';
import type { DocStructuralChange, SharePointAuthStatus } from '@watchtower/shared';

export type Locale = 'en' | 'zh-CN';

const STORAGE_KEY = 'watchtower.locale';
const listeners = new Set<() => void>();

function normalizeLocale(raw: string | null | undefined): Locale | null {
  if (!raw) return null;
  const lower = raw.trim().toLowerCase();
  if (lower === 'en' || lower.startsWith('en-')) return 'en';
  if (lower === 'zh' || lower.startsWith('zh-') || lower === 'cn') return 'zh-CN';
  return null;
}

function detectInitialLocale(): Locale {
  if (typeof window !== 'undefined') {
    try {
      const fromUrl = normalizeLocale(new URLSearchParams(window.location.search).get('lang'));
      if (fromUrl) return fromUrl;
    } catch {
      /* Ignore invalid URL search. */
    }
    try {
      const saved = normalizeLocale(window.localStorage.getItem(STORAGE_KEY));
      if (saved) return saved;
    } catch {
      /* Ignore storage restrictions. */
    }
  }
  if ((import.meta as ImportMeta & { env?: { MODE?: string } }).env?.MODE === 'test') {
    return 'zh-CN';
  }
  if (typeof navigator !== 'undefined' && navigator.language) {
    return navigator.language.toLowerCase().startsWith('zh') ? 'zh-CN' : 'en';
  }
  return 'en';
}

let activeLocale: Locale = detectInitialLocale();

function applyDocumentMeta(locale: Locale) {
  if (typeof document === 'undefined') return;
  document.documentElement.lang = locale;
  document.title =
    locale === 'en'
      ? 'Watchtower · Cloud Drive & Teams Intelligence'
      : 'Watchtower · 云盘业务脉搏与 Teams 会议情报';
}

applyDocumentMeta(activeLocale);

export function getLocale(): Locale {
  return activeLocale;
}

export function setLocale(next: Locale) {
  if (activeLocale === next) {
    applyDocumentMeta(next);
    return;
  }
  activeLocale = next;
  if (typeof window !== 'undefined') {
    try {
      window.localStorage.setItem(STORAGE_KEY, next);
    } catch {
      /* Ignore storage quota/privacy restrictions. */
    }
  }
  applyDocumentMeta(next);
  for (const fn of listeners) fn();
}

export function toggleLocale() {
  setLocale(activeLocale === 'en' ? 'zh-CN' : 'en');
}

function subscribe(listener: () => void) {
  listeners.add(listener);
  return () => {
    listeners.delete(listener);
  };
}

export function pickText(locale: Locale, zh: string, en: string): string {
  return locale === 'en' ? en : zh;
}

export function formatText(
  locale: Locale,
  zh: string,
  en: string,
  vars: Record<string, string | number>,
): string {
  const tpl = locale === 'en' ? en : zh;
  return tpl.replace(/\{(\w+)\}/g, (_, k: string) =>
    vars[k] !== undefined ? String(vars[k]) : `{${k}}`,
  );
}

const ACTION_EN: Record<string, string> = {
  新建: 'Created',
  内容变更: 'Modified',
  重命名: 'Renamed',
  移动: 'Moved',
  删除: 'Deleted',
  云端同步: 'Synced',
  历史更新: 'Historical',
  恢复: 'Restored',
  属性变更: 'Metadata',
  已下载: 'Cached',
};

export function translateAction(action: string, locale = activeLocale): string {
  if (locale !== 'en') return action;
  return ACTION_EN[action] ?? action;
}

const STRUCTURAL_CATEGORY_EN: Record<DocStructuralChange['category'], string> = {
  label: 'Sensitivity Label',
  media: 'Embedded Media',
  slides: 'Slide Count',
  layout: 'Visual Layout',
  notes: 'Speaker Notes',
  comments: 'Comments',
  metadata: 'Metadata',
};

export function translateStructuralLabel(
  item: DocStructuralChange,
  locale = activeLocale,
): string {
  if (locale !== 'en') return item.label;
  return STRUCTURAL_CATEGORY_EN[item.category] ?? item.label;
}

export function formatRemainingLocale(sec: number, locale = activeLocale): string {
  if (sec <= 0) return locale === 'en' ? 'Expired' : '已过期';
  if (sec >= 86_400) {
    const days = Math.floor(sec / 86_400);
    const hours = Math.floor((sec % 86_400) / 3600);
    if (locale === 'en') return hours > 0 ? `${days}d ${hours}h` : `${days}d`;
    return hours > 0 ? `${days} 天 ${hours} 小时` : `${days} 天`;
  }
  if (sec >= 3600) {
    const hours = Math.floor(sec / 3600);
    const minutes = Math.floor((sec % 3600) / 60);
    if (locale === 'en') return minutes > 0 ? `${hours}h ${minutes}m` : `${hours}h`;
    return minutes > 0 ? `${hours} 小时 ${minutes} 分钟` : `${hours} 小时`;
  }
  const minutes = Math.max(1, Math.floor(sec / 60));
  return locale === 'en' ? `${minutes}m` : `${minutes} 分钟`;
}

export function formatSharePointStatusMessage(
  status: SharePointAuthStatus,
  locale = activeLocale,
): string {
  if (locale !== 'en') return status.message;
  if (status.state === 'disabled') return 'SharePoint cloud diff is disabled';
  if (status.state === 'unconfigured') return 'No SharePoint cookie or Bearer token configured';
  if (status.state === 'expired') {
    return 'SharePoint session expired — update your Cookie or Token in Settings';
  }
  if (status.state === 'expiring_soon') {
    const rem =
      status.remaining_sec !== null
        ? formatRemainingLocale(status.remaining_sec, 'en')
        : '< 24h';
    return `Expiring soon · ${rem} left — refresh credentials soon`;
  }
  if (status.state === 'error') return status.message || 'SharePoint health check failed';
  if (status.remaining_sec !== null) {
    return `Valid · ${formatRemainingLocale(status.remaining_sec, 'en')} left`;
  }
  if (status.site_title) return `Valid · Connected to ${status.site_title}`;
  return 'Credentials saved (expiry not detected)';
}

export function useI18n() {
  const locale = useSyncExternalStore(subscribe, getLocale, getLocale);
  const isEn = locale === 'en';
  return {
    locale,
    isEn,
    setLocale,
    toggleLocale,
    t: (zh: string, en: string) => (isEn ? en : zh),
    tf: (zh: string, en: string, vars: Record<string, string | number>) =>
      formatText(locale, zh, en, vars),
    actionLabel: (action: string) => translateAction(action, locale),
  };
}
