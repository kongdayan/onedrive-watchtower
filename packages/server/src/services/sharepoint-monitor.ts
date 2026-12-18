import { createHash } from 'node:crypto';
import { existsSync } from 'node:fs';
import type { DatabaseSync } from 'node:sqlite';
import type { AppSettings, SharePointAuthConfig, SharePointAuthStatus } from '@watchtower/shared';
import { now, withMetaDb, withStateDb } from '../db/database.js';
import { sendDigestWebhook } from './digest.js';
import { loadSettings, saveSettings } from './settings.js';
import {
  inspectSharePointCredentialExpiry,
  mergeRenewedSetCookies,
  setSharePointAuthObserver,
  testSharePointConnection,
} from './sharepoint.js';
import type { SseHub } from './sse-hub.js';

const AUTH_STATE_KEY = 'sharepoint_auth_state';
const EXPIRING_SOON_THRESHOLD_SEC = 24 * 3600;
const INITIAL_PROBE_DELAY_MS = 2_500;
const PROBE_INTERVAL_MS = 30 * 60_000;

export interface PersistedSharePointAuthState {
  last_checked_at: number | null;
  last_renewed_at: number | null;
  last_probe_ok: boolean | null;
  last_probe_auth_failed: boolean;
  last_probe_message: string;
  site_title?: string;
  user_title?: string;
  user_email?: string;
  credential_fingerprint: string;
  last_webhook_alert_date_key?: string;
  last_webhook_alert_state?: 'expired' | 'expiring_soon';
}

export function credentialFingerprint(credential: string): string {
  const trimmed = credential.trim();
  if (!trimmed) return '';
  return createHash('sha1').update(trimmed).digest('hex').slice(0, 16);
}

export function formatRemainingDuration(sec: number): string {
  if (sec <= 0) return '已过期';
  if (sec >= 86_400) {
    const days = Math.floor(sec / 86_400);
    const hours = Math.floor((sec % 86_400) / 3600);
    return hours > 0 ? `${days} 天 ${hours} 小时` : `${days} 天`;
  }
  if (sec >= 3600) {
    const hours = Math.floor(sec / 3600);
    const minutes = Math.floor((sec % 3600) / 60);
    return minutes > 0 ? `${hours} 小时 ${minutes} 分钟` : `${hours} 小时`;
  }
  const minutes = Math.max(1, Math.floor(sec / 60));
  return `${minutes} 分钟`;
}

function localDateKey(tsSec: number): string {
  const d = new Date(tsSec * 1000);
  const y = d.getFullYear();
  const m = String(d.getMonth() + 1).padStart(2, '0');
  const day = String(d.getDate()).padStart(2, '0');
  return `${y}-${m}-${day}`;
}

function formatLocalDateTime(tsSec: number): string {
  const d = new Date(tsSec * 1000);
  const y = d.getFullYear();
  const m = String(d.getMonth() + 1).padStart(2, '0');
  const day = String(d.getDate()).padStart(2, '0');
  const hh = String(d.getHours()).padStart(2, '0');
  const mm = String(d.getMinutes()).padStart(2, '0');
  return `${y}-${m}-${day} ${hh}:${mm}`;
}

export function loadSharePointAuthState(db: DatabaseSync): PersistedSharePointAuthState | null {
  try {
    const row = db
      .prepare('SELECT value_json FROM app_settings WHERE key=?')
      .get(AUTH_STATE_KEY) as { value_json?: string } | undefined;
    if (!row?.value_json) return null;
    const parsed = JSON.parse(row.value_json) as Partial<PersistedSharePointAuthState>;
    return {
      last_checked_at: typeof parsed.last_checked_at === 'number' ? parsed.last_checked_at : null,
      last_renewed_at: typeof parsed.last_renewed_at === 'number' ? parsed.last_renewed_at : null,
      last_probe_ok: typeof parsed.last_probe_ok === 'boolean' ? parsed.last_probe_ok : null,
      last_probe_auth_failed: Boolean(parsed.last_probe_auth_failed),
      last_probe_message: typeof parsed.last_probe_message === 'string' ? parsed.last_probe_message : '',
      site_title: typeof parsed.site_title === 'string' ? parsed.site_title : undefined,
      user_title: typeof parsed.user_title === 'string' ? parsed.user_title : undefined,
      user_email: typeof parsed.user_email === 'string' ? parsed.user_email : undefined,
      credential_fingerprint:
        typeof parsed.credential_fingerprint === 'string' ? parsed.credential_fingerprint : '',
      last_webhook_alert_date_key:
        typeof parsed.last_webhook_alert_date_key === 'string'
          ? parsed.last_webhook_alert_date_key
          : undefined,
      last_webhook_alert_state:
        parsed.last_webhook_alert_state === 'expired' ||
        parsed.last_webhook_alert_state === 'expiring_soon'
          ? parsed.last_webhook_alert_state
          : undefined,
    };
  } catch {
    return null;
  }
}

export function saveSharePointAuthState(
  db: DatabaseSync,
  state: PersistedSharePointAuthState,
): void {
  db.prepare(
    'INSERT OR REPLACE INTO app_settings(key, value_json, updated_at) VALUES (?, ?, ?)',
  ).run(AUTH_STATE_KEY, JSON.stringify(state), now());
}

/**
 * Pure zero-network computation of SharePoint login status from saved settings + last probe state.
 */
export function computeSharePointAuthStatus(
  settings: AppSettings,
  persisted: PersistedSharePointAuthState | null,
  nowSec = now(),
): SharePointAuthStatus {
  const sp = settings.sharepoint;
  const auth_mode: 'cookie' | 'bearer' = sp?.authMode === 'bearer' ? 'bearer' : 'cookie';

  if (!sp?.enabled) {
    return {
      state: 'disabled',
      auth_mode,
      expires_at: null,
      remaining_sec: null,
      last_checked_at: persisted?.last_checked_at ?? null,
      last_renewed_at: persisted?.last_renewed_at ?? null,
      message: 'SharePoint 云端对比未启用',
    };
  }

  const rawCred = sp.credential.trim();
  if (!rawCred) {
    return {
      state: 'unconfigured',
      auth_mode,
      expires_at: null,
      remaining_sec: null,
      last_checked_at: null,
      last_renewed_at: null,
      message: '尚未填写 SharePoint Cookie 或 Bearer Token',
    };
  }

  const expiry = inspectSharePointCredentialExpiry(sp, nowSec);
  const fp = credentialFingerprint(rawCred);
  const sameCred = Boolean(persisted && persisted.credential_fingerprint === fp);
  const last_checked_at = sameCred ? (persisted?.last_checked_at ?? null) : null;
  const last_renewed_at = sameCred ? (persisted?.last_renewed_at ?? null) : null;
  const site_title = sameCred ? persisted?.site_title : undefined;
  const user_title = sameCred ? persisted?.user_title : undefined;
  const user_email = sameCred ? persisted?.user_email : undefined;

  if (
    (sameCred && persisted?.last_probe_auth_failed) ||
    (expiry.remaining_sec !== null && expiry.remaining_sec <= 0)
  ) {
    return {
      state: 'expired',
      auth_mode,
      expires_at: expiry.expires_at,
      expires_source: expiry.expires_source,
      remaining_sec: expiry.remaining_sec !== null ? Math.min(0, expiry.remaining_sec) : 0,
      last_checked_at,
      last_renewed_at,
      site_title,
      user_title,
      user_email,
      message:
        (sameCred && persisted?.last_probe_auth_failed && persisted.last_probe_message) ||
        'SharePoint 登录态已过期，请前往数据源设置更新 Cookie 或 Token',
    };
  }

  if (expiry.remaining_sec !== null && expiry.remaining_sec < EXPIRING_SOON_THRESHOLD_SEC) {
    return {
      state: 'expiring_soon',
      auth_mode,
      expires_at: expiry.expires_at,
      expires_source: expiry.expires_source,
      remaining_sec: expiry.remaining_sec,
      last_checked_at,
      last_renewed_at,
      site_title,
      user_title,
      user_email,
      message: `即将过期 · 剩余 ${formatRemainingDuration(expiry.remaining_sec)}，建议尽快更新凭证`,
    };
  }

  if (sameCred && persisted?.last_probe_ok === false) {
    return {
      state: 'error',
      auth_mode,
      expires_at: expiry.expires_at,
      expires_source: expiry.expires_source,
      remaining_sec: expiry.remaining_sec,
      last_checked_at,
      last_renewed_at,
      site_title,
      user_title,
      user_email,
      message: persisted.last_probe_message || 'SharePoint 巡检连接异常',
    };
  }

  const validMsg =
    expiry.remaining_sec !== null
      ? `有效 · 剩余 ${formatRemainingDuration(expiry.remaining_sec)}`
      : site_title
        ? `有效 · 已连接「${site_title}」`
        : '凭证已配置（暂未解析到明确到期时间）';

  return {
    state: 'valid',
    auth_mode,
    expires_at: expiry.expires_at,
    expires_source: expiry.expires_source,
    remaining_sec: expiry.remaining_sec,
    last_checked_at,
    last_renewed_at,
    site_title,
    user_title,
    user_email,
    message: validMsg,
  };
}

export class SharePointAuthMonitor {
  private startupTimer?: NodeJS.Timeout;
  private intervalTimer?: NodeJS.Timeout;
  private running = false;
  private inFlight: Promise<SharePointAuthStatus> | null = null;

  constructor(
    private readonly stateDbPath: string,
    private readonly metaDbPath: string,
    private readonly hub: SseHub,
  ) {}

  start() {
    this.stop();
    this.running = true;
    setSharePointAuthObserver({
      onAuthFailure: (message, _status, config) => this.handleAuthFailure(message, config),
      onSetCookies: (headers, config) => this.handleSetCookies(headers, config),
    });
    // Delay initial probe > 300ms so startup stays instantaneous and fake-timer tests stay clean.
    this.startupTimer = setTimeout(() => {
      if (!this.running) return;
      void this.checkNow({ notifyWebhook: true });
    }, INITIAL_PROBE_DELAY_MS);
    this.startupTimer.unref();
    this.intervalTimer = setInterval(() => {
      if (!this.running) return;
      void this.checkNow({ notifyWebhook: true });
    }, PROBE_INTERVAL_MS);
    this.intervalTimer.unref();
  }

  stop() {
    this.running = false;
    if (this.startupTimer) clearTimeout(this.startupTimer);
    this.startupTimer = undefined;
    if (this.intervalTimer) clearInterval(this.intervalTimer);
    this.intervalTimer = undefined;
    setSharePointAuthObserver(null);
  }

  getStatus(stateDb?: DatabaseSync): SharePointAuthStatus {
    if (stateDb) {
      return computeSharePointAuthStatus(loadSettings(stateDb), loadSharePointAuthState(stateDb));
    }
    return withStateDb(
      this.stateDbPath,
      (db) => computeSharePointAuthStatus(loadSettings(db), loadSharePointAuthState(db)),
      true,
    );
  }

  onSettingsUpdated(settings: AppSettings) {
    const status = withStateDb(
      this.stateDbPath,
      (db) => computeSharePointAuthStatus(settings, loadSharePointAuthState(db)),
      true,
    );
    this.hub.broadcast('sharepoint_auth_changed', status);
    if (this.running && settings.sharepoint?.enabled && settings.sharepoint.credential.trim()) {
      void this.checkNow({ notifyWebhook: false });
    }
  }

  recordProbeResult(
    config: SharePointAuthConfig,
    result: {
      ok: boolean;
      auth_failed?: boolean;
      site_title?: string;
      user_title?: string;
      user_email?: string;
      message: string;
    },
  ): SharePointAuthStatus | null {
    const status = withStateDb(this.stateDbPath, (db) => {
      const settings = loadSettings(db);
      const savedCred = settings.sharepoint?.credential ?? '';
      if (!savedCred.trim()) return null;
      if (credentialFingerprint(savedCred) !== credentialFingerprint(config.credential)) {
        return null;
      }
      const prev = loadSharePointAuthState(db);
      const fp = credentialFingerprint(savedCred);
      const sameCred = prev?.credential_fingerprint === fp;
      const next: PersistedSharePointAuthState = {
        last_checked_at: now(),
        last_renewed_at: sameCred ? (prev?.last_renewed_at ?? null) : null,
        last_probe_ok: result.ok,
        last_probe_auth_failed: Boolean(result.auth_failed),
        last_probe_message: result.message,
        site_title: result.site_title ?? (sameCred ? prev?.site_title : undefined),
        user_title: result.user_title ?? (sameCred ? prev?.user_title : undefined),
        user_email: result.user_email ?? (sameCred ? prev?.user_email : undefined),
        credential_fingerprint: fp,
        last_webhook_alert_date_key: prev?.last_webhook_alert_date_key,
        last_webhook_alert_state: prev?.last_webhook_alert_state,
      };
      saveSharePointAuthState(db, next);
      return computeSharePointAuthStatus(settings, next);
    });
    if (status) {
      this.hub.broadcast('sharepoint_auth_changed', status);
    }
    return status;
  }

  private findSharePointSiteUrl(): string {
    if (!existsSync(this.metaDbPath)) return '';
    try {
      return withMetaDb(this.metaDbPath, (metaDb) => {
        const spRow = metaDb
          .prepare("SELECT web_url FROM scopes WHERE web_url LIKE 'https://%.sharepoint.%' LIMIT 1")
          .get();
        if (typeof spRow?.web_url === 'string' && spRow.web_url) return spRow.web_url;
        const anyRow = metaDb
          .prepare("SELECT web_url FROM scopes WHERE web_url LIKE 'https://%' LIMIT 1")
          .get();
        return typeof anyRow?.web_url === 'string' ? anyRow.web_url : '';
      });
    } catch {
      return '';
    }
  }

  private handleSetCookies(headers: string[], reqConfig: SharePointAuthConfig) {
    try {
      const renewedStatus = withStateDb(this.stateDbPath, (db) => {
        const settings = loadSettings(db);
        const sp = settings.sharepoint;
        if (!sp?.enabled || sp.authMode !== 'cookie' || !sp.credential.trim()) return null;
        if (credentialFingerprint(sp.credential) !== credentialFingerprint(reqConfig.credential)) {
          return null;
        }
        const merged = mergeRenewedSetCookies(sp.credential, headers);
        if (!merged.updated) return null;
        const updatedSettings = saveSettings(db, {
          sharepoint: { ...sp, credential: merged.credential },
        });
        const prev = loadSharePointAuthState(db);
        const ts = now();
        const next: PersistedSharePointAuthState = {
          last_checked_at: prev?.last_checked_at ?? ts,
          last_renewed_at: ts,
          last_probe_ok: true,
          last_probe_auth_failed: false,
          last_probe_message: prev?.last_probe_message ?? '',
          site_title: prev?.site_title,
          user_title: prev?.user_title,
          user_email: prev?.user_email,
          credential_fingerprint: credentialFingerprint(merged.credential),
          last_webhook_alert_date_key: prev?.last_webhook_alert_date_key,
          last_webhook_alert_state: prev?.last_webhook_alert_state,
        };
        saveSharePointAuthState(db, next);
        return computeSharePointAuthStatus(updatedSettings, next);
      });
      if (renewedStatus) {
        this.hub.broadcast('sharepoint_auth_changed', renewedStatus);
      }
    } catch {
      /* Never break an active SharePoint request if persistence fails. */
    }
  }

  private handleAuthFailure(message: string, reqConfig: SharePointAuthConfig) {
    try {
      const outcome = withStateDb(this.stateDbPath, (db) => {
        const settings = loadSettings(db);
        const sp = settings.sharepoint;
        if (!sp?.enabled || !sp.credential.trim()) return null;
        const fp = credentialFingerprint(sp.credential);
        if (fp !== credentialFingerprint(reqConfig.credential)) return null;
        const prev = loadSharePointAuthState(db);
        const sameCred = prev?.credential_fingerprint === fp;
        const next: PersistedSharePointAuthState = {
          last_checked_at: now(),
          last_renewed_at: sameCred ? (prev?.last_renewed_at ?? null) : null,
          last_probe_ok: false,
          last_probe_auth_failed: true,
          last_probe_message: message,
          site_title: sameCred ? prev?.site_title : undefined,
          user_title: sameCred ? prev?.user_title : undefined,
          user_email: sameCred ? prev?.user_email : undefined,
          credential_fingerprint: fp,
          last_webhook_alert_date_key: prev?.last_webhook_alert_date_key,
          last_webhook_alert_state: prev?.last_webhook_alert_state,
        };
        saveSharePointAuthState(db, next);
        return {
          settings,
          persisted: next,
          status: computeSharePointAuthStatus(settings, next),
        };
      });
      if (outcome) {
        this.hub.broadcast('sharepoint_auth_changed', outcome.status);
        void this.maybeNotifyWebhook(outcome.settings, outcome.persisted, outcome.status);
      }
    } catch {
      /* Best-effort status persistence on auth failure. */
    }
  }

  async checkNow(options: { notifyWebhook?: boolean; siteUrl?: string } = {}): Promise<SharePointAuthStatus> {
    if (this.inFlight) return this.inFlight;
    const run = this.executeCheck(options).finally(() => {
      this.inFlight = null;
    });
    this.inFlight = run;
    return run;
  }

  private async executeCheck(options: {
    notifyWebhook?: boolean;
    siteUrl?: string;
  }): Promise<SharePointAuthStatus> {
    const { settings, persisted } = withStateDb(
      this.stateDbPath,
      (db) => ({
        settings: loadSettings(db),
        persisted: loadSharePointAuthState(db),
      }),
      true,
    );
    const sp = settings.sharepoint;
    if (!sp?.enabled || !sp.credential.trim()) {
      const status = computeSharePointAuthStatus(settings, persisted);
      this.hub.broadcast('sharepoint_auth_changed', status);
      return status;
    }

    const siteUrl = options.siteUrl?.trim() || this.findSharePointSiteUrl();
    if (!siteUrl) {
      const status = computeSharePointAuthStatus(settings, persisted);
      this.hub.broadcast('sharepoint_auth_changed', status);
      if (options.notifyWebhook && (status.state === 'expired' || status.state === 'expiring_soon')) {
        await this.maybeNotifyWebhook(settings, persisted, status);
      }
      return status;
    }

    const probe = await testSharePointConnection(siteUrl, sp);
    const outcome = withStateDb(this.stateDbPath, (db) => {
      // Re-read settings in case spFetch's Set-Cookie hook auto-renewed the stored cookie!
      const latestSettings = loadSettings(db);
      const latestPersisted = loadSharePointAuthState(db);
      const latestFp = credentialFingerprint(latestSettings.sharepoint?.credential ?? '');
      const sameCred = latestPersisted?.credential_fingerprint === latestFp;
      const next: PersistedSharePointAuthState = {
        last_checked_at: now(),
        last_renewed_at: sameCred ? (latestPersisted?.last_renewed_at ?? null) : null,
        last_probe_ok: probe.ok,
        last_probe_auth_failed: Boolean(probe.auth_failed),
        last_probe_message: probe.message,
        site_title: probe.site_title ?? (sameCred ? latestPersisted?.site_title : undefined),
        user_title: probe.user_title ?? (sameCred ? latestPersisted?.user_title : undefined),
        user_email: probe.user_email ?? (sameCred ? latestPersisted?.user_email : undefined),
        credential_fingerprint: latestFp,
        last_webhook_alert_date_key: latestPersisted?.last_webhook_alert_date_key,
        last_webhook_alert_state: latestPersisted?.last_webhook_alert_state,
      };
      saveSharePointAuthState(db, next);
      return {
        settings: latestSettings,
        persisted: next,
        status: computeSharePointAuthStatus(latestSettings, next),
      };
    });

    this.hub.broadcast('sharepoint_auth_changed', outcome.status);
    if (
      options.notifyWebhook &&
      (outcome.status.state === 'expired' || outcome.status.state === 'expiring_soon')
    ) {
      await this.maybeNotifyWebhook(outcome.settings, outcome.persisted, outcome.status);
    }
    return outcome.status;
  }

  private async maybeNotifyWebhook(
    settings: AppSettings,
    persisted: PersistedSharePointAuthState | null,
    status: SharePointAuthStatus,
  ): Promise<void> {
    if (status.state !== 'expired' && status.state !== 'expiring_soon') return;
    if (!settings.webhook?.enabled || !settings.webhook.url.trim()) return;

    const todayKey = localDateKey(now());
    if (
      persisted?.last_webhook_alert_date_key === todayKey &&
      (persisted.last_webhook_alert_state === status.state ||
        persisted.last_webhook_alert_state === 'expired')
    ) {
      return;
    }

    const isExpired = status.state === 'expired';
    const title = isExpired
      ? 'Watchtower 告警 · SharePoint 登录态已过期'
      : 'Watchtower 预警 · SharePoint 登录态即将过期';
    const lines = [
      `**状态**：${status.message}`,
      ...(status.expires_at ? [`**预计过期时间**：${formatLocalDateTime(status.expires_at)}`] : []),
      ...(status.site_title ? [`**关联站点**：${status.site_title}`] : []),
      ...(status.user_title ? [`**关联账号**：${status.user_title}`] : []),
      '',
      '请打开 Watchtower 的 **设置 → 数据源（/settings/sources）** 重新粘贴 SharePoint Cookie 或 Token，以恢复云端历史版本 Diff 与自动预分析能力。',
    ];

    try {
      const res = await sendDigestWebhook(settings.webhook, title, lines.join('\n'));
      if (res.ok) {
        withStateDb(this.stateDbPath, (db) => {
          const latest = loadSharePointAuthState(db);
          const fp = credentialFingerprint(settings.sharepoint?.credential ?? '');
          saveSharePointAuthState(db, {
            last_checked_at: latest?.last_checked_at ?? now(),
            last_renewed_at: latest?.last_renewed_at ?? null,
            last_probe_ok: latest?.last_probe_ok ?? null,
            last_probe_auth_failed: latest?.last_probe_auth_failed ?? isExpired,
            last_probe_message: latest?.last_probe_message ?? status.message,
            site_title: latest?.site_title,
            user_title: latest?.user_title,
            user_email: latest?.user_email,
            credential_fingerprint: latest?.credential_fingerprint || fp,
            last_webhook_alert_date_key: todayKey,
            last_webhook_alert_state: status.state === 'expired' ? 'expired' : 'expiring_soon',
          });
        });
      }
    } catch {
      /* Best-effort webhook alert; never crash background monitor. */
    }
  }
}
