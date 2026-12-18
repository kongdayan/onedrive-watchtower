import type { CloudFileVersion, SharePointAuthConfig } from '@watchtower/shared';

const GUID_RE = /\{?([0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12})\}?/;
const ALLOWED_HOST_SUFFIXES = ['.sharepoint.com', '.sharepoint.cn', '.sharepoint-df.com'];
const AUTH_COOKIE_NAMES = new Set(['fedauth', 'rtfa']);

export class SharePointAuthError extends Error {
  readonly isAuthError = true;
  readonly status: number;
  constructor(message: string, status: number) {
    super(message);
    this.name = 'SharePointAuthError';
    this.status = status;
  }
}

export interface SharePointAuthObserver {
  onAuthFailure?: (message: string, status: number, config: SharePointAuthConfig) => void;
  onSetCookies?: (setCookieHeaders: string[], config: SharePointAuthConfig) => void;
}

let activeAuthObserver: SharePointAuthObserver | null = null;

export function setSharePointAuthObserver(observer: SharePointAuthObserver | null) {
  activeAuthObserver = observer;
}

export interface CredentialExpiryInfo {
  expires_at: number | null;
  expires_source: 'cookie_json' | 'fedauth_xml' | 'jwt_exp' | 'unknown';
  remaining_sec: number | null;
}

function decodeFedAuthExpiry(fedAuthValue: string): number | null {
  const candidates = [fedAuthValue.trim()];
  try {
    const decodedUri = decodeURIComponent(fedAuthValue.trim());
    if (decodedUri !== candidates[0]) candidates.push(decodedUri);
  } catch {
    /* Ignore malformed URI escape sequences. */
  }
  const FILETIME_EPOCH_OFFSET = 116444736000000000n;
  for (const cand of candidates) {
    if (!cand) continue;
    try {
      const xml = Buffer.from(cand, 'base64').toString('utf8');
      if (!xml.includes('<SP>')) continue;
      let maxSec = 0;
      for (const m of xml.matchAll(/\b(13\d{16})\b/g)) {
        const raw = m[1];
        if (!raw) continue;
        const sec = Number((BigInt(raw) - FILETIME_EPOCH_OFFSET) / 10_000_000n);
        if (sec > 1_500_000_000 && sec < 2_600_000_000 && sec > maxSec) {
          maxSec = sec;
        }
      }
      if (maxSec > 0) return maxSec;
    } catch {
      /* Ignore non-base64 FedAuth values. */
    }
  }
  return null;
}

function decodeJwtExpiry(rawToken: string): number | null {
  const clean = rawToken
    .replace(/[\r\n]+/g, ' ')
    .replace(/^Bearer\s+/i, '')
    .trim();
  const parts = clean.split('.');
  if (parts.length < 2 || !parts[1]) return null;
  try {
    const json = Buffer.from(parts[1], 'base64url').toString('utf8');
    const payload = JSON.parse(json) as { exp?: unknown };
    if (typeof payload.exp === 'number' && Number.isFinite(payload.exp) && payload.exp > 1_000_000_000) {
      return Math.floor(payload.exp);
    }
  } catch {
    /* Not a valid JWT payload. */
  }
  return null;
}

/**
 * Parses credential expiry purely locally (zero network calls) from:
 * 1) Bearer JWT `exp` claim
 * 2) Cookie-Editor JSON `expirationDate` on `FedAuth` / `rtFa`
 * 3) Embedded Windows FILETIME expiry inside `FedAuth` Base64 `<SP>` XML
 */
export function inspectSharePointCredentialExpiry(
  config: SharePointAuthConfig | undefined,
  nowSec = Math.floor(Date.now() / 1000),
): CredentialExpiryInfo {
  const raw = config?.credential?.trim() ?? '';
  if (!raw) return { expires_at: null, expires_source: 'unknown', remaining_sec: null };

  if (config?.authMode === 'bearer') {
    const exp = decodeJwtExpiry(raw);
    if (exp !== null) {
      return { expires_at: exp, expires_source: 'jwt_exp', remaining_sec: exp - nowSec };
    }
    return { expires_at: null, expires_source: 'unknown', remaining_sec: null };
  }

  let fedAuthValue = '';
  if (raw.startsWith('[')) {
    try {
      const parsed: unknown = JSON.parse(raw);
      if (Array.isArray(parsed)) {
        const expList: number[] = [];
        for (const item of parsed) {
          if (!item || typeof item !== 'object') continue;
          const rec = item as Record<string, unknown>;
          const name = typeof rec.name === 'string' ? rec.name.trim() : '';
          const lower = name.toLowerCase();
          const value = typeof rec.value === 'string' ? rec.value : '';
          const domain = typeof rec.domain === 'string' ? rec.domain.toLowerCase() : '';
          if (domain && !domain.includes('sharepoint')) continue;
          if (lower === 'fedauth' && value) fedAuthValue = value;
          if (
            AUTH_COOKIE_NAMES.has(lower) &&
            typeof rec.expirationDate === 'number' &&
            Number.isFinite(rec.expirationDate) &&
            rec.expirationDate > 1_000_000_000
          ) {
            expList.push(Math.floor(rec.expirationDate));
          }
        }
        if (expList.length) {
          const earliest = Math.min(...expList);
          return {
            expires_at: earliest,
            expires_source: 'cookie_json',
            remaining_sec: earliest - nowSec,
          };
        }
      }
    } catch {
      /* Fall back to raw cookie string extraction. */
    }
  }

  if (!fedAuthValue) {
    const m = /(?:^|;\s*)FedAuth=([^;\r\n]+)/i.exec(raw.replace(/^Cookie:\s*/i, ''));
    if (m?.[1]) fedAuthValue = m[1].trim();
  }
  if (fedAuthValue) {
    const xmlExp = decodeFedAuthExpiry(fedAuthValue);
    if (xmlExp !== null) {
      return {
        expires_at: xmlExp,
        expires_source: 'fedauth_xml',
        remaining_sec: xmlExp - nowSec,
      };
    }
  }
  return { expires_at: null, expires_source: 'unknown', remaining_sec: null };
}

/**
 * Merges refreshed `FedAuth` / `rtFa` values from SharePoint `Set-Cookie` response headers
 * back into the user's stored credential (preserving Cookie-Editor JSON or raw Cookie string format).
 */
export function mergeRenewedSetCookies(
  rawCredential: string,
  setCookieHeaders: string[],
  nowSec = Math.floor(Date.now() / 1000),
): { updated: boolean; credential: string; names: string[] } {
  const updates = new Map<string, { name: string; value: string; expiresAt?: number }>();
  for (const header of setCookieHeaders) {
    const segments = header.split(';').map((s) => s.trim()).filter(Boolean);
    const first = segments[0];
    if (!first) continue;
    const eq = first.indexOf('=');
    if (eq <= 0) continue;
    const name = first.slice(0, eq).trim();
    const value = first.slice(eq + 1).trim();
    const lower = name.toLowerCase();
    if (!AUTH_COOKIE_NAMES.has(lower) || !value || value.toLowerCase() === 'deleted') continue;

    let expiresAt: number | undefined;
    let revoked = false;
    for (const attr of segments.slice(1)) {
      const aEq = attr.indexOf('=');
      if (aEq <= 0) continue;
      const k = attr.slice(0, aEq).trim().toLowerCase();
      const v = attr.slice(aEq + 1).trim();
      if (k === 'max-age') {
        const secs = Number(v);
        if (Number.isFinite(secs)) {
          if (secs <= 0) revoked = true;
          else expiresAt = nowSec + Math.floor(secs);
        }
      } else if (k === 'expires') {
        const ms = Date.parse(v);
        if (Number.isFinite(ms)) {
          const sec = Math.floor(ms / 1000);
          if (sec <= nowSec) revoked = true;
          else expiresAt = sec;
        }
      }
    }
    if (!revoked) {
      updates.set(lower, { name, value, expiresAt });
    }
  }
  if (!updates.size) return { updated: false, credential: rawCredential, names: [] };

  const trimmed = rawCredential.trim();
  const changedNames: string[] = [];

  if (trimmed.startsWith('[')) {
    try {
      const parsed: unknown = JSON.parse(trimmed);
      if (Array.isArray(parsed)) {
        const arr = parsed.map((entry) =>
          entry && typeof entry === 'object' ? { ...(entry as Record<string, unknown>) } : entry,
        );
        for (const [lower, upd] of updates) {
          const existing = arr.find(
            (e) =>
              e &&
              typeof e === 'object' &&
              typeof (e as Record<string, unknown>).name === 'string' &&
              String((e as Record<string, unknown>).name).trim().toLowerCase() === lower,
          ) as Record<string, unknown> | undefined;
          if (existing) {
            if (existing.value !== upd.value || (upd.expiresAt && existing.expirationDate !== upd.expiresAt)) {
              existing.value = upd.value;
              if (upd.expiresAt) {
                existing.expirationDate = upd.expiresAt;
                existing.session = false;
              }
              changedNames.push(upd.name);
            }
          } else {
            arr.push({
              domain: '.sharepoint.com',
              name: upd.name,
              path: '/',
              secure: true,
              httpOnly: true,
              session: !upd.expiresAt,
              ...(upd.expiresAt ? { expirationDate: upd.expiresAt } : {}),
              value: upd.value,
            });
            changedNames.push(upd.name);
          }
        }
        if (changedNames.length) {
          return {
            updated: true,
            credential: JSON.stringify(arr, null, 2),
            names: changedNames,
          };
        }
        return { updated: false, credential: rawCredential, names: [] };
      }
    } catch {
      /* Fall back to raw Cookie string merge. */
    }
  }

  const cleanRaw = trimmed.replace(/[\r\n]+/g, ' ').replace(/^Cookie:\s*/i, '');
  const parts = cleanRaw
    .split(';')
    .map((p) => p.trim())
    .filter(Boolean);
  const seen = new Set<string>();
  const nextParts: string[] = [];
  for (const part of parts) {
    const eq = part.indexOf('=');
    if (eq <= 0) {
      nextParts.push(part);
      continue;
    }
    const name = part.slice(0, eq).trim();
    const val = part.slice(eq + 1).trim();
    const lower = name.toLowerCase();
    const upd = updates.get(lower);
    if (upd) {
      seen.add(lower);
      if (val !== upd.value) changedNames.push(upd.name);
      nextParts.push(`${name}=${upd.value}`);
    } else {
      nextParts.push(part);
    }
  }
  for (const [lower, upd] of updates) {
    if (!seen.has(lower)) {
      changedNames.push(upd.name);
      nextParts.push(`${upd.name}=${upd.value}`);
    }
  }
  if (!changedNames.length) return { updated: false, credential: rawCredential, names: [] };
  return { updated: true, credential: nextParts.join('; '), names: changedNames };
}

export function extractSharePointGuid(etag: string | null | undefined): string | null {
  if (!etag) return null;
  const match = GUID_RE.exec(etag);
  return match?.[1] ? match[1].toLowerCase() : null;
}

export function validateSharePointSiteUrl(rawUrl: string): URL {
  const parsed = URL.parse(rawUrl.trim().replace(/\/+$/, ''));
  if (!parsed || parsed.protocol !== 'https:' || parsed.username || parsed.password) {
    throw new Error('SharePoint 站点地址无效，必须为 HTTPS 地址');
  }
  const host = parsed.hostname.toLowerCase();
  if (!ALLOWED_HOST_SUFFIXES.some((suffix) => host.endsWith(suffix))) {
    throw new Error(`出于安全限制，仅允许连接官方 SharePoint 域名（当前：${host}）`);
  }
  return parsed;
}

function parseCookieInput(raw: string): string {
  const trimmed = raw.trim();
  if (trimmed.startsWith('[')) {
    try {
      const parsed: unknown = JSON.parse(trimmed);
      if (Array.isArray(parsed)) {
        const pairs: string[] = [];
        for (const item of parsed) {
          if (!item || typeof item !== 'object') continue;
          const rec = item as Record<string, unknown>;
          const name = typeof rec.name === 'string' ? rec.name.trim() : '';
          const value = typeof rec.value === 'string' ? rec.value : '';
          const domain = typeof rec.domain === 'string' ? rec.domain.toLowerCase() : '';
          if (!name || !value) continue;
          if (domain && !domain.includes('sharepoint')) continue;
          pairs.push(`${name}=${value}`);
        }
        if (pairs.length) return pairs.join('; ');
      }
    } catch {
      /* Fall back to raw Cookie header parsing. */
    }
  }
  return trimmed
    .replace(/[\r\n]+/g, ' ')
    .replace(/^Cookie:\s*/i, '')
    .trim();
}

export function buildAuthHeaders(config: SharePointAuthConfig): Record<string, string> {
  const raw = config.credential.trim();
  if (!raw) throw new Error('尚未配置 SharePoint 登录凭证（Cookie 或 Bearer Token）');
  if (config.authMode === 'bearer') {
    const token = raw
      .replace(/[\r\n]+/g, ' ')
      .replace(/^Bearer\s+/i, '')
      .trim();
    if (!token) throw new Error('Bearer Token 为空');
    return { Authorization: `Bearer ${token}` };
  }
  const cookie = parseCookieInput(raw);
  if (!cookie) throw new Error('SharePoint Cookie 为空或未能从 JSON 中解析出有效 Cookie');
  return { Cookie: cookie };
}

function parseIsoTimestamp(value: unknown): number {
  if (typeof value !== 'string' || !value) return 0;
  const ms = Date.parse(value);
  return Number.isFinite(ms) ? Math.floor(ms / 1000) : 0;
}

function authErrorMessage(status: number, location?: string | null): string {
  if (status === 301 || status === 302 || status === 303 || status === 307 || status === 308) {
    if (location && /login\.microsoftonline|login\.live|_forms|authenticate/i.test(location)) {
      return 'SharePoint 登录态已过期，请重新从浏览器复制 Cookie 或更新 Token';
    }
    return `SharePoint 返回重定向（HTTP ${status}），请检查站点地址与登录态`;
  }
  if (status === 401 || status === 403) {
    return `SharePoint 鉴权失败（HTTP ${status}），请检查 Cookie / Token 是否有效或已过期`;
  }
  if (status === 404) {
    return '云端未找到该文件或历史版本（文件可能已删除或无权限访问）';
  }
  return `SharePoint 请求失败（HTTP ${status}）`;
}

async function spFetch(
  targetUrl: string,
  expectedOrigin: string,
  config: SharePointAuthConfig,
  accept = 'application/json;odata=nometadata',
  timeoutMs = 20_000,
): Promise<Response> {
  const parsed = URL.parse(targetUrl);
  if (!parsed || parsed.origin !== expectedOrigin) {
    throw new Error('拒绝向非同源地址发送 SharePoint 凭证');
  }
  const headers: Record<string, string> = {
    ...buildAuthHeaders(config),
    Accept: accept,
  };
  let response: Response;
  try {
    response = await fetch(parsed.href, {
      method: 'GET',
      headers,
      redirect: 'manual',
      signal: AbortSignal.timeout(timeoutMs),
    });
  } catch (error) {
    const msg = error instanceof Error ? error.message : '网络异常';
    throw new Error(`无法连接 SharePoint：${msg}`);
  }
  if (response.status >= 300 && response.status < 400) {
    const loc = response.headers.get('location');
    const msg = authErrorMessage(response.status, loc);
    if (loc && /login\.microsoftonline|login\.live|_forms|authenticate/i.test(loc)) {
      activeAuthObserver?.onAuthFailure?.(msg, response.status, config);
      throw new SharePointAuthError(msg, response.status);
    }
    throw new Error(msg);
  }
  if (!response.ok) {
    const msg = authErrorMessage(response.status);
    if (response.status === 401 || response.status === 403) {
      activeAuthObserver?.onAuthFailure?.(msg, response.status, config);
      throw new SharePointAuthError(msg, response.status);
    }
    throw new Error(msg);
  }
  if (config.authMode === 'cookie') {
    const setCookies =
      typeof response.headers.getSetCookie === 'function'
        ? response.headers.getSetCookie()
        : response.headers.get('set-cookie')
          ? [response.headers.get('set-cookie')!]
          : [];
    if (setCookies.length) {
      activeAuthObserver?.onSetCookies?.(setCookies, config);
    }
  }
  return response;
}

async function readBoundedBuffer(response: Response, maxBytes: number): Promise<Buffer> {
  const contentLength = Number(response.headers.get('content-length'));
  if (Number.isFinite(contentLength) && contentLength > maxBytes) {
    throw new Error(`云端历史版本超过大小限制（${Math.round(maxBytes / 1048576)} MB）`);
  }
  if (!response.body) {
    const buf = Buffer.from(await response.arrayBuffer());
    if (buf.length > maxBytes) {
      throw new Error(`云端历史版本超过大小限制（${Math.round(maxBytes / 1048576)} MB）`);
    }
    return buf;
  }
  const reader = response.body.getReader();
  const chunks: Buffer[] = [];
  let total = 0;
  try {
    for (;;) {
      const { done, value } = await reader.read();
      if (done) break;
      if (!value) continue;
      total += value.byteLength;
      if (total > maxBytes) {
        await reader.cancel();
        throw new Error(`云端历史版本超过大小限制（${Math.round(maxBytes / 1048576)} MB）`);
      }
      chunks.push(Buffer.from(value.buffer, value.byteOffset, value.byteLength));
    }
  } finally {
    reader.releaseLock();
  }
  return Buffer.concat(chunks, total);
}

function unwrapOData(raw: unknown): Record<string, unknown> {
  if (!raw || typeof raw !== 'object') return {};
  const obj = raw as Record<string, unknown>;
  if (obj.d && typeof obj.d === 'object') return obj.d as Record<string, unknown>;
  return obj;
}

function unwrapODataList(raw: unknown): Record<string, unknown>[] {
  const obj = unwrapOData(raw);
  const list = Array.isArray(obj.value)
    ? obj.value
    : Array.isArray(obj.results)
      ? obj.results
      : [];
  return list.filter((item): item is Record<string, unknown> => Boolean(item && typeof item === 'object'));
}

export async function testSharePointConnection(
  siteUrl: string,
  config: SharePointAuthConfig,
): Promise<{
  ok: boolean;
  auth_failed?: boolean;
  site_title?: string;
  user_title?: string;
  user_email?: string;
  message: string;
}> {
  try {
    const site = validateSharePointSiteUrl(siteUrl);
    const base = site.href.replace(/\/+$/, '');
    const webRes = await spFetch(
      `${base}/_api/web?$select=Title,Url`,
      site.origin,
      config,
      'application/json;odata=nometadata',
      15_000,
    );
    const webData = unwrapOData(await webRes.json());
    const siteTitle = typeof webData.Title === 'string' ? webData.Title : site.pathname;

    let userTitle = '';
    let userEmail = '';
    try {
      const userRes = await spFetch(
        `${base}/_api/web/currentuser?$select=Title,Email`,
        site.origin,
        config,
        'application/json;odata=nometadata',
        10_000,
      );
      const userData = unwrapOData(await userRes.json());
      userTitle = typeof userData.Title === 'string' ? userData.Title : '';
      userEmail = typeof userData.Email === 'string' ? userData.Email : '';
    } catch {
      /* Some minimal scopes disallow currentuser even when file reads work. */
    }

    return {
      ok: true,
      site_title: siteTitle,
      user_title: userTitle || undefined,
      user_email: userEmail || undefined,
      message: `已连接 SharePoint 站点「${siteTitle}」${userTitle ? `（当前账号：${userTitle}）` : ''}`,
    };
  } catch (error) {
    return {
      ok: false,
      auth_failed: error instanceof SharePointAuthError,
      message: error instanceof Error ? error.message : 'SharePoint 连接测试失败',
    };
  }
}

export async function listSharePointVersions(
  siteUrl: string,
  guid: string,
  config: SharePointAuthConfig,
): Promise<CloudFileVersion[]> {
  const site = validateSharePointSiteUrl(siteUrl);
  const cleanGuid = extractSharePointGuid(guid);
  if (!cleanGuid) throw new Error('无效的 SharePoint 文件 GUID');
  const base = site.href.replace(/\/+$/, '');

  const [currentRes, versionsRes] = await Promise.all([
    spFetch(
      `${base}/_api/web/GetFileById('${cleanGuid}')?$select=UIVersionLabel,TimeLastModified,Length,Name,ServerRelativeUrl,ModifiedBy/Title,Author/Title&$expand=ModifiedBy,Author`,
      site.origin,
      config,
    ),
    spFetch(
      `${base}/_api/web/GetFileById('${cleanGuid}')/Versions?$select=ID,VersionLabel,Created,Size,CheckInComment,IsCurrentVersion,Url,CreatedBy/Title,CreatedBy/Email&$expand=CreatedBy`,
      site.origin,
      config,
    ),
  ]);

  const currentData = unwrapOData(await currentRes.json());
  const modifiedByObj = currentData.ModifiedBy as Record<string, unknown> | undefined;
  const authorObj = currentData.Author as Record<string, unknown> | undefined;
  const currentModifier =
    (typeof modifiedByObj?.Title === 'string' && modifiedByObj.Title) ||
    (typeof authorObj?.Title === 'string' && authorObj.Title) ||
    '';
  const currentVersion: CloudFileVersion = {
    id: 'current',
    version_label:
      typeof currentData.UIVersionLabel === 'string' && currentData.UIVersionLabel
        ? currentData.UIVersionLabel
        : '当前版本',
    is_current: true,
    created_at: parseIsoTimestamp(currentData.TimeLastModified),
    size: Number(currentData.Length) || 0,
    modified_by: currentModifier,
    comment: '当前最新版本',
    url: typeof currentData.ServerRelativeUrl === 'string' ? currentData.ServerRelativeUrl : undefined,
  };

  const history = unwrapODataList(await versionsRes.json())
    .filter((v) => !v.IsCurrentVersion)
    .map((v): CloudFileVersion => {
      const createdBy = v.CreatedBy as Record<string, unknown> | undefined;
      return {
        id: String(v.ID ?? ''),
        version_label: String(v.VersionLabel ?? v.ID ?? ''),
        is_current: false,
        created_at: parseIsoTimestamp(v.Created),
        size: Number(v.Size) || 0,
        modified_by:
          typeof createdBy?.Title === 'string'
            ? createdBy.Title
            : typeof createdBy?.Email === 'string'
              ? createdBy.Email
              : '',
        comment: typeof v.CheckInComment === 'string' ? v.CheckInComment : '',
        url: typeof v.Url === 'string' ? v.Url : undefined,
      };
    })
    .filter((v) => v.id.length > 0)
    .sort((a, b) => Number(b.id) - Number(a.id) || b.created_at - a.created_at);

  return [currentVersion, ...history];
}

export async function downloadSharePointVersionBuffer(
  siteUrl: string,
  guid: string,
  version: CloudFileVersion,
  config: SharePointAuthConfig,
  maxBytes: number,
): Promise<Buffer> {
  const site = validateSharePointSiteUrl(siteUrl);
  const cleanGuid = extractSharePointGuid(guid);
  if (!cleanGuid) throw new Error('无效的 SharePoint 文件 GUID');
  const base = site.href.replace(/\/+$/, '');

  if (version.is_current || version.id === 'current') {
    const res = await spFetch(
      `${base}/_api/web/GetFileById('${cleanGuid}')/$value`,
      site.origin,
      config,
      '*/*',
      30_000,
    );
    return readBoundedBuffer(res, maxBytes);
  }

  const numericId = Number(version.id);
  if (!Number.isSafeInteger(numericId) || numericId <= 0) {
    throw new Error('无效的 SharePoint 历史版本 ID');
  }

  // Primary official SharePoint REST endpoint for historical version binary stream.
  try {
    const res = await spFetch(
      `${base}/_api/web/GetFileById('${cleanGuid}')/Versions(${numericId})/$value`,
      site.origin,
      config,
      '*/*',
      30_000,
    );
    return await readBoundedBuffer(res, maxBytes);
  } catch (primaryError) {
    // Fallback to SharePoint _vti_history relative URL when provided by Versions metadata.
    if (!version.url) throw primaryError;
    const rel = version.url.replace(/^\/+/, '');
    const fallbackUrl = rel.startsWith('teams/') || rel.startsWith('sites/') || rel.startsWith('personal/')
      ? `${site.origin}/${rel}`
      : `${base}/${rel}`;
    const res = await spFetch(fallbackUrl, site.origin, config, '*/*', 30_000);
    return readBoundedBuffer(res, maxBytes);
  }
}
