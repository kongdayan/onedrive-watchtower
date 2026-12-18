import { useState } from 'react';
import {
  Plus,
  Trash2,
  LoaderCircle,
  ScanSearch,
  RefreshCw,
  Save,
  Cloud,
  CheckCircle2,
  AlertCircle,
  ExternalLink,
  Eye,
  EyeOff,
} from 'lucide-react';
import type {
  AppSettings,
  DriveSourceConfig,
  DiscoveredDriveSource,
  SharePointAuthConfig,
} from '@watchtower/shared';
import { api } from '@/api/client';
import { useAppDispatch, useAppSelector } from '@/store/hooks';
import {
  fetchSettings,
  updateSettings,
  discoverSources,
  rebuildSnapshot,
} from '@/store/settingsSlice';
import { fetchRoots, toast } from '@/store/appSlice';
import { resetFinder } from '@/store/finderSlice';
import { Choice, Toggle, Empty } from '@/components/Common';
import { Button } from '@/components/ui/button';
import { Card } from '@/components/ui/card';
import { Badge } from '@/components/ui/badge';
import { Input, Textarea } from '@/components/ui/input';
import { formatCount, splitList } from '@/lib/utils';
const adapters: [DriveSourceConfig['adapter'], string][] = [
  ['macos-onedrive-dbfs', 'macOS OneDrive DBFS'],
  ['sync-engine-only', 'SyncEngine Only（跨平台）'],
  ['generic-filesystem', '通用文件系统（Windows / Google Drive / Dropbox / 本地）'],
];
const numbers = [
  ['defaultSilentDays', '默认静默天数'],
  ['hotspotWindowHours', '热点时间窗（小时）'],
  ['hotspotMinEdits', '热点最少编辑次数'],
  ['maxDiffFileSizeMb', 'Diff 上限（MB）'],
] as const;
function Field({
  label,
  value,
  onChange,
  type = 'text',
  required = false,
}: {
  label: string;
  value: string;
  onChange: (s: string) => void;
  type?: string;
  required?: boolean;
}) {
  return (
    <label className="block min-w-0 space-y-1.5 text-xs">
      {label}
      <Input
        className="mt-1.5"
        type={type}
        autoComplete={type === 'password' ? 'new-password' : 'off'}
        value={value}
        onChange={(e) => onChange(e.target.value)}
        required={required}
      />
    </label>
  );
}
function Source({
  source,
  patch,
  remove,
}: {
  source: DriveSourceConfig;
  patch: (v: Partial<DriveSourceConfig>) => void;
  remove: () => void;
}) {
  const [roots, set] = useState(source.includeRootFolders?.join(', ') ?? '');
  return (
    <Card className="space-y-4 p-5">
      <div className="heading">
        <Choice
          width="w-[min(100%,420px)]"
          label="适配器"
          value={source.adapter}
          options={adapters}
          onChange={(v) => patch({ adapter: v as DriveSourceConfig['adapter'] })}
        />
        <div className="line">
          <Toggle
            label="启用"
            checked={source.enabled}
            onChange={(enabled) => patch({ enabled })}
          />
          <Button
            type="button"
            size="icon"
            aria-label="移除数据源"
            variant="ghost"
            onClick={remove}
          >
            <Trash2 />
          </Button>
        </div>
      </div>
      <div className="grid grid-cols-2 gap-4">
        <Field
          label="数据源名称"
          required
          value={source.label}
          onChange={(label) => patch({ label })}
        />
        <Field
          label="挂载目录 · mountRootPath"
          value={source.mountRootPath ?? ''}
          required={source.enabled && source.adapter === 'generic-filesystem'}
          onChange={(mountRootPath) => patch({ mountRootPath })}
        />
        <Field
          label="OneDrive DBFS · dbfsPath"
          value={source.dbfsPath ?? ''}
          required={source.enabled && source.adapter === 'macos-onedrive-dbfs'}
          onChange={(dbfsPath) => patch({ dbfsPath })}
        />
        <Field
          label="同步数据库 · syncDbPath"
          value={source.syncDbPath ?? ''}
          required={source.enabled && source.adapter === 'sync-engine-only'}
          onChange={(syncDbPath) => patch({ syncDbPath })}
        />
      </div>
      <Field
        label="索引顶层文件夹 · 逗号分隔，留空表示全部"
        value={roots}
        onChange={(v) => {
          set(v);
          patch({ includeRootFolders: splitList(v) });
        }}
      />
    </Card>
  );
}
export function SettingsView() {
  const d = useAppDispatch();
  const { settings, discovered, discovering, rebuilding, saving, result } = useAppSelector(
    (s) => s.settings,
  );
  const scopes = useAppSelector((s) => s.app.scopes);
  const [draft, set] = useState<AppSettings>();
  const [spTesting, setSpTesting] = useState(false);
  const [spTestResult, setSpTestResult] = useState<{ ok: boolean; message: string } | null>(null);
  const [showSpCred, setShowSpCred] = useState(false);
  const config = draft ?? settings;
  if (!config)
    return (
      <Empty>
        <Button onClick={() => d(fetchSettings())}>重新加载设置</Button>
      </Empty>
    );
  const { driveSources, llm, webhook } = config;
  const sharepoint: SharePointAuthConfig = config.sharepoint ?? {
    enabled: false,
    authMode: 'cookie',
    credential: '',
  };
  const spSites = scopes.filter((s) => s.web_url && s.web_url.startsWith('https://'));
  const patch = (v: Partial<AppSettings>) => set({ ...config, ...v });
  async function testSharePoint() {
    setSpTesting(true);
    setSpTestResult(null);
    try {
      const res = await api.testSharePoint({
        siteUrl: spSites[0]?.web_url,
        sharepoint,
      });
      setSpTestResult({ ok: res.ok, message: res.message });
    } catch (e) {
      setSpTestResult({ ok: false, message: e instanceof Error ? e.message : String(e) });
    } finally {
      setSpTesting(false);
    }
  }
  function apply({
    id,
    label,
    adapter,
    mountRootPath,
    syncDbPath,
    dbfsPath,
  }: DiscoveredDriveSource) {
    const item = { id, label, adapter, mountRootPath, syncDbPath, dbfsPath, enabled: true };
    patch({
      driveSources: driveSources.some((s) => s.id === id)
        ? driveSources.map((s) => (s.id === id ? { ...s, ...item } : s))
        : [...driveSources, item],
    });
    d(toast('已应用至表单，保存后生效'));
  }
  async function discover() {
    const r = await d(discoverSources());
    if (discoverSources.fulfilled.match(r) && !r.payload.sources.length)
      d(toast('未探测到云盘，可手动添加数据源'));
  }
  async function rebuild() {
    const r = await d(rebuildSnapshot());
    if (rebuildSnapshot.fulfilled.match(r)) {
      d(fetchRoots());
      d(resetFinder());
    }
  }
  return (
    <form
      className="page max-w-6xl pt-0 xl:pt-0"
      onSubmit={async (e) => {
        e.preventDefault();
        const r = await d(updateSettings(config));
        if (updateSettings.fulfilled.match(r)) {
          set(undefined);
          d(toast('配置已保存'));
        }
      }}
    >
      <div className="heading sticky top-0 z-10 border-b bg-background py-4">
        <h2>数据源与系统配置</h2>
        <div className="line">
          {draft && <span className="sub">有未保存的更改</span>}
          <Button disabled={saving || rebuilding}>
            {saving ? <LoaderCircle className="animate-spin" /> : <Save />}保存配置
          </Button>
        </div>
      </div>
      <fieldset disabled={saving || rebuilding} className="min-w-0 space-y-4">
        <div className="heading">
          <h3>OneDrive 与云盘路径</h3>
          <div className="line">
            <Button
              type="button"
              size="sm"
              variant="outline"
              disabled={discovering}
              onClick={discover}
            >
              {discovering ? <LoaderCircle className="animate-spin" /> : <ScanSearch />}
              自动探测本机云盘数据库
            </Button>
            <Button
              type="button"
              size="sm"
              variant="outline"
              onClick={() =>
                patch({
                  driveSources: [
                    ...driveSources,
                    {
                      id: crypto.randomUUID(),
                      label: '新数据源',
                      adapter: 'generic-filesystem',
                      enabled: true,
                    },
                  ],
                })
              }
            >
              <Plus />
              添加数据源
            </Button>
          </div>
        </div>
        {discovered.map((s) => (
          <Card key={s.id} className="flex items-center justify-between gap-4 p-4">
            <div className="min-w-0 space-y-1 break-all">
              <div className="line">
                <b>{s.label}</b>
                <Badge variant={s.status === 'ready' ? 'success' : 'warning'}>{s.status}</Badge>
              </div>
              {[s.dbfsPath, s.syncDbPath, s.mountRootPath].map(
                (v, i) =>
                  v && (
                    <p className="sub" key={i}>
                      {v}
                    </p>
                  ),
              )}
              <p className="sub">
                {s.notes} {s.detectedRootFolders.join('、')}
              </p>
            </div>
            <Button type="button" variant="outline" size="sm" onClick={() => apply(s)}>
              应用此配置
            </Button>
          </Card>
        ))}
        {driveSources.map((s) => (
          <Source
            key={s.id}
            source={s}
            patch={(v) =>
              patch({ driveSources: driveSources.map((c) => (c.id === s.id ? { ...s, ...v } : c)) })
            }
            remove={() => patch({ driveSources: driveSources.filter((c) => c.id !== s.id) })}
          />
        ))}
        <div className="line">
          <Button
            type="button"
            disabled={!!draft || rebuilding}
            variant="outline"
            onClick={rebuild}
          >
            <RefreshCw className={rebuilding ? 'animate-spin' : ''} />
            立即重建目录快照
          </Button>
          <span className="sub">
            {draft
              ? '请先保存配置'
              : result
                ? formatCount(result.total_nodes) +
                  ' 个节点 · ' +
                  result.scopes.length +
                  ' 个范围 · ' +
                  result.duration_ms +
                  ' ms'
                : '使用已保存的数据源配置'}
          </span>
        </div>
        <Card className="space-y-4 p-5">
          <h3>分析与内容 Diff</h3>
          <div className="grid grid-cols-4 gap-4">
            {numbers.map(([k, t]) => (
              <label className="text-xs" key={k}>
                {t}
                <Input
                  className="mt-2"
                  type="number"
                  required
                  min="1"
                  value={config[k] || ''}
                  onChange={(e) => patch({ [k]: Number(e.target.value) })}
                />
              </label>
            ))}
          </div>
          <Toggle
            label="阅后自动释放回仅云端"
            checked={config.autoEvictAfterDiff}
            onChange={(autoEvictAfterDiff) => patch({ autoEvictAfterDiff })}
          />
        </Card>
        <Card className="space-y-4 p-5">
          <div className="heading">
            <h3 className="line">
              <Cloud className="size-4 text-sky-500" />
              SharePoint 云端历史版本（直出左右 Diff · 零本地下载）
            </h3>
            <Badge variant={sharepoint.enabled && sharepoint.credential ? 'success' : 'secondary'}>
              {sharepoint.enabled && sharepoint.credential ? '已启用' : '未配置'}
            </Badge>
          </div>
          <Toggle
            label="启用 SharePoint 官方历史版本对比（任意文件直接对比 v(N-1) vs v(N)）"
            checked={sharepoint.enabled}
            onChange={(enabled) => patch({ sharepoint: { ...sharepoint, enabled } })}
          />
          <div className="space-y-1.5 rounded-lg border bg-muted/30 p-3.5 text-xs text-muted-foreground">
            <p className="font-medium text-foreground">
              免注册企业应用配置步骤（凭证仅存本地数据库，且严格只发往官方 *.sharepoint.com）：
            </p>
            <ol className="list-decimal space-y-1 pl-4 leading-relaxed">
              <li>
                在浏览器打开并确认已登录公司 SharePoint 站点
                {spSites.length > 0 && (
                  <span className="ml-1 inline-flex flex-wrap gap-2">
                    {spSites.map((s) => (
                      <a
                        key={s.scope_key}
                        href={s.web_url}
                        target="_blank"
                        rel="noreferrer"
                        className="inline-flex items-center gap-0.5 text-primary underline underline-offset-2"
                      >
                        {s.display_name}
                        <ExternalLink className="size-3" />
                      </a>
                    ))}
                  </span>
                )}
              </li>
              <li>
                按 <code>⌥⌘I</code>（或 <code>F12</code>）打开开发者工具 → 切到 <b>Network</b> →
                刷新页面 → 点击任意一条 <code>sharepoint.com</code> 请求 → 在{' '}
                <b>Request Headers</b> 中复制整行 <code>Cookie</code> 值（含{' '}
                <code>FedAuth=...; rtFa=...</code>）
              </li>
              <li>粘贴到下方并点击「测试连接」，显示你的姓名与站点名称后保存即可。</li>
            </ol>
          </div>
          <div className="flex flex-wrap items-center gap-3">
            <Choice
              label="鉴权方式"
              width="w-60"
              value={sharepoint.authMode}
              options={[
                ['cookie', '浏览器会话 Cookie（推荐 · 免审批）'],
                ['bearer', 'OAuth Bearer Access Token'],
              ]}
              onChange={(v) =>
                patch({
                  sharepoint: { ...sharepoint, authMode: v as SharePointAuthConfig['authMode'] },
                })
              }
            />
            <Button
              type="button"
              size="sm"
              variant="outline"
              className="shrink-0"
              disabled={spTesting || !sharepoint.credential.trim()}
              onClick={() => void testSharePoint()}
            >
              {spTesting ? (
                <LoaderCircle className="size-3.5 animate-spin" />
              ) : (
                <Cloud className="size-3.5" />
              )}
              测试连接
            </Button>
            <Button
              type="button"
              size="sm"
              variant="ghost"
              className="shrink-0"
              onClick={() => setShowSpCred((v) => !v)}
            >
              {showSpCred ? <EyeOff className="size-3.5" /> : <Eye className="size-3.5" />}
              {showSpCred ? '隐藏凭证' : '明文查看'}
            </Button>
          </div>
          <label className="block space-y-1.5 text-xs">
            <span>
              {sharepoint.authMode === 'bearer'
                ? 'OAuth Bearer Access Token'
                : 'SharePoint Cookie（支持直接粘贴 Request Header 中的 Cookie 或 FedAuth=...; rtFa=...）'}
            </span>
            {showSpCred ? (
              <Textarea
                rows={3}
                className="font-mono text-xs"
                placeholder={
                  sharepoint.authMode === 'bearer'
                    ? 'eyJ0eXAiOiJKV1QiLCJhbGciOi...'
                    : 'FedAuth=...; rtFa=...'
                }
                value={sharepoint.credential}
                onChange={(e) =>
                  patch({ sharepoint: { ...sharepoint, credential: e.target.value } })
                }
              />
            ) : (
              <Input
                type="password"
                className="font-mono text-xs"
                placeholder={
                  sharepoint.authMode === 'bearer'
                    ? '粘贴 Bearer Access Token...'
                    : '粘贴浏览器 Request Headers 中的 Cookie...'
                }
                value={sharepoint.credential}
                onChange={(e) =>
                  patch({ sharepoint: { ...sharepoint, credential: e.target.value } })
                }
              />
            )}
          </label>
          {spTestResult && (
            <div
              className={
                spTestResult.ok
                  ? 'flex items-center gap-2 rounded-lg border border-emerald-500/30 bg-emerald-500/10 px-3 py-2 text-xs text-emerald-700 dark:text-emerald-300'
                  : 'flex items-center gap-2 rounded-lg border border-red-500/30 bg-red-500/10 px-3 py-2 text-xs text-red-700 dark:text-red-300'
              }
            >
              {spTestResult.ok ? (
                <CheckCircle2 className="size-4 shrink-0" />
              ) : (
                <AlertCircle className="size-4 shrink-0" />
              )}
              <span>{spTestResult.message}</span>
            </div>
          )}
        </Card>
        <Card className="space-y-4 p-5">
          <Toggle
            label="启用 OpenAI 兼容模型生成三点摘要"
            checked={llm.enabled}
            onChange={(enabled) => patch({ llm: { ...llm, enabled } })}
          />
          <p className="sub">启用后，按需分析会将文档内容发送到指定的模型服务。</p>
          <div className="grid grid-cols-3 gap-4">
            {(['baseUrl', 'model', 'apiKey'] as const).map((k) => (
              <Field
                key={k}
                label={k}
                value={llm[k]}
                required={llm.enabled && k !== 'apiKey'}
                type={k === 'apiKey' ? 'password' : k === 'baseUrl' ? 'url' : 'text'}
                onChange={(v) => patch({ llm: { ...llm, [k]: v } })}
              />
            ))}
          </div>
        </Card>
        <Card className="space-y-4 p-5">
          <Toggle
            label="启用简报 Webhook"
            checked={webhook.enabled}
            onChange={(enabled) => patch({ webhook: { ...webhook, enabled } })}
          />
          <Choice
            label="Webhook 服务"
            value={webhook.provider}
            options={[
              ['feishu', '飞书'],
              ['teams', 'Teams'],
              ['generic', '通用 Webhook'],
            ]}
            onChange={(v) =>
              patch({ webhook: { ...webhook, provider: v as typeof webhook.provider } })
            }
          />
          <Field
            label="Webhook URL"
            type="password"
            value={webhook.url}
            required={webhook.enabled}
            onChange={(url) => patch({ webhook: { ...webhook, url } })}
          />
        </Card>
      </fieldset>
    </form>
  );
}
