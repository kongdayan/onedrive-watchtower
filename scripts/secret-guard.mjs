#!/usr/bin/env node
import { execFileSync } from 'node:child_process';
import { existsSync, readFileSync } from 'node:fs';
import { userInfo } from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const REPO_ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const LOCAL_CONFIG_NAME = '.secret-guard.local.json';

const SAFE_SHAREPOINT_TENANTS = new Set([
  'contoso',
  'contoso-my',
  'acme',
  'acme-my',
  'example',
  'example-my',
  'microsoft',
  'microsoft-my',
  'tenant',
  'tenant-my',
  'yourcompany',
  'yourcompany-my',
  'company',
  'company-my',
  'demo',
  'demo-my',
  'test',
  'test-my',
  'org',
  'org-my',
]);

const SAFE_HOME_USERNAMES = new Set([
  'user',
  'username',
  'yourname',
  'your-name',
  'your_user',
  'demo',
  'test',
  'alice',
  'bob',
  'carol',
  'runner',
  'vscode',
  'root',
  'admin',
  'developer',
  'example',
]);

const IGNORED_CONTENT_PATHS = new Set([
  'pnpm-lock.yaml',
  'package-lock.json',
  'yarn.lock',
  'scripts/secret-guard.mjs',
  '.secret-guard.local.example.json',
]);

const FORBIDDEN_FILE_RULES = [
  {
    id: 'forbidden-db-file',
    label: '禁止提交本地 SQLite 数据库或运行数据目录',
    test: (filePath) =>
      /(^|\/)data\//i.test(filePath) ||
      /\.(db|sqlite|sqlite3|db-wal|db-shm)$/i.test(filePath) ||
      /(^|\/)\.watcher_cursor\.json$/i.test(filePath),
  },
  {
    id: 'forbidden-env-file',
    label: '禁止提交 .env 环境配置文件（请改用 .env.example）',
    test: (filePath) =>
      /(^|\/)\.env($|\.)/i.test(filePath) && !/(^|\/)\.env\.(example|sample|template)$/i.test(filePath),
  },
  {
    id: 'forbidden-key-file',
    label: '禁止提交私钥 / 证书 / Cookie 导出文件',
    test: (filePath) =>
      /\.(pem|key|p12|pfx|jks|keystore)$/i.test(filePath) ||
      /(^|\/)(id_rsa|id_ed25519|id_ecdsa)(\.pub)?$/i.test(filePath) ||
      /(^|\/)[^/]*(cookie|cookies|secret|secrets|credential|credentials)[^/]*\.json$/i.test(
        filePath,
      ) &&
        !filePath.endsWith('.example.json') &&
        !filePath.endsWith('.sample.json'),
  },
  {
    id: 'forbidden-local-guard',
    label: '禁止提交本机私有敏感词清单 (.secret-guard.local.json)',
    test: (filePath) => filePath === LOCAL_CONFIG_NAME || filePath.endsWith('/' + LOCAL_CONFIG_NAME),
  },
];

const CONTENT_RULES = [
  {
    id: 'private-key',
    label: '检测到私钥 PEM 内容',
    regex: /-----BEGIN [A-Z0-9 ]*PRIVATE KEY-----/g,
  },
  {
    id: 'openai-anthropic-key',
    label: '检测到疑似 OpenAI / Anthropic / DeepSeek API Key',
    regex: /\bsk-(?:proj-|ant-|live-|test-)?[A-Za-z0-9_-]{20,}\b/g,
  },
  {
    id: 'google-api-key',
    label: '检测到疑似 Google / Gemini API Key',
    regex: /\bAIza[0-9A-Za-z_-]{35}\b/g,
  },
  {
    id: 'aws-access-key',
    label: '检测到疑似 AWS Access Key ID',
    regex: /\b(?:AKIA|ASIA)[0-9A-Z]{16}\b/g,
  },
  {
    id: 'github-token',
    label: '检测到疑似 GitHub Personal Access Token',
    regex: /\b(?:gh[pousr]_[A-Za-z0-9_]{30,}|github_pat_[A-Za-z0-9_]{30,})\b/g,
  },
  {
    id: 'gitlab-token',
    label: '检测到疑似 GitLab Token',
    regex: /\bglpat-[A-Za-z0-9_-]{20,}\b/g,
  },
  {
    id: 'slack-token',
    label: '检测到疑似 Slack Token',
    regex: /\bxox[baprs]-[0-9A-Za-z-]{10,}\b/g,
  },
  {
    id: 'sharepoint-cookie-value',
    label: '检测到真实 SharePoint 登录 Cookie（FedAuth / rtFa / SPA_RT）',
    regex: /\b(?:FedAuth|rtFa|SPA_RT)=[A-Za-z0-9+/=%._-]{24,}/gi,
  },
  {
    id: 'raw-jwt',
    label: '检测到硬编码 JWT Token',
    regex: /\beyJ[A-Za-z0-9_-]{12,}\.eyJ[A-Za-z0-9_-]{12,}\.[A-Za-z0-9_-]{12,}\b/g,
  },
  {
    id: 'bearer-token',
    label: '检测到硬编码 Bearer Token',
    regex: /\bBearer\s+[A-Za-z0-9._~+/-]{28,}=*\b/g,
  },
  {
    id: 'real-webhook-url',
    label: '检测到真实 Webhook 回调 URL（Teams / Power Automate / Slack）',
    regex:
      /https?:\/\/(?:[^\s"'`]*logic\.azure\.com(?::\d+)?\/workflows\/[0-9a-f]{16,}|[^\s"'`]*webhook\.office\.com\/webhookb2\/[0-9a-f-]{20,}|hooks\.slack\.com\/services\/T[A-Z0-9]{6,}\/B[A-Z0-9]{6,}\/[A-Za-z0-9]{16,})/gi,
  },
];

function maskValue(raw) {
  const clean = String(raw).replace(/\s+/g, ' ').trim();
  if (clean.length <= 12) return clean.slice(0, 4) + '***';
  return `${clean.slice(0, 6)}***${clean.slice(-4)}`;
}

function escapeRegex(text) {
  return text.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

export function loadLocalGuardConfig(rootDir = REPO_ROOT) {
  const cfgPath = path.join(rootDir, LOCAL_CONFIG_NAME);
  if (!existsSync(cfgPath)) return { extraTerms: [], extraRegexes: [] };
  try {
    const parsed = JSON.parse(readFileSync(cfgPath, 'utf8'));
    return {
      extraTerms: Array.isArray(parsed.extraTerms)
        ? parsed.extraTerms.filter((t) => typeof t === 'string' && t.trim().length >= 3)
        : [],
      extraRegexes: Array.isArray(parsed.extraRegexes)
        ? parsed.extraRegexes.filter((r) => typeof r === 'string' && r.trim().length > 0)
        : [],
    };
  } catch (error) {
    console.warn(`[secret-guard] 无法解析 ${LOCAL_CONFIG_NAME}:`, error instanceof Error ? error.message : error);
    return { extraTerms: [], extraRegexes: [] };
  }
}

export function checkFilePath(filePath) {
  const normalized = filePath.replace(/\\/g, '/');
  const hits = [];
  for (const rule of FORBIDDEN_FILE_RULES) {
    if (rule.test(normalized)) {
      hits.push({
        file: normalized,
        line: 0,
        ruleId: rule.id,
        label: rule.label,
        sample: normalized,
      });
    }
  }
  return hits;
}

export function scanFileContent(filePath, content, options = {}) {
  const normalized = filePath.replace(/\\/g, '/');
  if (IGNORED_CONTENT_PATHS.has(normalized)) return [];
  if (content.includes('\0')) return [];

  const hits = [];
  const lines = content.split(/\r?\n/);

  // 1. Multi-line Cookie-Editor JSON detection ("name": "FedAuth"|"rtFa"|"SPA_RT" with long value)
  if (/["']name["']\s*:\s*["'](?:FedAuth|rtFa|SPA_RT)["']/i.test(content)) {
    const jsonCookieRe =
      /\{[^{}]{0,600}["']name["']\s*:\s*["'](FedAuth|rtFa|SPA_RT)["'][^{}]{0,600}["']value["']\s*:\s*["']([^"']{24,})["'][^{}]{0,600}\}/gi;
    for (const m of content.matchAll(jsonCookieRe)) {
      const idx = m.index ?? 0;
      const lineNo = content.slice(0, idx).split(/\r?\n/).length;
      const lineText = lines[lineNo - 1] ?? '';
      if (lineText.includes('secret-guard:allow')) continue;
      hits.push({
        file: normalized,
        line: lineNo,
        ruleId: 'cookie-editor-json',
        label: `检测到 Cookie-Editor 导出的真实 ${m[1]} 凭证`,
        sample: `${m[1]}=${maskValue(m[2] ?? '')}`,
      });
    }
  }

  const runtimeUsername =
    options.currentUsername !== undefined
      ? options.currentUsername
      : (() => {
          try {
            return userInfo().username || '';
          } catch {
            return '';
          }
        })();

  const userTokenRegex =
    runtimeUsername &&
    runtimeUsername.length >= 4 &&
    !SAFE_HOME_USERNAMES.has(runtimeUsername.toLowerCase())
      ? new RegExp(`(?<![A-Za-z0-9])${escapeRegex(runtimeUsername)}(?![A-Za-z0-9])`, 'gi')
      : null;

  const extraTermRules = (options.extraTerms ?? []).map((term, i) => ({
    id: `local-term-${i + 1}`,
    label: '命中本机自定义敏感词规则（.secret-guard.local.json）',
    regex: new RegExp(escapeRegex(term), 'gi'),
  }));
  const extraRegexRules = (options.extraRegexes ?? []).flatMap((pattern, i) => {
    try {
      return [
        {
          id: `local-regex-${i + 1}`,
          label: '命中本机自定义正则规则（.secret-guard.local.json）',
          regex: new RegExp(pattern, 'gi'),
        },
      ];
    } catch {
      return [];
    }
  });

  const sharepointUrlRe = /https?:\/\/([a-z0-9-]+)\.sharepoint\.(?:com|cn)\b/gi;
  const homePathRe = /(?:\/Users\/|\/home\/|[A-Za-z]:\\+Users\\+)([A-Za-z0-9._-]{2,})/g;
  const secretAssignRe =
    /\b(?:api[_-]?key|secret[_-]?key|client[_-]?secret|access[_-]?token|refresh[_-]?token|password|credential)\b\s*[:=]\s*(['"`])([^'"`\r\n]{20,})\1/gi;

  for (let i = 0; i < lines.length; i += 1) {
    const line = lines[i] ?? '';
    const lineNo = i + 1;
    if (!line.trim() || line.includes('secret-guard:allow')) continue;

    for (const rule of CONTENT_RULES) {
      rule.regex.lastIndex = 0;
      for (const m of line.matchAll(rule.regex)) {
        hits.push({
          file: normalized,
          line: lineNo,
          ruleId: rule.id,
          label: rule.label,
          sample: maskValue(m[0]),
        });
      }
    }

    // Non-placeholder SharePoint tenant URLs
    sharepointUrlRe.lastIndex = 0;
    for (const m of line.matchAll(sharepointUrlRe)) {
      const tenant = (m[1] ?? '').toLowerCase();
      if (!tenant || SAFE_SHAREPOINT_TENANTS.has(tenant)) continue;
      hits.push({
        file: normalized,
        line: lineNo,
        ruleId: 'real-sharepoint-tenant',
        label: '检测到非占位符的真实 SharePoint 企业租户域名（测试请改用 contoso / acme / example）',
        sample: maskValue(m[0]),
      });
    }

    // Personal absolute home directory paths
    homePathRe.lastIndex = 0;
    for (const m of line.matchAll(homePathRe)) {
      const user = (m[1] ?? '').toLowerCase();
      if (!user || /^\.+$/.test(user) || SAFE_HOME_USERNAMES.has(user)) continue;
      hits.push({
        file: normalized,
        line: lineNo,
        ruleId: 'personal-home-path',
        label: '检测到包含本机用户名的绝对路径（请改用 os.homedir() 或占位符）',
        sample: maskValue(m[0]),
      });
    }

    // Hardcoded secret assignment literals (skip obvious placeholders & URLs)
    secretAssignRe.lastIndex = 0;
    for (const m of line.matchAll(secretAssignRe)) {
      const val = (m[2] ?? '').trim();
      if (
        !val ||
        val.includes('...') ||
        val.includes('${') ||
        /^https?:\/\//i.test(val) ||
        /^[\u4e00-\u9fa5\s·，。！？（）、：]+$/.test(val) ||
        /^(?:placeholder|example|dummy|sample|test|mock|fake|your[-_])/i.test(val) ||
        /\s{2,}/.test(val) ||
        /\s/.test(val) && !/^(?:Bearer|Basic|FedAuth|rtFa)/i.test(val)
      ) {
        continue;
      }
      hits.push({
        file: normalized,
        line: lineNo,
        ruleId: 'hardcoded-secret-literal',
        label: '检测到疑似硬编码密钥/凭证赋值',
        sample: maskValue(val),
      });
    }

    // Dynamic current OS username match (zero hardcoding in repo!)
    if (userTokenRegex) {
      userTokenRegex.lastIndex = 0;
      for (const m of line.matchAll(userTokenRegex)) {
        hits.push({
          file: normalized,
          line: lineNo,
          ruleId: 'current-os-username',
          label: '检测到当前本机系统用户名',
          sample: maskValue(m[0]),
        });
      }
    }

    for (const rule of [...extraTermRules, ...extraRegexRules]) {
      rule.regex.lastIndex = 0;
      for (const m of line.matchAll(rule.regex)) {
        hits.push({
          file: normalized,
          line: lineNo,
          ruleId: rule.id,
          label: rule.label,
          sample: maskValue(m[0]),
        });
      }
    }
  }

  return hits;
}

function git(args, cwd = REPO_ROOT) {
  return execFileSync('git', args, {
    cwd,
    encoding: 'utf8',
    maxBuffer: 32 * 1024 * 1024,
  });
}

function listTargetFiles(mode) {
  const output =
    mode === 'staged'
      ? git(['diff', '--cached', '--name-only', '--diff-filter=ACMR', '-z'])
      : git(['ls-files', '-z']);
  return output.split('\0').filter(Boolean);
}

function readTargetFile(filePath, mode) {
  if (mode === 'staged') {
    return execFileSync('git', ['show', `:${filePath}`], {
      cwd: REPO_ROOT,
      maxBuffer: 32 * 1024 * 1024,
    });
  }
  const full = path.join(REPO_ROOT, filePath);
  if (!existsSync(full)) return null;
  return readFileSync(full);
}

function runCli() {
  const args = new Set(process.argv.slice(2));
  const mode = args.has('--all') ? 'all' : 'staged';
  const localCfg = loadLocalGuardConfig(REPO_ROOT);
  const files = listTargetFiles(mode);
  const allHits = [];

  for (const filePath of files) {
    allHits.push(...checkFilePath(filePath));
    const buf = readTargetFile(filePath, mode);
    if (!buf || buf.length > 5 * 1024 * 1024) continue;
    // Skip binary buffers quickly
    if (buf.subarray(0, Math.min(buf.length, 8192)).includes(0)) continue;
    const text = buf.toString('utf8');
    allHits.push(...scanFileContent(filePath, text, localCfg));
  }

  if (allHits.length === 0) {
    console.log(
      `[secret-guard] 通过（模式: ${mode}，已检查 ${files.length} 个文件，未发现密钥、敏感路径或企业租户硬编码）`,
    );
    return;
  }

  console.error(`\n[secret-guard] 提交已拦截：发现 ${allHits.length} 处潜在敏感信息 / 违规文件：\n`);
  for (const hit of allHits) {
    const loc = hit.line > 0 ? `${hit.file}:${hit.line}` : hit.file;
    console.error(`  ✗ ${loc} [${hit.ruleId}]`);
    console.error(`    原因: ${hit.label}`);
    console.error(`    片段: ${hit.sample}`);
  }
  console.error(
    '\n处理方式：请移除敏感内容或改用占位符；若确为测试假数据，可在该行末尾添加 `// secret-guard:allow`。\n',
  );
  process.exit(1);
}

if (process.argv[1] && path.resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  runCli();
}
