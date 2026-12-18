# Watchtower — Content-Aware Enterprise Cloud Drive Intelligence

面向管理者与团队的 **零下载云盘情报雷达**（Node.js 24 + TypeScript 全栈 Monorepo）。无需注册企业应用、无需下载海量云端文件，直接基于本地云盘元数据索引与实时增量监听，提供以业务 Tag 为核心的脉搏看板、团队投入矩阵、按需内容 Diff + 3 点摘要（阅后自动释放回云端）与一键周报/简报。

## 核心能力

- **业务脉搏看板（Tag Pulse，默认首页）**：按业务 Tag 聚合今日/近 N 天新建与编辑活跃度、活跃成员、🔥 48 小时高频热点文件、⚠️ 静默目录风险告警，以及实时系统性能指标（P50/P95 查询延迟、内存 RSS、节点总数、SSE 连接数）。
- **团队投入热力矩阵（人 × Tag）**：支持 7 / 30 / 90 天窗口，点击任意格子下钻该成员在对应 Tag 下的完整变更文件。
- **按需内容 Diff + 3 点结构化摘要（阅后即焚）**：针对 `< 20 MB` 文档（`.md/.txt/.yaml/.json/.csv/.docx/.xlsx/.pptx/.pdf`），按需读取抽取纯文本并算红绿 Diff，生成「核心改动 / 关键决策与风险信号 / 影响关联」摘要（支持 OpenAI 兼容 LLM 或本地规则引擎），读取完毕若原文件为仅云端（`dataless`），立即在 macOS 下调用 `evictUbiquitousItem` 释放本地副本。
- **一键周报 / 晨会简报（Tag Digest）**：按所选 Tag 与时间窗生成结构化 Markdown 简报，支持复制、下载 `.md`，或推送至 Teams / Generic Webhook。
- **云盘目录树（只读多级分栏，二级入口）**：仿 macOS Miller Columns 横向多级分栏、15 万节点毫秒级检索、关注与 Tag/备注/静默阈值配置、只读元数据检查器（绝不自动下载/打开云端文件），支持实时 SSE 目录树增删改移动热更新。
- **LIVE 实时更新流**：初始 100 条、下滑过半自动续载 100 条无限滚动，支持更新人/操作行为/Tag/仅已关注多维过滤，及右上角关注更新实时浮层通知。
- **跨平台多云数据源配置**：内置本机 OneDrive 自动探测（`Business*` / `Personal`），可在页面自由配置 `macos-onedrive-dbfs`、`sync-engine-only`（跨平台）、`generic-filesystem`（Windows / Google Drive / Dropbox / iCloud / 本地目录）数据源并一键重建目录快照。

## 技术栈

- **后端 (`packages/server`)**：Node.js 24（内置 `node:sqlite` 零原生编译）、TypeScript Strict、Fastify 5、SSE Hub、`diff`、`jszip`、Vitest
- **前端 (`packages/web`)**：React 19、TypeScript Strict、Vite 6、Tailwind CSS v4、shadcn/ui (Radix Primitives)、Redux Toolkit、Lucide Icons
- **共享契约 (`packages/shared`)**：统一前后端 TypeScript 类型定义
- **工程化**：ESLint Flat Config（强制零 `any`）、Prettier、GitHub Actions CI (`.github/workflows/ci.yml`)

## 一行命令运行

需要 Node.js `>= 22.5`（推荐 Node 24）与 `pnpm`：

```bash
# 首次安装依赖
pnpm install

# 生产模式一行命令构建并启动（单进程同时托管前端、REST/SSE API 与内置云盘实时监听）
pnpm start
# 打开浏览器访问 http://127.0.0.1:8765
```

开发模式（前端 Vite HMR + 后端热重载）：

```bash
pnpm dev
```

完整质量门禁（敏感信息扫描 + ESLint + TypeScript 严格检查 + 全部单测与集成测试 + 生产构建）：

```bash
pnpm run verify
```

## 提交前安全守卫（Pre-Commit Hook）

仓库内置了零依赖的提交前安全扫描钩子（`.githooks/pre-commit` → `scripts/secret-guard.mjs`），在 `pnpm install` 时会自动通过 `git config core.hooksPath .githooks` 启用，自动拦截：

- 本地数据库与敏感文件（`data/`、`*.db`、`.env*`、`*.pem` / `*.key`、`*cookies*.json` 等）
- API Key、私钥、JWT、Bearer Token、真实 SharePoint `FedAuth` / `rtFa` Cookie 与 Teams / Slack Webhook URL
- 非占位符的企业 SharePoint 租户域名与包含本机用户名的绝对路径
- 可选在仓库根目录新建 `.secret-guard.local.json`（已 gitignore，参考 `.secret-guard.local.example.json`）补充本机私有公司/项目敏感词清单

手动全量扫描仓库：

```bash
pnpm run security:scan
```

## 目录结构

```text
packages/
  shared/   # 前后端共享领域模型与 API 契约
  server/   # Fastify API、node:sqlite 引擎、多云适配器、实时监听、Tag Pulse/Matrix/Diff/Digest 服务
  web/      # React + shadcn/ui + Redux Toolkit 7 大视图与可复用组件
data/       # 运行时本地数据库与监听游标（已 gitignore）
```
