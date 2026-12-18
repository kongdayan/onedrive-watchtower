<div align="center">

# Watchtower

**零下载、内容感知的企业云盘与 Teams 会议情报雷达**  
*Zero-Download, Content-Aware OneDrive / SharePoint & Microsoft Teams Intelligence Radar*

[![CI](https://github.com/kongdayan/onedrive-watchtower/actions/workflows/ci.yml/badge.svg)](https://github.com/kongdayan/onedrive-watchtower/actions/workflows/ci.yml)
[![Node.js](https://img.shields.io/badge/Node.js-%3E%3D22.5%20%7C%2024-339933?logo=node.js&logoColor=white)](https://nodejs.org/)
[![TypeScript](https://img.shields.io/badge/TypeScript-Strict-3178C6?logo=typescript&logoColor=white)](https://www.typescriptlang.org/)
[![React](https://img.shields.io/badge/React-19-61DAFB?logo=react&logoColor=111)](https://react.dev/)
[![Fastify](https://img.shields.io/badge/Fastify-5-000000?logo=fastify&logoColor=white)](https://fastify.dev/)
[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](./LICENSE)
[![No Azure AD App](https://img.shields.io/badge/Enterprise%20App%20Approval-Not%20Required-10b981)](#核心设计理念)

</div>

---

## 核心设计理念

面对企业共享云盘里成千上万份文档与高频 Teams 会议，团队管理者与核心成员真正的痛点从来不是“查看一份文件流水”，而是：

> **“我关注的几个核心项目目录和周会系列里，这周到底改了哪些关键结论、计划和风险？我不想注册企业 Graph 应用走审批，也不想把几百 GB 的共享盘全量下载到本地。”**

**Watchtower** 通过纯本地读取 OneDrive 元数据数据库与新版 Microsoft Teams 本地 IndexedDB 缓存，**零企业应用注册、零全量文件下载**，即可在本地跑起一整套企业级云盘情报工作台：

- **100% 本地运行**：所有索引、Diff 快照、配置与凭证仅保存在本机 SQLite（`data/`），不经过任何第三方服务器。
- **零自动下载防护**：浏览 20 万+ 云端文件树与实时监听文件变更**不触发** macOS File Provider 自动下载；按需阅读本地文件后可自动 `evict` 释放回云端。
- **直接输出业务结论**：将“文件改动”与“Teams 会议记录”按业务 **Tag** 聚合，自动生成红绿版本 Diff、PPTX 非文本结构变更、Excel 单元格级变化与每日/每周简报。

---

## 核心能力一览

| 模块 | 核心特性 |
| --- | --- |
| **业务脉搏看板（Tag Pulse）** | 默认首页按业务 Tag 聚合今日/近 N 天活跃度、活跃成员、🔥 48h 热点文件、⚠️ 连续无更新静默告警，并同步融合关联的 Teams 会议结论。 |
| **团队投入热力矩阵（Team Matrix）** | `成员 × Tag` 二维热力表（7 / 30 / 90 天），点击任意格子下钻该成员在对应业务线下的全部改动记录。 |
| **零下载深度内容 Diff** | 支持 **Word (`.docx`)、Excel (`.xlsx` 单元格级 Diff)、PPTX（`<a:p>` 段落 + 演讲者备注 + SmartArt + 批注 + 嵌入图表 + 图片/幻灯片/版式/密级标签非文本结构变更）、PDF、Markdown/代码/JSON/CSV**；支持直连 SharePoint 拉取云端历史版本 `v(N-1) vs v(N)` 零本地落盘对比，以及 OpenAI 兼容 LLM 3 点结构化摘要。 |
| **SharePoint 登录态巡检与自动续期** | 零请求解析 Cookie-Editor JSON `expirationDate`、`FedAuth` 内嵌时间戳与 JWT `exp`；后台每 30 分钟轻量巡检，自动合并响应头 `Set-Cookie` 滑窗续期；即将过期（`< 24h`）或已过期时在**顶部横幅、右上角通知中心、设置页**与可选 Webhook 主动提醒。 |
| **Teams 本地会议与逐字稿解读** | 无依赖反序列化新版 Microsoft Teams 本地 IndexedDB（LevelDB + Snappy + Blink SSV + 外部 Blob），精准识别真实 SharePoint Transcript（过滤 `amsTranscript` 假阳性占位符），支持按会议系列自动继承业务 Tag 与 AI 纪要提炼。 |
| **多云盘目录树 & 标签盘** | 仿 macOS Miller Columns 多级分栏，支持多个 OneDrive / 本地数据源独立启停与独立同步、左侧标签盘快速聚合、⌘K 全局联合检索（文件 + 会议）、可分享深链 URL 与实时 SSE 目录热更新。 |
| **自动化预分析与定时简报** | 关注目录发生变动时后台自动预 Diff 并即时推送至通知浮层；支持按工作日/时间点定时生成 Markdown 简报并推送到 Microsoft Teams 或通用 Webhook。 |

---

## 系统架构

```mermaid
flowchart LR
  subgraph Local["本地只读数据源（免企业应用审批）"]
    OD["OneDrive DBFS / SyncEngine / 本地目录"]
    TM["Microsoft Teams 本地 IndexedDB + Blob"]
    SP["SharePoint REST（可选 · 浏览器 Cookie / Bearer）"]
  end

  subgraph Server["Watchtower Server（Node 24 · Fastify 5 · node:sqlite）"]
    AD["多云适配器 & 实时增量 Watcher"]
    DE["深度 Diff 引擎（DOCX / XLSX / PPTX / PDF）"]
    SM["SharePoint 登录态巡检 & 自动续期"]
    AI["自动预分析队列 & 定时简报调度"]
    DB[("本地 SQLite\nmeta.db + state.db")]
    SSE["SSE 实时推送中心"]
  end

  subgraph Web["Web 控制台（React 19 · TypeScript · shadcn/ui · Redux）"]
    UI["业务脉搏 · 热力矩阵 · 实时流 · 周报 · 云盘树 · Teams · 独立设置页"]
  end

  OD --> AD --> DB
  TM --> Server --> DB
  SP --> DE
  SP --> SM
  DB --> SSE --> UI
  AI --> SSE
  SM --> SSE
```

---

## 🤖 让 AI Agent 自动安装、配置与运行（AI-Ready）

本仓库内置了 [`AGENTS.md`](./AGENTS.md) 机器可读运行指南与无头配置 API。你可以直接把下面这段提示词复制给 **Claude Code / Codex / Cursor / Antigravity / Windsurf** 等任意 AI Agent，让它替你全自动完成安装、校验、云盘探测与启动：

```text
请帮我部署并运行这个仓库 https://github.com/kongdayan/onedrive-watchtower ：
1. 检查本机 Node.js（需要 >= 22.5，推荐 24）和 pnpm 是否就绪；
2. 克隆仓库并阅读根目录的 AGENTS.md；
3. 执行 pnpm install 和 pnpm run verify 确认安全扫描、lint、类型检查、测试与构建全部通过；
4. 启动服务（pnpm start:fast，默认监听 http://127.0.0.1:8765）；
5. 调用 GET /api/health 与 GET /api/settings/discover 检查本机自动探测到的 OneDrive / 云盘数据源；
6. 若已探测到可用数据源且尚未构建索引，帮我确认后通过 POST /api/snapshot/rebuild 建好目录索引，并告诉我打开 http://127.0.0.1:8765 访问。
```

### AI / 自动化无头配置接口

服务端启动后，支持完全通过 HTTP API 完成初始化与运维（无需手动点页面）：

```bash
# 1. 健康检查
curl -fsS http://127.0.0.1:8765/api/health

# 2. 自动探测本机 OneDrive / 云盘路径（macOS DBFS、SyncEngine、本地目录）
curl -fsS http://127.0.0.1:8765/api/settings/discover

# 3. 触发云盘目录快照同步（零下载）
curl -fsS -X POST http://127.0.0.1:8765/api/snapshot/rebuild

# 4. 扫描本机 Microsoft Teams 会议记录缓存
curl -fsS -X POST http://127.0.0.1:8765/api/teams/scan -H 'Content-Type: application/json' -d '{}'

# 5. 检查 SharePoint 登录态健康状态（零网络请求）
curl -fsS http://127.0.0.1:8765/api/settings/sharepoint/status
```

---

## 快速开始（手动安装）

### 前置依赖
- **Node.js `>= 22.5.0`**（推荐 **Node 24 LTS**，使用内置 `node:sqlite`，无需 Python/C++ 原生编译）
- **pnpm `>= 9`**（可用 `corepack enable` 启用）

### 安装与一行命令启动

```bash
# 1. 克隆仓库
git clone https://github.com/kongdayan/onedrive-watchtower.git
cd onedrive-watchtower

# 2. 安装依赖（同时会自动激活 .githooks/pre-commit 提交前安全钩子）
pnpm install

# 3. 一行命令构建并启动单进程生产服务（托管前端 + REST/SSE API + 后台实时同步）
pnpm start
```

打开浏览器访问：**http://127.0.0.1:8765**

> 已构建过产物时，可直接用 `pnpm start:fast` 秒级启动；开发调试请运行 `pnpm dev`（前端 Vite HMR + 后端热重载）。

### 跨平台数据源支持

| 适配器类型 | 适用平台 | 工作方式 |
| --- | --- | --- |
| `macos-onedrive-dbfs` | macOS（推荐） | 只读解析 OneDrive `dbfs.db` + `SyncEngineDatabase.db`，毫秒级增量监听，零下载 |
| `sync-engine-only` | macOS / Windows | 解析 OneDrive `SyncEngineDatabase.db` 元数据，跨平台免下载 |
| `generic-filesystem` | macOS / Windows / Linux | 监听任意本地目录 / Google Drive / Dropbox / iCloud 挂载目录 |

---

## 配置与环境变量

### 1. 服务端运行环境变量（可选 `.env`）

服务端启动时会自动读取根目录的可选 `.env` 文件（已 gitignore，可从 [`.env.example`](./.env.example) 复制）：

```bash
cp .env.example .env
```

| 环境变量 | 默认值 | 说明 |
| --- | --- | --- |
| `WATCHTOWER_HOST` | `127.0.0.1` | Fastify HTTP/SSE 绑定地址（强烈建议保持仅本机监听） |
| `WATCHTOWER_PORT` | `8765` | 服务监听端口（若未设置则回退读取 `PORT`） |
| `WATCHTOWER_DATA_DIR` | `./data` | 本地 SQLite 数据库与监听游标存放目录（**切勿**放在 macOS `~/Library/CloudStorage` 内） |

> Windows 平台下自动探测功能还会只读参考系统自带环境变量 `LOCALAPPDATA` 与 `USERPROFILE`，无需手动配置。

### 2. 业务配置（Web 设置页 `/settings/*`）

为避免明文密钥散落在环境变量或脚本中，以下业务配置均在页面可视化管理，并仅保存在本机 `${WATCHTOWER_DATA_DIR}/watchlist_state.db`：

- **数据源（`/settings/sources`）**：多云盘路径选择、顶层目录范围勾选、单盘独立同步，以及可选 SharePoint Cookie / Bearer Token 配置与登录态巡检。
- **Teams 会议（`/settings/teams`）**：新版 Teams IndexedDB 路径（留空自动探测 macOS / Windows 默认路径）与立即扫描。
- **推送自动化（`/settings/automation`）**：OpenAI 兼容 LLM（`baseUrl` / `model` / `apiKey`）、Microsoft Teams / 通用 Webhook、后台自动预 Diff 与定时简报推送排期。
- **系统常规（`/settings/general`）**：静默天数阈值、热点时间窗、Diff 大小上限、阅后自动释放本地缓存（`evict`）及运行性能与存储诊断。

---

## CI/CD 与提交前安全守卫

### GitHub Actions CI（[`.github/workflows/ci.yml`](./.github/workflows/ci.yml)）

每次向 `main` 推送、发起 Pull Request 或手动触发 `workflow_dispatch`，自动执行 5 道质量与安全门禁：

1. **Secret & Sensitive Data Guard**（`pnpm security:scan`）— 全量扫描密钥、Cookie、私钥、非占位符企业 SharePoint 域名与个人路径
2. **ESLint Flat Config**（`pnpm lint`）— 强制零 `any` 与 React Hooks 规范
3. **TypeScript Strict**（`pnpm typecheck`）— `shared` / `server` / `web` 三包联合类型检查
4. **Unit & Integration Tests**（`pnpm test`）— Vitest 前后端全量自动化测试
5. **Production Build**（`pnpm build`）— 三包完整构建校验

### 本地 Pre-Commit 安全钩子（[`.githooks/pre-commit`](./.githooks/pre-commit)）

执行 `pnpm install` 后会自动设置 `git config core.hooksPath .githooks`，在每次 `git commit` 前由零依赖脚本 [`scripts/secret-guard.mjs`](./scripts/secret-guard.mjs) 检查暂存区：

- 拦截本地数据库与敏感文件：`data/`、`*.db`、`*.sqlite*`、`.env*`（放行 `.env.example`）、`*.pem`/`*.key`、`*cookies*.json`
- 拦截密钥与登录态：OpenAI/Anthropic/Google/AWS/GitHub/GitLab/Slack Key、PEM 私钥、JWT、Bearer Token、SharePoint `FedAuth`/`rtFa`/`SPA_RT`（含 Cookie-Editor JSON）与真实 Webhook URL
- 拦截企业与个人硬编码：非占位符的 `*.sharepoint.com|cn` 租户域名、包含用户名的 `/Users/<username>` / `C:\Users\<username>` 路径以及当前系统用户名
- **私有敏感词扩展（不进 Git）**：可复制 [`.secret-guard.local.example.json`](./.secret-guard.local.example.json) 为 `.secret-guard.local.json`（已 gitignore），填入团队或项目私有禁用词

### 常用研发命令

| 命令 | 用途 |
| --- | --- |
| `pnpm run verify` | 本地一键运行全部 5 道 CI 门禁（安全扫描 + Lint + Typecheck + 测试 + 构建） |
| `pnpm run security:scan` | 对仓库全部已追踪文件执行敏感信息扫描 |
| `pnpm run security:staged` | 仅扫描当前 Git 暂存区（与 `pre-commit` 钩子一致） |
| `pnpm test` | 运行全部后端与前端 Vitest 单测 |
| `pnpm dev` | 启动前后端联合热更新开发环境 |
| `pnpm start` | 构建并启动单进程生产服务 |

---

## 目录结构

```text
.
├── .github/workflows/ci.yml       # GitHub Actions CI 5 道质量与安全门禁
├── .githooks/pre-commit           # 提交前敏感信息拦截钩子
├── scripts/secret-guard.mjs       # 零依赖安全扫描器
├── AGENTS.md                      # AI Agent 自动安装与运维指南
├── .env.example                   # 运行时环境变量模板
├── packages/
│   ├── shared/                    # 前后端共享领域类型与动作字典
│   ├── server/                    # Fastify 5 API、node:sqlite、多云适配器、Diff/Teams/SharePoint 巡检引擎
│   └── web/                       # React 19 + shadcn/ui + Redux Toolkit 控制台
└── data/                          # 运行时本地数据库与游标（已 gitignore）
```

## 隐私与安全声明

- Watchtower 默认仅绑定 `127.0.0.1`，所有文件索引、会议缓存、LLM API Key、Webhook URL 与 SharePoint 凭证均仅存储在你本机 `data/` 目录中。
- SharePoint 请求严格校验同源 `https://*.sharepoint.com|cn|sharepoint-df.com` 且禁用自动跨站重定向，凭证绝不外泄。
- 若启用“自动释放本地文件”，仅对读取前原本为“仅云端（`dataless`）”的文件执行 `evict`，绝不删除你主动离线保留的本地文件。

## License

[MIT](./LICENSE) © 2026 kongdayan
