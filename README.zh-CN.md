<div align="center">

# Watchtower

**零下载、内容感知的企业云盘与 Teams 会议情报雷达**  
*Zero-Download, Content-Aware Enterprise Cloud Drive & Teams Meeting Intelligence Radar*

[English](./README.md) | 简体中文

[![CI](https://github.com/kongdayan/onedrive-watchtower/actions/workflows/ci.yml/badge.svg)](https://github.com/kongdayan/onedrive-watchtower/actions/workflows/ci.yml)
[![Node.js](https://img.shields.io/badge/Node.js-%3E%3D22.5%20%7C%2024-339933?logo=node.js&logoColor=white)](https://nodejs.org/)
[![TypeScript](https://img.shields.io/badge/TypeScript-Strict-3178C6?logo=typescript&logoColor=white)](https://www.typescriptlang.org/)
[![React](https://img.shields.io/badge/React-19-61DAFB?logo=react&logoColor=111)](https://react.dev/)
[![Fastify](https://img.shields.io/badge/Fastify-5-000000?logo=fastify&logoColor=white)](https://fastify.dev/)
[![Platform](https://img.shields.io/badge/Platform-macOS%20就绪%20%7C%20多云盘路线图-0ea5e9)](#平台支持与多云盘路线图)
[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](./LICENSE)

<br />

<img src="./docs/assets/zh/hero.png" alt="Watchtower Tag 业务脉搏看板与 PPTX 深度 Diff 展示（Mock 数据）" width="100%" />

<sub>*以上全部截图均使用 100% 合成的 Mock 示例数据渲染。Web 控制台内置顶栏与设置页一键 **English / 简体中文** 实时切换。*</sub>

</div>

---

## 为什么做 Watchtower？

当团队在 OneDrive / SharePoint 共享着 **10 万+ 文档**、每周又开着高频 **Microsoft Teams** 会议时，管理者与技术负责人真正的痛点从来不是“想看一份文件变动流水”，而是：

> **“我关注的这 5 个核心项目目录和例会系列里，同事这周到底改了哪些关键结论、预算、排期和风险？我不想注册企业 Azure AD 应用走 IT 审批，也不想把几百 GB 的共享盘全量下载到电脑里。”**

**Watchtower** 通过纯本地只读解析本机 OneDrive 元数据数据库与新版 Microsoft Teams 本地 IndexedDB 缓存，**零企业应用注册、零全量文件下载**，把杂乱的文件变动升级为高信噪比的本地情报工作台：

- **免企业 IT 审批**：直接复用你本机已登录的 OneDrive 与 Teams 桌面客户端数据，无需申请 Graph API 权限。
- **零自动下载防护**：毫秒级索引与实时监听 **20 万+ 仅云端文件**，绝不触发 macOS File Provider 自动下载；按需阅读本地文件后还可自动 `evict` 释放空间。
- **内容级 Diff 与业务脉搏**：把“文档变动”与“Teams 会议纪要”统一归拢到你的**业务 Tag** 下，主动暴露 **48h 热点文件** 与 **连续无更新静默风险**，并提供 Word / Excel / PPTX 深度对比。
- **100% 本地隐私优先**：所有 SQLite 索引、Diff 快照、API Key、Webhook 与可选 SharePoint Cookie 仅保存在本机 `data/` 目录，默认仅监听 `127.0.0.1`。

---

## 功能与界面细节展示

### 1. Tag 业务脉搏看板与风险雷达（默认首页）
把你关注的核心目录与 Teams 周期例会按**业务 Tag**（如 `Project Apollo`、`Q2 Architecture`、`Release Readiness`、`Weekly Leadership`）分组呈现：一眼掌握今日/近 7 天活跃度、**🔥 48h 高频修改热点文件**、**⚠️ 连续 N 天无更新的静默项目告警**，并把关联会议的 AI 关键结论直接融合进每张 Tag 卡片。

<img src="./docs/assets/zh/preview-pulse.png" alt="Watchtower Tag 业务脉搏看板" width="100%" />

---

### 2. 零下载文档深度 Diff（PPTX / XLSX / DOCX / PDF）与云端版本历史
点开任意文档即可直出 `v(N-1) vs v(N)` 左右红绿对比（支持通过 SharePoint REST 内存直出零本地落盘，也支持本地按需读取后自动 `evict`）：
- **PPTX 深度解析与非文本结构变更**：按 `<a:p>` 整洁还原段落，提取 **演讲者备注**、**SmartArt**、**批注**与**嵌入图表**；同时自动识别 **幻灯片增删、嵌入图片增删/替换（SHA-1 哈希与体积变化）、版式图形变动（对 Mac↔Windows `xmlns` 重排零误报）、以及 Microsoft Purview 密级标签变更**。
- **Excel 单元格级 Diff（`.xlsx`）**：按工作表表格化渲染，精准定位每个改动单元格的坐标、表头与行标签。
- **类 Google Docs 右侧版本历史轴**：点选任意历史版本即时对比，右侧同步展示可选 OpenAI 兼容 LLM 生成的 3 点结构化结论（**核心改动 / 关键决策与风险 / 影响与关联人**）。
- **SharePoint 登录态巡检与自动续期**：零请求解析 `FedAuth` 内嵌过期时间、Cookie-Editor JSON `expirationDate` 与 JWT `exp`；后台每 30 分钟轻量巡检，遇到 `Set-Cookie` 滑窗令牌自动无感续期；距过期 `< 24h` 或已失效时在**顶部横幅、右上角通知中心、设置页**及可选 Webhook 主动提醒。

<img src="./docs/assets/zh/preview-diff.png" alt="Watchtower PPTX 深度 Diff 与版本历史" width="100%" />

---

### 3. 本地 Microsoft Teams 会议记录与逐字稿解读
无原生依赖反序列化新版 **Microsoft Teams** 本地 IndexedDB（LevelDB + Snappy + Blink SSV + 外部 `.blob`），自动覆盖自己 OneDrive、同事 OneDrive、SharePoint 团队站点乃至外部租户的会议记录：
- **精准区分真实 Transcript**：严格以 SharePoint `TranscriptV2` 元数据为准，彻底剔除 Teams XML 中硬编码的 `amsTranscript` 假阳性占位符（精准标记 `有 Transcript` / `仅录屏`）。
- **会议系列自动继承业务 Tag**：给同一周会系列的任意一场打上业务 Tag，同系列历史与未来场次自动继承，同步并入 **Tag 业务脉搏** 与 **一键周报**。
- **一键直达回放与本地 AI 纪要**：直链 SharePoint 在线回放页、Teams Recap 与 Transcript API，支持本地 `.vtt` 导入/粘贴一键提炼核心决策与待办项。

<img src="./docs/assets/zh/preview-teams.png" alt="Watchtower Teams 会议记录与逐字稿解读" width="100%" />

---

### 4. 多云盘 Miller Columns 目录树、标签盘与 ⌘K 联合搜索
仿 macOS 访达多级分栏浏览多个 OneDrive 账号（工作盘 + 个人盘），支持单盘独立启停与独立同步、云端/本地状态图标、左侧 **标签盘** 快速聚合关注目录、**⌘K** 一键联合检索云盘文件与 Teams 会议，以及可分享的深链 URL。

<img src="./docs/assets/zh/preview-finder.png" alt="Watchtower OneDrive 多级目录树与标签盘" width="100%" />

---

## 竞品与同类方案对比

| 核心维度 | **Watchtower** | OneDrive 原生客户端 | SharePoint 网页版 | 自建 Microsoft Graph API 应用 | 传统本地监听工具（`chokidar` / `fswatch`） | Notion / Confluence 协作动态 |
| --- | :---: | :---: | :---: | :---: | :---: | :---: |
| **免 Azure AD 企业应用审批** | ✅ 开箱即用 | ✅ | ✅ | ❌ 需管理员授权审批 | ✅ | ⚠️ 依赖空间管理员 |
| **零全量下载（监听 20 万+ 仅云端文件）** | ✅ 仅读元数据 DB | ✅ | ✅ | ✅ | ❌ 依赖本地已下载文件 | ✅ |
| **按业务 Tag 聚合脉搏 & 静默风险告警** | ✅ 内置 | ❌ | ❌ | ❌ 需从零开发 | ❌ | ⚠️ 需手工维护页面 |
| **团队投入热力矩阵（人 × Tag）** | ✅ 内置 | ❌ | ❌ | ❌ 需从零开发 | ❌ | ❌ |
| **PPTX 非文本/密级/图片 & Excel 单元格 Diff** | ✅ 内置 | ❌ | ❌ 仅二进制版本列表 | ❌ 需从零开发 | ❌ | ⚠️ 仅限自家文档格式 |
| **跨组织 Teams 会议 + 逐字稿情报融合** | ✅ 直读本地 IndexedDB | ❌ | ⚠️ 分散在各人站点 | ❌ 需高权限 Graph Scope | ❌ | ❌ |
| **多云盘（工作+个人）统一独立同步** | ✅ 统一工作台 | ⚠️ 多实例割裂 | ❌ 需频繁切账号 | ❌ 需按租户分别注册 | ⚠️ 仅限本地挂载盘 | ❌ |
| **100% 本地隐私（无第三方云端留存）** | ✅ 本地 SQLite | ✅ | ❌ 纯云端 | ⚠️ 取决于部署方式 | ✅ | ❌ 纯云端 SaaS |

---

## 平台支持与多云盘路线图

目前 Watchtower 在 **macOS** 上已完整打通（原生 OneDrive DBFS + SyncEngine + 新版 Teams IndexedDB），底层采用模块化多云适配器架构，后续将持续扩展到 Windows 与更多网盘生态：

| 平台 / 云盘 | 适配器 | 当前状态 | 说明 |
| --- | --- | :---: | --- |
| **macOS · OneDrive（企业版 / 个人版）** | `macos-onedrive-dbfs` | ✅ **生产就绪** | 零下载读取 `dbfs.db` + `SyncEngineDatabase.db`，亚秒级实时增量监听，支持阅后自动 `evict` |
| **macOS · 新版 Microsoft Teams** | 内置 IndexedDB 解析器 | ✅ **生产就绪** | 纯 Node.js 解析 LevelDB + Snappy + Blink SSV + 外部 Blob |
| **任意本地目录 / 挂载盘** | `generic-filesystem` | ✅ **已支持** | 跨 macOS / Windows / Linux 监听任意本地文件夹或已挂载云盘目录 |
| **Windows · OneDrive** | `sync-engine-only` | 🚧 **Beta / 下一阶段** | 解析 `%LOCALAPPDATA%/Microsoft/OneDrive/settings/*/SyncEngineDatabase.db` 与 Windows Teams IndexedDB |
| **Google Drive / Dropbox / iCloud Drive** | 专属元数据适配器 | 🗺️ **规划中** | 扩展更多主流云盘的免下载元数据索引与云端占位符识别 |
| **Web 控制台双语切换（EN / 简体中文）** | Web UI i18n | ✅ **生产就绪** | 自动识别浏览器语言，支持顶栏与设置页一键实时切换（支持 `?lang=en` / `?lang=zh-CN`） |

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

## 🤖 让 AI Agent 自动为你安装、配置与运行（AI-Ready）

仓库内置 [`AGENTS.md`](./AGENTS.md) 机器可读运行指南与无头 HTTP API。直接把下面这段提示词复制给 **Claude Code / Codex / Cursor / Antigravity / Windsurf**，即可全自动完成环境检查、校验、探测云盘与启动：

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

```bash
# 1. 健康检查
curl -fsS http://127.0.0.1:8765/api/health

# 2. 自动探测本机 OneDrive / 云盘路径
curl -fsS http://127.0.0.1:8765/api/settings/discover

# 3. 触发云盘目录快照同步（零下载）
curl -fsS -X POST http://127.0.0.1:8765/api/snapshot/rebuild

# 4. 扫描本机 Microsoft Teams 会议记录缓存
curl -fsS -X POST http://127.0.0.1:8765/api/teams/scan -H 'Content-Type: application/json' -d '{}'

# 5. 检查 SharePoint 登录态状态（零网络请求）
curl -fsS http://127.0.0.1:8765/api/settings/sharepoint/status
```

---

## 快速开始（手动安装）

### 前置依赖
- **Node.js `>= 22.5.0`**（推荐 **Node 24 LTS**，内置 `node:sqlite`，零 C++/Python 原生编译）
- **pnpm `>= 9`**（可用 `corepack enable` 启用）

### 安装与一行命令启动

```bash
# 1. 克隆仓库
git clone https://github.com/kongdayan/onedrive-watchtower.git
cd onedrive-watchtower

# 2. 安装依赖（自动激活 .githooks/pre-commit 提交前安全钩子）
pnpm install

# 3. 一行命令构建并启动单进程生产服务（托管前端 + REST/SSE API + 后台实时同步）
pnpm start
```

打开浏览器访问：**http://127.0.0.1:8765**

> 已构建过产物时可用 `pnpm start:fast` 秒级启动；开发调试运行 `pnpm dev`（前端 Vite HMR + 后端热重载）。

---

## 配置与环境变量

### 1. 服务端运行环境变量（可选 `.env`）

服务端启动时会自动加载根目录的可选 `.env` 文件（已 gitignore，可从 [`.env.example`](./.env.example) 复制）：

```bash
cp .env.example .env
```

| 环境变量 | 默认值 | 说明 |
| --- | --- | --- |
| `WATCHTOWER_HOST` | `127.0.0.1` | Fastify HTTP/SSE 绑定地址（强烈建议保持仅本机监听） |
| `WATCHTOWER_PORT` | `8765` | 服务监听端口（未设置时回退读取 `PORT`） |
| `WATCHTOWER_DATA_DIR` | `./data` | 本地 SQLite 数据库与监听游标目录（**切勿**放在 macOS `~/Library/CloudStorage` 内） |

> Windows 平台下自动探测还会只读参考系统变量 `LOCALAPPDATA` 与 `USERPROFILE`，无需手动配置。

### 2. 业务配置（Web 设置页 `/settings/*`）

为避免明文凭证散落在环境变量或脚本中，业务配置统一在页面可视化管理，并仅存储在本机 `${WATCHTOWER_DATA_DIR}/watchlist_state.db`：

- **数据源（`/settings/sources`）**：多云盘路径、顶层目录范围勾选、单盘独立同步，以及可选 SharePoint Cookie / Bearer 配置与登录态巡检。
- **Teams 会议（`/settings/teams`）**：新版 Teams IndexedDB 路径（留空自动探测）与立即扫描。
- **推送自动化（`/settings/automation`）**：OpenAI 兼容 LLM、Microsoft Teams / 通用 Webhook、后台自动预 Diff 与定时简报推送排期。
- **系统常规（`/settings/general`）**：静默天数阈值、热点时间窗、Diff 大小上限、阅后自动释放本地缓存与运行性能诊断。

---

## CI/CD 与提交前安全守卫

### GitHub Actions CI（[`.github/workflows/ci.yml`](./.github/workflows/ci.yml)）
每次向 `main` 推送、发起 PR 或手动触发 `workflow_dispatch`，自动串行执行 5 道门禁：
1. **`pnpm security:scan`** — 全量扫描密钥、Cookie、私钥、非占位符企业 SharePoint 域名与个人路径
2. **`pnpm lint`** — ESLint Flat Config（强制零 `any` 与 React Hooks 规范）
3. **`pnpm typecheck`** — `shared` / `server` / `web` 三包联合严格类型检查
4. **`pnpm test`** — Vitest 前后端全量单测与集成测试
5. **`pnpm build`** — 三包完整生产构建校验

### 本地 Pre-Commit 安全钩子（[`.githooks/pre-commit`](./.githooks/pre-commit)）
执行 `pnpm install` 会自动配置 `git config core.hooksPath .githooks`，在每次 `git commit` 前由零依赖脚本 [`scripts/secret-guard.mjs`](./scripts/secret-guard.mjs) 扫描暂存区：
- 拦截本地数据库与敏感文件：`data/`、`*.db*`、`.env*`（放行 `.env.example`）、`*.pem`/`*.key`、`*cookies*.json`
- 拦截 API Key、私钥、JWT、Bearer Token、SharePoint `FedAuth`/`rtFa`/`SPA_RT`（原始串或 Cookie-Editor JSON）及真实 Webhook URL
- 拦截非占位符的 `*.sharepoint.com|cn` 企业租户域名、包含用户名的 `/Users/<username>` / `C:\Users\<username>` 路径以及当前系统用户名
- 支持在根目录新建已 gitignore 的 `.secret-guard.local.json`（参考 [`.secret-guard.local.example.json`](./.secret-guard.local.example.json)）追加团队/项目私有敏感词

### 常用研发命令

| 命令 | 用途 |
| --- | --- |
| `pnpm run verify` | 本地一键运行全部 5 道 CI 门禁 |
| `pnpm run security:scan` | 扫描全仓库受控文件的敏感信息 |
| `pnpm run security:staged` | 仅扫描当前 Git 暂存区 |
| `pnpm test` | 运行全部前后端 Vitest 测试 |
| `pnpm dev` | 启动前后端联合热更新开发环境 |
| `pnpm start` | 构建并启动单进程生产服务 |

---

## 隐私与安全声明

- 默认仅绑定 `127.0.0.1`，零埋点、零遥测、零第三方中转。
- SharePoint 请求严格校验同源 `https://*.sharepoint.com|cn|sharepoint-df.com` 并禁用自动跨站重定向，确保凭证绝不外泄。
- 本地 SQLite 明确拒绝位于 macOS `~/Library/CloudStorage` 下的路径，杜绝意外触发云端文件下载。
- 阅后自动释放仅对读取前原本为“仅云端（`dataless`）”的文件执行 `evict`，绝不影响你主动保留的离线本地文件。

## License

[MIT](./LICENSE) © 2026 kongdayan
