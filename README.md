<div align="center">

# Watchtower

**Zero-Download, Content-Aware Enterprise Cloud Drive & Teams Meeting Intelligence Radar**

English | [简体中文](./README.zh-CN.md)

[![CI](https://github.com/kongdayan/onedrive-watchtower/actions/workflows/ci.yml/badge.svg)](https://github.com/kongdayan/onedrive-watchtower/actions/workflows/ci.yml)
[![Node.js](https://img.shields.io/badge/Node.js-%3E%3D22.5%20%7C%2024-339933?logo=node.js&logoColor=white)](https://nodejs.org/)
[![TypeScript](https://img.shields.io/badge/TypeScript-Strict-3178C6?logo=typescript&logoColor=white)](https://www.typescriptlang.org/)
[![React](https://img.shields.io/badge/React-19-61DAFB?logo=react&logoColor=111)](https://react.dev/)
[![Fastify](https://img.shields.io/badge/Fastify-5-000000?logo=fastify&logoColor=white)](https://fastify.dev/)
[![Platform](https://img.shields.io/badge/Platform-macOS%20Ready%20%7C%20Multi--Cloud%20Roadmap-0ea5e9)](#-platform--cloud-drive-roadmap)
[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](./LICENSE)

<br />

<img src="./docs/assets/en/hero.png" alt="Watchtower Tag Pulse Dashboard and Deep PPTX Diff Showcase (Mock Data)" width="100%" />

<sub>*All screenshots use 100% synthetic mock data. Built-in 1-click **English / 简体中文** UI switcher in the top header and Settings.*</sub>

</div>

---

## Why Watchtower?

When your team shares **100,000+ documents** across OneDrive/SharePoint and runs recurring **Microsoft Teams** meetings every week, the real bottleneck for engineering managers and tech leads is never *"how do I list file events?"* — it is:

> **"Across the 5 key project folders and weekly meetings I care about, what decisions, budgets, timelines, or risks actually changed this week — without registering an Azure AD enterprise app and without downloading hundreds of gigabytes to my laptop?"**

**Watchtower** reads local OneDrive metadata databases and the local Microsoft Teams IndexedDB cache directly on your machine (**zero Azure AD app registration, zero bulk file hydration**) and turns raw metadata into a local-first intelligence workspace:

- **Zero Corporate IT Approval**: Works out of the box on your existing signed-in OneDrive & Teams desktop apps.
- **Zero Automatic File Downloads**: Indexes and monitors **200,000+ cloud-only files** in milliseconds without hydrating macOS File Provider placeholders.
- **Content-Aware Diffs & Business Pulse**: Groups document edits + Teams meeting transcripts under your own **business Tags**, surfaces **48h hotspots** and **silent project risks**, and computes deep Word / Excel / PPTX diffs on demand.
- **100% Local-First Privacy**: Everything — SQLite index, diff snapshots, API keys, and optional SharePoint cookies — stays strictly on `127.0.0.1` inside your local `data/` directory.

---

## Visual Feature Tour

### 1. Tag Business Pulse & Risk Radar (Default Home)
Organize watched folders and recurring Teams meetings under business **Tags** (`Project Apollo`, `Q2 Architecture`, `Release Readiness`, `Weekly Leadership`). Instantly spot **today's & 7-day activity**, **🔥 48h hotspot files** edited repeatedly during sprints, **⚠️ silent project alerts** when a tracked deliverable goes untouched for *N* days, and **AI meeting summaries** merged right into each Tag card.

<img src="./docs/assets/en/preview-pulse.png" alt="Watchtower Tag Pulse Dashboard" width="100%" />

---

### 2. Deep Document Diff (PPTX / XLSX / DOCX / PDF) & SharePoint Version History
Open any tracked file to inspect **what actually changed** between `v(N-1)` and `v(N)` — directly in memory from SharePoint (zero local disk download) or via on-demand local read with automatic macOS `evict`:
- **Deep PPTX Diff**: Reconstructs clean `<a:p>` paragraphs, extracts **Speaker Notes**, **SmartArt**, **Comments**, and **Embedded Charts**, and automatically detects **non-text structural changes** (slide count delta, embedded image additions/replacements by SHA-1 hash, layout geometry shifts immune to Mac↔Windows `xmlns` noise, and **Microsoft Purview sensitivity label changes**).
- **Cell-Level Excel Diff (`.xlsx`)**: Sheet-by-sheet spreadsheet grid diff with exact cell coordinates, column headers, and row labels.
- **Google Docs–Style Version Rail**: Click any historical version on the right rail to compare instantly, paired with optional OpenAI-compatible 3-point LLM change summaries (*Core Change / Decisions & Risks / Impact & People*).
- **SharePoint Auth Health & Auto-Renewal**: Parses `FedAuth` embedded expiry, Cookie-Editor JSON `expirationDate`, and JWT `exp` with zero network calls; runs lightweight background checks every 30 minutes, auto-merges sliding `Set-Cookie` renewals, and proactively alerts via top banner, notification center, and optional Webhook when `< 24h` remains.

<img src="./docs/assets/en/preview-diff.png" alt="Watchtower Deep PPTX Diff and Version History" width="100%" />

---

### 3. Local Microsoft Teams Meetings & Transcript Intelligence
Deserializes the local **New Microsoft Teams** IndexedDB (`LevelDB` + `Snappy` + `Blink SSV` + external `.blob` files) with **zero native dependencies**, recovering meetings across your OneDrive, colleagues' OneDrives, SharePoint team sites, and external partner tenants:
- **Zero False Positives**: Distinguishes genuine SharePoint `TranscriptV2` assets from Teams' hardcoded placeholder `amsTranscript` URLs (`Transcript Available` vs. `Recording Only`).
- **Series Tag Inheritance**: Tagging one session of a weekly recurring meeting automatically tags all past and future sessions in that series — flowing seamlessly into **Tag Pulse** and **Manager Digests**.
- **One-Click Playback & Transcript Interpretation**: Direct links to SharePoint Stream playback, Teams Recap, Transcript API, and local VTT/text AI summarization.

<img src="./docs/assets/en/preview-teams.png" alt="Watchtower Teams Meetings and Transcript Studio" width="100%" />

---

### 4. Multi-Drive Miller Columns, Tag Drives & ⌘K Unified Search
Browse multiple OneDrive accounts (Business + Personal) in a fast macOS **Miller Columns** file explorer with per-drive independent sync, native-style cloud vs. cached icons, macOS-inspired **sidebar Tag Drives**, **⌘K** instant search across both files and Teams meetings, and copyable deep-link URLs.

<img src="./docs/assets/en/preview-finder.png" alt="Watchtower OneDrive Miller Columns and Tag Drives" width="100%" />

---

## Comparison with Existing Tools

| Capability | **Watchtower** | Native OneDrive Client | SharePoint Web UI | Custom Microsoft Graph API App | Generic File Watchers (`chokidar` / `fswatch`) | Notion / Confluence Feeds |
| --- | :---: | :---: | :---: | :---: | :---: | :---: |
| **No Azure AD / Enterprise IT Approval** | ✅ Out of the box | ✅ | ✅ | ❌ Admin consent required | ✅ | ⚠️ Workspace admin |
| **Zero Bulk File Download (200k+ Cloud Files)** | ✅ Metadata DB only | ✅ | ✅ | ✅ | ❌ Requires local files | ✅ |
| **Business Tag Pulse & Silent Risk Alerts** | ✅ Built-in | ❌ | ❌ | ❌ Build from scratch | ❌ | ⚠️ Manual pages |
| **Team Focus Matrix (`Member × Tag`)** | ✅ Built-in | ❌ | ❌ | ❌ Build from scratch | ❌ | ❌ |
| **Deep PPTX (Non-Text / Label / Media) & Excel Cell Diff** | ✅ Built-in | ❌ | ❌ Binary versions only | ❌ Build from scratch | ❌ | ⚠️ Own docs only |
| **Cross-Org Teams Meeting & Transcript Radar** | ✅ Local IndexedDB | ❌ | ⚠️ Siloed per site | ❌ High-privilege Graph scopes | ❌ | ❌ |
| **Multi-Drive Independent Sync (Work + Personal)** | ✅ Unified console | ⚠️ Separate instances | ❌ Per-tenant tabs | ❌ Per-tenant apps | ⚠️ Local mounts only | ❌ |
| **100% Local-First (No External SaaS Storage)** | ✅ Local SQLite | ✅ | ❌ Cloud-only | ⚠️ Depends on host | ✅ | ❌ Cloud SaaS |

---

## Platform & Cloud Drive Roadmap

Watchtower is currently **production-ready on macOS** (native OneDrive DBFS + SyncEngine + New Microsoft Teams IndexedDB), with modular adapters designed to expand to additional platforms and cloud drives:

| Platform / Cloud Drive | Adapter | Status | Notes |
| --- | --- | :---: | --- |
| **macOS · OneDrive (Business & Personal)** | `macos-onedrive-dbfs` | ✅ **Production Ready** | Zero-download `dbfs.db` + `SyncEngineDatabase.db`, sub-second live change watcher, automatic `evict` after local read |
| **macOS · New Microsoft Teams** | Built-in IndexedDB parser | ✅ **Production Ready** | Pure Node.js LevelDB + Snappy + Blink SSV + external Blob decoder |
| **Local Folders / Mounted Drives** | `generic-filesystem` | ✅ **Available** | Works on macOS / Windows / Linux for any local or mounted directory |
| **Windows · OneDrive** | `sync-engine-only` | 🚧 **Beta / Next** | Reads `%LOCALAPPDATA%/Microsoft/OneDrive/settings/*/SyncEngineDatabase.db` + Windows Teams IndexedDB |
| **Google Drive / Dropbox / iCloud Drive** | Dedicated metadata adapters | 🗺️ **Roadmap** | Zero-download metadata adapters & native placeholder awareness |
| **Bilingual Web Console (EN / 简体中文)** | Web UI i18n | ✅ **Production Ready** | Auto-detects browser locale with instant top-bar & Settings switcher (`?lang=en` / `?lang=zh-CN`) |

---

## Architecture

```mermaid
flowchart LR
  subgraph Local["Local Read-Only Sources (No Enterprise App Approval)"]
    OD["OneDrive DBFS / SyncEngine / Local Folder"]
    TM["Microsoft Teams Local IndexedDB + Blobs"]
    SP["SharePoint REST (Optional · Cookie / Bearer)"]
  end

  subgraph Server["Watchtower Server (Node 24 · Fastify 5 · node:sqlite)"]
    AD["Multi-Drive Adapters & Live Watcher"]
    DE["Deep Diff Engine (DOCX / XLSX / PPTX / PDF)"]
    SM["SharePoint Auth Monitor & Auto-Renewal"]
    AI["Auto Pre-Diff Queue & Digest Scheduler"]
    DB[("Local SQLite\nmeta.db + state.db")]
    SSE["SSE Real-Time Hub"]
  end

  subgraph Web["Web Console (React 19 · TypeScript · shadcn/ui · Redux)"]
    UI["Tag Pulse · Team Matrix · Live Stream · Digest · Drive Tree · Teams · Settings"]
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

## 🤖 AI-Agent Ready Quickstart

Watchtower ships with a machine-readable [`AGENTS.md`](./AGENTS.md) guide and headless HTTP APIs so AI coding agents (**Claude Code, Codex, Cursor, Antigravity, Windsurf**, etc.) can clone, verify, configure, and launch it autonomously.

Copy and paste this prompt to your AI coding agent:

```text
Please set up and run https://github.com/kongdayan/onedrive-watchtower locally:
1. Verify Node.js (>= 22.5, Node 24 recommended) and pnpm are installed.
2. Clone the repo and read AGENTS.md at the repository root.
3. Run `pnpm install` and `pnpm run verify` to confirm secret scan, lint, typecheck, tests, and build all pass.
4. Start the server (`pnpm start:fast`, default http://127.0.0.1:8765).
5. Call `GET /api/health` and `GET /api/settings/discover` to inspect auto-detected local OneDrive / cloud sources.
6. Confirm the discovered drive sources with me, rebuild the snapshot via `POST /api/snapshot/rebuild`, and let me know when http://127.0.0.1:8765 is ready.
```

### Headless API Operations

```bash
# Health check
curl -fsS http://127.0.0.1:8765/api/health

# Auto-detect local OneDrive / cloud drive databases
curl -fsS http://127.0.0.1:8765/api/settings/discover

# Rebuild virtual drive snapshot (zero file downloads)
curl -fsS -X POST http://127.0.0.1:8765/api/snapshot/rebuild

# Scan local Microsoft Teams meeting cache (IndexedDB)
curl -fsS -X POST http://127.0.0.1:8765/api/teams/scan -H 'Content-Type: application/json' -d '{}'

# Check SharePoint credential expiry status (zero network calls)
curl -fsS http://127.0.0.1:8765/api/settings/sharepoint/status
```

---

## Manual Installation & Quickstart

### Prerequisites
- **Node.js `>= 22.5.0`** (**Node 24 LTS** recommended — uses built-in `node:sqlite`, zero native C++/Python compilation)
- **pnpm `>= 9`** (`corepack enable`)

### Install & Run in One Command

```bash
# 1. Clone repository
git clone https://github.com/kongdayan/onedrive-watchtower.git
cd onedrive-watchtower

# 2. Install dependencies (automatically enables .githooks/pre-commit via `prepare`)
pnpm install

# 3. Build and launch single-process production server (UI + REST/SSE API + live watcher)
pnpm start
```

Open **http://127.0.0.1:8765** in your browser.

> Use `pnpm start:fast` for instant startup when already built, or `pnpm dev` for frontend Vite HMR + backend hot reload.

---

## Configuration & Environment Variables

### 1. Server Runtime Environment Variables (Optional `.env`)

On startup, Watchtower automatically loads an optional `.env` file at the repository root (gitignored; copy from [`.env.example`](./.env.example)):

```bash
cp .env.example .env
```

| Variable | Default | Description |
| --- | --- | --- |
| `WATCHTOWER_HOST` | `127.0.0.1` | Fastify HTTP/SSE bind address (keep localhost-only unless intentionally exposed) |
| `WATCHTOWER_PORT` | `8765` | Server listening port (falls back to `PORT` if unset) |
| `WATCHTOWER_DATA_DIR` | `./data` | Directory for local SQLite databases and watcher cursor (**never** place inside macOS `~/Library/CloudStorage`) |

> On Windows, auto-discovery also reads standard OS variables (`LOCALAPPDATA`, `USERPROFILE`) automatically.

### 2. Application Settings (Web UI `/settings/*`)

Credentials and workspace preferences are managed visually in the Web UI and stored exclusively in local `${WATCHTOWER_DATA_DIR}/watchlist_state.db`:

- **Sources (`/settings/sources`)**: Multi-drive paths, top-level folder scoping, per-drive sync, and optional SharePoint Cookie/Bearer credential with live expiry monitoring & 1-click health check.
- **Teams (`/settings/teams`)**: Local Teams IndexedDB path (blank = auto-detect) and manual re-scan.
- **Automation (`/settings/automation`)**: OpenAI-compatible LLM (`baseUrl`, `model`, `apiKey`), Microsoft Teams / Generic Webhook, background auto pre-diff queue, and scheduled Tag Digest delivery.
- **General (`/settings/general`)**: Silent alert threshold, hotspot window, max diff size, auto-evict toggle, and live runtime/storage diagnostics.

---

## CI/CD & Pre-Commit Security Guard

### GitHub Actions CI ([`.github/workflows/ci.yml`](./.github/workflows/ci.yml))
Every push to `main`, pull request, and manual `workflow_dispatch` runs a 5-stage gate:
1. **`pnpm security:scan`** — Zero-dependency secret, cookie, tenant-domain, and personal-path scan
2. **`pnpm lint`** — ESLint Flat Config (strict zero-`any` + React Hooks rules)
3. **`pnpm typecheck`** — TypeScript strict check across `shared`, `server`, and `web`
4. **`pnpm test`** — Full server & web Vitest suites
5. **`pnpm build`** — Production build verification

### Local Pre-Commit Hook ([`.githooks/pre-commit`](./.githooks/pre-commit))
Running `pnpm install` automatically configures `git config core.hooksPath .githooks` so [`scripts/secret-guard.mjs`](./scripts/secret-guard.mjs) inspects staged files before every commit:
- Blocks local SQLite DBs & sensitive files (`data/`, `*.db*`, `.env*` except `.env.example`, `*.pem`/`*.key`, `*cookies*.json`)
- Blocks leaked API keys, private keys, JWTs, Bearer tokens, SharePoint `FedAuth`/`rtFa`/`SPA_RT` cookies (raw or Cookie-Editor JSON), and real Webhook URLs
- Blocks non-placeholder `*.sharepoint.com|cn` tenant URLs, personal `/Users/<username>` / `C:\Users\<username>` paths, and your current OS username dynamically at runtime
- Supports an optional gitignored `.secret-guard.local.json` (copy from [`.secret-guard.local.example.json`](./.secret-guard.local.example.json)) for private company or internal project blocklists

### Useful Scripts

| Script | Purpose |
| --- | --- |
| `pnpm run verify` | Run all 5 CI gates locally (`security:scan` + `lint` + `typecheck` + `test` + `build`) |
| `pnpm run security:scan` | Scan all tracked files for secrets or hardcoded tenant info |
| `pnpm run security:staged` | Scan only staged Git changes (same check run by `pre-commit`) |
| `pnpm test` | Run all backend & frontend Vitest tests |
| `pnpm dev` | Start dev mode (Vite HMR + live backend reload) |
| `pnpm start` | Build and start production single-process server |

---

## Privacy & Security Guarantees

- Binds to `127.0.0.1` by default; zero telemetry and zero external cloud relays.
- SharePoint requests enforce strict same-origin `https://*.sharepoint.com|cn|sharepoint-df.com` host validation with manual redirect handling so cookies are never leaked across origins.
- Local SQLite access explicitly refuses paths under macOS `~/Library/CloudStorage` to guarantee File Provider placeholders are never accidentally hydrated.
- Optional post-diff `evict` only evicts files that were originally cloud-only (`dataless`) before reading — never removing files you chose to keep offline.

## License

[MIT](./LICENSE) © 2026 kongdayan
