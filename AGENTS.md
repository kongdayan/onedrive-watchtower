# AGENTS.md — AI Agent Setup, Operation & Contribution Guide

This repository is designed so AI coding agents (Claude Code, Codex, Cursor, Antigravity, Windsurf, etc.) can autonomously install, verify, configure, run, and extend **Watchtower** safely.

## 1. Prerequisites
- **Node.js `>= 22.5.0`** (Node 24 LTS recommended — uses built-in `node:sqlite`, zero native C++ compilation)
- **pnpm `>= 9`** (`corepack enable` or `npm install -g pnpm`)

## 2. One-Shot Install, Verify & Launch
Run the following commands from the repository root:

```bash
# 1. Install dependencies (automatically enables .githooks/pre-commit via `prepare`)
pnpm install

# 2. Run the full quality & security gate
pnpm run verify

# 3. Build and start the single-process production server (default: http://127.0.0.1:8765)
pnpm start
```

Verify the server is healthy:

```bash
curl -fsS http://127.0.0.1:8765/api/health
```

## 3. Headless / API-Driven Configuration
Agents can inspect and configure Watchtower without manual clicks:

- **Auto-detect local OneDrive / cloud databases**:
  ```bash
  curl -fsS http://127.0.0.1:8765/api/settings/discover
  ```
- **Inspect current settings**:
  ```bash
  curl -fsS http://127.0.0.1:8765/api/settings
  ```
- **Update settings** (e.g. enable a discovered drive source, LLM, or Webhook):
  ```bash
  curl -fsS -X PUT http://127.0.0.1:8765/api/settings \
    -H 'Content-Type: application/json' \
    -d '{"defaultSilentDays": 7}'
  ```
- **Rebuild the virtual drive snapshot**:
  ```bash
  curl -fsS -X POST http://127.0.0.1:8765/api/snapshot/rebuild
  ```
- **Scan local Microsoft Teams meetings cache (IndexedDB)**:
  ```bash
  curl -fsS -X POST http://127.0.0.1:8765/api/teams/scan \
    -H 'Content-Type: application/json' \
    -d '{}'
  ```
- **Check SharePoint auth status (zero network)**:
  ```bash
  curl -fsS http://127.0.0.1:8765/api/settings/sharepoint/status
  ```

## 4. Environment Variables
Optional runtime overrides (may be placed in a gitignored `.env` file at repo root; see `.env.example`):

| Variable | Default | Purpose |
| --- | --- | --- |
| `WATCHTOWER_HOST` | `127.0.0.1` | Bind host for Fastify HTTP + SSE server |
| `WATCHTOWER_PORT` (or `PORT`) | `8765` | Server listening port |
| `WATCHTOWER_DATA_DIR` | `./data` | Directory for local SQLite databases and watcher cursor |

## 5. Workspace Layout
- `packages/shared`: Shared TypeScript domain types and action helpers (`@watchtower/shared`).
- `packages/server`: Fastify 5 API, `node:sqlite` queries, multi-drive adapters, live watcher, PPTX/DOCX/XLSX/PDF diff engine, SharePoint version & auth monitor, Teams IndexedDB parser, and automation scheduler.
- `packages/web`: React 19 + Vite 6 + Tailwind CSS v4 + shadcn/ui + Redux Toolkit web console.
- `scripts/secret-guard.mjs` & `.githooks/pre-commit`: Zero-dependency pre-commit secret, cookie, tenant-domain, and personal-path guard.

## 6. Rules for Modifying Code
1. Always run `pnpm run verify` (`security:scan` + `lint` + `typecheck` + `test` + `build`) before committing.
2. Never commit `data/`, `*.db*`, `.env`, cookies, API keys, personal `/Users/<name>` paths, or real non-placeholder `*.sharepoint.com` tenant URLs (`.githooks/pre-commit` enforces this).
3. In `packages/web/src/views/SettingsView.tsx`, avoid native `<form>` tags and `<input type="password">` elements (use `.secret-mask` with `type="text"` instead) so browser password managers do not hijack API key / cookie fields.
4. Keep `packages/server/src/db/database.ts` refusing any DB path under `~/Library/CloudStorage` so macOS File Provider placeholders are never accidentally hydrated.
