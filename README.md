# xeneon-graph-proxy

[![Release](https://img.shields.io/github/v/release/joshuawowk/xeneon-graph-proxy)](https://github.com/joshuawowk/xeneon-graph-proxy/releases)
[![License: MIT](https://img.shields.io/github/license/joshuawowk/xeneon-graph-proxy)](LICENSE)

Tiny zero-dependency Node service that signs in to **Microsoft Graph** once (device-code flow), keeps tokens refreshed on disk, and serves clean CORS-enabled JSON to the CORSAIR Xeneon Edge iCUE widgets:

- [icue-widget-mstodo](https://github.com/joshuawowk/icue-widget-mstodo) → `/api/todo/tasks`
- [icue-widget-outlook-calendar](https://github.com/joshuawowk/icue-widget-outlook-calendar) → `/api/calendar`

Why a proxy? Microsoft Graph requires OAuth2 — there's no static API key a display widget could hold, and corporate tenants typically disallow long-lived secrets in client-side code. This service does the auth dance once, server-side, on your LAN.

## Install

Multi-arch image (linux/amd64, linux/arm64) on GHCR:

```bash
docker run -d --name xeneon-graph-proxy --restart unless-stopped \
  -p 8585:8585 -v "$PWD/data:/data" \
  ghcr.io/joshuawowk/xeneon-graph-proxy:latest
```

Or with Compose (pulls the published image; `docker compose up -d --build` builds from source instead):

```bash
git clone https://github.com/joshuawowk/xeneon-graph-proxy
cd xeneon-graph-proxy
docker compose up -d
```

## Quick start

```bash
# start sign-in
curl -X POST http://localhost:8585/auth/start
# → { "user_code": "ABC-DEF-GHJ", "verification_uri": "https://microsoft.com/devicelogin" }
# open the URL, enter the code, sign in with your Microsoft account

curl http://localhost:8585/auth/status
# → { "authenticated": true, "account": "you@company.com" }
```

The refresh token is cached in `./data/tokens.json` (mode 600) and refreshed automatically.

## Endpoints

| Method | Path | Description |
|--------|------|-------------|
| GET | `/healthz` | Liveness check |
| GET | `/auth/status` | `{ authenticated, account, pending }` |
| POST | `/auth/start` | Begin device-code sign-in; returns `user_code` + `verification_uri` |
| GET | `/api/todo/lists` | All To-Do lists |
| GET | `/api/todo/tasks?list=<id\|default>&top=50` | Open tasks (default = your default list) |
| GET | `/api/calendar?days=7` | Calendar events from today, normalized |

All responses send `Access-Control-Allow-Origin: *` so iCUE's embedded webview can fetch them.

## Configuration

| Env | Default | Notes |
|-----|---------|-------|
| `PORT` | `8585` | |
| `MS_CLIENT_ID` | `14d82eec-…` (Microsoft Graph PowerShell) | Use your own app registration if your tenant blocks public clients |
| `MS_TENANT` | `organizations` | Or your tenant ID/domain |
| `TZ_NAME` | `America/New_York` | Outlook timezone for calendar responses |
| `DATA_DIR` | `/data` (container) | Token cache location |

Delegated scopes requested: `Tasks.Read Calendars.Read User.Read offline_access`.

## Security notes

- Read-only Graph scopes; the service can't modify your mailbox or tasks
- Intended for trusted LAN use — don't expose port 8585 to the internet (no inbound auth)
- Token cache contains a refresh token; protect the `data/` volume accordingly

## License

MIT
