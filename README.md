# Outlook Meeting Banner

[![CI](https://github.com/0xmmreuter/outlook-meeting-banner/actions/workflows/ci.yml/badge.svg)](https://github.com/0xmmreuter/outlook-meeting-banner/actions/workflows/ci.yml)
[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](LICENSE)

Linux desktop app that connects to a Microsoft 365 work/school calendar and flies a banner across every monitor about a minute before a busy meeting starts. Sits in the tray, polls the calendar in the background, fires exactly once per meeting (persisted across restarts), and centers on every attached monitor.

## Stack

- Electron + React + TypeScript
- Two calendar sources:
  - **Microsoft Graph** via MSAL Node public client (real-time; needs Entra app + consent)
  - **Published ICS feed** (no auth, ~3-hour refresh lag, works without admin)
- Bun for scripts, Vitest for tests

## Quick start

```bash
git clone https://github.com/0xmmreuter/outlook-meeting-banner.git
cd outlook-meeting-banner
bun install
cp .env.example .env
# edit .env -- see "Calendar setup" below
bun run dev
```

On Linux the app forces X11/XWayland mode for reliable overlay positioning. The app keeps running from the tray after the settings window is closed.

## Calendar setup

See [docs/entra-setup.md](docs/entra-setup.md) for both setup paths.

### Option A: Published ICS feed (no admin needed)

1. Outlook on the Web > **Settings** > **Calendar** > **Shared calendars** > **Publish a calendar** > **Can view all details**.
2. Copy the ICS URL.
3. `cp .env.example .env` and set `MS_CALENDAR_ICS_URL` to that URL.

The URL is a bearer credential. Treat it like a password — `.env` is gitignored, keep it that way.

### Option B: Microsoft Graph

1. Register a public client desktop app in Entra. Redirect URI `http://localhost`. Delegated `User.Read` + `Calendars.ReadBasic`. Allow public client flows.
2. `cp .env.example .env` and set `MS_CLIENT_ID` + `MS_TENANT_ID`.
3. If your org blocks user consent, an admin must approve the permissions.

The app prefers ICS when both are configured.

## Quality checks

```bash
bun run typecheck
bun run test
bun run build
```

CI runs all three on every push and pull request — see [`.github/workflows/ci.yml`](.github/workflows/ci.yml).

## Run it in the background (systemd `--user`)

After `bun run build`, drop this in `~/.config/systemd/user/outlook-meeting-banner.service`, swapping `WorkingDirectory` and `ExecStart` for your clone path:

```ini
[Unit]
Description=Outlook Meeting Banner
PartOf=graphical-session.target
After=graphical-session.target

[Service]
Type=simple
WorkingDirectory=%h/outlook-meeting-banner
ExecStart=%h/outlook-meeting-banner/node_modules/electron/dist/electron .
Restart=on-failure
RestartSec=5
Nice=5

[Install]
WantedBy=graphical-session.target
```

Then:

```bash
systemctl --user daemon-reload
systemctl --user enable --now outlook-meeting-banner.service
journalctl --user -u outlook-meeting-banner.service -f
```

The dedupe set is persisted to `~/.config/outlook-meeting-banner/seen-reminders.json`, so a meeting whose 60-second lead window crosses a restart still fires exactly once.

## Behavior

- Polls the configured calendar source every 30 seconds.
- Looks 10 minutes ahead.
- Shows one banner when a busy meeting starts within 60 seconds.
- Ignores cancelled, all-day, free, already-started, and previously-seen meeting instances. The dedupe set survives app restarts.
- One transparent `BrowserWindow` per attached monitor, each positioned at `display.bounds` so the banner sits at each monitor's vertical midpoint regardless of layout (side-by-side, stacked, mixed DPI).
- All windows share a `bannerStartedAt` timestamp; the renderer applies it as a negative CSS `animation-delay` so per-monitor frame drift stays bounded.
- Shows only meeting title and local start time.
- In Graph mode, stores Microsoft tokens via the OS secret service (`@azure/msal-node-extensions`, e.g. GNOME Keyring / KWallet on Linux).
- In ICS mode, the published feed URL stays in `.env` only. Recurring events, `EXDATE` cancellations, and `RECURRENCE-ID` overrides are expanded locally via `node-ical`.

## License

[MIT](LICENSE) © 2026 Mark Reuter
