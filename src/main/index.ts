import { app, BrowserWindow, ipcMain, Menu, nativeImage, screen, Tray } from "electron";
import { join } from "node:path";
import log from "electron-log/main";
import type { AppStatus, BannerPayload, MeetingSnapshot } from "../shared/types";
import { DEFAULT_SETTINGS } from "../shared/types";
import { MicrosoftAuthService } from "./auth";
import { CalendarMonitor } from "./calendar-monitor";
import {
  loadDotEnv,
  readCalendarSourceConfig,
  type CalendarSourceConfig,
} from "./config";
import type { CalendarSource } from "./calendar-source";
import { GraphCalendarClient } from "./graph";
import { IcsCalendarSource } from "./ics";
import { meetingToBannerPayload } from "./banner";
import { SeenStore } from "./seen-store";
import { accountLabel, icsCalendarLabel, initialStatus } from "./status";

let settingsWindow: BrowserWindow | null = null;
let bannerWindows: BrowserWindow[] = [];
let bannerDestroyTimer: NodeJS.Timeout | null = null;
let tray: Tray | null = null;
let status: AppStatus = { ...initialStatus };
let isQuitting = false;
let authService: MicrosoftAuthService | null = null;
let monitor: CalendarMonitor;
let icsSource: IcsCalendarSource | null = null;
let sourceConfig: CalendarSourceConfig = null;
let seenStore: SeenStore;

log.initialize();

if (process.platform === "linux") {
  app.commandLine.appendSwitch("ozone-platform", "x11");
}

function rendererUrl(hash?: string): string | null {
  const devUrl = process.env.ELECTRON_RENDERER_URL;
  if (!devUrl) {
    return null;
  }

  return hash ? `${devUrl}/#/${hash}` : devUrl;
}

function preloadPath(): string {
  return join(__dirname, "../preload/index.mjs");
}

async function loadRenderer(window: BrowserWindow, hash?: string): Promise<void> {
  const devUrl = rendererUrl(hash);

  if (devUrl) {
    await window.loadURL(devUrl);
    return;
  }

  await window.loadFile(join(__dirname, "../renderer/index.html"), {
    hash: hash ? `/${hash}` : undefined,
  });
}

function broadcastStatus(): void {
  if (settingsWindow && !settingsWindow.isDestroyed()) {
    settingsWindow.webContents.send("status:changed", status);
  }

  rebuildTrayMenu();
}

function updateStatus(patch: Partial<AppStatus>): AppStatus {
  status = {
    ...status,
    ...patch,
  };
  broadcastStatus();
  return status;
}

function createTrayIcon(): Electron.NativeImage {
  const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="32" height="32" viewBox="0 0 32 32">
    <rect width="32" height="32" rx="8" fill="#111827"/>
    <path d="M9 8h14a2 2 0 0 1 2 2v12a2 2 0 0 1-2 2H9a2 2 0 0 1-2-2V10a2 2 0 0 1 2-2Z" fill="#f9fafb"/>
    <path d="M10 13h12M10 17h8" stroke="#2563eb" stroke-width="2" stroke-linecap="round"/>
    <path d="M12 6v4M20 6v4" stroke="#f97316" stroke-width="2" stroke-linecap="round"/>
  </svg>`;

  return nativeImage.createFromDataURL(
    `data:image/svg+xml;base64,${Buffer.from(svg).toString("base64")}`,
  );
}

function rebuildTrayMenu(): void {
  if (!tray) {
    return;
  }

  const connectionLabel = buildConnectionLabel(status);
  const showAuthEntries = status.mode === "graph" || status.mode === null;

  tray.setToolTip("Outlook Meeting Banner");
  tray.setContextMenu(
    Menu.buildFromTemplate([
      { label: connectionLabel, enabled: false },
      { type: "separator" },
      {
        label: "Show Settings",
        click: () => {
          void showSettingsWindow();
        },
      },
      ...(showAuthEntries
        ? [
            {
              label: "Sign in",
              enabled: status.configured && !status.signedIn,
              click: () => {
                void handleSignIn();
              },
            } as const,
            {
              label: "Sign out",
              enabled: status.signedIn,
              click: () => {
                void handleSignOut();
              },
            } as const,
          ]
        : []),
      {
        label: "Check calendar now",
        enabled: status.configured && status.signedIn,
        click: () => {
          void monitor.checkNow();
        },
      },
      {
        label: "Preview banner",
        click: () => {
          void showPreviewBanner();
        },
      },
      { type: "separator" },
      {
        label: "Quit",
        click: () => {
          isQuitting = true;
          app.quit();
        },
      },
    ]),
  );
}

function buildConnectionLabel(current: AppStatus): string {
  if (current.mode === "ics") {
    return current.sourceLabel
      ? `Source: ${current.sourceLabel}`
      : "Source: published calendar feed";
  }

  if (current.signedIn) {
    return `Connected: ${current.accountName ?? "Microsoft 365"}`;
  }

  return "Not connected";
}

function createTray(): void {
  tray = new Tray(createTrayIcon());
  tray.on("click", () => {
    void showSettingsWindow();
  });
  rebuildTrayMenu();
}

async function showSettingsWindow(): Promise<void> {
  if (settingsWindow && !settingsWindow.isDestroyed()) {
    settingsWindow.show();
    settingsWindow.focus();
    return;
  }

  settingsWindow = new BrowserWindow({
    width: 460,
    height: 600,
    minWidth: 420,
    minHeight: 520,
    title: "Outlook Meeting Banner",
    webPreferences: {
      preload: preloadPath(),
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: false,
    },
  });

  settingsWindow.on("close", (event) => {
    if (!isQuitting) {
      event.preventDefault();
      settingsWindow?.hide();
    }
  });

  settingsWindow.on("closed", () => {
    settingsWindow = null;
  });

  await loadRenderer(settingsWindow);
}

function destroyAllBannerWindows(): void {
  if (bannerDestroyTimer) {
    clearTimeout(bannerDestroyTimer);
    bannerDestroyTimer = null;
  }
  for (const win of bannerWindows) {
    if (!win.isDestroyed()) {
      win.destroy();
    }
  }
  bannerWindows = [];
}

/**
 * Multi-monitor strategy: one transparent BrowserWindow per Display.
 *
 * We tried a single window spanning the union of all displays. That works
 * for side-by-side layouts but fails for vertically-stacked monitors: the
 * union's vertical center lands on the seam between displays, so the banner
 * shows on only one screen.
 *
 * Per-display windows keep the banner at `display.bounds.y + height/2` on
 * every monitor. Since `payload.bannerStartedAt` and `durationMs` are shared
 * and the CSS animation is keyed off the window's own `100vw`, monitors of
 * equal width animate in lockstep and read as one coordinated flight (just
 * rendered on each screen at that screen's own vertical center).
 *
 * `payload.bannerStartedAt` is set once here and forwarded to every window.
 * The renderer applies it as a negative `animation-delay` so windows that
 * load a few frames later still draw the plane at the same fractional
 * position as the others, bounding cross-monitor frame drift.
 */
async function showBanner(input: Omit<BannerPayload, "bannerStartedAt">): Promise<void> {
  destroyAllBannerWindows();

  const displays =
    DEFAULT_SETTINGS.screenScope === "primary"
      ? [screen.getPrimaryDisplay()]
      : screen.getAllDisplays();

  if (displays.length === 0) {
    return;
  }

  const payload: BannerPayload = {
    ...input,
    bannerStartedAt: Date.now(),
  };

  log.info("banner:show", {
    bannerStartedAt: payload.bannerStartedAt,
    durationMs: payload.durationMs,
    displays: displays.map((display) => ({
      id: display.id,
      bounds: display.bounds,
      scaleFactor: display.scaleFactor,
      expectedCenterY: display.bounds.y + Math.floor(display.bounds.height / 2),
    })),
  });

  const created: BrowserWindow[] = [];
  for (const display of displays) {
    const { x, y, width, height } = display.bounds;
    const win = new BrowserWindow({
      x,
      y,
      width,
      height,
      frame: false,
      transparent: true,
      hasShadow: false,
      resizable: false,
      movable: false,
      minimizable: false,
      maximizable: false,
      closable: false,
      focusable: false,
      skipTaskbar: true,
      alwaysOnTop: true,
      show: false,
      webPreferences: {
        preload: preloadPath(),
        contextIsolation: true,
        nodeIntegration: false,
        sandbox: false,
      },
    });

    win.setAlwaysOnTop(true, "screen-saver");
    win.setVisibleOnAllWorkspaces(true, { visibleOnFullScreen: true });
    win.setIgnoreMouseEvents(true, { forward: true });

    win.webContents.once("did-finish-load", () => {
      if (!win.isDestroyed()) {
        win.webContents.send("banner:show", payload);
        win.showInactive();
      }
    });

    win.on("closed", () => {
      bannerWindows = bannerWindows.filter((other) => other !== win);
    });

    created.push(win);
  }

  bannerWindows = created;

  await Promise.all(created.map((win) => loadRenderer(win, "banner")));

  bannerDestroyTimer = setTimeout(destroyAllBannerWindows, payload.durationMs + 500);
}

async function showMeetingBanner(meeting: MeetingSnapshot): Promise<void> {
  await showBanner(meetingToBannerPayload(meeting));
}

async function showPreviewBanner(): Promise<void> {
  await showBanner({
    title: "Design sync",
    startsAtLabel:
      "Starts at " +
      new Intl.DateTimeFormat(undefined, {
        hour: "2-digit",
        minute: "2-digit",
      }).format(new Date(Date.now() + 60_000)),
    durationMs: DEFAULT_SETTINGS.bannerDurationMs,
  });
}

async function handleSignIn(): Promise<AppStatus> {
  if (!authService) {
    updateStatus({
      lastError:
        "Sign-in is unavailable: the calendar is configured to use a published ICS feed.",
    });
    return status;
  }

  const account = await authService.signIn();
  updateStatus({
    signedIn: true,
    accountName: accountLabel(account),
    lastError: null,
  });
  monitor.start();
  await monitor.checkNow();
  return status;
}

async function handleSignOut(): Promise<AppStatus> {
  if (!authService) {
    return status;
  }

  await authService.signOut();
  monitor.stop();
  updateStatus({
    signedIn: false,
    accountName: null,
    nextMeeting: null,
    lastError: null,
  });
  return status;
}

function registerIpcHandlers(): void {
  ipcMain.handle("auth:sign-in", handleSignIn);
  ipcMain.handle("auth:sign-out", handleSignOut);
  ipcMain.handle("status:get", () => status);
  ipcMain.handle("calendar:check-now", () => monitor.checkNow());
  ipcMain.handle("banner:preview", showPreviewBanner);
  ipcMain.handle("app:quit", () => {
    isQuitting = true;
    app.quit();
  });
}

app.whenReady().then(async () => {
  loadDotEnv();

  seenStore = new SeenStore({
    path: join(app.getPath("userData"), "seen-reminders.json"),
    onWarn: (message, detail) => {
      log.warn(message, detail);
    },
  });
  seenStore.load();

  sourceConfig = readCalendarSourceConfig();

  let source: CalendarSource;

  if (sourceConfig?.mode === "ics") {
    icsSource = new IcsCalendarSource(sourceConfig.ics.url);
    source = icsSource;
    updateStatus({
      configured: true,
      signedIn: true,
      mode: "ics",
      accountName: null,
      sourceLabel: icsCalendarLabel(null, sourceConfig.ics.url),
      lastError: null,
    });
  } else if (sourceConfig?.mode === "graph") {
    authService = new MicrosoftAuthService(sourceConfig.microsoft);

    try {
      await authService.initialize();
    } catch (error) {
      log.error(error);
      updateStatus({
        lastError:
          error instanceof Error
            ? error.message
            : "Failed to initialize Microsoft authentication.",
      });
    }

    const account = await authService.getAccount();
    updateStatus({
      configured: true,
      signedIn: Boolean(account),
      mode: "graph",
      accountName: accountLabel(account),
      sourceLabel: null,
    });

    source = new GraphCalendarClient(() => authService!.getAccessToken(false));
  } else {
    source = new GraphCalendarClient(async () => {
      throw new Error(
        "Calendar source is not configured. Add either MS_CALENDAR_ICS_URL or MS_CLIENT_ID + MS_TENANT_ID to .env.",
      );
    });
    updateStatus({
      configured: false,
      signedIn: false,
      mode: null,
      lastError:
        "Add MS_CALENDAR_ICS_URL (published ICS feed) or MS_CLIENT_ID + MS_TENANT_ID (Microsoft Graph) to .env.",
    });
  }

  monitor = new CalendarMonitor(source, updateStatus, () => status, showMeetingBanner, seenStore);

  registerIpcHandlers();
  createTray();
  await showSettingsWindow();

  if (status.signedIn) {
    monitor.start();
    if (sourceConfig?.mode === "ics") {
      await monitor.checkNow();
      if (icsSource?.calendarName) {
        updateStatus({
          sourceLabel: icsCalendarLabel(icsSource.calendarName, sourceConfig.ics.url),
        });
      }
    }
  }
});

app.on("activate", () => {
  void showSettingsWindow();
});

app.on("window-all-closed", () => {
  // Keep the tray process alive after all visible windows are closed.
});
