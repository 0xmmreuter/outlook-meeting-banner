export type EventShowAs =
  | "free"
  | "tentative"
  | "busy"
  | "oof"
  | "workingElsewhere"
  | "unknown";

export interface MeetingSnapshot {
  id: string;
  subject: string;
  start: string;
  end: string;
  showAs: EventShowAs;
  isAllDay: boolean;
  isCancelled: boolean;
}

export interface BannerPayload {
  title: string;
  startsAtLabel: string;
  durationMs: number;
  /**
   * Epoch ms when the main process decided to show the banner. Forwarded
   * unchanged to every per-display BrowserWindow so the renderer can apply a
   * negative `animation-delay` and keep all windows in lockstep regardless
   * of per-window load latency.
   */
  bannerStartedAt: number;
}

export type ScreenScope = "all" | "primary";

export interface AppSettings {
  leadSeconds: number;
  pollIntervalMs: number;
  lookAheadMinutes: number;
  bannerDurationMs: number;
  screenScope: ScreenScope;
  bannerContent: "title-time";
}

export type CalendarSourceMode = "graph" | "ics";

export interface AppStatus {
  configured: boolean;
  signedIn: boolean;
  polling: boolean;
  mode: CalendarSourceMode | null;
  accountName: string | null;
  sourceLabel: string | null;
  nextMeeting: MeetingSnapshot | null;
  lastSyncAt: string | null;
  lastError: string | null;
}

export interface CalendarCheckResult {
  status: AppStatus;
  triggeredMeeting: MeetingSnapshot | null;
}

export interface MeetingBannerApi {
  signIn: () => Promise<AppStatus>;
  signOut: () => Promise<AppStatus>;
  getStatus: () => Promise<AppStatus>;
  checkNow: () => Promise<CalendarCheckResult>;
  previewBanner: () => Promise<void>;
  quit: () => Promise<void>;
  onStatusChanged: (callback: (status: AppStatus) => void) => () => void;
  onBanner: (callback: (payload: BannerPayload) => void) => () => void;
}

export const DEFAULT_SETTINGS: AppSettings = {
  leadSeconds: 120,
  pollIntervalMs: 30_000,
  lookAheadMinutes: 10,
  bannerDurationMs: 32_000,
  screenScope: "all",
  bannerContent: "title-time",
};
