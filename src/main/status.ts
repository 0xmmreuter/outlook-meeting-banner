import type { AppStatus, MeetingSnapshot } from "../shared/types";

export const initialStatus: AppStatus = {
  configured: false,
  signedIn: false,
  polling: false,
  mode: null,
  accountName: null,
  sourceLabel: null,
  nextMeeting: null,
  lastSyncAt: null,
  lastError: null,
};

export function accountLabel(account: { name?: string; username?: string } | null): string | null {
  return account?.name ?? account?.username ?? null;
}

export function icsCalendarLabel(name: string | null, url: string): string {
  if (name) {
    return name;
  }

  try {
    const parsed = new URL(url);
    return `Published feed (${parsed.host})`;
  } catch {
    return "Published feed";
  }
}

export function statusWithMeeting(
  status: AppStatus,
  nextMeeting: MeetingSnapshot | null,
): AppStatus {
  return {
    ...status,
    nextMeeting,
    lastSyncAt: new Date().toISOString(),
    lastError: null,
  };
}
