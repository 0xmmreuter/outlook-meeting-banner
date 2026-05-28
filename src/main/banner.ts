import type { BannerPayload, MeetingSnapshot } from "../shared/types";
import { DEFAULT_SETTINGS } from "../shared/types";

export function formatMeetingTime(startIso: string, locale = undefined): string {
  const date = new Date(startIso);

  return new Intl.DateTimeFormat(locale, {
    hour: "2-digit",
    minute: "2-digit",
  }).format(date);
}

export function meetingToBannerPayload(
  meeting: MeetingSnapshot,
): Omit<BannerPayload, "bannerStartedAt"> {
  return {
    title: meeting.subject,
    startsAtLabel: `Starts at ${formatMeetingTime(meeting.start)}`,
    durationMs: DEFAULT_SETTINGS.bannerDurationMs,
  };
}
