import type { MeetingSnapshot } from "../shared/types";

const SEEN_TTL_MS = 24 * 60 * 60 * 1000;

export function reminderKey(meeting: Pick<MeetingSnapshot, "id" | "start">): string {
  return `${meeting.id}:${meeting.start}`;
}

export function pruneSeenReminders(
  seen: Map<string, number>,
  now: Date,
  ttlMs = SEEN_TTL_MS,
): void {
  const threshold = now.getTime() - ttlMs;

  for (const [key, seenAt] of seen.entries()) {
    if (seenAt < threshold) {
      seen.delete(key);
    }
  }
}

export function isReminderCandidate(
  meeting: MeetingSnapshot,
  now: Date,
  leadSeconds: number,
): boolean {
  if (meeting.isCancelled || meeting.isAllDay || meeting.showAs === "free") {
    return false;
  }

  const startMs = Date.parse(meeting.start);
  if (!Number.isFinite(startMs)) {
    return false;
  }

  const msUntilStart = startMs - now.getTime();
  return msUntilStart > 0 && msUntilStart <= leadSeconds * 1000;
}

export function selectDueMeeting(
  meetings: MeetingSnapshot[],
  now: Date,
  leadSeconds: number,
  seen: Map<string, number>,
): MeetingSnapshot | null {
  pruneSeenReminders(seen, now);

  const due = meetings
    .filter((meeting) => isReminderCandidate(meeting, now, leadSeconds))
    .filter((meeting) => !seen.has(reminderKey(meeting)))
    .sort((left, right) => Date.parse(left.start) - Date.parse(right.start));

  const selected = due[0] ?? null;
  if (selected) {
    seen.set(reminderKey(selected), now.getTime());
  }

  return selected;
}

export function selectNextMeeting(
  meetings: MeetingSnapshot[],
  now: Date,
): MeetingSnapshot | null {
  return (
    meetings
      .filter((meeting) => {
        if (meeting.isCancelled || meeting.isAllDay || meeting.showAs === "free") {
          return false;
        }

        const startMs = Date.parse(meeting.start);
        return Number.isFinite(startMs) && startMs > now.getTime();
      })
      .sort((left, right) => Date.parse(left.start) - Date.parse(right.start))[0] ?? null
  );
}
