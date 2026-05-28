import { describe, expect, it } from "vitest";
import type { MeetingSnapshot } from "../src/shared/types";
import {
  isReminderCandidate,
  reminderKey,
  selectDueMeeting,
  selectNextMeeting,
} from "../src/main/scheduler";

function meeting(overrides: Partial<MeetingSnapshot> = {}): MeetingSnapshot {
  return {
    id: "event-1",
    subject: "Planning",
    start: "2026-05-26T10:01:00.000Z",
    end: "2026-05-26T10:30:00.000Z",
    showAs: "busy",
    isAllDay: false,
    isCancelled: false,
    ...overrides,
  };
}

describe("scheduler", () => {
  const now = new Date("2026-05-26T10:00:10.000Z");

  it("selects a meeting inside the one-minute reminder window", () => {
    const selected = selectDueMeeting([meeting()], now, 60, new Map());
    expect(selected?.id).toBe("event-1");
  });

  it("ignores free, cancelled, all-day, running, and far future meetings", () => {
    expect(isReminderCandidate(meeting({ showAs: "free" }), now, 60)).toBe(false);
    expect(isReminderCandidate(meeting({ isCancelled: true }), now, 60)).toBe(false);
    expect(isReminderCandidate(meeting({ isAllDay: true }), now, 60)).toBe(false);
    expect(
      isReminderCandidate(meeting({ start: "2026-05-26T09:59:00.000Z" }), now, 60),
    ).toBe(false);
    expect(
      isReminderCandidate(meeting({ start: "2026-05-26T10:05:00.000Z" }), now, 60),
    ).toBe(false);
  });

  it("dedupes reminders by event id and start time", () => {
    const seen = new Map<string, number>();
    const candidate = meeting();

    expect(selectDueMeeting([candidate], now, 60, seen)).toEqual(candidate);
    expect(selectDueMeeting([candidate], now, 60, seen)).toBeNull();
    expect(seen.has(reminderKey(candidate))).toBe(true);
  });

  it("returns the next eligible meeting", () => {
    const selected = selectNextMeeting(
      [
        meeting({ id: "far", start: "2026-05-26T10:09:00.000Z" }),
        meeting({ id: "free", showAs: "free", start: "2026-05-26T10:02:00.000Z" }),
        meeting({ id: "near", start: "2026-05-26T10:03:00.000Z" }),
      ],
      now,
    );

    expect(selected?.id).toBe("near");
  });
});
