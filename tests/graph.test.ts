import { describe, expect, it } from "vitest";
import { buildCalendarViewUrl, mapGraphEventToMeeting, parseGraphDateTime } from "../src/main/graph";

describe("Graph calendar helpers", () => {
  it("builds a calendarView URL with UTC window and selected fields", () => {
    const url = new URL(
      buildCalendarViewUrl(
        new Date("2026-05-26T10:00:00.000Z"),
        new Date("2026-05-26T10:10:00.000Z"),
      ),
    );

    expect(url.pathname).toBe("/v1.0/me/calendar/calendarView");
    expect(url.searchParams.get("startDateTime")).toBe("2026-05-26T10:00:00.000Z");
    expect(url.searchParams.get("endDateTime")).toBe("2026-05-26T10:10:00.000Z");
    expect(url.searchParams.get("$select")).toContain("subject");
    expect(url.searchParams.get("$orderby")).toBe("start/dateTime");
  });

  it("parses Microsoft Graph UTC date values with seven fractional digits", () => {
    const parsed = parseGraphDateTime({
      dateTime: "2026-05-26T10:01:00.1234567",
      timeZone: "UTC",
    });

    expect(parsed?.toISOString()).toBe("2026-05-26T10:01:00.123Z");
  });

  it("maps Graph events to meeting snapshots with safe defaults", () => {
    const meeting = mapGraphEventToMeeting({
      id: "abc",
      subject: "  ",
      start: { dateTime: "2026-05-26T10:01:00", timeZone: "UTC" },
      end: { dateTime: "2026-05-26T10:30:00", timeZone: "UTC" },
      showAs: "busy",
      isAllDay: false,
      isCancelled: false,
    });

    expect(meeting).toMatchObject({
      id: "abc",
      subject: "Untitled meeting",
      start: "2026-05-26T10:01:00.000Z",
      end: "2026-05-26T10:30:00.000Z",
    });
  });
});
