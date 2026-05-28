import { describe, expect, it } from "vitest";
import ical from "node-ical";
import {
  expandIcsEventsInWindow,
  IcsCalendarSource,
  parseIsAllDay,
  parseIsCancelled,
  parseShowAs,
  readCalendarName,
} from "../src/main/ics";

const TZ_BLOCK = `BEGIN:VTIMEZONE\r
TZID:UTC\r
BEGIN:STANDARD\r
DTSTART:19700101T000000\r
TZOFFSETFROM:+0000\r
TZOFFSETTO:+0000\r
TZNAME:UTC\r
END:STANDARD\r
END:VTIMEZONE\r
`;

function buildCalendar(events: string[]): string {
  return [
    "BEGIN:VCALENDAR",
    "VERSION:2.0",
    "PRODID:-//Test//Test//EN",
    "METHOD:PUBLISH",
    "X-WR-CALNAME:Mark's Calendar",
    TZ_BLOCK.trim(),
    ...events,
    "END:VCALENDAR",
  ].join("\r\n");
}

function singleEvent(overrides: Record<string, string> = {}): string {
  const defaults: Record<string, string> = {
    UID: "single-event-1",
    DTSTAMP: "20260526T080000Z",
    "DTSTART;TZID=UTC": "20260601T090000",
    "DTEND;TZID=UTC": "20260601T093000",
    SUMMARY: "Single one-off meeting",
    STATUS: "CONFIRMED",
    TRANSP: "OPAQUE",
    "X-MICROSOFT-CDO-BUSYSTATUS": "BUSY",
    "X-MICROSOFT-CDO-ALLDAYEVENT": "FALSE",
  };
  const merged = { ...defaults, ...overrides };
  const lines = ["BEGIN:VEVENT"];
  for (const [key, value] of Object.entries(merged)) {
    lines.push(`${key}:${value}`);
  }
  lines.push("END:VEVENT");
  return lines.join("\r\n");
}

describe("parseShowAs", () => {
  it("honors X-MICROSOFT-CDO-BUSYSTATUS over TRANSP", () => {
    const ics = buildCalendar([
      singleEvent({
        "X-MICROSOFT-CDO-BUSYSTATUS": "FREE",
        TRANSP: "OPAQUE",
      }),
    ]);
    const parsed = ical.sync.parseICS(ics);
    const event = parsed["single-event-1"];
    if (!event || event.type !== "VEVENT") throw new Error("missing event");
    expect(parseShowAs(event)).toBe("free");
  });

  it("maps each Microsoft busy status value", () => {
    for (const [busyStatus, expected] of [
      ["FREE", "free"],
      ["TENTATIVE", "tentative"],
      ["OOF", "oof"],
      ["WORKINGELSEWHERE", "workingElsewhere"],
      ["BUSY", "busy"],
    ] as const) {
      const ics = buildCalendar([
        singleEvent({
          UID: `evt-${busyStatus}`,
          "X-MICROSOFT-CDO-BUSYSTATUS": busyStatus,
        }),
      ]);
      const parsed = ical.sync.parseICS(ics);
      const event = parsed[`evt-${busyStatus}`];
      if (!event || event.type !== "VEVENT") throw new Error("missing event");
      expect(parseShowAs(event)).toBe(expected);
    }
  });

  it("falls back to TRANSP when X-MICROSOFT-CDO-BUSYSTATUS is absent", () => {
    const ics = `BEGIN:VCALENDAR\r\nVERSION:2.0\r\nPRODID:-//T//T//EN\r\n${TZ_BLOCK}BEGIN:VEVENT\r\nUID:no-cdo\r\nDTSTAMP:20260526T080000Z\r\nDTSTART;TZID=UTC:20260601T090000\r\nDTEND;TZID=UTC:20260601T093000\r\nSUMMARY:m\r\nSTATUS:CONFIRMED\r\nTRANSP:TRANSPARENT\r\nEND:VEVENT\r\nEND:VCALENDAR`;
    const parsed = ical.sync.parseICS(ics);
    const event = parsed["no-cdo"];
    if (!event || event.type !== "VEVENT") throw new Error("missing event");
    expect(parseShowAs(event)).toBe("free");
  });
});

describe("parseIsAllDay / parseIsCancelled", () => {
  it("recognizes Microsoft all-day flag", () => {
    const ics = buildCalendar([
      singleEvent({
        "X-MICROSOFT-CDO-ALLDAYEVENT": "TRUE",
      }),
    ]);
    const parsed = ical.sync.parseICS(ics);
    const event = parsed["single-event-1"];
    if (!event || event.type !== "VEVENT") throw new Error("missing event");
    expect(parseIsAllDay(event)).toBe(true);
  });

  it("treats STATUS:CANCELLED as cancelled", () => {
    const ics = buildCalendar([singleEvent({ STATUS: "CANCELLED" })]);
    const parsed = ical.sync.parseICS(ics);
    const event = parsed["single-event-1"];
    if (!event || event.type !== "VEVENT") throw new Error("missing event");
    expect(parseIsCancelled(event)).toBe(true);
  });
});

describe("expandIcsEventsInWindow", () => {
  it("returns single-occurrence events that overlap the window", () => {
    const ics = buildCalendar([singleEvent()]);
    const parsed = ical.sync.parseICS(ics);

    const meetings = expandIcsEventsInWindow(
      parsed,
      new Date("2026-06-01T08:00:00.000Z"),
      new Date("2026-06-01T10:00:00.000Z"),
    );

    expect(meetings).toHaveLength(1);
    expect(meetings[0]).toMatchObject({
      id: "single-event-1",
      subject: "Single one-off meeting",
      start: "2026-06-01T09:00:00.000Z",
      end: "2026-06-01T09:30:00.000Z",
      showAs: "busy",
      isAllDay: false,
      isCancelled: false,
    });
  });

  it("excludes events outside the window", () => {
    const ics = buildCalendar([singleEvent()]);
    const parsed = ical.sync.parseICS(ics);

    const meetings = expandIcsEventsInWindow(
      parsed,
      new Date("2026-06-02T00:00:00.000Z"),
      new Date("2026-06-03T00:00:00.000Z"),
    );

    expect(meetings).toEqual([]);
  });

  it("expands weekly recurring events", () => {
    const recurring = `BEGIN:VEVENT\r
UID:weekly-1\r
DTSTAMP:20260526T080000Z\r
DTSTART;TZID=UTC:20260601T140000\r
DTEND;TZID=UTC:20260601T143000\r
SUMMARY:Weekly sync\r
RRULE:FREQ=WEEKLY;BYDAY=MO;COUNT=4\r
STATUS:CONFIRMED\r
TRANSP:OPAQUE\r
X-MICROSOFT-CDO-BUSYSTATUS:BUSY\r
END:VEVENT`;
    const parsed = ical.sync.parseICS(buildCalendar([recurring]));

    const meetings = expandIcsEventsInWindow(
      parsed,
      new Date("2026-06-01T00:00:00.000Z"),
      new Date("2026-06-30T00:00:00.000Z"),
    );

    expect(meetings).toHaveLength(4);
    expect(meetings.map((m) => m.start)).toEqual([
      "2026-06-01T14:00:00.000Z",
      "2026-06-08T14:00:00.000Z",
      "2026-06-15T14:00:00.000Z",
      "2026-06-22T14:00:00.000Z",
    ]);
    expect(new Set(meetings.map((m) => m.id))).toEqual(new Set(["weekly-1"]));
  });

  it("applies EXDATE to skip cancelled occurrences", () => {
    const recurring = `BEGIN:VEVENT\r
UID:weekly-exdate\r
DTSTAMP:20260526T080000Z\r
DTSTART;TZID=UTC:20260601T140000\r
DTEND;TZID=UTC:20260601T143000\r
SUMMARY:Weekly with exception\r
RRULE:FREQ=WEEKLY;BYDAY=MO;COUNT=3\r
EXDATE;TZID=UTC:20260608T140000\r
STATUS:CONFIRMED\r
TRANSP:OPAQUE\r
X-MICROSOFT-CDO-BUSYSTATUS:BUSY\r
END:VEVENT`;
    const parsed = ical.sync.parseICS(buildCalendar([recurring]));

    const meetings = expandIcsEventsInWindow(
      parsed,
      new Date("2026-06-01T00:00:00.000Z"),
      new Date("2026-06-30T00:00:00.000Z"),
    );

    expect(meetings.map((m) => m.start)).toEqual([
      "2026-06-01T14:00:00.000Z",
      "2026-06-15T14:00:00.000Z",
    ]);
  });

  it("ignores non-VEVENT components", () => {
    const parsed = ical.sync.parseICS(buildCalendar([]));
    const meetings = expandIcsEventsInWindow(
      parsed,
      new Date("2026-01-01T00:00:00.000Z"),
      new Date("2027-01-01T00:00:00.000Z"),
    );
    expect(meetings).toEqual([]);
  });
});

describe("readCalendarName", () => {
  it("extracts X-WR-CALNAME from the VCALENDAR block", () => {
    const parsed = ical.sync.parseICS(buildCalendar([]));
    expect(readCalendarName(parsed)).toBe("Mark's Calendar");
  });

  it("returns null when the calendar has no name", () => {
    const ics = `BEGIN:VCALENDAR\r\nVERSION:2.0\r\nPRODID:-//T//T//EN\r\nEND:VCALENDAR`;
    expect(readCalendarName(ical.sync.parseICS(ics))).toBeNull();
  });
});

describe("IcsCalendarSource", () => {
  it("fetches, parses, and returns meetings via the injected fetcher", async () => {
    const ics = buildCalendar([singleEvent()]);
    const source = new IcsCalendarSource("https://example.invalid/cal.ics", async (url) => {
      expect(url).toBe("https://example.invalid/cal.ics");
      return ics;
    });

    const meetings = await source.listCalendarView(
      new Date("2026-06-01T00:00:00.000Z"),
      new Date("2026-06-02T00:00:00.000Z"),
    );

    expect(source.kind).toBe("ics");
    expect(source.calendarName).toBe("Mark's Calendar");
    expect(meetings).toHaveLength(1);
    expect(meetings[0]?.subject).toBe("Single one-off meeting");
  });
});
