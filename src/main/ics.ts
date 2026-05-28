import ical, {
  type CalendarComponent,
  type CalendarResponse,
  type EventInstance,
  type ParameterValue,
  type VEvent,
} from "node-ical";
import type { EventShowAs, MeetingSnapshot } from "../shared/types";
import type { CalendarSource } from "./calendar-source";

export type IcsFetcher = (url: string) => Promise<string>;

const MAX_FEED_BYTES = 25 * 1024 * 1024;
const FETCH_TIMEOUT_MS = 30_000;

const defaultFetcher: IcsFetcher = async (url) => {
  const controller = new AbortController();
  const timeout = setTimeout(() => controller.abort(), FETCH_TIMEOUT_MS);

  try {
    const response = await fetch(url, {
      redirect: "follow",
      signal: controller.signal,
      headers: { Accept: "text/calendar, */*;q=0.8" },
    });

    if (!response.ok) {
      throw new Error(
        `ICS feed request failed (${response.status} ${response.statusText}).`,
      );
    }

    const contentLength = Number(response.headers.get("content-length") ?? "0");
    if (Number.isFinite(contentLength) && contentLength > MAX_FEED_BYTES) {
      throw new Error(
        `ICS feed is too large (${contentLength} bytes); refusing to load.`,
      );
    }

    const text = await response.text();
    if (text.length > MAX_FEED_BYTES) {
      throw new Error(
        `ICS feed is too large (${text.length} bytes); refusing to load.`,
      );
    }

    return text;
  } finally {
    clearTimeout(timeout);
  }
};

export function pickString(value: ParameterValue | string | undefined): string | undefined {
  if (value == null) {
    return undefined;
  }

  if (typeof value === "string") {
    return value;
  }

  if (typeof value === "object" && "val" in value && typeof value.val === "string") {
    return value.val;
  }

  return undefined;
}

function readEventField(event: VEvent, ...keys: string[]): string | undefined {
  const record = event as unknown as Record<string, unknown>;

  for (const key of keys) {
    const raw = record[key];
    if (raw == null) {
      continue;
    }

    if (typeof raw === "string") {
      return raw;
    }

    if (typeof raw === "object" && "val" in raw && typeof (raw as { val: unknown }).val === "string") {
      return (raw as { val: string }).val;
    }
  }

  return undefined;
}

export function parseShowAs(event: VEvent): EventShowAs {
  const busyStatus = readEventField(event, "MICROSOFT-CDO-BUSYSTATUS")?.toUpperCase();
  if (busyStatus) {
    switch (busyStatus) {
      case "FREE":
        return "free";
      case "TENTATIVE":
        return "tentative";
      case "OOF":
        return "oof";
      case "WORKINGELSEWHERE":
        return "workingElsewhere";
      case "BUSY":
        return "busy";
    }
  }

  if (event.status === "TENTATIVE") {
    return "tentative";
  }

  if (event.transparency === "TRANSPARENT") {
    return "free";
  }

  if (event.transparency === "OPAQUE" || event.status === "CONFIRMED") {
    return "busy";
  }

  return "unknown";
}

export function parseIsAllDay(event: VEvent, instance?: EventInstance): boolean {
  if (instance?.isFullDay) {
    return true;
  }

  if (event.datetype === "date") {
    return true;
  }

  if (event.start?.dateOnly === true) {
    return true;
  }

  return readEventField(event, "MICROSOFT-CDO-ALLDAYEVENT")?.toUpperCase() === "TRUE";
}

export function parseIsCancelled(event: VEvent): boolean {
  return event.status === "CANCELLED" || event.method === "CANCEL";
}

function instanceToMeeting(
  baseEvent: VEvent,
  instance: EventInstance,
): MeetingSnapshot | null {
  const start = instance.start;
  const end = instance.end;
  if (!(start instanceof Date) || !(end instanceof Date)) {
    return null;
  }
  if (!Number.isFinite(start.getTime()) || !Number.isFinite(end.getTime())) {
    return null;
  }

  const sourceEvent = instance.event ?? baseEvent;
  const summary =
    pickString(instance.summary) ??
    pickString(sourceEvent.summary) ??
    pickString(baseEvent.summary) ??
    "";

  return {
    id: baseEvent.uid,
    subject: summary.trim() || "Untitled meeting",
    start: start.toISOString(),
    end: end.toISOString(),
    showAs: parseShowAs(sourceEvent),
    isAllDay: parseIsAllDay(sourceEvent, instance),
    isCancelled: parseIsCancelled(sourceEvent),
  };
}

function isVEvent(item: CalendarComponent | undefined): item is VEvent {
  return Boolean(item && item.type === "VEVENT");
}

export function expandIcsEventsInWindow(
  parsed: CalendarResponse,
  start: Date,
  end: Date,
): MeetingSnapshot[] {
  const meetings: MeetingSnapshot[] = [];

  for (const key of Object.keys(parsed)) {
    if (key === "vcalendar") {
      continue;
    }

    const item = parsed[key] as CalendarComponent | undefined;
    if (!isVEvent(item)) {
      continue;
    }

    let instances: EventInstance[];
    try {
      instances = ical.expandRecurringEvent(item, {
        from: start,
        to: end,
        includeOverrides: true,
        excludeExdates: true,
        expandOngoing: false,
      });
    } catch {
      continue;
    }

    for (const instance of instances) {
      const meeting = instanceToMeeting(item, instance);
      if (meeting) {
        meetings.push(meeting);
      }
    }
  }

  return meetings;
}

export function readCalendarName(parsed: CalendarResponse): string | null {
  const name = parsed.vcalendar?.["WR-CALNAME"];
  if (typeof name === "string") {
    const trimmed = name.trim();
    return trimmed.length > 0 ? trimmed : null;
  }
  return null;
}

export class IcsCalendarSource implements CalendarSource {
  readonly kind = "ics" as const;
  private cachedCalendarName: string | null = null;

  constructor(
    private readonly url: string,
    private readonly fetcher: IcsFetcher = defaultFetcher,
  ) {}

  get calendarName(): string | null {
    return this.cachedCalendarName;
  }

  async listCalendarView(start: Date, end: Date): Promise<MeetingSnapshot[]> {
    const text = await this.fetcher(this.url);
    const parsed = ical.sync.parseICS(text);
    this.cachedCalendarName = readCalendarName(parsed);
    return expandIcsEventsInWindow(parsed, start, end);
  }
}
