import type { EventShowAs, MeetingSnapshot } from "../shared/types";
import type { CalendarSource } from "./calendar-source";

const GRAPH_ROOT = "https://graph.microsoft.com/v1.0";

interface GraphDateTime {
  dateTime: string;
  timeZone: string;
}

export interface GraphCalendarEvent {
  id: string;
  subject?: string | null;
  start?: GraphDateTime | null;
  end?: GraphDateTime | null;
  showAs?: EventShowAs | null;
  isAllDay?: boolean | null;
  isCancelled?: boolean | null;
}

export interface GraphCalendarResponse {
  value?: GraphCalendarEvent[];
}

export function buildCalendarViewUrl(start: Date, end: Date): string {
  const url = new URL(`${GRAPH_ROOT}/me/calendar/calendarView`);
  url.searchParams.set("startDateTime", start.toISOString());
  url.searchParams.set("endDateTime", end.toISOString());
  url.searchParams.set("$select", "id,subject,start,end,showAs,isAllDay,isCancelled");
  url.searchParams.set("$orderby", "start/dateTime");
  url.searchParams.set("$top", "25");

  return url.toString();
}

export function parseGraphDateTime(value: GraphDateTime | null | undefined): Date | null {
  if (!value?.dateTime) {
    return null;
  }

  const trimmed = value.dateTime.trim();
  const millisecondPrecision = trimmed.replace(/(\.\d{3})\d+/, "$1");
  const hasZone = /(?:Z|[+-]\d{2}:\d{2})$/i.test(millisecondPrecision);
  const zoneSuffix = value.timeZone?.toUpperCase() === "UTC" && !hasZone ? "Z" : "";
  const parsed = new Date(`${millisecondPrecision}${zoneSuffix}`);

  return Number.isFinite(parsed.getTime()) ? parsed : null;
}

export function mapGraphEventToMeeting(event: GraphCalendarEvent): MeetingSnapshot | null {
  const start = parseGraphDateTime(event.start);
  const end = parseGraphDateTime(event.end);

  if (!event.id || !start || !end) {
    return null;
  }

  return {
    id: event.id,
    subject: event.subject?.trim() || "Untitled meeting",
    start: start.toISOString(),
    end: end.toISOString(),
    showAs: event.showAs ?? "unknown",
    isAllDay: Boolean(event.isAllDay),
    isCancelled: Boolean(event.isCancelled),
  };
}

export class GraphCalendarClient implements CalendarSource {
  readonly kind = "graph" as const;

  constructor(private readonly getAccessToken: () => Promise<string>) {}

  async listCalendarView(start: Date, end: Date): Promise<MeetingSnapshot[]> {
    const accessToken = await this.getAccessToken();
    const response = await fetch(buildCalendarViewUrl(start, end), {
      headers: {
        Authorization: `Bearer ${accessToken}`,
        Accept: "application/json",
      },
    });

    if (!response.ok) {
      const body = await response.text().catch(() => "");
      throw new Error(
        `Microsoft Graph calendar request failed (${response.status}): ${
          body || response.statusText
        }`,
      );
    }

    const payload = (await response.json()) as GraphCalendarResponse;
    return (payload.value ?? [])
      .map(mapGraphEventToMeeting)
      .filter((meeting): meeting is MeetingSnapshot => Boolean(meeting));
  }
}
