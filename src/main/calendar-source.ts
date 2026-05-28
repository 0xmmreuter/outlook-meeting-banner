import type { MeetingSnapshot } from "../shared/types";

export type CalendarSourceKind = "graph" | "ics";

export interface CalendarSource {
  readonly kind: CalendarSourceKind;
  listCalendarView(start: Date, end: Date): Promise<MeetingSnapshot[]>;
}
