import type { AppStatus, CalendarCheckResult, MeetingSnapshot } from "../shared/types";
import { DEFAULT_SETTINGS } from "../shared/types";
import type { CalendarSource } from "./calendar-source";
import { selectDueMeeting, selectNextMeeting } from "./scheduler";
import type { SeenStore } from "./seen-store";
import { statusWithMeeting } from "./status";

export type StatusUpdater = (patch: Partial<AppStatus>) => AppStatus;
export type BannerPresenter = (meeting: MeetingSnapshot) => Promise<void> | void;

export class CalendarMonitor {
  private timer: NodeJS.Timeout | null = null;

  constructor(
    private readonly source: CalendarSource,
    private readonly updateStatus: StatusUpdater,
    private readonly getStatus: () => AppStatus,
    private readonly showBanner: BannerPresenter,
    private readonly seenStore: SeenStore,
  ) {}

  start(): void {
    if (this.timer) {
      return;
    }

    this.updateStatus({ polling: true });
    this.timer = setInterval(() => {
      void this.checkNow();
    }, DEFAULT_SETTINGS.pollIntervalMs);
    void this.checkNow();
  }

  stop(): void {
    if (!this.timer) {
      return;
    }

    clearInterval(this.timer);
    this.timer = null;
    this.updateStatus({ polling: false });
  }

  async checkNow(now = new Date()): Promise<CalendarCheckResult> {
    try {
      const start = now;
      const end = new Date(now.getTime() + DEFAULT_SETTINGS.lookAheadMinutes * 60_000);
      const meetings = await this.source.listCalendarView(start, end);
      const nextMeeting = selectNextMeeting(meetings, now);
      const dueMeeting = selectDueMeeting(
        meetings,
        now,
        DEFAULT_SETTINGS.leadSeconds,
        this.seenStore.getMap(),
      );

      const nextStatus = statusWithMeeting(this.getStatus(), nextMeeting);
      this.updateStatus(nextStatus);

      if (dueMeeting) {
        // Persist the dedupe set immediately so a crash between firing the
        // banner and the next poll cannot resurrect this meeting.
        this.seenStore.save();
        await this.showBanner(dueMeeting);
      }

      return {
        status: this.getStatus(),
        triggeredMeeting: dueMeeting,
      };
    } catch (error) {
      this.updateStatus({
        lastSyncAt: new Date().toISOString(),
        lastError: error instanceof Error ? error.message : String(error),
      });

      return {
        status: this.getStatus(),
        triggeredMeeting: null,
      };
    }
  }
}
