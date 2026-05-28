import { useEffect, useMemo, useState } from "react";
import type { ReactElement } from "react";
import type { AppStatus, MeetingSnapshot } from "../../../shared/types";

const emptyStatus: AppStatus = {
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

function formatDateTime(iso: string | null): string {
  if (!iso) {
    return "Never";
  }

  return new Intl.DateTimeFormat(undefined, {
    weekday: "short",
    hour: "2-digit",
    minute: "2-digit",
  }).format(new Date(iso));
}

function MeetingCard({ meeting }: { meeting: MeetingSnapshot | null }): ReactElement {
  if (!meeting) {
    return (
      <section className="panel muted-panel">
        <div className="panel-label">Next meeting</div>
        <p>No upcoming busy meetings in the next 10 minutes.</p>
      </section>
    );
  }

  return (
    <section className="panel">
      <div className="panel-label">Next meeting</div>
      <h2>{meeting.subject}</h2>
      <p>{formatDateTime(meeting.start)}</p>
    </section>
  );
}

export function SettingsApp(): ReactElement {
  const [status, setStatus] = useState<AppStatus>(emptyStatus);
  const [busyAction, setBusyAction] = useState<string | null>(null);

  useEffect(() => {
    let mounted = true;

    window.meetingBanner.getStatus().then((nextStatus) => {
      if (mounted) {
        setStatus(nextStatus);
      }
    });

    const unsubscribe = window.meetingBanner.onStatusChanged(setStatus);

    return () => {
      mounted = false;
      unsubscribe();
    };
  }, []);

  const statusText = useMemo(() => {
    if (!status.configured) {
      return "Setup required";
    }

    if (!status.signedIn) {
      return "Ready to connect";
    }

    return status.polling ? "Monitoring calendar" : "Connected";
  }, [status.configured, status.polling, status.signedIn]);

  async function runAction(label: string, action: () => Promise<unknown>): Promise<void> {
    setBusyAction(label);
    try {
      await action();
    } finally {
      setBusyAction(null);
    }
  }

  return (
    <main className="settings-shell">
      <header className="settings-header">
        <div>
          <p className="eyebrow">Outlook Meeting Banner</p>
          <h1>{statusText}</h1>
        </div>
        <span className={status.signedIn ? "status-pill connected" : "status-pill"}>
          {status.signedIn ? "Online" : "Offline"}
        </span>
      </header>

      <section className="panel account-panel">
        <div className="panel-label">
          {status.mode === "ics" ? "Calendar source" : "Microsoft 365"}
        </div>
        <p className="account-name">
          {status.mode === "ics"
            ? status.sourceLabel ?? "Published calendar feed"
            : status.accountName ?? "No account connected"}
        </p>
        <p className="account-detail">
          {status.mode === "ics" ? "Published ICS feed · " : null}
          Last sync: {formatDateTime(status.lastSyncAt)}
        </p>
      </section>

      {status.lastError ? (
        <section className="error-panel" role="alert">
          {status.lastError}
        </section>
      ) : null}

      <MeetingCard meeting={status.nextMeeting} />

      <section className="button-grid" aria-label="Actions">
        {status.mode === "ics" ? null : (
          <button
            type="button"
            className="primary-button"
            disabled={!status.configured || status.signedIn || Boolean(busyAction)}
            onClick={() => runAction("sign-in", window.meetingBanner.signIn)}
          >
            {busyAction === "sign-in" ? "Signing in..." : "Sign in"}
          </button>
        )}
        <button
          type="button"
          disabled={!status.signedIn || Boolean(busyAction)}
          onClick={() => runAction("check", window.meetingBanner.checkNow)}
        >
          {busyAction === "check" ? "Checking..." : "Check now"}
        </button>
        <button
          type="button"
          disabled={Boolean(busyAction)}
          onClick={() => runAction("preview", window.meetingBanner.previewBanner)}
        >
          Preview banner
        </button>
        {status.mode === "ics" ? null : (
          <button
            type="button"
            disabled={!status.signedIn || Boolean(busyAction)}
            onClick={() => runAction("sign-out", window.meetingBanner.signOut)}
          >
            Sign out
          </button>
        )}
      </section>

      <footer className="settings-footer">
        <button type="button" className="text-button" onClick={window.meetingBanner.quit}>
          Quit app
        </button>
      </footer>
    </main>
  );
}
