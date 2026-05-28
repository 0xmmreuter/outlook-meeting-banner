import { useEffect, useState } from "react";
import type { CSSProperties, ReactElement } from "react";
import type { BannerPayload } from "../../../shared/types";

type BannerStyle = CSSProperties & {
  "--banner-duration": string;
  "--banner-delay": string;
};

function TowPlane(): ReactElement {
  return (
    <svg
      className="tow-plane"
      viewBox="0 0 120 64"
      xmlns="http://www.w3.org/2000/svg"
      aria-hidden="true"
    >
      <ellipse cx="54" cy="58" rx="36" ry="2.4" fill="rgba(0, 0, 0, 0.18)" />
      <path
        d="M 10 32 L 28 22 L 86 22 Q 100 22 110 28 L 118 32 L 110 36 Q 100 42 86 42 L 28 42 Z"
        fill="#e63946"
        stroke="#161616"
        strokeWidth="2"
        strokeLinejoin="round"
      />
      <path
        d="M 14 30 L 26 24 L 26 32 Z"
        fill="#dbeafe"
        stroke="#161616"
        strokeWidth="1.5"
        strokeLinejoin="round"
      />
      <path
        d="M 48 38 L 72 38 L 62 54 L 50 54 Z"
        fill="#b21e2f"
        stroke="#161616"
        strokeWidth="2"
        strokeLinejoin="round"
      />
      <path
        d="M 88 22 L 102 8 L 112 10 L 100 22 Z"
        fill="#b21e2f"
        stroke="#161616"
        strokeWidth="2"
        strokeLinejoin="round"
      />
      <circle cx="40" cy="30" r="1.6" fill="#dbeafe" />
      <circle cx="48" cy="30" r="1.6" fill="#dbeafe" />
      <circle cx="56" cy="30" r="1.6" fill="#dbeafe" />
      <circle cx="64" cy="30" r="1.6" fill="#dbeafe" />
      <circle cx="72" cy="30" r="1.6" fill="#dbeafe" />
      <circle cx="80" cy="30" r="1.6" fill="#dbeafe" />
    </svg>
  );
}

function TowRope(): ReactElement {
  return (
    <svg
      className="tow-rope"
      viewBox="0 0 100 30"
      preserveAspectRatio="none"
      xmlns="http://www.w3.org/2000/svg"
      aria-hidden="true"
    >
      <path
        d="M 2 8 Q 50 28 98 12"
        fill="none"
        stroke="#161616"
        strokeWidth="2.5"
        strokeLinecap="round"
      />
    </svg>
  );
}

export function BannerView({ payload }: { payload: BannerPayload }): ReactElement {
  // Each per-display window loads independently, so each one's animation
  // starts at a slightly different wall-clock time. We pin every window's
  // animation to a shared start (payload.bannerStartedAt) by setting a
  // negative animation-delay equal to the elapsed time, clamped so a
  // future-dated payload never reverses the animation.
  const elapsed = Math.max(0, Date.now() - payload.bannerStartedAt);
  const style: BannerStyle = {
    "--banner-duration": `${payload.durationMs}ms`,
    "--banner-delay": `-${elapsed}ms`,
  };

  return (
    <main className="banner-shell" style={style}>
      <div className="tow-assembly" aria-live="assertive">
        <TowPlane />
        <TowRope />
        <section className="flying-banner">
          <div className="banner-kicker">Meeting starting</div>
          <div className="banner-title">{payload.title}</div>
          <div className="banner-time">{payload.startsAtLabel}</div>
        </section>
      </div>
    </main>
  );
}

export function BannerApp(): ReactElement | null {
  const [payload, setPayload] = useState<BannerPayload | null>(null);

  useEffect(() => {
    return window.meetingBanner.onBanner((nextPayload) => {
      setPayload(nextPayload);
    });
  }, []);

  if (!payload) {
    return null;
  }

  return <BannerView payload={payload} />;
}
