/// <reference types="vite/client" />

import type { MeetingBannerApi } from "../../shared/types";

declare global {
  interface Window {
    meetingBanner: MeetingBannerApi;
  }
}
