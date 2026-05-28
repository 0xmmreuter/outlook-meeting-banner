import { contextBridge, ipcRenderer } from "electron";
import type {
  AppStatus,
  BannerPayload,
  CalendarCheckResult,
  MeetingBannerApi,
} from "../shared/types";

const api: MeetingBannerApi = {
  signIn: () => ipcRenderer.invoke("auth:sign-in") as Promise<AppStatus>,
  signOut: () => ipcRenderer.invoke("auth:sign-out") as Promise<AppStatus>,
  getStatus: () => ipcRenderer.invoke("status:get") as Promise<AppStatus>,
  checkNow: () => ipcRenderer.invoke("calendar:check-now") as Promise<CalendarCheckResult>,
  previewBanner: () => ipcRenderer.invoke("banner:preview") as Promise<void>,
  quit: () => ipcRenderer.invoke("app:quit") as Promise<void>,
  onStatusChanged: (callback) => {
    const listener = (_event: Electron.IpcRendererEvent, status: AppStatus): void => {
      callback(status);
    };

    ipcRenderer.on("status:changed", listener);
    return () => {
      ipcRenderer.removeListener("status:changed", listener);
    };
  },
  onBanner: (callback) => {
    const listener = (_event: Electron.IpcRendererEvent, payload: BannerPayload): void => {
      callback(payload);
    };

    ipcRenderer.on("banner:show", listener);
    return () => {
      ipcRenderer.removeListener("banner:show", listener);
    };
  },
};

contextBridge.exposeInMainWorld("meetingBanner", api);
