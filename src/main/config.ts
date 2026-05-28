import { app } from "electron";
import { existsSync } from "node:fs";
import { join } from "node:path";
import dotenv from "dotenv";

export interface MicrosoftConfig {
  clientId: string;
  tenantId: string;
  authorityHost: string;
  authority: string;
}

export interface IcsFeedConfig {
  url: string;
}

export type CalendarSourceConfig =
  | { mode: "graph"; microsoft: MicrosoftConfig }
  | { mode: "ics"; ics: IcsFeedConfig }
  | null;

export function loadDotEnv(): void {
  const candidates = [
    join(process.cwd(), ".env"),
    join(app.getAppPath(), ".env"),
    app.isPackaged ? join(process.resourcesPath, ".env") : null,
  ].filter((path): path is string => Boolean(path));

  for (const candidate of candidates) {
    if (existsSync(candidate)) {
      dotenv.config({ path: candidate });
      return;
    }
  }
}

export function readMicrosoftConfig(): MicrosoftConfig | null {
  const clientId = process.env.MS_CLIENT_ID?.trim();
  const tenantId = process.env.MS_TENANT_ID?.trim();
  const authorityHost =
    process.env.MS_AUTHORITY_HOST?.trim() || "https://login.microsoftonline.com";

  if (!clientId || !tenantId) {
    return null;
  }

  return {
    clientId,
    tenantId,
    authorityHost,
    authority: `${authorityHost.replace(/\/$/, "")}/${tenantId}`,
  };
}

export function readIcsFeedConfig(): IcsFeedConfig | null {
  const raw = process.env.MS_CALENDAR_ICS_URL?.trim();
  if (!raw) {
    return null;
  }

  let parsed: URL;
  try {
    parsed = new URL(raw);
  } catch {
    return null;
  }

  if (parsed.protocol !== "https:" && parsed.protocol !== "http:") {
    return null;
  }

  return { url: parsed.toString() };
}

/**
 * Chooses the calendar source mode. ICS wins if configured because it requires
 * no sign-in; users add it intentionally when Graph auth is blocked.
 */
export function readCalendarSourceConfig(): CalendarSourceConfig {
  const ics = readIcsFeedConfig();
  if (ics) {
    return { mode: "ics", ics };
  }

  const microsoft = readMicrosoftConfig();
  if (microsoft) {
    return { mode: "graph", microsoft };
  }

  return null;
}
