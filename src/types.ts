/**
 * Shared types for the calendar sync Worker.
 *
 * A CalendarEvent is the provider-neutral model. The iCloud CalDAV client,
 * the Google Calendar client and the Microsoft Graph client all convert
 * to/from this shape, and the sync engine only ever works with it.
 *
 * SYNC MODEL — hub and spoke, iCloud is the master:
 *  - iCloud always wins conflicts.
 *  - An event deleted in iCloud deletes its mirrors in Google and Outlook.
 *  - An event deleted in Google or Outlook only is re-created from iCloud.
 *  - An event created in Google/Outlook is copied INTO iCloud first, then
 *    mirrored to the third calendar from iCloud.
 */

/** A point in time. Exactly one of `dateTime` / `date` is set. */
export interface EventDateTime {
  /** Wall-clock ISO string without an offset, e.g. "2026-12-10T09:00:00". */
  dateTime?: string;
  /** All-day date, e.g. "2026-12-10". */
  date?: string;
  /** IANA timezone for a floating dateTime, e.g. "Europe/Bucharest". */
  timeZone?: string;
}

export interface CalendarEvent {
  /** Stable iCalendar UID — the dedup key across both providers. */
  uid: string;
  summary: string;
  description?: string;
  location?: string;
  start: EventDateTime;
  end: EventDateTime;
  /** True when start/end are VALUE=DATE all-day dates. */
  allDay: boolean;
  /**
   * Raw RRULE value (without the "RRULE:" prefix),
   * e.g. "FREQ=WEEKLY;BYDAY=MO,WE,FR". Recurring events are copied as a
   * single master VEVENT; exception instances (RECURRENCE-ID) are not synced.
   */
  rrule?: string;
  /** Epoch ms of the last modification (LAST-MODIFIED, else DTSTAMP). */
  updatedMs: number;
  status?: 'confirmed' | 'cancelled' | 'tentative';
}

/** One mirrored event, keyed by iCalendar UID in the sync state. */
export interface Mapping {
  /** Google Calendar event id of the mirrored copy. */
  googleId: string;
  /** Microsoft Graph event id of the mirrored copy. */
  outlookId: string;
  /** iCloud CalDAV path of the master copy, e.g. "/…/calendars/<id>/<uid>.ics". */
  icloudHref: string;
  /** Last-seen `updated` of the Google copy (epoch ms). */
  googleUpdatedMs: number;
  /** Last-seen `updated` of the Outlook copy (epoch ms). */
  outlookUpdatedMs: number;
  /** Last-seen `updated` of the iCloud copy (epoch ms). */
  icloudUpdatedMs: number;
}

/** Everything persisted in KV under the key `sync-state`. */
export interface SyncState {
  mappings: Record<string, Mapping>;
  lastRunAt?: string;
  lastRunStatus?: 'ok' | 'error' | 'dry-run';
  lastStats?: SyncStats;
  lastError?: string;
  /** Most recent run's activity, shown on the dashboard. */
  recentActivity?: { at: string; actions: string[]; errors: string[] };
  /**
   * Paused (disconnected) — set from the dashboard. While paused, cron and
   * manual syncs do nothing and copies stay in each calendar as ordinary
   * events. Mappings are kept, so resuming re-adopts the copies exactly
   * (no duplicates). See README §8.
   */
  paused?: boolean;
  /** Usage counters (CalendarBridge-style): total runs and events mirrored. */
  usage?: { totalRuns: number; totalMirrored: number; firstRunAt?: string };
}

export interface SyncStats {
  icloudEvents: number;
  googleEvents: number;
  outlookEvents: number;
  createdGoogle: number;
  updatedGoogle: number;
  deletedGoogle: number;
  createdOutlook: number;
  updatedOutlook: number;
  deletedOutlook: number;
  createdIcloud: number;
  updatedIcloud: number;
  deletedIcloud: number;
  skipped: number;
  startedAt: string;
  finishedAt: string;
}

export interface Env {
  SYNC_STATE: KVNamespace;
  GOOGLE_CLIENT_ID: string;
  GOOGLE_CLIENT_SECRET: string;
  GOOGLE_REFRESH_TOKEN: string;
  GOOGLE_CALENDAR_ID: string;
  MS_CLIENT_ID: string;
  MS_CLIENT_SECRET: string;
  MS_REFRESH_TOKEN: string;
  /** "primary" = the account's default Outlook calendar. */
  MS_CALENDAR_ID: string;
  ICLOUD_USERNAME: string;
  ICLOUD_APP_PASSWORD: string;
  ICLOUD_CALENDAR_NAME: string;
  /** "true" (default) = log only, write nothing. "false" = live sync. */
  DRY_RUN?: string;
  /**
   * What mirrored copies in Google/Outlook show. 'full' = title, description
   * and location as-is; 'busy' = title becomes "Busy", details stripped;
   * 'private' = title becomes "Private", details stripped.
   * Default: 'busy' (privacy-first — the OneCal/Hetk best practice).
   * Applies only to copies LEAVING iCloud; iCloud (the master) always
   * keeps full details. Change with a var or secret.
   */
  PRIVACY_MODE?: string;
  /** Optional token guarding the manual POST /sync endpoint. */
  MANUAL_SYNC_TOKEN?: string;
  /** Dashboard login (all three required, all set as secrets). */
  DASHBOARD_USERNAME?: string;
  DASHBOARD_PASSWORD_HASH?: string;
  SESSION_SECRET?: string;
}

export type Logger = (message: string) => void;
