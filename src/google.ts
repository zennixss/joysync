/**
 * Google Calendar API v3 client (OAuth 2.0, refresh-token flow).
 *
 * The Worker stores a long-lived refresh token as a secret
 * (GOOGLE_REFRESH_TOKEN) and exchanges it for a short-lived access token
 * on every sync run. No user interaction is needed at runtime.
 *
 * Attendees / organizers are stripped from mirrored copies (see sync.ts) so
 * the other side never sends duplicate invitations.
 */
import type { CalendarEvent, EventDateTime, Logger } from './types.js';

interface GoogleEventDateTime {
  dateTime?: string;
  date?: string;
  timeZone?: string;
}

interface GoogleEvent {
  id?: string;
  iCalUID?: string;
  summary?: string;
  description?: string;
  location?: string;
  start?: GoogleEventDateTime;
  end?: GoogleEventDateTime;
  recurrence?: string[];
  status?: string;
  updated?: string;
}

const TOKEN_URL = 'https://oauth2.googleapis.com/token';
const API_BASE = 'https://www.googleapis.com/calendar/v3';

function toInternalDateTime(g: GoogleEventDateTime | undefined): EventDateTime {
  if (!g) return { dateTime: '' };
  if (g.date) return { date: g.date };
  const raw = g.dateTime ?? '';
  // Google returns an offset ("2026-12-10T09:00:00+02:00"): keep wall time.
  const wall = raw.length >= 19 ? raw.slice(0, 19) : raw;
  if (g.timeZone) return { dateTime: wall, timeZone: g.timeZone };
  if (raw.endsWith('Z')) return { dateTime: wall + 'Z' };
  // Offset but no timeZone: normalise to UTC so it never silently shifts.
  const ms = Date.parse(raw);
  return { dateTime: Number.isNaN(ms) ? wall : new Date(ms).toISOString().replace(/\.\d{3}Z$/, 'Z') };
}

/** Convert a Google API event to the provider-neutral model. */
export function googleEventToInternal(g: GoogleEvent): CalendarEvent | null {
  if (!g.iCalUID || !g.start || !g.end) return null;
  const start = toInternalDateTime(g.start);
  const end = toInternalDateTime(g.end);
  const allDay = start.date !== undefined;
  const rruleRaw = g.recurrence?.find((r) => r.startsWith('RRULE:'));
  const event: CalendarEvent = {
    uid: g.iCalUID,
    summary: g.summary ?? '',
    start,
    end,
    allDay,
    updatedMs: g.updated ? Date.parse(g.updated) : 0,
    status: g.status === 'cancelled' ? 'cancelled' : g.status === 'tentative' ? 'tentative' : 'confirmed',
  };
  if (g.description) event.description = g.description;
  if (g.location) event.location = g.location;
  if (rruleRaw) event.rrule = rruleRaw.slice('RRULE:'.length);
  return event;
}

function toGoogleDateTime(dt: EventDateTime): GoogleEventDateTime {
  if (dt.date) return { date: dt.date };
  const out: GoogleEventDateTime = { dateTime: dt.dateTime ?? '' };
  if (dt.timeZone) out.timeZone = dt.timeZone;
  return out;
}

/** Convert the provider-neutral model to a Google API request body. */
export function internalToGoogleBody(event: CalendarEvent): Record<string, unknown> {
  const body: Record<string, unknown> = {
    iCalUID: event.uid,
    summary: event.summary,
    start: toGoogleDateTime(event.start),
    end: toGoogleDateTime(event.end),
    status: 'confirmed',
  };
  if (event.description) body.description = event.description;
  if (event.location) body.location = event.location;
  if (event.rrule) body.recurrence = [`RRULE:${event.rrule}`];
  // NOTE: no attendees / organizer — mirrored copies must not re-invite people.
  return body;
}

export class GoogleClient {
  private accessToken: string | null = null;
  private accessTokenExpiresAt = 0;
  private readonly log: Logger;

  constructor(
    private readonly clientId: string,
    private readonly clientSecret: string,
    private readonly refreshToken: string,
    private readonly calendarId: string,
    log: Logger = console.log,
  ) {
    this.log = log;
  }

  private async getAccessToken(forceRefresh = false): Promise<string> {
    if (!forceRefresh && this.accessToken && Date.now() < this.accessTokenExpiresAt - 60_000) {
      return this.accessToken;
    }
    const res = await fetch(TOKEN_URL, {
      method: 'POST',
      headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
      body: new URLSearchParams({
        client_id: this.clientId,
        client_secret: this.clientSecret,
        refresh_token: this.refreshToken,
        grant_type: 'refresh_token',
      }),
    });
    const data = (await res.json()) as { access_token?: string; expires_in?: number; error?: string; error_description?: string };
    if (!res.ok || !data.access_token) {
      throw new Error(
        `Google token refresh failed: HTTP ${res.status} ${data.error ?? ''} ${data.error_description ?? ''}. ` +
          'The refresh token may have been revoked — generate a new one (see README §1).',
      );
    }
    this.accessToken = data.access_token;
    this.accessTokenExpiresAt = Date.now() + (data.expires_in ?? 3600) * 1000;
    return this.accessToken;
  }

  private async api<T>(path: string, init: RequestInit = {}, retry = true): Promise<T> {
    const token = await this.getAccessToken();
    const res = await fetch(`${API_BASE}${path}`, {
      ...init,
      headers: { ...(init.headers ?? {}), Authorization: `Bearer ${token}`, 'Content-Type': 'application/json' },
    });
    if (res.status === 401 && retry) {
      // Access token expired mid-run: refresh once and retry.
      const fresh = await this.getAccessToken(true);
      const retryRes = await fetch(`${API_BASE}${path}`, {
        ...init,
        headers: { ...(init.headers ?? {}), Authorization: `Bearer ${fresh}`, 'Content-Type': 'application/json' },
      });
      if (!retryRes.ok) {
        throw new Error(`Google API ${path} failed: HTTP ${retryRes.status}: ${(await retryRes.text()).slice(0, 300)}`);
      }
      return (await retryRes.json()) as T;
    }
    if (!res.ok) {
      throw new Error(`Google API ${path} failed: HTTP ${res.status}: ${(await res.text()).slice(0, 300)}`);
    }
    return (await res.json()) as T;
  }

  /** List events in [timeMin, timeMax). singleEvents=false keeps recurring masters intact. */
  async listEvents(timeMin: Date, timeMax: Date): Promise<CalendarEvent[]> {
    const events: CalendarEvent[] = [];
    let pageToken: string | undefined;
    do {
      const params = new URLSearchParams({
        timeMin: timeMin.toISOString(),
        timeMax: timeMax.toISOString(),
        singleEvents: 'false',
        showDeleted: 'true',
        maxResults: '2500',
      });
      if (pageToken) params.set('pageToken', pageToken);
      const page = await this.api<{ items?: GoogleEvent[]; nextPageToken?: string }>(
        `/calendars/${encodeURIComponent(this.calendarId)}/events?${params}`,
      );
      for (const item of page.items ?? []) {
        const event = googleEventToInternal(item);
        if (!event) continue;
        // Keep the Google id alongside the UID so updates can target it.
        (event as CalendarEvent & { googleId?: string }).googleId = item.id;
        events.push(event);
      }
      pageToken = page.nextPageToken;
    } while (pageToken);
    this.log(`Google: listed ${events.length} event(s) in range.`);
    return events;
  }

  async createEvent(event: CalendarEvent): Promise<string> {
    const created = await this.api<{ id?: string }>(
      `/calendars/${encodeURIComponent(this.calendarId)}/events`,
      { method: 'POST', body: JSON.stringify(internalToGoogleBody(event)) },
    );
    if (!created.id) throw new Error('Google createEvent returned no id.');
    return created.id;
  }

  async updateEvent(googleId: string, event: CalendarEvent): Promise<void> {
    await this.api(
      `/calendars/${encodeURIComponent(this.calendarId)}/events/${encodeURIComponent(googleId)}`,
      { method: 'PUT', body: JSON.stringify(internalToGoogleBody(event)) },
    );
  }

  async deleteEvent(googleId: string): Promise<void> {
    await this.api(
      `/calendars/${encodeURIComponent(this.calendarId)}/events/${encodeURIComponent(googleId)}`,
      { method: 'DELETE' },
    );
  }
}
