/**
 * Outlook Calendar client via Microsoft Graph (personal Microsoft account).
 *
 * Auth: OAuth 2.0 refresh-token flow against the "common" endpoint, with the
 * delegated Calendars.ReadWrite permission (see README §2 for the Azure app
 * registration steps). The Worker stores a long-lived refresh token as a
 * secret (MS_REFRESH_TOKEN) and exchanges it for an access token each run.
 *
 * Two Graph quirks this client works around:
 *  1. Graph generates its own iCalUId on create — it cannot be set. The
 *     sync therefore matches Outlook events back to their UID through the
 *     KV mapping (UID → Graph event id) first, and iCalUId second. See
 *     `resolveOutlookUids` in sync.ts.
 *  2. /events returns recurring masters AND their instances. Instances
 *     (seriesMasterId set) are skipped — the master carries the RRULE.
 *     Recurrence is converted both ways (Graph pattern/range ↔ RRULE) for
 *     the common patterns; exotic patterns fall back to no recurrence
 *     and are logged.
 *
 * Attendees are never copied to mirrored events (see sync.ts) so nobody
 * gets a duplicate invitation.
 */
import type { CalendarEvent, EventDateTime, Logger } from './types.js';

const TOKEN_URL = 'https://login.microsoftonline.com/common/oauth2/v2.0/token';
const GRAPH_BASE = 'https://graph.microsoft.com/v1.0';
const SCOPES = 'https://graph.microsoft.com/Calendars.ReadWrite offline_access';

interface GraphDateTime {
  dateTime: string;
  timeZone: string;
}

interface GraphRecurrencePattern {
  type: string;
  interval?: number;
  month?: number;
  dayOfMonth?: number;
  daysOfWeek?: string[];
  firstDayOfWeek?: string;
  index?: string;
}

interface GraphRecurrenceRange {
  type: string;
  startDate: string;
  endDate?: string;
  numberOfOccurrences?: number;
}

interface GraphEvent {
  id?: string;
  iCalUId?: string;
  subject?: string;
  body?: { contentType?: string; content?: string };
  location?: { displayName?: string };
  start?: GraphDateTime;
  end?: GraphDateTime;
  isAllDay?: boolean;
  isCancelled?: boolean;
  seriesMasterId?: string | null;
  recurrence?: { pattern?: GraphRecurrencePattern; range?: GraphRecurrenceRange } | null;
  lastModifiedDateTime?: string;
}

const DAY_MAP: Record<string, string> = {
  sunday: 'SU',
  monday: 'MO',
  tuesday: 'TU',
  wednesday: 'WE',
  thursday: 'TH',
  friday: 'FR',
  saturday: 'SA',
};

const DAY_MAP_REVERSE: Record<string, string> = {
  SU: 'sunday',
  MO: 'monday',
  TU: 'tuesday',
  WE: 'wednesday',
  TH: 'thursday',
  FR: 'friday',
  SA: 'saturday',
};

/** Graph recurrence pattern/range → RRULE string (without the "RRULE:" prefix). */
export function graphRecurrenceToRRule(
  recurrence: { pattern?: GraphRecurrencePattern; range?: GraphRecurrenceRange } | null | undefined,
): string | undefined {
  const pattern = recurrence?.pattern;
  const range = recurrence?.range;
  if (!pattern || !range) return undefined;
  const interval = pattern.interval ?? 1;
  let rrule = '';
  switch (pattern.type) {
    case 'daily':
      rrule = `FREQ=DAILY;INTERVAL=${interval}`;
      break;
    case 'weekly': {
      const days = (pattern.daysOfWeek ?? []).map((d) => DAY_MAP[d.toLowerCase()] ?? '').filter(Boolean);
      rrule = `FREQ=WEEKLY;INTERVAL=${interval}${days.length ? `;BYDAY=${days.join(',')}` : ''}`;
      break;
    }
    case 'absoluteMonthly':
      rrule = `FREQ=MONTHLY;INTERVAL=${interval};BYMONTHDAY=${pattern.dayOfMonth ?? 1}`;
      break;
    case 'absoluteYearly':
      rrule = `FREQ=YEARLY;INTERVAL=${interval};BYMONTH=${pattern.month ?? 1};BYMONTHDAY=${pattern.dayOfMonth ?? 1}`;
      break;
    case 'relativeMonthly': {
      const days = (pattern.daysOfWeek ?? []).map((d) => DAY_MAP[d.toLowerCase()] ?? '').filter(Boolean);
      const index = (pattern.index ?? 'first').toLowerCase();
      const ordinal = index === 'last' ? '-1' : { first: '1', second: '2', third: '3', fourth: '4' }[index] ?? '1';
      rrule = `FREQ=MONTHLY;INTERVAL=${interval}${days.length ? `;BYDAY=${days.map((d) => `${ordinal}${d}`).join(',')}` : ''}`;
      break;
    }
    case 'relativeYearly': {
      const days = (pattern.daysOfWeek ?? []).map((d) => DAY_MAP[d.toLowerCase()] ?? '').filter(Boolean);
      const index = (pattern.index ?? 'first').toLowerCase();
      const ordinal = index === 'last' ? '-1' : { first: '1', second: '2', third: '3', fourth: '4' }[index] ?? '1';
      rrule =
        `FREQ=YEARLY;INTERVAL=${interval};BYMONTH=${pattern.month ?? 1}` +
        `${days.length ? `;BYDAY=${days.map((d) => `${ordinal}${d}`).join(',')}` : ''}`;
      break;
    }
    default:
      return undefined;
  }
  if (range.type === 'endDate' && range.endDate) {
    // Graph endDate is a date ("2027-06-30"); RRULE UNTIL needs a datetime.
    rrule += `;UNTIL=${range.endDate.replace(/-/g, '')}T235959Z`;
  } else if (range.type === 'numbered' && range.numberOfOccurrences) {
    rrule += `;COUNT=${range.numberOfOccurrences}`;
  }
  return rrule;
}

/** RRULE string (without "RRULE:") → Graph recurrence { pattern, range }. */
export function rruleToGraphRecurrence(
  rrule: string,
): { pattern: GraphRecurrencePattern; range: GraphRecurrenceRange } | undefined {
  const parts: Record<string, string> = Object.fromEntries(
    rrule.split(';').map((p) => {
      const [k, v] = p.split('=');
      return [k?.toUpperCase() ?? '', v ?? ''] as const;
    }),
  );
  const freq = parts['FREQ'];
  const interval = parts['INTERVAL'] ? parseInt(parts['INTERVAL'], 10) : 1;
  const range: GraphRecurrenceRange = { type: 'noEnd', startDate: new Date().toISOString().slice(0, 10) };
  if (parts['UNTIL']) {
    range.type = 'endDate';
    range.endDate = parts['UNTIL'].slice(0, 8).replace(/(\d{4})(\d{2})(\d{2})/, '$1-$2-$3');
  } else if (parts['COUNT']) {
    range.type = 'numbered';
    range.numberOfOccurrences = parseInt(parts['COUNT'], 10);
  }
  const byday = parts['BYDAY'];
  const days = byday
    ? byday
        .split(',')
        .map((d) => DAY_MAP_REVERSE[d.replace(/^-?\d/, '')] ?? '')
        .filter(Boolean)
    : [];
  const ordinalFor = (first: string): 'first' | 'second' | 'third' | 'fourth' | 'last' => {
    if (/^-1/.test(first)) return 'last';
    const map: Record<string, 'first' | 'second' | 'third' | 'fourth'> = {
      '1': 'first',
      '2': 'second',
      '3': 'third',
      '4': 'fourth',
    };
    return map[first.replace(/[^0-9]/g, '')] ?? 'first';
  };
  switch (freq) {
    case 'DAILY':
      return { pattern: { type: 'daily', interval }, range };
    case 'WEEKLY':
      return { pattern: { type: 'weekly', interval, daysOfWeek: days }, range };
    case 'MONTHLY': {
      if (parts['BYMONTHDAY']) {
        return { pattern: { type: 'absoluteMonthly', interval, dayOfMonth: parseInt(parts['BYMONTHDAY'], 10) }, range };
      }
      const first = parts['BYDAY']?.split(',')[0] ?? '';
      return { pattern: { type: 'relativeMonthly', interval, daysOfWeek: days, index: ordinalFor(first) }, range };
    }
    case 'YEARLY': {
      const month = parts['BYMONTH'] ? parseInt(parts['BYMONTH'], 10) : 1;
      if (parts['BYMONTHDAY']) {
        return { pattern: { type: 'absoluteYearly', interval, month, dayOfMonth: parseInt(parts['BYMONTHDAY'], 10) }, range };
      }
      const first = parts['BYDAY']?.split(',')[0] ?? '';
      return { pattern: { type: 'relativeYearly', interval, month, daysOfWeek: days, index: ordinalFor(first) }, range };
    }
    default:
      return undefined;
  }
}

function stripHtml(html: string): string {
  return html.replace(/<[^>]*>/g, '').replace(/&nbsp;/g, ' ').replace(/&amp;/g, '&').trim();
}

function toInternalDateTime(g: GraphDateTime | undefined, isAllDay: boolean): EventDateTime {
  if (!g) return { dateTime: '' };
  if (isAllDay) return { date: g.dateTime.slice(0, 10) };
  const wall = g.dateTime.length >= 19 ? g.dateTime.slice(0, 19) : g.dateTime;
  return { dateTime: wall, timeZone: g.timeZone || undefined };
}

/** Convert a Graph event to the provider-neutral model. Returns null for instances. */
export function graphEventToInternal(g: GraphEvent): CalendarEvent | null {
  if (g.seriesMasterId) return null; // recurring instance, not the master
  if (!g.iCalUId || !g.start || !g.end) return null;
  const allDay = g.isAllDay ?? false;
  const start = toInternalDateTime(g.start, allDay);
  const end = toInternalDateTime(g.end, allDay);
  const event: CalendarEvent = {
    uid: g.iCalUId,
    summary: g.subject ?? '',
    start,
    end,
    allDay,
    updatedMs: g.lastModifiedDateTime ? Date.parse(g.lastModifiedDateTime) : 0,
    status: g.isCancelled ? 'cancelled' : 'confirmed',
  };
  if (g.body?.content) {
    event.description = g.body.contentType === 'html' ? stripHtml(g.body.content) : g.body.content;
  }
  if (g.location?.displayName) event.location = g.location.displayName;
  const rrule = graphRecurrenceToRRule(g.recurrence);
  if (rrule) event.rrule = rrule;
  return event;
}

function toGraphDateTime(dt: EventDateTime, isAllDay: boolean): GraphDateTime {
  if (dt.date) {
    return { dateTime: `${dt.date}T00:00:00.0000000`, timeZone: 'UTC' };
  }
  return { dateTime: dt.dateTime ?? '', timeZone: dt.timeZone ?? 'UTC' };
}

/** Convert the provider-neutral model to a Graph create/update body. */
export function internalToGraphBody(event: CalendarEvent): Record<string, unknown> {
  const body: Record<string, unknown> = {
    subject: event.summary,
    body: { contentType: 'text', content: event.description ?? '' },
    start: toGraphDateTime(event.start, event.allDay),
    end: toGraphDateTime(event.end, event.allDay),
    isAllDay: event.allDay,
  };
  if (event.location) body.location = { displayName: event.location };
  if (event.rrule) {
    const recurrence = rruleToGraphRecurrence(event.rrule);
    if (recurrence) body.recurrence = recurrence;
  }
  // NOTE: no attendees — mirrored copies must not re-invite people.
  // NOTE: iCalUId is read-only in Graph and cannot be set on create.
  return body;
}

export class OutlookClient {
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

  /** /me/calendar (default) or /me/calendars/{id} for a named calendar. */
  private get calendarPath(): string {
    if (!this.calendarId || this.calendarId === 'primary') return '/me/calendar';
    return `/me/calendars/${encodeURIComponent(this.calendarId)}`;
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
        scope: SCOPES,
      }),
    });
    const data = (await res.json()) as { access_token?: string; expires_in?: number; error?: string; error_description?: string };
    if (!res.ok || !data.access_token) {
      throw new Error(
        `Outlook token refresh failed: HTTP ${res.status} ${data.error ?? ''} ${data.error_description ?? ''}. ` +
          'The refresh token may have expired or been revoked — generate a new one (see README §2).',
      );
    }
    this.accessToken = data.access_token;
    this.accessTokenExpiresAt = Date.now() + (data.expires_in ?? 3600) * 1000;
    return this.accessToken;
  }

  private async api<T>(path: string, init: RequestInit = {}, retry = true): Promise<T> {
    const token = await this.getAccessToken();
    const res = await fetch(`${GRAPH_BASE}${path}`, {
      ...init,
      headers: { ...(init.headers ?? {}), Authorization: `Bearer ${token}`, 'Content-Type': 'application/json' },
    });
    if (res.status === 401 && retry) {
      const fresh = await this.getAccessToken(true);
      const retryRes = await fetch(`${GRAPH_BASE}${path}`, {
        ...init,
        headers: { ...(init.headers ?? {}), Authorization: `Bearer ${fresh}`, 'Content-Type': 'application/json' },
      });
      if (!retryRes.ok) {
        throw new Error(`Graph API ${path} failed: HTTP ${retryRes.status}: ${(await retryRes.text()).slice(0, 300)}`);
      }
      return (await retryRes.json()) as T;
    }
    if (res.status === 204) return undefined as T;
    if (!res.ok) {
      throw new Error(`Graph API ${path} failed: HTTP ${res.status}: ${(await res.text()).slice(0, 300)}`);
    }
    return (await res.json()) as T;
  }

  /**
   * List events. Graph has no time-window list that keeps recurring masters
   * intact, so events are fetched newest-first (up to 10 pages of 250) and
   * filtered client-side: keep anything overlapping the window, any
   * recurring master, and anything already mapped (knownUids).
   */
  async listEvents(timeMin: Date, timeMax: Date, knownUids: Set<string> = new Set()): Promise<CalendarEvent[]> {
    const select = [
      'id', 'iCalUId', 'subject', 'body', 'location', 'start', 'end',
      'isAllDay', 'isCancelled', 'seriesMasterId', 'recurrence', 'lastModifiedDateTime',
    ].join(',');
    const events: CalendarEvent[] = [];
    let url = `${this.calendarPath}/events?$select=${select}&$top=250&$orderby=lastModifiedDateTime desc`;
    for (let page = 0; page < 10; page++) {
      const data = await this.api<{ value?: (GraphEvent & { '@odata.nextLink'?: string })[]; '@odata.nextLink'?: string }>(url.replace(GRAPH_BASE, ''));
      for (const item of data.value ?? []) {
        const event = graphEventToInternal(item);
        if (!event) continue;
        (event as CalendarEvent & { outlookId?: string }).outlookId = item.id;
        const overlapsWindow =
          eventDateMs(event.end) >= timeMin.getTime() && eventDateMs(event.start) <= timeMax.getTime();
        if (event.rrule || overlapsWindow || knownUids.has(event.uid)) {
          events.push(event);
        }
      }
      const next = data['@odata.nextLink'];
      if (!next) break;
      url = next;
    }
    this.log(`Outlook: listed ${events.length} event(s) in range.`);
    return events;
  }

  async createEvent(event: CalendarEvent): Promise<string> {
    const created = await this.api<{ id?: string }>(`${this.calendarPath}/events`, {
      method: 'POST',
      body: JSON.stringify(internalToGraphBody(event)),
    });
    if (!created.id) throw new Error('Graph createEvent returned no id.');
    return created.id;
  }

  async updateEvent(outlookId: string, event: CalendarEvent): Promise<void> {
    await this.api(`${this.calendarPath}/events/${encodeURIComponent(outlookId)}`, {
      method: 'PATCH',
      body: JSON.stringify(internalToGraphBody(event)),
    });
  }

  async deleteEvent(outlookId: string): Promise<void> {
    await this.api(`${this.calendarPath}/events/${encodeURIComponent(outlookId)}`, { method: 'DELETE' });
  }
}

/** Epoch ms for an internal start/end (all-day dates count from midnight UTC). */
function eventDateMs(dt: EventDateTime): number {
  if (dt.date) return Date.parse(`${dt.date}T00:00:00Z`);
  return Date.parse(dt.dateTime ?? '');
}
