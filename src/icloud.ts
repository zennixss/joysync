/**
 * iCloud Calendar client over CalDAV (RFC 4791).
 *
 * Auth: Apple ID email + app-specific password, HTTP Basic auth.
 * (Create one at https://account.apple.com → Sign-In and Security →
 * App-Specific Passwords. Your real Apple password never goes here.)
 *
 * Discovery follows the standard CalDAV flow:
 *   PROPFIND https://caldav.icloud.com/            → current-user-principal
 *   PROPFIND <principal>                        → calendar-home-set
 *   PROPFIND <calendar-home-set>, Depth: 1      → calendar collections
 *
 * Events are read with a calendar-query REPORT (time-range filter) and
 * written with PUT / DELETE on <calendar-url><uid>.ics.
 */
import { parseICS, generateICS, formatIcsUtc } from './ics.js';
import type { CalendarEvent, Logger } from './types.js';

export interface ICloudCalendar {
  name: string;
  /** Absolute CalDAV URL, always ending with "/". */
  url: string;
}

const DAV_NS = 'DAV:';
const CALDAV_NS = 'urn:ietf:params:xml:ns:caldav';

function xmlEscape(value: string): string {
  return value.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}

function xmlUnescape(value: string): string {
  return value
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&amp;/g, '&');
}

/** Find the first <href> inside the first <tag>…</tag> block (prefix-agnostic). */
function hrefInside(xml: string, tag: string): string | null {
  const block = new RegExp(`<[^>]*${tag}[^>]*>([\\s\\S]*?)</[^>]*${tag}>`, 'i').exec(xml);
  if (!block) return null;
  const href = /<[^>]*href[^>]*>([^<]+)<\/[^>]*href>/i.exec(block[1] ?? '');
  return href?.[1]?.trim() ?? null;
}

/** Split a multistatus body into its <response> blocks. */
function responseBlocks(xml: string): string[] {
  const blocks: string[] = [];
  const re = /<[^>]*response[^>]*>([\s\S]*?)<\/[^>]*response>/gi;
  let m: RegExpExecArray | null;
  while ((m = re.exec(xml)) !== null) blocks.push(m[1] ?? '');
  return blocks;
}

function hrefOf(block: string): string | null {
  const m = /<[^>]*href[^>]*>([^<]+)<\/[^>]*href>/i.exec(block);
  return m?.[1]?.trim() ?? null;
}

function displayNameOf(block: string): string | null {
  const m = /<[^>]*displayname[^>]*>([^<]*)<\/[^>]*displayname>/i.exec(block);
  return m?.[1]?.trim() ? xmlUnescape(m[1].trim()) : null;
}

export class ICloudClient {
  private readonly authHeader: string;
  private readonly log: Logger;

  constructor(
    private readonly username: string,
    private readonly appPassword: string,
    log: Logger = console.log,
  ) {
    this.authHeader = `Basic ${btoa(`${username}:${appPassword}`)}`;
    this.log = log;
  }

  private async request(
    url: string,
    method: string,
    body?: string,
    depth?: string,
  ): Promise<{ status: number; text: string }> {
    const headers: Record<string, string> = {
      Authorization: this.authHeader,
      'Content-Type': 'application/xml; charset=utf-8',
    };
    if (depth !== undefined) headers['Depth'] = depth;
    const res = await fetch(url, { method, headers, body });
    const text = await res.text();
    if (res.status === 401) {
      throw new Error(
        'iCloud auth failed (401). Check ICLOUD_USERNAME and that ICLOUD_APP_PASSWORD is a valid app-specific password from account.apple.com — not your Apple ID password.',
      );
    }
    if (!res.ok) {
      throw new Error(`iCloud ${method} ${url} failed: HTTP ${res.status}: ${text.slice(0, 300)}`);
    }
    return { status: res.status, text };
  }

  /** Discover all calendars on the account. */
  async listCalendars(): Promise<ICloudCalendar[]> {
    const root = await this.request('https://caldav.icloud.com/', 'PROPFIND', propfindBody(['current-user-principal']), '0');
    const principal = hrefInside(root.text, 'current-user-principal');
    if (!principal) throw new Error('iCloud discovery failed: no current-user-principal in PROPFIND response.');
    const principalUrl = new URL(principal, 'https://caldav.icloud.com/').toString();

    const home = await this.request(principalUrl, 'PROPFIND', propfindBody(['calendar-home-set']), '0');
    const homeSet = hrefInside(home.text, 'calendar-home-set');
    if (!homeSet) throw new Error('iCloud discovery failed: no calendar-home-set in principal response.');
    const homeUrl = new URL(homeSet, 'https://caldav.icloud.com/').toString();

    const list = await this.request(
      homeUrl,
      'PROPFIND',
      propfindBody(['displayname', 'resourcetype']),
      '1',
    );
    const calendars: ICloudCalendar[] = [];
    for (const block of responseBlocks(list.text)) {
      if (!/<[^>]*calendar[^>]*\/>/i.test(block) && !/<[^>]*calendar[^>]*>[\s\S]*?<\/[^>]*calendar>/i.test(block)) {
        continue;
      }
      const href = hrefOf(block);
      const name = displayNameOf(block);
      if (href && name) {
        calendars.push({ name, url: new URL(href, 'https://caldav.icloud.com/').toString() });
      }
    }
    this.log(`iCloud: found ${calendars.length} calendar(s): ${calendars.map((c) => c.name).join(', ')}`);
    return calendars;
  }

  /** Fetch events in [start, end) from one calendar collection. */
  async listEvents(calendarUrl: string, start: Date, end: Date): Promise<CalendarEvent[]> {
    const body =
      `<C:calendar-query xmlns:D="${DAV_NS}" xmlns:C="${CALDAV_NS}">` +
      `<D:prop><D:getetag/><C:calendar-data/></D:prop>` +
      `<C:filter><C:comp-filter name="VCALENDAR"><C:comp-filter name="VEVENT">` +
      `<C:time-range start="${formatIcsUtc(start.getTime())}" end="${formatIcsUtc(end.getTime())}"/>` +
      `</C:comp-filter></C:comp-filter></C:filter></C:calendar-query>`;
    const { text } = await this.request(calendarUrl, 'REPORT', body, '1');
    const events: CalendarEvent[] = [];
    const re = /<[^>]*calendar-data[^>]*>([\s\S]*?)<\/[^>]*calendar-data>/gi;
    let m: RegExpExecArray | null;
    while ((m = re.exec(text)) !== null) {
      let data = (m[1] ?? '').trim();
      // iCloud returns the ICS XML-escaped; occasionally wrapped in CDATA.
      if (data.startsWith('<![CDATA[')) data = data.slice(9, data.endsWith(']]>') ? -9 : undefined);
      data = xmlUnescape(data);
      events.push(...parseICS(data));
    }
    return events;
  }

  private eventUrl(calendarUrl: string, uid: string): string {
    const base = calendarUrl.endsWith('/') ? calendarUrl : `${calendarUrl}/`;
    return `${base}${encodeURIComponent(uid)}.ics`;
  }

  async createEvent(calendarUrl: string, event: CalendarEvent): Promise<string> {
    const url = this.eventUrl(calendarUrl, event.uid);
    const res = await fetch(url, {
      method: 'PUT',
      headers: { Authorization: this.authHeader, 'Content-Type': 'text/calendar; charset=utf-8' },
      body: generateICS(event),
    });
    if (res.status === 401) {
      throw new Error('iCloud auth failed (401). Check ICLOUD_USERNAME and ICLOUD_APP_PASSWORD.');
    }
    if (!res.ok) {
      throw new Error(`iCloud PUT ${url} failed: HTTP ${res.status}: ${(await res.text()).slice(0, 300)}`);
    }
    return url;
  }

  /** CalDAV PUT is idempotent: create and update are the same call. */
  async updateEvent(calendarUrl: string, event: CalendarEvent): Promise<string> {
    return this.createEvent(calendarUrl, event);
  }

  async deleteEvent(calendarUrl: string, uid: string): Promise<void> {
    const url = this.eventUrl(calendarUrl, uid);
    const res = await fetch(url, { method: 'DELETE', headers: { Authorization: this.authHeader } });
    if (!res.ok && res.status !== 404) {
      throw new Error(`iCloud DELETE ${url} failed: HTTP ${res.status}: ${(await res.text()).slice(0, 200)}`);
    }
  }
}

function propfindBody(props: string[]): string {
  const inner = props.map((p) => `<D:${p}/>`).join('');
  return `<D:propfind xmlns:D="${DAV_NS}"><D:prop>${inner}</D:prop></D:propfind>`;
}
