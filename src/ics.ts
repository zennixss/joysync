/**
 * Minimal, dependency-free iCalendar (RFC 5545) parsing and generation.
 *
 * Only what the sync needs is supported:
 *  - VEVENT properties: UID, SUMMARY, DESCRIPTION, LOCATION, DTSTART,
 *    DTEND, RRULE, DTSTAMP, LAST-MODIFIED, STATUS, SEQUENCE
 *  - VALUE=DATE all-day dates, TZID floating times, UTC ("Z") times
 *  - Line unfolding, text escaping
 *
 * Deliberately NOT handled (noted as limitations in the README):
 *  - RECURRENCE-ID exception instances (skipped; the master RRULE is kept)
 *  - VALARM (dropped from mirrored copies)
 *  - EXDATE / RDATE (dropped; RRULE alone is carried through)
 *  - VTIMEZONE blocks (TZIDs are preserved by name, not defined)
 */
import type { CalendarEvent, EventDateTime } from './types.js';

interface IcsProperty {
  name: string;
  params: Record<string, string>;
  value: string;
}

function unfold(text: string): string[] {
  const raw = text.replace(/\r\n/g, '\n').replace(/\r/g, '\n').split('\n');
  const lines: string[] = [];
  for (const line of raw) {
    if (line === '') continue;
    if ((line.startsWith(' ') || line.startsWith('\t')) && lines.length > 0) {
      lines[lines.length - 1] += line.slice(1);
    } else {
      lines.push(line);
    }
  }
  return lines;
}

function parseProperty(line: string): IcsProperty | null {
  const colon = line.indexOf(':');
  if (colon < 0) return null;
  const head = line.slice(0, colon);
  const value = line.slice(colon + 1);
  const parts = head.split(';');
  const name = (parts[0] ?? '').toUpperCase();
  const params: Record<string, string> = {};
  for (const part of parts.slice(1)) {
    const eq = part.indexOf('=');
    if (eq > 0) params[part.slice(0, eq).toUpperCase()] = part.slice(eq + 1);
  }
  return { name, params, value };
}

function unescapeText(value: string): string {
  return value
    .replace(/\\n/gi, '\n')
    .replace(/\\,/g, ',')
    .replace(/\\;/g, ';')
    .replace(/\\\\/g, '\\');
}

function escapeText(value: string): string {
  return value
    .replace(/\\/g, '\\\\')
    .replace(/\n/g, '\\n')
    .replace(/;/g, '\\;')
    .replace(/,/g, '\\,');
}

/** "20261210T090000" | "20261210" -> { wall-clock ISO, isDate } */
function parseIcsDateTime(value: string, params: Record<string, string>): EventDateTime {
  if (params['VALUE'] === 'DATE' || /^\d{8}$/.test(value)) {
    return { date: `${value.slice(0, 4)}-${value.slice(4, 6)}-${value.slice(6, 8)}` };
  }
  const date = `${value.slice(0, 4)}-${value.slice(4, 6)}-${value.slice(6, 8)}`;
  const time = value.length >= 15 ? `${value.slice(9, 11)}:${value.slice(11, 13)}:${value.slice(13, 15)}` : '00:00:00';
  const isUtc = value.endsWith('Z');
  const tzid = params['TZID'];
  if (isUtc) {
    return { dateTime: `${date}T${time}Z` };
  }
  if (tzid) {
    return { dateTime: `${date}T${time}`, timeZone: tzid };
  }
  // Floating time with no TZID: treat as UTC so it never silently shifts.
  return { dateTime: `${date}T${time}Z` };
}

/** Parse an ICS date-time value ("20261210T090000Z" / "20261210") to epoch ms. */
export function icsDateToMs(value: string, params: Record<string, string>): number {
  const dt = parseIcsDateTime(value, params);
  if (dt.date) return Date.parse(`${dt.date}T00:00:00Z`);
  return Date.parse(dt.dateTime ?? '');
}

function parseVEvent(lines: IcsProperty[]): CalendarEvent | null {
  const get = (name: string): IcsProperty | undefined => lines.find((p) => p.name === name);
  // Exception instances of a recurring series are out of scope.
  if (get('RECURRENCE-ID')) return null;
  const uid = get('UID');
  const start = get('DTSTART');
  const end = get('DTEND');
  if (!uid || !start || !end) return null;

  const startDt = parseIcsDateTime(start.value, start.params);
  const endDt = parseIcsDateTime(end.value, end.params);
  const allDay = startDt.date !== undefined;

  const lastMod = get('LAST-MODIFIED');
  const dtstamp = get('DTSTAMP');
  const updatedMs = lastMod
    ? icsDateToMs(lastMod.value, lastMod.params)
    : dtstamp
      ? icsDateToMs(dtstamp.value, dtstamp.params)
      : 0;

  const statusRaw = (get('STATUS')?.value ?? 'CONFIRMED').toUpperCase();
  const status: CalendarEvent['status'] =
    statusRaw === 'CANCELLED' ? 'cancelled' : statusRaw === 'TENTATIVE' ? 'tentative' : 'confirmed';

  const rrule = get('RRULE');
  const event: CalendarEvent = {
    uid: uid.value.trim(),
    summary: unescapeText(get('SUMMARY')?.value ?? ''),
    start: startDt,
    end: endDt,
    allDay,
    updatedMs,
    status,
  };
  const description = get('DESCRIPTION');
  if (description) event.description = unescapeText(description.value);
  const location = get('LOCATION');
  if (location) event.location = unescapeText(location.value);
  if (rrule) event.rrule = rrule.value.trim();
  return event;
}

/** Parse all VEVENTs out of an ICS document. */
export function parseICS(text: string): CalendarEvent[] {
  const lines = unfold(text).map(parseProperty).filter((p): p is IcsProperty => p !== null);
  const events: CalendarEvent[] = [];
  let current: IcsProperty[] | null = null;
  for (const prop of lines) {
    if (prop.name === 'BEGIN' && prop.value.toUpperCase() === 'VEVENT') {
      current = [];
      continue;
    }
    if (prop.name === 'END' && prop.value.toUpperCase() === 'VEVENT') {
      if (current) {
        const event = parseVEvent(current);
        if (event) events.push(event);
      }
      current = null;
      continue;
    }
    if (current) current.push(prop);
  }
  return events;
}

/** Format an internal date-time back to ICS form. Returns [params, value]. */
function formatIcsDateTime(dt: EventDateTime): { params: string; value: string } {
  if (dt.date) {
    return { params: ';VALUE=DATE', value: dt.date.replace(/-/g, '') };
  }
  const raw = dt.dateTime ?? '';
  const compact = raw.replace(/[-:]/g, '').replace(/T(\d{6}).*$/, 'T$1');
  if (raw.endsWith('Z')) {
    return { params: '', value: `${compact}Z` };
  }
  if (dt.timeZone) {
    return { params: `;TZID=${dt.timeZone}`, value: compact };
  }
  return { params: '', value: `${compact}Z` };
}

/** Format epoch ms as an ICS UTC timestamp, e.g. 20261210T083000Z. */
export function formatIcsUtc(ms: number): string {
  const d = new Date(ms);
  const pad = (n: number): string => String(n).padStart(2, '0');
  return (
    `${d.getUTCFullYear()}${pad(d.getUTCMonth() + 1)}${pad(d.getUTCDate())}` +
    `T${pad(d.getUTCHours())}${pad(d.getUTCMinutes())}${pad(d.getUTCSeconds())}Z`
  );
}

/** Fold a long ICS line at 75 octets (RFC 5545). */
function foldLine(line: string): string {
  if (line.length <= 75) return line;
  const chunks: string[] = [];
  let rest = line;
  chunks.push(rest.slice(0, 75));
  rest = rest.slice(75);
  while (rest.length > 0) {
    chunks.push(` ${rest.slice(0, 74)}`);
    rest = rest.slice(74);
  }
  return chunks.join('\r\n');
}

/** Generate a minimal VCALENDAR document for one event. */
export function generateICS(event: CalendarEvent): string {
  const now = formatIcsUtc(Date.now());
  const start = formatIcsDateTime(event.start);
  const end = formatIcsDateTime(event.end);
  const lines: string[] = [
    'BEGIN:VCALENDAR',
    'VERSION:2.0',
    'PRODID:-//calendar-sync//iCloud-Google Sync//EN',
    'CALSCALE:GREGORIAN',
    'METHOD:PUBLISH',
    'BEGIN:VEVENT',
    `UID:${event.uid}`,
    `DTSTAMP:${now}`,
    `LAST-MODIFIED:${formatIcsUtc(event.updatedMs || Date.now())}`,
    `DTSTART${start.params}:${start.value}`,
    `DTEND${end.params}:${end.value}`,
    `SUMMARY:${escapeText(event.summary)}`,
  ];
  if (event.description) lines.push(`DESCRIPTION:${escapeText(event.description)}`);
  if (event.location) lines.push(`LOCATION:${escapeText(event.location)}`);
  if (event.rrule) lines.push(`RRULE:${event.rrule}`);
  if (event.status === 'cancelled') lines.push('STATUS:CANCELLED');
  if (event.status === 'tentative') lines.push('STATUS:TENTATIVE');
  lines.push('SEQUENCE:0', 'END:VEVENT', 'END:VCALENDAR');
  return lines.map(foldLine).join('\r\n') + '\r\n';
}

/** Wall-clock ISO ("2026-12-10T09:00:00") + optional TZID -> ICS basic format. */
export function isoToIcsBasic(iso: string): string {
  return iso.replace(/[-:]/g, '').replace(/T(\d{6}).*$/, 'T$1');
}
