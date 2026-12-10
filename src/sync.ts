/**
 * Three-way sync engine — hub and spoke around iCloud as the master.
 *
 * THE MODEL (iCloud is the source of truth):
 *  - Clone/copy, not a true merge. Each event has ONE original (the copy
 *    that lives in iCloud) and up to two copies (Google, Outlook). The sync
 *    never merges two different versions of an event — the original wins.
 *  - "Master" is a product rule, not a provider capability: the original
 *    wins conflicts, copies are read-only, and the sync never re-copies its
 *    own copies (the UID mapping is the proof an event is already a copy).
 *  - One-way syncs as the primitive (CalendarBridge-style): iCloud→Google,
 *    iCloud→Outlook, Google→iCloud and Outlook→iCloud are four independent
 *    one-way flows, composed into the three-way hub. The dashboard's
 *    Synchronizations table shows each one separately.
 *  - iCloud always wins conflicts. If the same event changed in iCloud and
 *    in a mirror, the iCloud version overwrites the mirrors.
 *  - Master deleted → mirrors deleted. If an event disappears from iCloud,
 *    its Google and Outlook copies are deleted and the mapping is dropped.
 *  - Mirror deleted → re-created from iCloud. A Google/Outlook copy that
 *    goes missing (deleted, or cancelled) is simply re-created from the
 *    iCloud master on the next run. The master is never deleted by sync.
 *  - New mirror event → copied INTO iCloud first, then mirrored to the
 *    third calendar from iCloud. iCloud ends up holding everything.
 *  - New iCloud event → mirrored out to Google and Outlook.
 *  - Privacy (OneCal/Hetk-style): copies LEAVING iCloud are transformed by
 *    PRIVACY_MODE (default 'busy' — title becomes "Busy", details stripped).
 *    iCloud, the master, always keeps full details.
 *
 * Dedup key: the iCalendar UID. The first time an event is seen it is
 * copied to the other calendars and a mapping (UID → Google id + Outlook id
 * + iCloud href + last-seen updated timestamps) is stored in KV.
 *
 * Change detection: an event is "changed" when its `updated` timestamp is
 * newer than the value stored in the mapping. If both sides changed, the
 * master wins; if only mirrors changed, the later mirror wins and flows
 * into the hub first, then out to the other mirror.
 *
 * Attendees/organizers are never copied (see google.ts / outlook.ts /
 * ics.ts): mirrored copies are attendee-free, so nobody gets a duplicate
 * invitation. Attendees are omitted entirely — not even in the description.
 */
import { ICloudClient } from './icloud.js';
import { GoogleClient } from './google.js';
import { OutlookClient } from './outlook.js';
import type {
  CalendarEvent,
  Env,
  Logger,
  Mapping,
  SyncState,
  SyncStats,
} from './types.js';

/** iCloud is the master calendar. This is a deliberate product decision, not a tunable. */
export const MASTER = 'icloud' as const;

/** How far back / forward the sync window reaches (events outside it are ignored). */
export const SYNC_WINDOW_PAST_DAYS = 90;
export const SYNC_WINDOW_FUTURE_DAYS = 365;

export const STATE_KEY = 'sync-state';

export type SyncAction =
  | { type: 'create-google'; event: CalendarEvent }
  | { type: 'update-google'; event: CalendarEvent; googleId: string }
  | { type: 'delete-google'; event: CalendarEvent; googleId: string }
  | { type: 'create-outlook'; event: CalendarEvent }
  | { type: 'update-outlook'; event: CalendarEvent; outlookId: string }
  | { type: 'delete-outlook'; event: CalendarEvent; outlookId: string }
  | { type: 'create-icloud'; event: CalendarEvent }
  | { type: 'update-icloud'; event: CalendarEvent }
  | { type: 'remove-mapping'; uid: string };

type SideEvent = CalendarEvent & { googleId?: string; outlookId?: string };

function googleIdOf(e: SideEvent, mapping?: Mapping): string {
  return e.googleId ?? mapping?.googleId ?? '';
}

function outlookIdOf(e: SideEvent, mapping?: Mapping): string {
  return e.outlookId ?? mapping?.outlookId ?? '';
}

/** Prefer the live copy when a provider returns a UID twice (e.g. master + cancelled copy). */
function dedupeByUid(events: CalendarEvent[]): Map<string, SideEvent> {
  const map = new Map<string, SideEvent>();
  for (const e of events) {
    const existing = map.get(e.uid);
    if (!existing || existing.status === 'cancelled') map.set(e.uid, e as SideEvent);
  }
  return map;
}

function describe(action: SyncAction): string {
  const title = (e: CalendarEvent): string => `"${e.summary}" (${e.uid})`;
  switch (action.type) {
    case 'create-google':
      return `CREATE in Google: ${title(action.event)}`;
    case 'update-google':
      return `UPDATE in Google: ${title(action.event)}`;
    case 'delete-google':
      return `DELETE in Google: ${title(action.event)}`;
    case 'create-outlook':
      return `CREATE in Outlook: ${title(action.event)}`;
    case 'update-outlook':
      return `UPDATE in Outlook: ${title(action.event)}`;
    case 'delete-outlook':
      return `DELETE in Outlook: ${title(action.event)}`;
    case 'create-icloud':
      return `CREATE in iCloud: ${title(action.event)}`;
    case 'update-icloud':
      return `UPDATE in iCloud: ${title(action.event)}`;
    case 'remove-mapping':
      return `DROP mapping for uid ${action.uid}`;
  }
}

/**
 * Storage-safe version of describe(): action type + event UID only — no
 * titles, descriptions, locations or attendees. This is what is persisted
 * in KV (recent activity) and shown on the dashboard, so the sync state
 * never stores calendar content. See /security.
 */
export function describeForStorage(action: SyncAction): string {
  const uid = (e: CalendarEvent): string => `uid ${e.uid}`;
  switch (action.type) {
    case 'create-google':
      return `CREATE in Google: ${uid(action.event)}`;
    case 'update-google':
      return `UPDATE in Google: ${uid(action.event)}`;
    case 'delete-google':
      return `DELETE in Google: ${uid(action.event)}`;
    case 'create-outlook':
      return `CREATE in Outlook: ${uid(action.event)}`;
    case 'update-outlook':
      return `UPDATE in Outlook: ${uid(action.event)}`;
    case 'delete-outlook':
      return `DELETE in Outlook: ${uid(action.event)}`;
    case 'create-icloud':
      return `CREATE in iCloud: ${uid(action.event)}`;
    case 'update-icloud':
      return `UPDATE in iCloud: ${uid(action.event)}`;
    case 'remove-mapping':
      return `DROP mapping for uid ${action.uid}`;
  }
}

export type PrivacyMode = 'full' | 'busy' | 'private';

export function parsePrivacyMode(value: string | undefined): PrivacyMode {
  const v = (value ?? 'busy').toLowerCase();
  if (v === 'full' || v === 'private') return v;
  return 'busy';
}

/**
 * Privacy transform for copies LEAVING iCloud (OneCal/Hetk-style per-field
 * privacy, Busy-only by default). 'full' keeps everything; 'busy'/'private'
 * replace the title and strip description and location, so a mirror shows
 * only that you are busy. Times, recurrence and all-day status are always
 * kept — the copy still blocks the time. Never applied to events written
 * INTO iCloud: the master always holds full details.
 */
export function applyPrivacy(event: CalendarEvent, mode: PrivacyMode): CalendarEvent {
  if (mode === 'full') return event;
  return {
    ...event,
    summary: mode === 'private' ? 'Private' : 'Busy',
    description: undefined,
    location: undefined,
  };
}

/** What a mirrored copy's subject looks like under each privacy mode (live preview). */
export function privacyPreview(event: CalendarEvent, mode: PrivacyMode): { summary: string; description?: string; location?: string } {
  const copy = applyPrivacy(event, mode);
  return { summary: copy.summary, description: copy.description, location: copy.location };
}

/**
 * Graph generates its own iCalUId on create, so an Outlook copy's iCalUId
 * usually differs from the UID it was mirrored from. Match Outlook events
 * back to their canonical UID through the stored mapping (outlookId → UID)
 * first; fall back to the event's own iCalUId.
 */
export function resolveOutlookUids(
  outlookEvents: CalendarEvent[],
  mappings: Record<string, Mapping>,
): CalendarEvent[] {
  const byOutlookId = new Map<string, string>();
  for (const [uid, m] of Object.entries(mappings)) {
    if (m.outlookId) byOutlookId.set(m.outlookId, uid);
  }
  return outlookEvents.map((e) => {
    const outlookId = (e as SideEvent).outlookId;
    const mappedUid = outlookId ? byOutlookId.get(outlookId) : undefined;
    if (mappedUid && mappedUid !== e.uid) return { ...e, uid: mappedUid };
    return e;
  });
}

/**
 * Pure planning step: given all three sides' events and the stored mappings,
 * decide what has to happen. No I/O — fully unit-testable.
 */
export function planSync(
  icloudEvents: CalendarEvent[],
  googleEvents: CalendarEvent[],
  outlookEvents: CalendarEvent[],
  mappings: Record<string, Mapping>,
): SyncAction[] {
  const actions: SyncAction[] = [];
  const icloudByUid = dedupeByUid(icloudEvents);
  const googleByUid = dedupeByUid(googleEvents);
  const outlookByUid = dedupeByUid(outlookEvents);

  const uids = new Set([
    ...icloudByUid.keys(),
    ...googleByUid.keys(),
    ...outlookByUid.keys(),
    ...Object.keys(mappings),
  ]);

  for (const uid of uids) {
    const master = icloudByUid.get(uid);
    const google = googleByUid.get(uid);
    const outlook = outlookByUid.get(uid);
    const mapping = mappings[uid];
    // Cancelled mirror copies count as "missing" — they get re-created.
    const googleLive = google && google.status !== 'cancelled' ? google : undefined;
    const outlookLive = outlook && outlook.status !== 'cancelled' ? outlook : undefined;

    if (master) {
      // --- Master present: pick the winning version, apply it everywhere. ---
      const masterChanged = master.updatedMs > (mapping?.icloudUpdatedMs ?? 0);
      const googleChanged = !!googleLive && googleLive.updatedMs > (mapping?.googleUpdatedMs ?? 0);
      const outlookChanged = !!outlookLive && outlookLive.updatedMs > (mapping?.outlookUpdatedMs ?? 0);

      let winner: CalendarEvent | undefined;
      let winnerSide: 'icloud' | 'google' | 'outlook' | undefined;
      if (masterChanged) {
        // iCloud always wins, even if mirrors also changed.
        winner = master;
        winnerSide = 'icloud';
      } else if (googleChanged || outlookChanged) {
        // Only mirrors changed: the later one wins, flows via the hub.
        if (googleChanged && (!outlookChanged || (googleLive?.updatedMs ?? 0) >= (outlookLive?.updatedMs ?? 0))) {
          winner = googleLive;
          winnerSide = 'google';
        } else if (outlookChanged) {
          winner = outlookLive;
          winnerSide = 'outlook';
        }
      }
      if (!winner || !winnerSide) {
        // Nothing changed — but a known mirror copy may have gone missing
        // (deleted, or cancelled in Google/Outlook). Re-create it from the
        // master. The master is never touched for a missing mirror.
        if (mapping) {
          if (!googleLive) actions.push({ type: 'create-google', event: master });
          if (!outlookLive) actions.push({ type: 'create-outlook', event: master });
        }
        continue;
      }

      if (winnerSide !== 'google') {
        if (!googleLive) {
          actions.push({ type: 'create-google', event: winner });
        } else if (googleLive.updatedMs !== winner.updatedMs) {
          actions.push({ type: 'update-google', event: winner, googleId: googleIdOf(googleLive, mapping) });
        }
      }
      if (winnerSide !== 'outlook') {
        if (!outlookLive) {
          actions.push({ type: 'create-outlook', event: winner });
        } else if (outlookLive.updatedMs !== winner.updatedMs) {
          actions.push({ type: 'update-outlook', event: winner, outlookId: outlookIdOf(outlookLive, mapping) });
        }
      }
      if (winnerSide !== 'icloud') {
        actions.push({ type: 'update-icloud', event: winner });
      }
      continue;
    }

    // --- Master missing. ---
    if (mapping) {
      // The master was deleted → propagate the deletion to the mirrors.
      if (googleLive) {
        actions.push({ type: 'delete-google', event: googleLive, googleId: googleIdOf(googleLive, mapping) });
      }
      if (outlookLive) {
        actions.push({ type: 'delete-outlook', event: outlookLive, outlookId: outlookIdOf(outlookLive, mapping) });
      }
      actions.push({ type: 'remove-mapping', uid });
      continue;
    }

    // No master, never mapped: mirrors only. Converge on the newest mirror,
    // copy it into iCloud, then mirror it to the third calendar.
    const candidates = [googleLive, outlookLive].filter((e): e is SideEvent => !!e);
    if (candidates.length === 0) continue;
    const newest = candidates.reduce((a, b) => ((b.updatedMs ?? 0) > (a.updatedMs ?? 0) ? b : a));
    actions.push({ type: 'create-icloud', event: newest });
    if (!googleLive) {
      actions.push({ type: 'create-google', event: newest });
    } else if (googleLive !== newest && googleLive.updatedMs !== newest.updatedMs) {
      actions.push({ type: 'update-google', event: newest, googleId: googleIdOf(googleLive, mapping) });
    }
    if (!outlookLive) {
      actions.push({ type: 'create-outlook', event: newest });
    } else if (outlookLive !== newest && outlookLive.updatedMs !== newest.updatedMs) {
      actions.push({ type: 'update-outlook', event: newest, outlookId: outlookIdOf(outlookLive, mapping) });
    }
  }

  return actions;
}

export interface RunSyncOptions {
  dryRun: boolean;
}

/** Load the persisted state from KV (empty state on first run). */
export async function loadState(kv: KVNamespace): Promise<SyncState> {
  const raw = await kv.get(STATE_KEY, 'text');
  if (!raw) return { mappings: {} };
  try {
    const parsed = JSON.parse(raw) as SyncState;
    return { ...parsed, mappings: parsed.mappings ?? {} };
  } catch {
    return { mappings: {} };
  }
}

export async function saveState(kv: KVNamespace, state: SyncState): Promise<void> {
  await kv.put(STATE_KEY, JSON.stringify(state));
}

function ensureMapping(state: SyncState, uid: string): Mapping {
  let m = state.mappings[uid];
  if (!m) {
    m = { googleId: '', outlookId: '', icloudHref: '', googleUpdatedMs: 0, outlookUpdatedMs: 0, icloudUpdatedMs: 0 };
    state.mappings[uid] = m;
  }
  return m;
}

function emptyStats(startedAt: string): SyncStats {
  return {
    icloudEvents: 0,
    googleEvents: 0,
    outlookEvents: 0,
    createdGoogle: 0,
    updatedGoogle: 0,
    deletedGoogle: 0,
    createdOutlook: 0,
    updatedOutlook: 0,
    deletedOutlook: 0,
    createdIcloud: 0,
    updatedIcloud: 0,
    deletedIcloud: 0,
    skipped: 0,
    startedAt,
    finishedAt: startedAt,
  };
}

export interface FetchedCalendars {
  icloud: ICloudClient;
  google: GoogleClient;
  outlook: OutlookClient;
  calendarName: string;
  calendarUrl: string;
  icloudEvents: CalendarEvent[];
  googleEvents: CalendarEvent[];
  outlookEvents: CalendarEvent[];
  windowStart: Date;
  windowEnd: Date;
}

/** List all three calendars for the sync window (read-only). Shared by runSync and previewSync. */
export async function fetchAll(env: Env, log: Logger, state: SyncState): Promise<FetchedCalendars> {
  const icloud = new ICloudClient(env.ICLOUD_USERNAME, env.ICLOUD_APP_PASSWORD, log);
  const google = new GoogleClient(
    env.GOOGLE_CLIENT_ID,
    env.GOOGLE_CLIENT_SECRET,
    env.GOOGLE_REFRESH_TOKEN,
    env.GOOGLE_CALENDAR_ID,
    log,
  );
  const outlook = new OutlookClient(
    env.MS_CLIENT_ID,
    env.MS_CLIENT_SECRET,
    env.MS_REFRESH_TOKEN,
    env.MS_CALENDAR_ID,
    log,
  );

  const calendars = await icloud.listCalendars();
  const calendar = calendars.find((c) => c.name === env.ICLOUD_CALENDAR_NAME) ?? calendars[0];
  if (!calendar) throw new Error('iCloud: no calendars found on the account.');
  if (calendar.name !== env.ICLOUD_CALENDAR_NAME) {
    log(`iCloud: calendar "${env.ICLOUD_CALENDAR_NAME}" not found; using "${calendar.name}" instead.`);
  }
  log(`iCloud (master): syncing calendar "${calendar.name}" (${calendar.url})`);

  const now = Date.now();
  const windowStart = new Date(now - SYNC_WINDOW_PAST_DAYS * 24 * 60 * 60 * 1000);
  const windowEnd = new Date(now + SYNC_WINDOW_FUTURE_DAYS * 24 * 60 * 60 * 1000);

  const [icloudEvents, googleEvents, outlookRaw] = await Promise.all([
    icloud.listEvents(calendar.url, windowStart, windowEnd),
    google.listEvents(windowStart, windowEnd),
    outlook.listEvents(windowStart, windowEnd, new Set(Object.keys(state.mappings))),
  ]);
  const outlookEvents = resolveOutlookUids(outlookRaw, state.mappings);
  log(
    `Sync window ${windowStart.toISOString().slice(0, 10)} → ${windowEnd.toISOString().slice(0, 10)}: ` +
      `${icloudEvents.length} iCloud, ${googleEvents.length} Google, ${outlookEvents.length} Outlook event(s).`,
  );
  return {
    icloud,
    google,
    outlook,
    calendarName: calendar.name,
    calendarUrl: calendar.url,
    icloudEvents,
    googleEvents,
    outlookEvents,
    windowStart,
    windowEnd,
  };
}

/**
 * Read-only preview (Hetk-style): plan the next sync without writing
 * anything, and return the plan plus the events, so the dashboard can show
 * the coming week with New / Will-change / Removal states.
 */
export async function previewSync(
  env: Env,
  log: Logger = console.log,
): Promise<{
  actions: SyncAction[];
  icloudEvents: CalendarEvent[];
  googleEvents: CalendarEvent[];
  outlookEvents: CalendarEvent[];
  mappings: Record<string, Mapping>;
  state: SyncState;
}> {
  const state = await loadState(env.SYNC_STATE);
  const fetched = await fetchAll(env, log, state);
  const actions = planSync(fetched.icloudEvents, fetched.googleEvents, fetched.outlookEvents, state.mappings);
  return {
    actions,
    icloudEvents: fetched.icloudEvents,
    googleEvents: fetched.googleEvents,
    outlookEvents: fetched.outlookEvents,
    mappings: state.mappings,
    state,
  };
}

/**
 * One full three-way sync run. Writes are skipped when `dryRun` is true
 * (planned actions are still logged and returned). `opts.dryRun` overrides
 * the DRY_RUN env var for a single run (used by the dashboard dry-run button).
 */
export async function runSync(
  env: Env,
  log: Logger = console.log,
  opts: { dryRun?: boolean } = {},
): Promise<{ stats: SyncStats; plannedActions: string[] }> {
  const startedAt = new Date().toISOString();
  const dryRun = opts.dryRun ?? (env.DRY_RUN ?? 'true').toLowerCase() !== 'false';
  const privacyMode = parsePrivacyMode(env.PRIVACY_MODE);
  const plannedActions: string[] = [];
  const storedErrors: string[] = [];
  const stats: SyncStats = emptyStats(startedAt);

  const state = await loadState(env.SYNC_STATE);

  if (state.paused) {
    // Disconnected from the dashboard: do nothing, keep everything as-is.
    // Copies stay in each calendar as ordinary events; mappings are kept
    // so resuming re-adopts them exactly. See README §8.
    log('Sync is paused — resume from the dashboard to sync again.');
    return {
      stats: state.lastStats ?? stats,
      plannedActions: ['Sync is paused — resume from the dashboard to sync again.'],
    };
  }

  const fetched = await fetchAll(env, log, state);
  const { icloud, google, outlook } = fetched;
  const calendar = { url: fetched.calendarUrl, name: fetched.calendarName };
  const icloudEvents = fetched.icloudEvents;
  const googleEvents = fetched.googleEvents;
  const outlookEvents = fetched.outlookEvents;
  stats.icloudEvents = icloudEvents.length;
  stats.googleEvents = googleEvents.length;
  stats.outlookEvents = outlookEvents.length;

  const actions = planSync(icloudEvents, googleEvents, outlookEvents, state.mappings);
  log(`Planned ${actions.length} action(s)${dryRun ? ' (DRY RUN — nothing will be written)' : ''}.`);

  for (const action of actions) {
    const line = describe(action);
    plannedActions.push(line);
    log(line);
    if (dryRun) {
      stats.skipped += 1;
      continue;
    }
    try {
      switch (action.type) {
        case 'create-google': {
          // Privacy applies to copies leaving iCloud; the master keeps full details.
          const googleId = await google.createEvent(applyPrivacy(action.event, privacyMode));
          const m = ensureMapping(state, action.event.uid);
          m.googleId = googleId;
          m.googleUpdatedMs = action.event.updatedMs;
          m.icloudUpdatedMs = action.event.updatedMs;
          stats.createdGoogle += 1;
          break;
        }
        case 'update-google': {
          await google.updateEvent(action.googleId, applyPrivacy(action.event, privacyMode));
          const m = state.mappings[action.event.uid];
          if (m) m.googleUpdatedMs = action.event.updatedMs;
          stats.updatedGoogle += 1;
          break;
        }
        case 'delete-google': {
          await google.deleteEvent(action.googleId);
          stats.deletedGoogle += 1;
          break;
        }
        case 'create-outlook': {
          const outlookId = await outlook.createEvent(applyPrivacy(action.event, privacyMode));
          const m = ensureMapping(state, action.event.uid);
          m.outlookId = outlookId;
          m.outlookUpdatedMs = action.event.updatedMs;
          m.icloudUpdatedMs = action.event.updatedMs;
          stats.createdOutlook += 1;
          break;
        }
        case 'update-outlook': {
          await outlook.updateEvent(action.outlookId, applyPrivacy(action.event, privacyMode));
          const m = state.mappings[action.event.uid];
          if (m) m.outlookUpdatedMs = action.event.updatedMs;
          stats.updatedOutlook += 1;
          break;
        }
        case 'delete-outlook': {
          await outlook.deleteEvent(action.outlookId);
          stats.deletedOutlook += 1;
          break;
        }
        case 'create-icloud': {
          const href = await icloud.createEvent(calendar.url, action.event);
          const m = ensureMapping(state, action.event.uid);
          m.icloudHref = href;
          m.icloudUpdatedMs = action.event.updatedMs;
          m.googleUpdatedMs = action.event.updatedMs;
          m.outlookUpdatedMs = action.event.updatedMs;
          stats.createdIcloud += 1;
          break;
        }
        case 'update-icloud': {
          await icloud.updateEvent(calendar.url, action.event);
          const m = state.mappings[action.event.uid];
          if (m) m.icloudUpdatedMs = action.event.updatedMs;
          stats.updatedIcloud += 1;
          break;
        }
        case 'remove-mapping': {
          delete state.mappings[action.uid];
          break;
        }
      }
    } catch (err) {
      // One failed event must not abort the whole run. The logged message
      // may contain the event title; the stored one never does.
      const detail = err instanceof Error ? err.message : String(err);
      storedErrors.push(`ERROR on ${describeForStorage(action)}: ${detail}`);
      log(`ERROR on ${line}: ${detail}`);
    }
  }

  // Adopt mappings for events now present on more than one side: record the
  // ids and current updated timestamps so the next run can detect changes.
  const icloudUids = new Set(icloudEvents.map((e) => e.uid));
  const googleMap = dedupeByUid(googleEvents);
  const outlookMap = dedupeByUid(outlookEvents);
  for (const uid of new Set([...icloudUids, ...googleMap.keys(), ...outlookMap.keys()])) {
    const onSides =
      (icloudUids.has(uid) ? 1 : 0) +
      (googleMap.has(uid) && googleMap.get(uid)?.status !== 'cancelled' ? 1 : 0) +
      (outlookMap.has(uid) && outlookMap.get(uid)?.status !== 'cancelled' ? 1 : 0);
    if (onSides < 2) continue;
    const m = ensureMapping(state, uid);
    const g = googleMap.get(uid);
    const o = outlookMap.get(uid);
    const i = icloudEvents.find((e) => e.uid === uid);
    if (g?.googleId) m.googleId = g.googleId;
    if (o?.outlookId) m.outlookId = o.outlookId;
    if (g && g.status !== 'cancelled') m.googleUpdatedMs = Math.max(m.googleUpdatedMs, g.updatedMs);
    if (o && o.status !== 'cancelled') m.outlookUpdatedMs = Math.max(m.outlookUpdatedMs, o.updatedMs);
    if (i) m.icloudUpdatedMs = Math.max(m.icloudUpdatedMs, i.updatedMs);
  }

  stats.finishedAt = new Date().toISOString();
  state.lastRunAt = stats.finishedAt;
  state.lastRunStatus = dryRun ? 'dry-run' : 'ok';
  state.lastStats = stats;
  // Stored activity is UID-only (no titles, descriptions, locations or
  // attendees) — see describeForStorage() and /security.
  state.recentActivity = {
    at: stats.finishedAt,
    actions: actions.map(describeForStorage).slice(0, 100),
    errors: storedErrors.slice(0, 20),
  };
  // Usage counters (CalendarBridge-style).
  const usage = state.usage ?? { totalRuns: 0, totalMirrored: 0 };
  usage.totalRuns += 1;
  if (!dryRun) {
    usage.totalMirrored +=
      stats.createdGoogle +
      stats.updatedGoogle +
      stats.createdOutlook +
      stats.updatedOutlook +
      stats.createdIcloud +
      stats.updatedIcloud;
  }
  if (!usage.firstRunAt) usage.firstRunAt = stats.finishedAt;
  state.usage = usage;
  delete state.lastError;
  await saveState(env.SYNC_STATE, state);
  log(`Sync finished: ${JSON.stringify(stats)}`);
  return { stats, plannedActions };
}
