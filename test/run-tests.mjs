/**
 * Tests for JoySync — ICS parser, Google/Outlook mapping, the three-way
 * hub-and-spoke planner, and dashboard auth. No network, no credentials,
 * no live calendars.
 *
 * Run with:  npm test        (builds first, then runs this file)
 * Or:         node test/run-tests.mjs   (after `npm run build`)
 */
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { dirname, join } from 'node:path';
import { parseICS, generateICS } from '../dist/ics.js';
import { planSync, resolveOutlookUids, applyPrivacy, parsePrivacyMode, describeForStorage } from '../dist/sync.js';
import { googleEventToInternal, internalToGoogleBody } from '../dist/google.js';
import {
  graphEventToInternal,
  internalToGraphBody,
  graphRecurrenceToRRule,
  rruleToGraphRecurrence,
} from '../dist/outlook.js';
import {
  hashPassword,
  verifyPassword,
  createSession,
  verifySession,
  csrfToken,
  verifyCsrfToken,
  checkLoginRateLimit,
  recordFailedLogin,
  clearLoginRateLimit,
} from '../dist/auth.js';

const dir = dirname(fileURLToPath(import.meta.url));
const fixture = (name) => readFileSync(join(dir, 'fixtures', name), 'utf8');

let passed = 0;
let failed = 0;

function check(name, cond, extra = '') {
  if (cond) {
    passed += 1;
    console.log(`  ✓ ${name}`);
  } else {
    failed += 1;
    console.log(`  ✗ ${name}${extra ? ` — ${extra}` : ''}`);
  }
}

function eq(a, b) {
  return JSON.stringify(a) === JSON.stringify(b);
}

function ev(partial) {
  return {
    uid: 'test-uid',
    summary: 'Test',
    start: { dateTime: '2026-12-10T09:00:00', timeZone: 'Europe/Bucharest' },
    end: { dateTime: '2026-12-10T10:00:00', timeZone: 'Europe/Bucharest' },
    allDay: false,
    updatedMs: 1_000_000,
    status: 'confirmed',
    ...partial,
  };
}

function mapping(partial = {}) {
  return {
    googleId: 'g1',
    outlookId: 'o1',
    icloudHref: '/cal/a.ics',
    googleUpdatedMs: 1000,
    outlookUpdatedMs: 1000,
    icloudUpdatedMs: 1000,
    ...partial,
  };
}

console.log('\nICS parser');
{
  const [e] = parseICS(fixture('timed-event.ics'));
  check('timed event parses', !!e);
  check('UID kept', e?.uid === 'team-standup-001@example.com');
  check('TZID preserved', e?.start.timeZone === 'Europe/Bucharest');
  check('wall time kept', e?.start.dateTime === '2026-12-10T09:00:00');
  check('RRULE carried through', e?.rrule === 'FREQ=WEEKLY;BYDAY=MO,WE,FR');
  check('location unescaped', e?.location === 'Office, Room 3');
  check('LAST-MODIFIED used for updatedMs', e?.updatedMs === Date.parse('2026-12-05T09:30:00Z'));
  check('not all-day', e?.allDay === false);
}
{
  const [e] = parseICS(fixture('all-day-event.ics'));
  check('all-day event parses', !!e);
  check('all-day flagged', e?.allDay === true);
  check('all-day dates kept', e?.start.date === '2026-12-24' && e?.end.date === '2026-12-25');
  check('no timeZone on all-day', e?.start.timeZone === undefined);
}
{
  const events = parseICS(fixture('recurring-with-exception.ics'));
  check('RECURRENCE-ID exception skipped, master kept', events.length === 1, `got ${events.length}`);
  check('master RRULE kept', events[0]?.rrule === 'FREQ=WEEKLY;BYDAY=MO');
  check('UTC times kept with Z', events[0]?.start.dateTime === '2026-12-07T18:00:00Z');
}
{
  const original = parseICS(fixture('timed-event.ics'))[0];
  const roundTripped = parseICS(generateICS(original))[0];
  check(
    'parse → generate → parse round-trips',
    roundTripped &&
      roundTripped.uid === original.uid &&
      roundTripped.summary === original.summary &&
      roundTripped.start.dateTime === original.start.dateTime &&
      roundTripped.start.timeZone === original.start.timeZone &&
      roundTripped.rrule === original.rrule &&
      roundTripped.allDay === original.allDay,
  );
  const allDay = parseICS(fixture('all-day-event.ics'))[0];
  const allDayRt = parseICS(generateICS(allDay))[0];
  check('all-day round-trips', allDayRt?.start.date === '2026-12-24' && allDayRt?.end.date === '2026-12-25');
}

console.log('\nGoogle mapping');
{
  const g = JSON.parse(fixture('google-event.json'));
  const e = googleEventToInternal(g);
  check('Google event converts', !!e);
  check('UID from iCalUID', e?.uid === 'team-standup-001@example.com');
  check('offset stripped to wall time', e?.start.dateTime === '2026-12-10T09:00:00');
  check('Google timeZone kept', e?.start.timeZone === 'Europe/Bucharest');
  check('RRULE extracted from recurrence[]', e?.rrule === 'FREQ=WEEKLY;BYDAY=MO,WE,FR');
  const body = internalToGoogleBody(e);
  check('body sets iCalUID', body.iCalUID === 'team-standup-001@example.com');
  check('body carries RRULE', eq(body.recurrence, ['RRULE:FREQ=WEEKLY;BYDAY=MO,WE,FR']));
  check('body has no attendees (no duplicate invites)', !('attendees' in body));
  check('body start keeps timeZone', body.start.timeZone === 'Europe/Bucharest');
}

console.log('\nOutlook mapping');
{
  const g = {
    id: 'outlook-ev-9',
    iCalUId: 'team-standup-001@example.com',
    subject: 'Team standup',
    body: { contentType: 'html', content: '<p>Weekly <b>sync</b>.</p>' },
    location: { displayName: 'Office, Room 3' },
    start: { dateTime: '2026-12-10T09:00:00.0000000', timeZone: 'Europe/Bucharest' },
    end: { dateTime: '2026-12-10T09:30:00.0000000', timeZone: 'Europe/Bucharest' },
    isAllDay: false,
    recurrence: {
      pattern: { type: 'weekly', interval: 1, daysOfWeek: ['monday', 'wednesday', 'friday'] },
      range: { type: 'noEnd', startDate: '2026-12-10' },
    },
    lastModifiedDateTime: '2026-12-05T09:30:00Z',
  };
  const e = graphEventToInternal(g);
  check('Graph event converts', !!e);
  check('UID from iCalUId', e?.uid === 'team-standup-001@example.com');
  check('HTML body stripped to text', e?.description === 'Weekly sync.');
  check('weekly recurrence → RRULE', e?.rrule === 'FREQ=WEEKLY;INTERVAL=1;BYDAY=MO,WE,FR');
  const instance = { ...g, seriesMasterId: 'master-id', iCalUId: 'instance-uid' };
  check('recurring instance skipped', graphEventToInternal(instance) === null);
  const body = internalToGraphBody(e);
  check('Graph body keeps subject/times', body.subject === 'Team standup' && body.start.timeZone === 'Europe/Bucharest');
  check('Graph body has no attendees', !('attendees' in body));
  check('Graph body carries recurrence', body.recurrence?.pattern?.type === 'weekly');
}
{
  check(
    'Graph daily → RRULE',
    graphRecurrenceToRRule({ pattern: { type: 'daily', interval: 2 }, range: { type: 'noEnd', startDate: '2026-01-01' } }) ===
      'FREQ=DAILY;INTERVAL=2',
  );
  check(
    'Graph absoluteMonthly → RRULE',
    graphRecurrenceToRRule({
      pattern: { type: 'absoluteMonthly', interval: 1, dayOfMonth: 15 },
      range: { type: 'noEnd', startDate: '2026-01-01' },
    }) === 'FREQ=MONTHLY;INTERVAL=1;BYMONTHDAY=15',
  );
  check(
    'Graph endDate range → UNTIL',
    graphRecurrenceToRRule({
      pattern: { type: 'weekly', interval: 1, daysOfWeek: ['monday'] },
      range: { type: 'endDate', startDate: '2026-01-01', endDate: '2027-06-30' },
    }) === 'FREQ=WEEKLY;INTERVAL=1;BYDAY=MO;UNTIL=20270630T235959Z',
  );
  check(
    'Graph numbered range → COUNT',
    graphRecurrenceToRRule({
      pattern: { type: 'daily', interval: 1 },
      range: { type: 'numbered', startDate: '2026-01-01', numberOfOccurrences: 10 },
    }) === 'FREQ=DAILY;INTERVAL=1;COUNT=10',
  );
  check(
    'unknown Graph pattern → undefined',
    graphRecurrenceToRRule({ pattern: { type: 'weird' }, range: { type: 'noEnd', startDate: '2026-01-01' } }) === undefined,
  );
  check(
    'RRULE weekly → Graph pattern',
    eq(rruleToGraphRecurrence('FREQ=WEEKLY;INTERVAL=1;BYDAY=MO,WE,FR')?.pattern, {
      type: 'weekly',
      interval: 1,
      daysOfWeek: ['monday', 'wednesday', 'friday'],
    }),
  );
  check(
    'RRULE monthly BYMONTHDAY → Graph absoluteMonthly',
    rruleToGraphRecurrence('FREQ=MONTHLY;BYMONTHDAY=15')?.pattern?.type === 'absoluteMonthly',
  );
  check(
    'RRULE COUNT → Graph numbered range',
    rruleToGraphRecurrence('FREQ=DAILY;COUNT=10')?.range?.numberOfOccurrences === 10,
  );
  check('unknown RRULE freq → undefined', rruleToGraphRecurrence('FREQ=HOURLY') === undefined);
}
{
  // Graph assigns its own iCalUId on create: match via the stored mapping.
  const outlookEvents = [{ ...ev({ uid: 'graph-generated-uid', summary: 'Standup' }), outlookId: 'o1' }];
  const resolved = resolveOutlookUids(outlookEvents, { a: mapping({ googleId: 'g1', outlookId: 'o1' }) });
  check('Outlook event matched to UID via mapping', resolved[0]?.uid === 'a');
  const unresolved = resolveOutlookUids(outlookEvents, {});
  check('without a mapping the Graph iCalUId is kept', unresolved[0]?.uid === 'graph-generated-uid');
}

console.log('\nSync planner (iCloud master, three-way)');
{
  const actions = planSync([ev({ uid: 'a' })], [], [], {});
  check(
    'iCloud-only event mirrors to Google + Outlook',
    actions.some((a) => a.type === 'create-google') && actions.some((a) => a.type === 'create-outlook'),
  );
}
{
  const actions = planSync([], [{ ...ev({ uid: 'b' }), googleId: 'g9' }], [], {});
  check(
    'Google-only event goes into iCloud, then to Outlook',
    actions.some((a) => a.type === 'create-icloud') && actions.some((a) => a.type === 'create-outlook'),
  );
}
{
  const actions = planSync([], [], [{ ...ev({ uid: 'c' }), outlookId: 'o9' }], {});
  check(
    'Outlook-only event goes into iCloud, then to Google',
    actions.some((a) => a.type === 'create-icloud') && actions.some((a) => a.type === 'create-google'),
  );
}
{
  const m = { a: mapping() };
  const actions = planSync(
    [ev({ uid: 'a', updatedMs: 2000 })],
    [{ ...ev({ uid: 'a', updatedMs: 1000 }), googleId: 'g1' }],
    [{ ...ev({ uid: 'a', updatedMs: 1000 }), outlookId: 'o1' }],
    m,
  );
  check(
    'master change updates both mirrors',
    actions.some((a) => a.type === 'update-google') && actions.some((a) => a.type === 'update-outlook'),
  );
  check('master change does not update iCloud', !actions.some((a) => a.type === 'update-icloud'));
}
{
  const m = { a: mapping() };
  const actions = planSync(
    [ev({ uid: 'a', updatedMs: 1000 })],
    [{ ...ev({ uid: 'a', updatedMs: 3000 }), googleId: 'g1' }],
    [{ ...ev({ uid: 'a', updatedMs: 1000 }), outlookId: 'o1' }],
    m,
  );
  check(
    'Google-only change flows into iCloud + Outlook',
    actions.some((a) => a.type === 'update-icloud') && actions.some((a) => a.type === 'update-outlook'),
  );
  check('Google-only change does not touch Google', !actions.some((a) => a.type === 'update-google'));
}
{
  // Master AND mirror changed: master wins.
  const m = { a: mapping() };
  const actions = planSync(
    [ev({ uid: 'a', updatedMs: 4000 })],
    [{ ...ev({ uid: 'a', updatedMs: 3000 }), googleId: 'g1' }],
    [{ ...ev({ uid: 'a', updatedMs: 1000 }), outlookId: 'o1' }],
    m,
  );
  check(
    'master wins when both master and mirror changed',
    actions.some((a) => a.type === 'update-google') &&
      actions.some((a) => a.type === 'update-outlook') &&
      !actions.some((a) => a.type === 'update-icloud'),
  );
}
{
  // Both mirrors changed, master untouched: later mirror wins.
  const m = { a: mapping() };
  const actions = planSync(
    [ev({ uid: 'a', updatedMs: 1000 })],
    [{ ...ev({ uid: 'a', updatedMs: 2000 }), googleId: 'g1' }],
    [{ ...ev({ uid: 'a', updatedMs: 5000 }), outlookId: 'o1' }],
    m,
  );
  check(
    'later mirror wins when both mirrors changed',
    actions.some((a) => a.type === 'update-icloud') &&
      actions.some((a) => a.type === 'update-google') &&
      !actions.some((a) => a.type === 'update-outlook'),
  );
}
{
  // Mirror copy deleted: re-created from the master, master untouched.
  const m = { a: mapping() };
  const actions = planSync([ev({ uid: 'a', updatedMs: 1000 })], [], [{ ...ev({ uid: 'a', updatedMs: 1000 }), outlookId: 'o1' }], m);
  check(
    'deleted Google copy is re-created from iCloud',
    actions.some((a) => a.type === 'create-google') && !actions.some((a) => a.type === 'delete-icloud'),
  );
}
{
  // Cancelled Google copy: same — re-created from the master.
  const m = { a: mapping() };
  const cancelled = { ...ev({ uid: 'a', updatedMs: 2000 }), status: 'cancelled', googleId: 'g1' };
  const actions = planSync(
    [ev({ uid: 'a', updatedMs: 1000 })],
    [cancelled],
    [{ ...ev({ uid: 'a', updatedMs: 1000 }), outlookId: 'o1' }],
    m,
  );
  check('cancelled Google copy is re-created from iCloud', actions.some((a) => a.type === 'create-google'));
}
{
  // Master deleted: mirrors deleted, mapping dropped.
  const m = { a: mapping() };
  const actions = planSync(
    [],
    [{ ...ev({ uid: 'a', updatedMs: 1000 }), googleId: 'g1' }],
    [{ ...ev({ uid: 'a', updatedMs: 1000 }), outlookId: 'o1' }],
    m,
  );
  check(
    'master deletion deletes mirrors + mapping',
    actions.some((a) => a.type === 'delete-google') &&
      actions.some((a) => a.type === 'delete-outlook') &&
      actions.some((a) => a.type === 'remove-mapping'),
  );
}
{
  // Nothing changed: silence.
  const m = { a: mapping() };
  const actions = planSync(
    [ev({ uid: 'a', updatedMs: 1000 })],
    [{ ...ev({ uid: 'a', updatedMs: 1000 }), googleId: 'g1' }],
    [{ ...ev({ uid: 'a', updatedMs: 1000 }), outlookId: 'o1' }],
    m,
  );
  check('unchanged triple produces no actions', actions.length === 0, `got ${JSON.stringify(actions)}`);
}
{
  // Unmapped identical triple: no actions (adopted by the runner).
  const actions = planSync(
    [ev({ uid: 'a', updatedMs: 1000 })],
    [{ ...ev({ uid: 'a', updatedMs: 1000 }), googleId: 'g1' }],
    [{ ...ev({ uid: 'a', updatedMs: 1000 }), outlookId: 'o1' }],
    {},
  );
  check('unmapped identical triple produces no actions', actions.length === 0);
}
{
  // No master, both mirrors have it: newest mirror seeds iCloud.
  const actions = planSync(
    [],
    [{ ...ev({ uid: 'a', updatedMs: 2000 }), googleId: 'g1' }],
    [{ ...ev({ uid: 'a', updatedMs: 5000 }), outlookId: 'o1' }],
    {},
  );
  check(
    'mirror-only event seeds iCloud from the newest mirror',
    actions.some((a) => a.type === 'create-icloud') && actions.some((a) => a.type === 'update-google'),
  );
}

console.log('\nPrivacy (copies leaving iCloud)');
{
  const full = ev({ uid: 'p', summary: 'Team standup', description: 'Weekly sync', location: 'Office, Room 3' });
  const busy = applyPrivacy(full, 'busy');
  check('busy mode replaces the title', busy.summary === 'Busy');
  check('busy mode strips description + location', busy.description === undefined && busy.location === undefined);
  check('busy mode keeps times + recurrence', busy.start.dateTime === full.start.dateTime && busy.uid === full.uid);
  const priv = applyPrivacy(full, 'private');
  check('private mode replaces the title', priv.summary === 'Private');
  const kept = applyPrivacy(full, 'full');
  check('full mode keeps everything', kept.summary === 'Team standup' && kept.location === 'Office, Room 3');
  check('unknown mode defaults to busy', parsePrivacyMode('weird') === 'busy');
  check('empty mode defaults to busy', parsePrivacyMode(undefined) === 'busy');
  check('full parses', parsePrivacyMode('full') === 'full');
  check('private parses', parsePrivacyMode('private') === 'private');
}
{
  // Stored activity lines must never contain calendar content.
  const line = describeForStorage({ type: 'create-google', event: ev({ uid: 's3cr3t', summary: 'Surprise party for Ana' }) });
  check('stored action line has no title', !line.includes('Surprise party'));
  check('stored action line has the UID', line.includes('s3cr3t'));
}

console.log('\nDashboard auth');
{
  const stored = await hashPassword('correct-horse-battery-staple');
  check('hash format is pbkdf2$...', stored.startsWith('pbkdf2$600000$'));
  check('correct password verifies', await verifyPassword('correct-horse-battery-staple', stored));
  check('wrong password fails', !(await verifyPassword('wrong-password', stored)));
  check('malformed hash fails', !(await verifyPassword('x', 'not-a-hash')));
  check('short iteration count rejected', !(await verifyPassword('x', 'pbkdf2$1000$AAAAAAAAAAAAAAAAAAAAAA$AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA')));
}
{
  const { cookieValue, session } = await createSession('test-session-secret', 'joy');
  const verified = await verifySession('test-session-secret', cookieValue);
  check('session round-trips', verified?.u === 'joy' && verified?.sid === session.sid);
  check('tampered session fails', (await verifySession('test-session-secret', `${cookieValue}tampered`)) === null);
  check('wrong secret fails', (await verifySession('other-secret', cookieValue)) === null);
  check('missing cookie fails', (await verifySession('test-session-secret', null)) === null);
  const token = await csrfToken('test-session-secret', session);
  check('CSRF token verifies', await verifyCsrfToken('test-session-secret', session, token));
  check('wrong CSRF token fails', !(await verifyCsrfToken('test-session-secret', session, 'bogus')));
}
{
  // In-memory fake KV for the rate limiter.
  const store = new Map();
  const kv = {
    get: async (k) => store.get(k) ?? null,
    put: async (k, v) => void store.set(k, v),
    delete: async (k) => void store.delete(k),
  };
  for (let i = 0; i < 5; i++) await recordFailedLogin(kv, '1.2.3.4');
  const blocked = await checkLoginRateLimit(kv, '1.2.3.4');
  check('5 failed logins block the 6th', blocked.allowed === false && blocked.retryAfterSec > 0);
  check('other IPs unaffected', (await checkLoginRateLimit(kv, '5.6.7.8')).allowed === true);
  await clearLoginRateLimit(kv, '1.2.3.4');
  check('clearing resets the limit', (await checkLoginRateLimit(kv, '1.2.3.4')).allowed === true);
}

console.log(`\n${passed} passed, ${failed} failed`);
process.exit(failed === 0 ? 0 : 1);
