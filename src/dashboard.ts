/**
 * JoySync dashboard HTML. No JavaScript anywhere — all actions are plain
 * forms — so the Content-Security-Policy can forbid scripts entirely.
 *
 * Design: calm, modern SaaS dashboard (clean cards, status pills, one clear
 * call to action per section), inspired by the best of SyncGene, OneCal,
 * CalendarBridge and Hetk: status at a glance, simple navigation, no noise.
 */
import type { CalendarEvent, Mapping, SyncState } from './types.js';
import { applyPrivacy, type PrivacyMode, type SyncAction } from './sync.js';

function esc(value: string): string {
  return value.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

const CSS = `
:root{--bg:#f6f7f9;--card:#fff;--ink:#1a1d21;--muted:#6b7280;--line:#e5e7eb;
--green:#137333;--green-bg:#e6f4ea;--amber:#8a6100;--amber-bg:#fef7e0;--red:#a50e0e;--red-bg:#fce8e6;
--blue:#1a56db;--blue-bg:#e8f0fe;--radius:14px}
*{box-sizing:border-box}
body{margin:0;font-family:-apple-system,BlinkMacSystemFont,"Segoe UI",Roboto,Helvetica,Arial,sans-serif;background:var(--bg);color:var(--ink)}
.wrap{max-width:880px;margin:0 auto;padding:0 20px 48px}
header{display:flex;align-items:center;justify-content:space-between;padding:22px 0 8px}
.logo{font-size:20px;font-weight:700;letter-spacing:-.02em}
.logo span{color:var(--blue)}
nav{font-size:14px;color:var(--muted)}
nav form{display:inline}
nav button{background:none;border:0;color:var(--muted);font:inherit;cursor:pointer;text-decoration:underline;padding:0}
h1{font-size:26px;margin:10px 0 4px;letter-spacing:-.02em}
.sub{color:var(--muted);margin:0 0 20px;font-size:15px}
.grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(180px,1fr));gap:12px;margin:18px 0}
.card{background:var(--card);border:1px solid var(--line);border-radius:var(--radius);padding:16px 18px}
.card h2{font-size:12px;text-transform:uppercase;letter-spacing:.06em;color:var(--muted);margin:0 0 6px;font-weight:600}
.big{font-size:26px;font-weight:700;letter-spacing:-.02em}
.small{font-size:13px;color:var(--muted);margin-top:4px}
.pill{display:inline-block;padding:2px 10px;border-radius:999px;font-size:13px;font-weight:600}
.pill.ok{background:var(--green-bg);color:var(--green)}
.pill.warn{background:var(--amber-bg);color:var(--amber)}
.pill.err{background:var(--red-bg);color:var(--red)}
.pill.info{background:var(--blue-bg);color:var(--blue)}
table{width:100%;border-collapse:collapse;font-size:14px}
td{padding:7px 2px;border-bottom:1px solid var(--line)}
td:last-child{text-align:right;font-variant-numeric:tabular-nums}
section{margin-top:20px}
section>h2{font-size:16px;margin:0 0 10px}
ul.activity{list-style:none;margin:0;padding:0;font-size:14px}
ul.activity li{padding:7px 0;border-bottom:1px solid var(--line);display:flex;gap:8px}
ul.activity li:last-child{border-bottom:0}
.dot{flex:0 0 auto;width:8px;height:8px;border-radius:50%;margin-top:6px;background:var(--blue)}
.dot.err{background:var(--red)}
.dot.warn{background:var(--amber)}
.day{font-size:15px;font-weight:700;margin:18px 0 6px}
.ev{border:1px solid var(--line);border-radius:10px;padding:10px 12px;margin:6px 0;display:flex;justify-content:space-between;gap:10px;align-items:baseline;background:var(--card)}
.ev.new{border-style:dashed;border-color:var(--blue)}
.ev.removed{opacity:.75}
.ev.removed .title{text-decoration:line-through}
.ev .title{font-weight:600}
.ev .time{color:var(--muted);font-size:13px;white-space:nowrap}
.steps{counter-reset:step;list-style:none;margin:0;padding:0}
.steps li{counter-increment:step;padding:14px 0 14px 44px;position:relative;border-bottom:1px solid var(--line)}
.steps li:last-child{border-bottom:0}
.steps li:before{content:counter(step);position:absolute;left:0;top:14px;width:28px;height:28px;border-radius:50%;background:var(--blue-bg);color:var(--blue);font-weight:700;display:flex;align-items:center;justify-content:center;font-size:14px}
.steps li.done:before{content:"✓";background:var(--green-bg);color:var(--green)}
.sticky{position:sticky;top:12px}
.danger{border-color:#f5c6c6}
.danger h2{color:var(--red)}
.actions{display:flex;gap:10px;flex-wrap:wrap;margin-top:6px}
button.primary{background:var(--blue);color:#fff;border:0;border-radius:10px;padding:10px 18px;font-size:15px;font-weight:600;cursor:pointer}
button.secondary{background:#fff;color:var(--ink);border:1px solid var(--line);border-radius:10px;padding:10px 18px;font-size:15px;font-weight:600;cursor:pointer}
button:disabled{opacity:.5;cursor:default}
input[type=text],input[type=password]{width:100%;padding:11px 12px;border:1px solid var(--line);border-radius:10px;font-size:16px;margin:6px 0 12px}
label{font-size:14px;font-weight:600}
.error{background:var(--red-bg);color:var(--red);border-radius:10px;padding:10px 14px;font-size:14px;margin:12px 0}
.note{font-size:13px;color:var(--muted)}
footer{margin-top:28px;font-size:13px;color:var(--muted)}
.center{max-width:420px;margin:80px auto 0}
`;

function page(title: string, body: string): string {
  return `<!doctype html>
<html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">
<title>${esc(title)} · JoySync</title><style>${CSS}</style></head>
<body><div class="wrap">${body}</div></body></html>`;
}

export function renderLogin(error?: string, next?: string): string {
  const nextInput = next ? `<input type="hidden" name="next" value="${esc(next)}">` : '';
  return page(
    'Sign in',
    `<div class="center">
      <div class="logo">Joy<span>Sync</span></div>
      <h1>Sign in</h1>
      <p class="sub">Your calendars, in sync.</p>
      ${error ? `<div class="error">${esc(error)}</div>` : ''}
      <form method="post" action="/login">
        ${nextInput}
        <label for="username">Username</label>
        <input id="username" name="username" type="text" autocomplete="username" required autofocus>
        <label for="password">Password</label>
        <input id="password" name="password" type="password" autocomplete="current-password" required>
        <button class="primary" type="submit" style="width:100%">Sign in</button>
      </form>
      <p class="note">Protected by a password only you know. Too many wrong tries locks sign-in for 15 minutes. <a href="/security">What JoySync stores</a></p>
    </div>`,
  );
}

export interface DashboardData {
  username: string;
  csrf: string;
  dryRun: boolean;
  privacyMode: PrivacyMode;
  icloudCalendarName: string;
  googleCalendarId: string;
  outlookCalendarId: string;
  state: SyncState;
}

function statusPill(state: SyncState): string {
  if (state.paused) return '<span class="pill warn">Paused</span>';
  if (!state.lastRunAt) return '<span class="pill warn">Never run</span>';
  if (state.lastRunStatus === 'error') return '<span class="pill err">Error</span>';
  if (state.lastRunStatus === 'dry-run') return '<span class="pill warn">Dry run</span>';
  return '<span class="pill ok">Healthy</span>';
}

function fmtDateTime(iso: string): string {
  return new Date(iso).toLocaleString('en-GB', { timeZone: 'Europe/Bucharest' });
}

function privacyLabel(mode: PrivacyMode): string {
  return mode === 'full' ? 'Full details' : mode === 'private' ? 'Private' : 'Busy only';
}

function privacySample(mode: PrivacyMode): string {
  const sample = { uid: 'sample', summary: 'Team standup', description: 'Weekly sync with Sarah', location: 'Office, Room 3', start: { dateTime: '' }, end: { dateTime: '' }, allDay: false, updatedMs: 0 };
  const copy = applyPrivacy(sample, mode);
  const parts = [copy.summary, copy.location, copy.description].filter(Boolean);
  return parts.join(' · ');
}

export function renderDashboard(data: DashboardData): string {
  const { state } = data;
  const stats = state.lastStats;
  const activity = state.recentActivity;
  const mode = data.dryRun ? 'Dry run — nothing is written' : 'Live sync';
  const lastRun = state.lastRunAt ? new Date(state.lastRunAt).toLocaleString('en-GB', { timeZone: 'Europe/Bucharest' }) : '—';

  const statRows = stats
    ? (
        [
          ['Events seen — iCloud (master)', String(stats.icloudEvents)],
          ['Events seen — Google', String(stats.googleEvents)],
          ['Events seen — Outlook', String(stats.outlookEvents)],
          ['Created in Google', String(stats.createdGoogle)],
          ['Updated in Google', String(stats.updatedGoogle)],
          ['Deleted in Google', String(stats.deletedGoogle)],
          ['Created in Outlook', String(stats.createdOutlook)],
          ['Updated in Outlook', String(stats.updatedOutlook)],
          ['Deleted in Outlook', String(stats.deletedOutlook)],
          ['Created in iCloud', String(stats.createdIcloud)],
          ['Updated in iCloud', String(stats.updatedIcloud)],
          ['Skipped (dry run)', String(stats.skipped)],
        ] as [string, string][]
      )
        .map(([k, v]) => `<tr><td>${esc(k)}</td><td>${esc(v)}</td></tr>`)
        .join('')
    : '<tr><td colspan="2">No sync has run yet.</td></tr>';

  const activityItems =
    activity && activity.actions.length > 0
      ? activity.actions
          .slice(0, 30)
          .map((a) => `<li><span class="dot"></span><span>${esc(a)}</span></li>`)
          .join('')
      : '<li><span class="dot"></span><span>No activity recorded yet.</span></li>';
  const errorItems = (activity?.errors ?? [])
    .slice(0, 10)
    .map((e) => `<li><span class="dot err"></span><span>${esc(e)}</span></li>`)
    .join('');

  // Synchronizations table (OneCal-style): each one-way flow is a row.
  // The three-way sync is four one-way syncs composed around the hub.
  const flowPill = state.paused
    ? '<span class="pill warn">Paused</span>'
    : data.dryRun
      ? '<span class="pill warn">Dry run</span>'
      : '<span class="pill ok">Active</span>';
  const change = (created: number, updated: number, deleted: number): string =>
    stats ? `+${created + updated} · −${deleted} · ${esc(fmtDateTime(state.lastRunAt ?? ''))}` : '—';
  const syncRows = (
    [
      ['iCloud → Google', change(stats?.createdGoogle ?? 0, stats?.updatedGoogle ?? 0, stats?.deletedGoogle ?? 0)],
      ['iCloud → Outlook', change(stats?.createdOutlook ?? 0, stats?.updatedOutlook ?? 0, stats?.deletedOutlook ?? 0)],
      ['Google → iCloud', change(stats?.createdIcloud ?? 0, stats?.updatedIcloud ?? 0, 0)],
      ['Outlook → iCloud', change(stats?.createdIcloud ?? 0, stats?.updatedIcloud ?? 0, 0)],
    ] as [string, string][]
  )
    .map(([flow, last]) => `<tr><td>${esc(flow)}</td><td>${flowPill}</td><td>${last}</td></tr>`)
    .join('');

  const usage = state.usage;

  return page(
    'Dashboard',
    `<header>
      <div class="logo">Joy<span>Sync</span></div>
      <nav><a href="/preview">Week preview</a> · <a href="/setup">Setup</a> · <a href="/security">Security</a> · Signed in as ${esc(data.username)} · <form method="post" action="/logout"><input type="hidden" name="csrf" value="${esc(data.csrf)}"><button type="submit">Sign out</button></form></nav>
    </header>
    <h1>Calendar sync</h1>
    <p class="sub">iCloud is the master — Google and Outlook mirror it. ${esc(mode)}.${state.paused ? ' Sync is paused.' : ''}</p>

    <div class="grid">
      <div class="card"><h2>Status</h2><div>${statusPill(state)}</div><div class="small">Last run ${esc(lastRun)}</div></div>
      <div class="card"><h2>Mode</h2><div class="big">${data.dryRun ? 'Dry run' : 'Live'}</div><div class="small">${data.dryRun ? 'Preview only — enable live sync in the Worker settings when ready.' : 'Changes are being written.'}</div></div>
      <div class="card"><h2>Mirrored events</h2><div class="big">${Object.keys(state.mappings).length}</div><div class="small">events tracked across calendars</div></div>
      <div class="card"><h2>Master</h2><div class="big">iCloud</div><div class="small">${esc(data.icloudCalendarName)}</div></div>
      <div class="card"><h2>Privacy</h2><div class="big" style="font-size:20px">${esc(privacyLabel(data.privacyMode))}</div><div class="small">Copies in Google/Outlook show: ${esc(privacySample(data.privacyMode))}</div></div>
      <div class="card"><h2>Usage</h2><div class="big">${usage ? usage.totalMirrored : 0}</div><div class="small">events mirrored · ${usage ? usage.totalRuns : 0} sync runs</div></div>
    </div>

    <section class="card">
      <h2>Actions</h2>
      ${state.paused
        ? `<div class="actions"><form method="post" action="/resume"><input type="hidden" name="csrf" value="${esc(data.csrf)}"><button class="primary" type="submit">Resume sync</button></form></div>
           <p class="note">Sync is paused. Your copies stay in each calendar as ordinary events, and resuming re-adopts them exactly — nothing is duplicated or deleted.</p>`
        : `<div class="actions">
        <form method="post" action="/sync"><input type="hidden" name="csrf" value="${esc(data.csrf)}"><button class="primary" type="submit">Run sync now</button></form>
        <form method="post" action="/sync"><input type="hidden" name="csrf" value="${esc(data.csrf)}"><input type="hidden" name="dry_run" value="1"><button class="secondary" type="submit">Dry-run preview</button></form>
        <a href="/preview"><button class="secondary" type="button">Week preview</button></a>
      </div>
      <p class="note">Dry-run preview shows what would change without writing anything. The week preview shows the next 7 days before you sync.</p>`}
    </section>

    <section class="card">
      <h2>Synchronizations</h2>
      <table>
        <tr><td><strong>Flow</strong></td><td><strong>Status</strong></td><td style="text-align:right"><strong>Last detected change</strong></td></tr>
        ${syncRows}
      </table>
      <p class="note">Each row is one one-way sync; together they make the three-way hub. Inbound counts (into iCloud) are shared across Google and Outlook. iCloud always wins conflicts.</p>
    </section>

    <section class="card">
      <h2>Last run</h2>
      <table>${statRows}</table>
    </section>

    <section class="card">
      <h2>Connected calendars</h2>
      <table>
        <tr><td>iCloud (master)</td><td>${esc(data.icloudCalendarName)}</td></tr>
        <tr><td>Google Calendar</td><td>${esc(data.googleCalendarId)}</td></tr>
        <tr><td>Outlook Calendar</td><td>${esc(data.outlookCalendarId)}</td></tr>
      </table>
    </section>

    <section class="card">
      <h2>Recent activity</h2>
      ${activity ? `<p class="note">From the run at ${esc(fmtDateTime(activity.at))}. Shown as event IDs only — titles are never stored (see <a href="/security">Security</a>).</p>` : ''}
      <ul class="activity">${activityItems}</ul>
      ${errorItems ? `<h2 style="margin-top:14px">Errors</h2><ul class="activity">${errorItems}</ul>` : ''}
    </section>

    ${state.paused
      ? ''
      : `<section class="card danger">
      <h2>Disconnect</h2>
      <p class="note">Pausing stops all syncing. Your copies stay in Google, Outlook and iCloud exactly as they are — nothing is deleted. Resuming picks up where it left off, because the sync remembers every event by ID.</p>
      <form method="post" action="/disconnect"><input type="hidden" name="csrf" value="${esc(data.csrf)}"><button class="secondary" type="submit">Pause sync</button></form>
    </section>`}

    <footer>JoySync syncs every 10 minutes. iCloud always wins conflicts; deleting an event in iCloud deletes its mirrors, deleting a mirror only re-creates it from iCloud. <a href="/security">What JoySync stores</a></footer>`,
  );
}

function appHeader(username: string, csrf: string): string {
  return `<header>
      <div class="logo">Joy<span>Sync</span></div>
      <nav><a href="/">Dashboard</a> · <a href="/preview">Week preview</a> · <a href="/setup">Setup</a> · <a href="/security">Security</a> · Signed in as ${esc(username)} · <form method="post" action="/logout"><input type="hidden" name="csrf" value="${esc(csrf)}"><button type="submit">Sign out</button></form></nav>
    </header>`;
}

export interface PreviewData {
  username: string;
  csrf: string;
  actions: SyncAction[];
  icloudEvents: CalendarEvent[];
  mappings: Record<string, Mapping>;
}

function eventDay(e: CalendarEvent): string {
  return e.start.date ?? e.start.dateTime?.slice(0, 10) ?? '';
}

function eventTimeLabel(e: CalendarEvent): string {
  if (e.allDay) return 'All day';
  const start = e.start.dateTime?.slice(11, 16) ?? '';
  const end = e.end.dateTime?.slice(11, 16) ?? '';
  return end ? `${start}–${end}` : start;
}

/**
 * Read-only week preview (Hetk-style): the next 7 days from the iCloud
 * master, with New (dashed) / Will change / Synced states, plus planned
 * removals struck through. Nothing here writes anything.
 */
export function renderPreview(data: PreviewData): string {
  const now = new Date();
  const weekEnd = new Date(now.getTime() + 7 * 24 * 60 * 60 * 1000);
  const today = now.toISOString().slice(0, 10);
  const inWeek = data.icloudEvents.filter((e) => {
    const d = eventDay(e);
    return d >= today && d <= weekEnd.toISOString().slice(0, 10);
  });
  inWeek.sort((a, b) => eventDay(a).localeCompare(eventDay(b)) || eventTimeLabel(a).localeCompare(eventTimeLabel(b)));

  let newCount = 0;
  let changeCount = 0;
  const removals = data.actions.filter((a) => a.type === 'delete-google' || a.type === 'delete-outlook');

  const byDay = new Map<string, CalendarEvent[]>();
  for (const e of inWeek) {
    const day = eventDay(e);
    if (!byDay.has(day)) byDay.set(day, []);
    byDay.get(day)?.push(e);
  }

  const daySections = [...byDay.entries()]
    .map(([day, events]) => {
      const label = new Date(`${day}T12:00:00`).toLocaleDateString('en-GB', {
        weekday: 'long',
        day: 'numeric',
        month: 'long',
        timeZone: 'Europe/Bucharest',
      });
      const rows = events
        .map((e) => {
          const m = data.mappings[e.uid];
          let status: string;
          let cls = '';
          if (!m) {
            status = '<span class="pill info">New</span>';
            cls = ' new';
            newCount += 1;
          } else if (e.updatedMs > m.icloudUpdatedMs) {
            status = '<span class="pill warn">Will change</span>';
            changeCount += 1;
          } else {
            status = '<span class="pill ok">Synced</span>';
          }
          return `<div class="ev${cls}"><span><span class="title">${esc(e.summary)}</span>${e.location ? ` · ${esc(e.location)}` : ''}</span><span class="time">${esc(eventTimeLabel(e))} ${status}</span></div>`;
        })
        .join('');
      return `<div class="day">${esc(label)}</div>${rows}`;
    })
    .join('');

  const removalRows = removals
    .map((a) => {
      const e = (a as { event: CalendarEvent }).event;
      return `<div class="ev removed"><span><span class="title">${esc(e.summary)}</span></span><span class="time">will be removed from ${a.type === 'delete-google' ? 'Google' : 'Outlook'}</span></div>`;
    })
    .join('');

  return page(
    'Week preview',
    `${appHeader(data.username, data.csrf)}
    <h1>Week preview</h1>
    <p class="sub">What the next sync will do, for the next 7 days. Read-only — nothing is written here. Dashed = new, struck-through = will be removed.</p>
    <div class="grid">
      <div class="card"><h2>New</h2><div class="big">${newCount}</div><div class="small">events to be created in Google + Outlook</div></div>
      <div class="card"><h2>Will change</h2><div class="big">${changeCount}</div><div class="small">events whose iCloud version will overwrite the mirrors</div></div>
      <div class="card"><h2>Removals</h2><div class="big">${removals.length}</div><div class="small">mirrors to be deleted (master event deleted)</div></div>
    </div>
    ${daySections || '<p class="note">No iCloud events in the next 7 days.</p>'}
    ${removalRows ? `<div class="day">Removals</div>${removalRows}` : ''}
    <section class="card" style="margin-top:20px">
      <h2>Actions</h2>
      <div class="actions">
        <form method="post" action="/sync"><input type="hidden" name="csrf" value="${esc(data.csrf)}"><button class="primary" type="submit">Run sync now</button></form>
        <a href="/"><button class="secondary" type="button">Back to dashboard</button></a>
      </div>
    </section>`,
  );
}

export interface SetupData {
  username: string;
  csrf: string;
  credentials: { google: boolean; microsoft: boolean; icloud: boolean };
  dryRun: boolean;
  hasRun: boolean;
  privacyMode: PrivacyMode;
  icloudCalendarName: string;
  googleCalendarId: string;
  outlookCalendarId: string;
  mappingsCount: number;
}

/**
 * Onboarding wizard (CalendarBridge-style): 3 steps with a sticky live
 * Review panel and a live Subject preview showing what a mirrored copy's
 * title looks like under the current privacy mode.
 */
export function renderSetup(data: SetupData): string {
  const credsOk = data.credentials.google && data.credentials.microsoft && data.credentials.icloud;
  const sample: CalendarEvent = {
    uid: 'sample',
    summary: 'Team standup',
    description: 'Weekly sync with Sarah',
    location: 'Office, Room 3',
    start: { dateTime: '' },
    end: { dateTime: '' },
    allDay: false,
    updatedMs: 0,
  };
  const previewRows = (['full', 'busy', 'private'] as PrivacyMode[])
    .map((mode) => {
      const copy = applyPrivacy(sample, mode);
      const shown = [copy.summary, copy.location, copy.description].filter(Boolean).join(' · ');
      const current = mode === data.privacyMode ? ' <span class="pill ok">Current</span>' : '';
      return `<tr><td>${esc(privacyLabel(mode))}</td><td>${esc(shown)}${current}</td></tr>`;
    })
    .join('');

  return page(
    'Setup',
    `${appHeader(data.username, data.csrf)}
    <h1>Setup</h1>
    <p class="sub">Three steps to live sync. The Review panel on the right always shows the live configuration.</p>
    <div style="display:grid;grid-template-columns:minmax(0,1fr) 300px;gap:16px;align-items:start">
      <div>
        <ol class="steps">
          <li class="${credsOk ? 'done' : ''}">
            <strong>Connect your calendars</strong>
            <p class="note">Credentials live only as Worker secrets — never in code. ${data.credentials.google ? '✓ Google connected.' : '✗ Google secrets missing — see README §1.'} ${data.credentials.microsoft ? '✓ Outlook connected.' : '✗ Microsoft secrets missing — see README §2.'} ${data.credentials.icloud ? '✓ iCloud connected.' : '✗ iCloud secrets missing — see README §3.'}</p>
          </li>
          <li class="${data.hasRun ? 'done' : ''}">
            <strong>Preview a dry run</strong>
            <p class="note">A dry run plans the sync without writing anything. Run one and check the <a href="/preview">week preview</a> before going live.</p>
            <div class="actions">
              <form method="post" action="/sync"><input type="hidden" name="csrf" value="${esc(data.csrf)}"><input type="hidden" name="dry_run" value="1"><button class="secondary" type="submit">Run dry-run preview</button></form>
            </div>
          </li>
          <li class="${!data.dryRun ? 'done' : ''}">
            <strong>Go live</strong>
            <p class="note">${data.dryRun ? 'Dry-run mode is still on. When the preview looks right, set DRY_RUN to "false" in wrangler.toml and redeploy (or set a DRY_RUN secret to "false").' : 'Live sync is on — the Worker syncs every 10 minutes and writes real changes.'}</p>
          </li>
        </ol>
      </div>
      <div class="card sticky">
        <h2>Review — live configuration</h2>
        <table>
          <tr><td>Master</td><td>iCloud (${esc(data.icloudCalendarName)})</td></tr>
          <tr><td>Google</td><td>${esc(data.googleCalendarId)}</td></tr>
          <tr><td>Outlook</td><td>${esc(data.outlookCalendarId)}</td></tr>
          <tr><td>Mode</td><td>${data.dryRun ? 'Dry run' : 'Live'}</td></tr>
          <tr><td>Privacy</td><td>${esc(privacyLabel(data.privacyMode))}</td></tr>
          <tr><td>Mirrored events</td><td>${data.mappingsCount}</td></tr>
        </table>
        <h2 style="margin-top:14px">Subject preview — what mirrors show</h2>
        <table>${previewRows}</table>
        <p class="note">Sample event: “Team standup · Office, Room 3 · Weekly sync with Sarah”. Privacy applies to copies leaving iCloud; iCloud keeps full details. Change it with the PRIVACY_MODE var (full / busy / private).</p>
      </div>
    </div>`,
  );
}

/**
 * Public security page (Hetk-style): names exactly what JoySync stores,
 * and what it never stores. No login needed — it describes the system,
 * not your data.
 */
export function renderSecurity(): string {
  return page(
    'Security',
    `<header><div class="logo">Joy<span>Sync</span></div><nav><a href="/">Dashboard</a> · <a href="/login">Sign in</a></nav></header>
    <h1>What JoySync stores</h1>
    <p class="sub">JoySync runs as a Cloudflare Worker in your own Cloudflare account. It talks only to Apple (iCloud CalDAV), Google Calendar and Microsoft Graph — no other service, no analytics, no tracking.</p>

    <section class="card">
      <h2>Stored as Worker secrets (encrypted by Cloudflare, never in code, logs or this repo)</h2>
      <table>
        <tr><td>Google OAuth</td><td>client ID, client secret, refresh token</td></tr>
        <tr><td>Microsoft OAuth</td><td>client ID, client secret, refresh token</td></tr>
        <tr><td>iCloud</td><td>Apple ID email, app-specific password</td></tr>
        <tr><td>Dashboard login</td><td>username, PBKDF2 password hash (600,000 iterations, per-user salt), session secret</td></tr>
      </table>
      <p class="note">OAuth tokens are short-lived access tokens traded from the stored refresh tokens; the refresh tokens themselves are never logged. Your dashboard password is never stored — only its PBKDF2 hash — and can be changed by generating a new hash (see README §5).</p>
    </section>

    <section class="card">
      <h2>Stored in Cloudflare KV (sync state, in your account only)</h2>
      <table>
        <tr><td>Event mappings</td><td>iCalendar UID ↔ Google event ID, Outlook event ID, iCloud href, last-seen update timestamps</td></tr>
        <tr><td>Run stats</td><td>last run time and status, per-calendar counts, usage totals</td></tr>
        <tr><td>Recent activity</td><td>last run's actions as action type + event UID only</td></tr>
        <tr><td>Login rate limits</td><td>failed-attempt counts per IP (15-minute window)</td></tr>
      </table>
    </section>

    <section class="card">
      <h2>Never stored, anywhere</h2>
      <p>Event titles, descriptions, locations and attendees are <strong>never</strong> stored in KV, logs or the repo — the sync state holds IDs and timestamps only. Attendees are never copied as invitees; mirrored copies carry no attendees at all. Calendar content is read only to compare and copy it, and is shown only to you, signed in, on the dashboard and week preview.</p>
    </section>

    <section class="card">
      <h2>How the dashboard is protected</h2>
      <p>Password login (PBKDF2-HMAC-SHA256, 600,000 iterations). Sessions are HMAC-signed cookies: HttpOnly, Secure on HTTPS, SameSite=Lax, 7-day expiry. Failed logins are rate-limited (5 per IP per 15 minutes). Every state-changing action requires a per-session CSRF token. Every response carries strict security headers (Content-Security-Policy with no JavaScript at all, X-Frame-Options, HSTS).</p>
    </section>

    <section class="card">
      <h2>Disconnecting</h2>
      <p>Pausing the sync from the dashboard stops all syncing. Your copies stay in Google, Outlook and iCloud exactly as they are — nothing is deleted. Resuming re-adopts them by ID, so nothing is duplicated. Deleting the Worker or its KV namespace removes the sync state entirely; your calendar events themselves are never deleted by JoySync except as described in the README (§7: only mirrors of events deleted in iCloud).</p>
    </section>

    <section class="card">
      <h2>Honest limits</h2>
      <p>JoySync is a self-hosted Worker, not a SaaS product — it has no SOC 2 audit and no third-party security review. What it has instead: no third-party processors at all, minimal stored data (IDs and timestamps, no content), and everything under your control in your own Cloudflare account. Cloudflare's own platform compliance applies to the infrastructure. iCloud is polled every 10 minutes (Apple offers no calendar push or OAuth); Google and Outlook are polled on the same schedule — real-time webhooks are a possible future improvement, not yet implemented.</p>
    </section>

    <footer>JoySync · <a href="/">Back to dashboard</a></footer>`,
  );
}
