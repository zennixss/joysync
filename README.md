# JoySync

Three-way calendar sync between **Apple iCloud Calendar** (the master), **Google Calendar** and **Outlook Calendar**, running as a Cloudflare Worker with a password-protected dashboard.

iCloud is the source of truth. Everything else mirrors it.

- **Dashboard:** status at a glance, a Synchronizations table (one row per one-way flow), per-calendar counts, recent activity, usage counters, a read-only **week preview** of the next 7 days, and manual sync / dry-run buttons — at `https://<your-worker>.workers.dev` (or your custom domain).
- **Login:** username + password. The password is stored only as a PBKDF2 hash; sessions are HMAC-signed HttpOnly cookies; logins are rate-limited; every state-changing action needs a CSRF token. See [§5](#5-dashboard-login) and the in-app Security page (`/security` on your Worker).
- **Syncs every 10 minutes** via a cron trigger, plus manual runs from the dashboard.

## How it works (the model)

JoySync is a **clone/copy sync, not a true merge**. Each event has one original (the copy that lives in iCloud) and up to two copies (Google, Outlook). The sync never merges two different versions of an event — the original wins.

- **"Master" is a product rule, not a provider capability.** iCloud wins conflicts, copies are read-only, and the sync never re-copies its own copies — the UID mapping is the proof an event is already a copy.
- **One-way syncs are the primitive.** iCloud→Google, iCloud→Outlook, Google→iCloud and Outlook→iCloud are four independent one-way flows, composed into the three-way hub. The dashboard's Synchronizations table shows each one separately, with its status and last detected change.
- **iCloud always wins conflicts.** If an event changed in iCloud and in a mirror, the iCloud version overwrites the mirrors.
- **Deletions:** if an event is deleted in iCloud, its Google and Outlook copies are deleted. If a copy is deleted in Google or Outlook only, it is **re-created from iCloud** on the next run — the master is never deleted by sync.
- **New events:** an event created in Google or Outlook is copied **into iCloud** first (so iCloud ends up holding everything), then mirrored to the third calendar from iCloud. An event created in iCloud is mirrored out to Google and Outlook.
- **Attendees are never copied as invitees.** Mirrored copies carry no attendees at all — attendees are omitted entirely, not even put in the description — so nobody gets a duplicate invitation.
- **Privacy:** copies *leaving* iCloud are transformed by `PRIVACY_MODE` (default `busy` — the copy's title becomes "Busy" and description/location are stripped; `private` shows "Private"; `full` copies everything). Times, recurrence and all-day status are always kept, so the copy still blocks the time. iCloud, the master, always keeps full details. The dashboard shows a live preview of what mirrors will show.
- **Dedup key:** the iCalendar UID. Mappings (UID ↔ Google event ID, Outlook event ID, iCloud href, last-seen update timestamps) live in Cloudflare KV.
- **Recurring events** are synced as single VEVENTs with the RRULE carried through (daily/weekly/monthly/yearly, UNTIL/COUNT). Single-instance exceptions (RECURRENCE-ID) are **not** synced. Alarms, EXDATE/RDATE are dropped.
- **Timezones** are preserved by TZID name (or UTC); all-day events stay all-day.

### Polling, not push

- **iCloud is reached via CalDAV + app-specific password** (Apple offers no calendar OAuth). It is polled every 10 minutes; there is no push.
- **Google and Outlook are also polled every 10 minutes** by this Worker. Both support real-time webhooks (Google watch channels, Microsoft Graph subscriptions), but those are not implemented yet — they would need public subscription endpoints and renewal handling. Polling every 10 minutes is the honest current behaviour; a change made in Google/Outlook can take up to 10 minutes to appear in iCloud, and vice versa.

## 1. Google setup

1. Go to [Google Cloud Console](https://console.cloud.google.com/) → create a project (any name, e.g. `joysync`).
2. **APIs & Services → Library** → search **Google Calendar API** → Enable.
3. **APIs & Services → Credentials → Create Credentials → OAuth client ID** → application type **Desktop app** → Create. Note the **client ID** and **client secret**.
4. On that OAuth client, under **Authorized redirect URIs**, add `http://localhost:8080`.
5. Get a refresh token (run once, on your computer):
   ```bash
   npm install
   GOOGLE_CLIENT_ID=... GOOGLE_CLIENT_SECRET=... npm run tokens:google
   ```
   Open the printed link, sign in with your Google account, approve. The script prints your `GOOGLE_REFRESH_TOKEN`. (Minimum scope used: `https://www.googleapis.com/auth/calendar`.)
6. Keep the three values for §4 — they become Worker secrets, never committed.

## 2. Microsoft (Outlook) setup

1. Go to [Azure Portal → App registrations](https://portal.azure.com/#blade/Microsoft_AAD_RegisteredApps/ApplicationsListBlade) → **New registration**. Name it e.g. `JoySync`. Under **Supported account types** choose **Personal Microsoft accounts only**. Redirect URI: leave blank for now → Register.
2. Note the **Application (client) ID**.
3. **Certificates & secrets → New client secret** → add one, copy the **Value** (it is shown once).
4. **API permissions → Add a permission → Microsoft Graph → Delegated permissions** → add **Calendars.ReadWrite** (and `offline_access`, which is included by default). Minimum scopes used: `https://graph.microsoft.com/Calendars.ReadWrite offline_access`.
5. **Authentication → Add a platform → Mobile and desktop applications** → add `http://localhost:8080` as a redirect URI.
6. Get a refresh token (run once, on your computer):
   ```bash
   MS_CLIENT_ID=... MS_CLIENT_SECRET=... npm run tokens:microsoft
   ```
   Open the printed link, sign in with your Microsoft account, approve. The script prints your `MS_REFRESH_TOKEN`.
7. Keep the three values for §4.

## 3. Apple (iCloud) setup

1. Your Apple ID must have **two-factor authentication** on.
2. Go to [account.apple.com](https://account.apple.com) → **Sign-In and Security → App-Specific Passwords** → **Generate an app-specific password** (name it e.g. `JoySync`). Copy the generated password — it is shown once.
3. Note the **email address of your Apple ID** (this is `ICLOUD_USERNAME`) and the **display name of the calendar** to sync in Apple Calendar (default `Calendar`; set `ICLOUD_CALENDAR_NAME` in `wrangler.toml` if yours differs).
4. Apple offers no calendar OAuth — CalDAV + app-specific password is the only way, and it is why iCloud is polled rather than pushed.

## 4. GitHub + Cloudflare

1. Create a GitHub repo (e.g. `joysync`, private is fine) and push this code:
   ```bash
   git init && git add . && git commit -m "JoySync"
   git remote add origin git@github.com:<you>/joysync.git
   git push -u origin main
   ```
   Never commit secrets — `.gitignore` excludes `.env`, `*.pem`, `wrangler` state and `node_modules`.
2. In Cloudflare: **Workers & Pages → Create → Worker → Import a repository** (or "Connect to Git") → pick the repo. Framework: none. The `wrangler.toml` in the repo already sets the cron trigger (every 10 minutes).
3. Create the KV namespace (the sync state lives here):
   ```bash
   npx wrangler kv namespace create SYNC_STATE
   ```
   Put the printed id into `wrangler.toml` (replace `REPLACE_WITH_YOUR_KV_NAMESPACE_ID`) and redeploy.
4. Set the secrets (nothing secret goes in `wrangler.toml`):
   ```bash
   wrangler secret put GOOGLE_CLIENT_ID
   wrangler secret put GOOGLE_CLIENT_SECRET
   wrangler secret put GOOGLE_REFRESH_TOKEN
   wrangler secret put MS_CLIENT_ID
   wrangler secret put MS_CLIENT_SECRET
   wrangler secret put MS_REFRESH_TOKEN
   wrangler secret put ICLOUD_USERNAME
   wrangler secret put ICLOUD_APP_PASSWORD
   ```
   Plus the dashboard secrets from §5.
5. Deploy: `npx wrangler deploy` (or push to Git — Cloudflare redeploys on push if connected).
6. Open the Worker URL → you should see the setup wizard (or a "not configured" page until §5 is done).

## 5. Dashboard login

The dashboard is protected by a username + password. The password is **never stored** — only a PBKDF2 hash (SHA-256, 600,000 iterations, random 16-byte salt).

1. Generate the hash (run on your computer; typing is hidden):
   ```bash
   npm run password
   ```
   Use at least 12 characters. The script prints a `pbkdf2$600000$…` string.
2. Set the three secrets:
   ```bash
   wrangler secret put DASHBOARD_USERNAME      # e.g. joy
   wrangler secret put DASHBOARD_PASSWORD_HASH # paste the pbkdf2$… string
   wrangler secret put SESSION_SECRET          # any long random string, e.g. from: openssl rand -hex 32
   ```
3. Redeploy (or wait for the next Git push). Until all three are set, the Worker refuses to serve the dashboard at all (fail closed) — only `/health` and the public `/security` page respond.
4. Sign in at the Worker URL. Sessions last 7 days (HMAC-signed HttpOnly, Secure, SameSite=Lax cookies). Five failed logins from one IP lock sign-in for 15 minutes. To change the password, generate a new hash and update the secret.
5. Optional: `wrangler secret put MANUAL_SYNC_TOKEN` — if set, `POST /sync?token=<value>` triggers a sync without a session (for automation). Keep it long and random.

## 6. Going live

`DRY_RUN` defaults to `"true"` — the Worker plans every sync and logs it, but writes nothing. Recommended path (also the in-app Setup wizard at `/setup`):

1. Deploy with `DRY_RUN = "true"`.
2. Open the dashboard → **Dry-run preview** (or the **Week preview** at `/preview` — the next 7 days from iCloud, with New / Will-change / Removal states; dashed = new, struck-through = will be removed). Check the planned actions look right.
3. When happy, set `DRY_RUN` to `"false"` in `wrangler.toml` and redeploy (or `wrangler secret put DRY_RUN` with value `false` — secrets override vars), then run one manual sync and watch the dashboard.
4. Privacy: `PRIVACY_MODE` defaults to `"busy"`. Set it to `"full"` in `wrangler.toml` if you want mirrored copies to show titles, descriptions and locations. The Setup page shows a live Subject preview for each mode.

## 7. Disconnecting (pausing)

**Pause sync** on the dashboard (or `POST /disconnect`) stops all syncing — cron and manual. This is explicit and safe:

- Your copies **stay** in Google, Outlook and iCloud exactly as they are. Nothing is deleted.
- The sync **remembers every event by ID** (mappings are kept), so **Resume sync** picks up where it left off — nothing is duplicated or deleted.
- Deleting the Worker or its KV namespace removes the sync state entirely. Note: if you delete the state and start over, Outlook copies cannot be re-adopted automatically (Microsoft Graph generates its own `iCalUId` on create and does not let us set it), so old Outlook copies could be duplicated as new events in iCloud. Prefer Pause/Resume over deleting state.

## 8. What JoySync stores

Full details on the in-app Security page (`/security`, public). In short:

- **Worker secrets (encrypted by Cloudflare):** OAuth client IDs/secrets and refresh tokens, iCloud app-specific password, dashboard username + PBKDF2 password hash + session secret.
- **KV sync state (your account only):** UID ↔ event-ID mappings, last-seen update timestamps, run counts, last-run stats, recent activity as **action type + event UID only**.
- **Never stored:** event titles, descriptions, locations, attendees — the sync state holds IDs and timestamps only. Attendees are never copied at all. No third-party services, analytics or tracking; the Worker talks only to Apple, Google and Microsoft.

## 9. Troubleshooting

| Symptom | Likely cause / fix |
|---|---|
| Dashboard says "not configured" | `DASHBOARD_USERNAME`, `DASHBOARD_PASSWORD_HASH` or `SESSION_SECRET` missing — see §5. |
| "Wrong username or password" / locked out | Wait 15 minutes (rate limit), then retry. To reset, generate a new hash (`npm run password`) and update the secret. |
| iCloud: 401 / "unauthorized" | App-specific password wrong or revoked — generate a new one at account.apple.com (§3). The Apple ID must have 2FA on. |
| Google: `invalid_grant` | Refresh token expired/revoked — re-run `npm run tokens:google` and update the secret. |
| Microsoft: `invalid_grant` / `AADSTS70000` | Refresh token expired or the client secret expired — re-run `npm run tokens:microsoft`; check the secret hasn't expired in Azure. |
| Events appear in Google but not Outlook (or vice versa) | Check the dashboard's Synchronizations table — one direction may be erroring. Outlook copies are matched by the stored mapping because Graph generates its own `iCalUId`; a first sync after deleting state can duplicate Outlook copies (see §7). |
| Duplicates after a sync | Usually a UID mismatch: an event copied before a mapping existed, or state deleted and recreated. Delete the duplicate copy in the mirror calendar — the master copy is untouched — and let the next run re-adopt it by UID. |
| Times off by an hour | Timezone: JoySync preserves TZID names and UTC. If a calendar shows the wrong zone, check the event's timezone in the source calendar; VTIMEZONE definitions are not synced, only the TZID name. |
| A deleted mirror copy keeps coming back | By design: mirror deletions never propagate — the copy is re-created from iCloud. Delete the event in iCloud to delete it everywhere. |
| Recurring event changed for one occurrence only | Single-instance exceptions (RECURRENCE-ID) are not synced — only the series rule. Edit the whole series, or the exception stays local. |
| Sync runs but nothing changes | Check `DRY_RUN` — it defaults to `"true"`. The dashboard Mode card shows Dry run vs Live. |

## 10. Development

```bash
npm install
npm run typecheck   # tsc --noEmit
npm test            # build + node test/run-tests.mjs (85 tests, no network/credentials)
npx wrangler deploy --dry-run   # validate the bundle without deploying
npx wrangler dev    # local dev (dashboard login needs the secrets set in .dev.vars)
```

Tests cover the ICS parser (round-trips, all-day, recurrence exceptions), Google/Outlook mapping (including recurrence conversion both ways), the three-way planner (all conflict/deletion cases), privacy modes, storage-safe activity lines, and dashboard auth (PBKDF2, sessions, CSRF, rate limiting).

### Project layout

```
wrangler.toml          Worker config: cron every 10 min, KV binding, vars
src/index.ts           entrypoint: cron + dashboard routes + auth guard
src/auth.ts            PBKDF2 passwords, signed sessions, CSRF, rate limits, headers
src/dashboard.ts       dashboard / week preview / setup wizard / security page HTML
src/sync.ts            three-way hub-and-spoke planner + runner + privacy
src/icloud.ts          CalDAV client (PROPFIND discovery, REPORT, PUT/DELETE)
src/ics.ts             minimal ICS parser/generator (no dependencies)
src/google.ts          Google Calendar API v3 (OAuth2 refresh flow)
src/outlook.ts         Microsoft Graph client (OAuth2 refresh flow)
scripts/               make-password-hash, get-google-token, get-microsoft-token
test/                  fixtures + run-tests.mjs
```

## Limitations (honest list)

- **Polling, not real-time.** All three calendars are polled every 10 minutes. Google/Outlook webhooks are not implemented.
- **iCloud:** CalDAV only, app-specific password, no push. Apple's rate limits apply; very large calendars (thousands of events in the window) make each run slower.
- **Recurrence exceptions** (one changed occurrence) are not synced; alarms, EXDATE/RDATE are dropped; no VTIMEZONE definitions are synced (TZIDs by name only).
- **Outlook matching:** Graph generates its own `iCalUId` on create, so Outlook copies are matched back via the stored mapping. If the mapping is lost, Outlook copies cannot be re-adopted by UID.
- **No conflict UI:** conflicts resolve by rule (iCloud wins; later mirror wins if only mirrors changed). There is no manual conflict picker.
- **Single user, single calendar per provider.** One iCloud calendar, one Google calendar, one Outlook calendar.
- **No SOC 2 audit** — it is a self-hosted Worker in your own account, with no third-party processors. See `/security`.
