/**
 * JoySync — Cloudflare Worker entrypoint.
 *
 *  - Cron trigger (every 10 minutes, see wrangler.toml) → full three-way sync.
 *  - GET  /            → password-protected dashboard (sync status, counts,
 *                        recent activity, connected calendars, manual sync).
 *  - GET  /login      → sign-in page. POST /login → verify password, set
 *                        the HttpOnly session cookie.
 *  - POST /logout     → clear the session cookie.
 *  - POST /sync       → manual sync (session + CSRF token, or a valid
 *                        MANUAL_SYNC_TOKEN for automation). Form field
 *                        dry_run=1 runs a dry-run preview instead.
 *  - GET  /preview    → read-only week preview (Hetk-style): what the next
 *                        sync will do for the next 7 days (New / Will change /
 *                        Removal), without writing anything.
 *  - GET  /setup      → 3-step onboarding wizard with a sticky live Review
 *                        panel and a live Subject preview.
 *  - GET  /security   → public security page: exactly what is stored.
 *  - POST /disconnect → pause the sync (copies stay; mappings kept so
 *                        resuming re-adopts them exactly). POST /resume undoes it.
 *  - GET  /api/status → JSON status (signed-in session required).
 *  - GET  /health     → {"ok": true}, unauthenticated, for uptime checks.
 *
 * Security: every response carries the headers from auth.securityHeaders().
 * Calendar credentials live only in Worker secrets — never in code or logs.
 */
import { loadState, parsePrivacyMode, previewSync, runSync, saveState } from './sync.js';
import {
  authConfigured,
  checkLoginRateLimit,
  clearLoginRateLimit,
  clearSessionCookieHeader,
  clientIp,
  createSession,
  csrfToken,
  getSessionCookie,
  recordFailedLogin,
  sessionCookieHeader,
  verifyCsrfToken,
  verifyPassword,
  verifySession,
  withSecurityHeaders,
  type SessionData,
} from './auth.js';
import { renderDashboard, renderLogin, renderPreview, renderSecurity, renderSetup } from './dashboard.js';
import type { Env, SyncState } from './types.js';

type AuthedEnv = Env & {
  DASHBOARD_USERNAME: string;
  DASHBOARD_PASSWORD_HASH: string;
  SESSION_SECRET: string;
};

function html(body: string, status = 200, extraHeaders: Record<string, string> = {}): Response {
  return withSecurityHeaders(
    new Response(body, {
      status,
      headers: { 'Content-Type': 'text/html; charset=utf-8', ...extraHeaders },
    }),
  );
}

function redirect(location: string, extraHeaders: Record<string, string> = {}): Response {
  return withSecurityHeaders(new Response(null, { status: 303, headers: { Location: location, ...extraHeaders } }));
}

function isHttps(request: Request): boolean {
  return new URL(request.url).protocol === 'https:';
}

async function requireSession(request: Request, env: Env): Promise<SessionData | null> {
  if (!authConfigured(env)) return null;
  return verifySession(env.SESSION_SECRET as string, getSessionCookie(request));
}

async function doSync(
  env: Env,
  log: (m: string) => void,
  opts: { dryRun?: boolean } = {},
): Promise<Response> {
  try {
    const { stats } = await runSync(env, log, opts);
    return withSecurityHeaders(
      Response.json({
        ok: true,
        dryRun: opts.dryRun ?? (env.DRY_RUN ?? 'true').toLowerCase() !== 'false',
        stats,
      }),
    );
  } catch (err) {
    const message = err instanceof Error ? err.message : String(err);
    log(`SYNC FAILED: ${message}`);
    const state = await loadState(env.SYNC_STATE).catch((): SyncState => ({ mappings: {} }));
    state.lastRunAt = new Date().toISOString();
    state.lastRunStatus = 'error';
    state.lastError = message;
    await env.SYNC_STATE.put('sync-state', JSON.stringify(state)).catch(() => undefined);
    return withSecurityHeaders(Response.json({ ok: false, error: message }, { status: 500 }));
  }
}

export default {
  async fetch(request: Request, env: Env): Promise<Response> {
    const url = new URL(request.url);
    const path = url.pathname;

    if (path === '/health') {
      return withSecurityHeaders(Response.json({ ok: true }));
    }

    if (path === '/security') {
      return html(renderSecurity());
    }

    if (!authConfigured(env)) {
      // Fail closed: without a configured password + session secret, the
      // dashboard does not serve anything except the health check.
      if (path === '/login' || path === '/') {
        return html(
          '<!doctype html><html><body style="font-family:system-ui;padding:2rem"><h1>JoySync is not configured</h1>' +
            '<p>The dashboard password has not been set up yet. Follow the README (§5) to set ' +
            'DASHBOARD_USERNAME, DASHBOARD_PASSWORD_HASH and SESSION_SECRET, then redeploy.</p></body></html>',
          503,
        );
      }
      return withSecurityHeaders(new Response('Not configured.', { status: 503 }));
    }

    const authed = env as AuthedEnv;

    // ---- Login ----
    if (path === '/login') {
      if (request.method === 'GET') {
        const existing = await requireSession(request, env);
        if (existing) return redirect('/');
        return html(renderLogin(undefined, url.searchParams.get('next') ?? undefined));
      }
      if (request.method === 'POST') {
        const ip = clientIp(request);
        const rate = await checkLoginRateLimit(env.SYNC_STATE, ip);
        if (!rate.allowed) {
          return html(
            renderLogin(`Too many failed sign-ins. Try again in ${Math.ceil(rate.retryAfterSec / 60)} minute(s).`),
            429,
          );
        }
        const form = await request.formData();
        const username = String(form.get('username') ?? '');
        const password = String(form.get('password') ?? '');
        const next = String(form.get('next') ?? '') || '/';
        const ok =
          username === authed.DASHBOARD_USERNAME && (await verifyPassword(password, authed.DASHBOARD_PASSWORD_HASH));
        if (!ok) {
          await recordFailedLogin(env.SYNC_STATE, ip);
          return html(renderLogin('Wrong username or password.', next === '/' ? undefined : next), 401);
        }
        await clearLoginRateLimit(env.SYNC_STATE, ip);
        const { cookieValue } = await createSession(authed.SESSION_SECRET, username);
        return redirect(next.startsWith('/') ? next : '/', {
          'Set-Cookie': sessionCookieHeader(cookieValue, isHttps(request)),
        });
      }
      return withSecurityHeaders(new Response('Method not allowed.', { status: 405 }));
    }

    // ---- Logout ----
    if (path === '/logout' && request.method === 'POST') {
      const session = await requireSession(request, env);
      if (session) {
        const form = await request.formData();
        if (!(await verifyCsrfToken(authed.SESSION_SECRET, session, String(form.get('csrf') ?? '')))) {
          return withSecurityHeaders(new Response('Invalid CSRF token.', { status: 403 }));
        }
      }
      return redirect('/login', { 'Set-Cookie': clearSessionCookieHeader(isHttps(request)) });
    }

    // ---- Disconnect / resume (pause the sync; copies stay untouched) ----
    if ((path === '/disconnect' || path === '/resume') && request.method === 'POST') {
      const session = await requireSession(request, env);
      if (!session) return redirect('/login?next=/');
      const form = await request.formData();
      if (!(await verifyCsrfToken(authed.SESSION_SECRET, session, String(form.get('csrf') ?? '')))) {
        return withSecurityHeaders(new Response('Invalid CSRF token.', { status: 403 }));
      }
      const state = await loadState(env.SYNC_STATE);
      state.paused = path === '/disconnect';
      await saveState(env.SYNC_STATE, state);
      return redirect('/');
    }

    // ---- Manual sync (session + CSRF, or automation token) ----
    if (path === '/sync' && request.method === 'POST') {
      const token = url.searchParams.get('token');
      const tokenOk = !!env.MANUAL_SYNC_TOKEN && token === env.MANUAL_SYNC_TOKEN;
      if (!tokenOk) {
        const session = await requireSession(request, env);
        if (!session) return redirect('/login?next=/');
        const form = await request.formData();
        if (!(await verifyCsrfToken(authed.SESSION_SECRET, session, String(form.get('csrf') ?? '')))) {
          return withSecurityHeaders(new Response('Invalid CSRF token.', { status: 403 }));
        }
        const wantsDryRun = form.get('dry_run') === '1';
        const result = await doSync(env, console.log, wantsDryRun ? { dryRun: true } : {});
        if (result.status === 200 && request.headers.get('Accept')?.includes('application/json')) return result;
        return redirect('/');
      }
      const result = await doSync(env, console.log);
      return result;
    }

    // ---- Authenticated pages ----
    const session = await requireSession(request, env);
    if (!session) {
      return redirect(`/login?next=${encodeURIComponent(path === '/' ? '/' : path)}`);
    }

    if (path === '/' || path === '/status') {
      const state = await loadState(env.SYNC_STATE);
      const csrf = await csrfToken(authed.SESSION_SECRET, session);
      return html(
        renderDashboard({
          username: session.u,
          csrf,
          dryRun: (env.DRY_RUN ?? 'true').toLowerCase() !== 'false',
          privacyMode: parsePrivacyMode(env.PRIVACY_MODE),
          icloudCalendarName: env.ICLOUD_CALENDAR_NAME,
          googleCalendarId: env.GOOGLE_CALENDAR_ID,
          outlookCalendarId: env.MS_CALENDAR_ID || 'primary',
          state,
        }),
      );
    }

    if (path === '/preview') {
      try {
        const preview = await previewSync(env, console.log);
        const csrf = await csrfToken(authed.SESSION_SECRET, session);
        return html(
          renderPreview({
            username: session.u,
            csrf,
            actions: preview.actions,
            icloudEvents: preview.icloudEvents,
            mappings: preview.mappings,
          }),
        );
      } catch (err) {
        const message = err instanceof Error ? err.message : String(err);
        return html(
          `<!doctype html><html><body style="font-family:system-ui;padding:2rem"><h1>Preview unavailable</h1>` +
            `<p>Could not read the calendars: ${message}</p><p><a href="/setup">Check the setup</a> · <a href="/">Back to dashboard</a></p></body></html>`,
          500,
        );
      }
    }

    if (path === '/setup') {
      const state = await loadState(env.SYNC_STATE);
      const csrf = await csrfToken(authed.SESSION_SECRET, session);
      return html(
        renderSetup({
          username: session.u,
          csrf,
          credentials: {
            google: Boolean(env.GOOGLE_CLIENT_ID && env.GOOGLE_CLIENT_SECRET && env.GOOGLE_REFRESH_TOKEN),
            microsoft: Boolean(env.MS_CLIENT_ID && env.MS_CLIENT_SECRET && env.MS_REFRESH_TOKEN),
            icloud: Boolean(env.ICLOUD_USERNAME && env.ICLOUD_APP_PASSWORD),
          },
          dryRun: (env.DRY_RUN ?? 'true').toLowerCase() !== 'false',
          hasRun: Boolean(state.lastRunAt),
          privacyMode: parsePrivacyMode(env.PRIVACY_MODE),
          icloudCalendarName: env.ICLOUD_CALENDAR_NAME,
          googleCalendarId: env.GOOGLE_CALENDAR_ID,
          outlookCalendarId: env.MS_CALENDAR_ID || 'primary',
          mappingsCount: Object.keys(state.mappings).length,
        }),
      );
    }

    if (path === '/api/status') {
      const state = await loadState(env.SYNC_STATE);
      return withSecurityHeaders(
        Response.json({
          ok: true,
          master: 'icloud',
          dryRun: (env.DRY_RUN ?? 'true').toLowerCase() !== 'false',
          lastRunAt: state.lastRunAt ?? null,
          lastRunStatus: state.lastRunStatus ?? null,
          lastStats: state.lastStats ?? null,
          lastError: state.lastError ?? null,
          mappings: Object.keys(state.mappings).length,
          recentActivity: state.recentActivity ?? null,
        }),
      );
    }

    return withSecurityHeaders(new Response('Not found.', { status: 404 }));
  },

  async scheduled(_event: ScheduledEvent, env: Env, ctx: ExecutionContext): Promise<void> {
    ctx.waitUntil(doSync(env, console.log));
  },
};
