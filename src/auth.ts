/**
 * Dashboard authentication for JoySync.
 *
 * Security model (nothing sensitive ever lives in code or the repo):
 *  - The dashboard password is stored ONLY as a PBKDF2 hash in the
 *    DASHBOARD_PASSWORD_HASH Worker secret. Format produced by
 *    `scripts/make-password-hash.mjs`:
 *        pbkdf2$<iterations>$<salt base64url>$<hash base64url>
 *    (SHA-256, 600,000 iterations, 16-byte salt, 32-byte hash — OWASP's
 *    current recommendation for PBKDF2-HMAC-SHA256.)
 *  - Sessions are HMAC-SHA256-signed cookies (SESSION_SECRET), HttpOnly,
 *    SameSite=Lax, Secure on HTTPS, 7-day expiry. No server-side session
 *    store is needed; the signature is the proof.
 *  - State-changing POSTs require a per-session CSRF token (HMAC of the
 *    session id) as a form field, plus SameSite cookies.
 *  - Login attempts are rate-limited in KV: 5 failed attempts per IP in
 *    15 minutes → HTTP 429.
 *  - Security headers are applied to every response (see securityHeaders()).
 *
 * If DASHBOARD_PASSWORD_HASH / SESSION_SECRET are not configured, the
 * dashboard refuses to serve logins at all (fail closed) — see
 * `authConfigured()`.
 */

export const SESSION_COOKIE = 'joysync_session';
export const SESSION_MAX_AGE_SEC = 7 * 24 * 60 * 60;
export const LOGIN_RATE_LIMIT_MAX = 5;
export const LOGIN_RATE_LIMIT_WINDOW_MS = 15 * 60 * 1000;

export interface SessionData {
  v: 1;
  u: string;
  sid: string;
  exp: number;
}

// ---------------------------------------------------------------------------
// base64url helpers (work in Workers and in Node)
// ---------------------------------------------------------------------------

export function bytesToBase64url(bytes: Uint8Array): string {
  let binary = '';
  const chunk = 0x8000;
  for (let i = 0; i < bytes.length; i += chunk) {
    binary += String.fromCharCode(...bytes.subarray(i, i + chunk));
  }
  return btoa(binary).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
}

export function base64urlToBytes(value: string): Uint8Array {
  const padded = value.replace(/-/g, '+').replace(/_/g, '/');
  const binary = atob(padded + '='.repeat((4 - (padded.length % 4)) % 4));
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) bytes[i] = binary.charCodeAt(i);
  return bytes;
}

export function randomBytes(length: number): Uint8Array {
  const bytes = new Uint8Array(length);
  crypto.getRandomValues(bytes);
  return bytes;
}

export function randomToken(length = 24): string {
  return bytesToBase64url(randomBytes(length));
}

/** Constant-time comparison (avoids leaking secrets through timing). */
export function constantTimeEqual(a: Uint8Array, b: Uint8Array): boolean {
  if (a.length !== b.length) return false;
  let diff = 0;
  for (let i = 0; i < a.length; i++) diff |= (a[i] ?? 0) ^ (b[i] ?? 0);
  return diff === 0;
}

async function hmacSha256(secret: string, data: string): Promise<Uint8Array> {
  const key = await crypto.subtle.importKey(
    'raw',
    new TextEncoder().encode(secret),
    { name: 'HMAC', hash: 'SHA-256' },
    false,
    ['sign'],
  );
  const sig = await crypto.subtle.sign('HMAC', key, new TextEncoder().encode(data));
  return new Uint8Array(sig);
}

// ---------------------------------------------------------------------------
// Password hashing (PBKDF2-HMAC-SHA256)
// ---------------------------------------------------------------------------

export const PBKDF2_ITERATIONS = 600_000;

export async function hashPassword(password: string, iterations = PBKDF2_ITERATIONS): Promise<string> {
  const salt = randomBytes(16);
  const key = await crypto.subtle.importKey('raw', new TextEncoder().encode(password), 'PBKDF2', false, ['deriveBits']);
  const bits = await crypto.subtle.deriveBits(
    { name: 'PBKDF2', salt: salt as BufferSource, iterations, hash: 'SHA-256' },
    key,
    256,
  );
  return `pbkdf2$${iterations}$${bytesToBase64url(salt)}$${bytesToBase64url(new Uint8Array(bits))}`;
}

export async function verifyPassword(password: string, stored: string): Promise<boolean> {
  const parts = stored.split('$');
  if (parts.length !== 4 || parts[0] !== 'pbkdf2') return false;
  const iterations = parseInt(parts[1] ?? '', 10);
  if (!Number.isFinite(iterations) || iterations < 100_000) return false;
  const salt = base64urlToBytes(parts[2] ?? '');
  const expected = base64urlToBytes(parts[3] ?? '');
  if (salt.length === 0 || expected.length === 0) return false;
  const key = await crypto.subtle.importKey('raw', new TextEncoder().encode(password), 'PBKDF2', false, ['deriveBits']);
  const bits = await crypto.subtle.deriveBits(
    { name: 'PBKDF2', salt: salt as BufferSource, iterations, hash: 'SHA-256' },
    key,
    expected.length * 8,
  );
  return constantTimeEqual(new Uint8Array(bits), expected);
}

// ---------------------------------------------------------------------------
// Sessions (HMAC-signed cookies)
// ---------------------------------------------------------------------------

export function authConfigured(env: { DASHBOARD_USERNAME?: string; DASHBOARD_PASSWORD_HASH?: string; SESSION_SECRET?: string }): boolean {
  return Boolean(env.DASHBOARD_USERNAME && env.DASHBOARD_PASSWORD_HASH && env.SESSION_SECRET);
}

export async function createSession(
  sessionSecret: string,
  username: string,
): Promise<{ cookieValue: string; session: SessionData }> {
  const session: SessionData = {
    v: 1,
    u: username,
    sid: randomToken(16),
    exp: Math.floor(Date.now() / 1000) + SESSION_MAX_AGE_SEC,
  };
  const payload = bytesToBase64url(new TextEncoder().encode(JSON.stringify(session)));
  const sig = bytesToBase64url(await hmacSha256(sessionSecret, payload));
  return { cookieValue: `${payload}.${sig}`, session };
}

export async function verifySession(sessionSecret: string, cookieValue: string | null | undefined): Promise<SessionData | null> {
  if (!cookieValue) return null;
  const [payload, sig] = cookieValue.split('.');
  if (!payload || !sig) return null;
  const expected = await hmacSha256(sessionSecret, payload);
  if (!constantTimeEqual(base64urlToBytes(sig), expected)) return null;
  try {
    const session = JSON.parse(new TextDecoder().decode(base64urlToBytes(payload))) as SessionData;
    if (session.v !== 1 || typeof session.u !== 'string' || typeof session.sid !== 'string') return null;
    if (session.exp * 1000 < Date.now()) return null;
    return session;
  } catch {
    return null;
  }
}

/** Per-session CSRF token: HMAC(session secret, "csrf:" + session id). */
export async function csrfToken(sessionSecret: string, session: SessionData): Promise<string> {
  return bytesToBase64url(await hmacSha256(sessionSecret, `csrf:${session.sid}`));
}

export async function verifyCsrfToken(sessionSecret: string, session: SessionData, token: string | null): Promise<boolean> {
  if (!token) return false;
  const expected = await csrfToken(sessionSecret, session);
  return constantTimeEqual(new TextEncoder().encode(token), new TextEncoder().encode(expected));
}

export function sessionCookieHeader(cookieValue: string, secure: boolean): string {
  const parts = [
    `${SESSION_COOKIE}=${cookieValue}`,
    'HttpOnly',
    'Path=/',
    'SameSite=Lax',
    `Max-Age=${SESSION_MAX_AGE_SEC}`,
  ];
  if (secure) parts.push('Secure');
  return parts.join('; ');
}

export function clearSessionCookieHeader(secure: boolean): string {
  const parts = [`${SESSION_COOKIE}=`, 'HttpOnly', 'Path=/', 'SameSite=Lax', 'Max-Age=0'];
  if (secure) parts.push('Secure');
  return parts.join('; ');
}

export function getSessionCookie(request: Request): string | null {
  const header = request.headers.get('Cookie');
  if (!header) return null;
  for (const part of header.split(';')) {
    const [name, ...rest] = part.trim().split('=');
    if (name === SESSION_COOKIE) return rest.join('=');
  }
  return null;
}

// ---------------------------------------------------------------------------
// Login rate limiting (KV-backed)
// ---------------------------------------------------------------------------

function rateLimitKey(ip: string): string {
  return `ratelimit:login:${ip}`;
}

export async function checkLoginRateLimit(kv: KVNamespace, ip: string): Promise<{ allowed: boolean; retryAfterSec: number }> {
  const raw = await kv.get(rateLimitKey(ip), 'text');
  if (!raw) return { allowed: true, retryAfterSec: 0 };
  try {
    const { count, firstAt } = JSON.parse(raw) as { count: number; firstAt: number };
    if (Date.now() - firstAt > LOGIN_RATE_LIMIT_WINDOW_MS) return { allowed: true, retryAfterSec: 0 };
    if (count >= LOGIN_RATE_LIMIT_MAX) {
      return { allowed: false, retryAfterSec: Math.ceil((LOGIN_RATE_LIMIT_WINDOW_MS - (Date.now() - firstAt)) / 1000) };
    }
    return { allowed: true, retryAfterSec: 0 };
  } catch {
    return { allowed: true, retryAfterSec: 0 };
  }
}

export async function recordFailedLogin(kv: KVNamespace, ip: string): Promise<void> {
  const key = rateLimitKey(ip);
  const raw = await kv.get(key, 'text');
  let record = { count: 0, firstAt: Date.now() };
  if (raw) {
    try {
      const parsed = JSON.parse(raw) as { count: number; firstAt: number };
      record = Date.now() - parsed.firstAt > LOGIN_RATE_LIMIT_WINDOW_MS ? { count: 0, firstAt: Date.now() } : parsed;
    } catch {
      // fall through with a fresh record
    }
  }
  record.count += 1;
  await kv.put(key, JSON.stringify(record), { expirationTtl: Math.ceil(LOGIN_RATE_LIMIT_WINDOW_MS / 1000) });
}

export async function clearLoginRateLimit(kv: KVNamespace, ip: string): Promise<void> {
  await kv.delete(rateLimitKey(ip));
}

export function clientIp(request: Request): string {
  return request.headers.get('CF-Connecting-IP') ?? request.headers.get('X-Forwarded-For')?.split(',')[0]?.trim() ?? 'unknown';
}

// ---------------------------------------------------------------------------
// Security headers
// ---------------------------------------------------------------------------

export function securityHeaders(): Record<string, string> {
  return {
    // No JavaScript is used anywhere in the dashboard; styles are inline.
    'Content-Security-Policy':
      "default-src 'none'; style-src 'unsafe-inline'; img-src 'none'; font-src 'none'; " +
      "connect-src 'none'; script-src 'none'; base-uri 'none'; form-action 'self'; frame-ancestors 'none'",
    'X-Content-Type-Options': 'nosniff',
    'X-Frame-Options': 'DENY',
    'Referrer-Policy': 'no-referrer',
    'Permissions-Policy': 'camera=(), microphone=(), geolocation=(), payment=()',
    'Strict-Transport-Security': 'max-age=31536000; includeSubDomains',
  };
}

export function withSecurityHeaders(response: Response): Response {
  const headers = new Headers(response.headers);
  for (const [k, v] of Object.entries(securityHeaders())) headers.set(k, v);
  return new Response(response.body, { status: response.status, statusText: response.statusText, headers });
}
