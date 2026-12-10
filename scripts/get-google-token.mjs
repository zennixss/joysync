#!/usr/bin/env node
/**
 * Get a Google OAuth refresh token for JoySync (run once, on your computer).
 *
 * Prerequisites (README §1):
 *  - A Google Cloud project with the Calendar API enabled.
 *  - An OAuth client (Desktop app) — its client ID and secret.
 *  - http://localhost:8080 added as an authorised redirect URI on that client.
 *
 * Usage:
 *   GOOGLE_CLIENT_ID=... GOOGLE_CLIENT_SECRET=... npm run tokens:google
 *
 * The script starts a tiny server on localhost:8080, prints a Google
 * sign-in link, and — after you sign in and approve — exchanges the code
 * for tokens and prints the REFRESH TOKEN. Put it in the Worker secret:
 *   wrangler secret put GOOGLE_REFRESH_TOKEN
 * The client ID/secret also become Worker secrets; the refresh token is
 * what the Worker uses day to day (it trades it for short-lived access
 * tokens automatically). Nothing is written to disk.
 */
import { createServer } from 'node:http';

const clientId = process.env.GOOGLE_CLIENT_ID;
const clientSecret = process.env.GOOGLE_CLIENT_SECRET;
if (!clientId || !clientSecret) {
  console.error('Set GOOGLE_CLIENT_ID and GOOGLE_CLIENT_SECRET first. See README §1.');
  process.exit(1);
}
const redirectUri = 'http://localhost:8080';
const scope = 'https://www.googleapis.com/auth/calendar';

const authUrl =
  'https://accounts.google.com/o/oauth2/v2/auth?' +
  new URLSearchParams({
    client_id: clientId,
    redirect_uri: redirectUri,
    response_type: 'code',
    scope,
    access_type: 'offline',
    prompt: 'consent',
  });

console.log('1. Open this link in your browser and sign in with your Google account:\n');
console.log(`   ${authUrl}\n`);
console.log('2. Google will redirect to http://localhost:8080 — keep this script running.\n');

const server = createServer(async (req, res) => {
  const url = new URL(req.url, redirectUri);
  const code = url.searchParams.get('code');
  const error = url.searchParams.get('error');
  if (error || !code) {
    res.writeHead(400, { 'Content-Type': 'text/plain' });
    res.end(`Authorisation failed: ${error ?? 'no code returned'}. You can close this tab.`);
    console.error(`Authorisation failed: ${error ?? 'no code returned'}`);
    server.close();
    process.exit(1);
  }
  try {
    const tokenRes = await fetch('https://oauth2.googleapis.com/token', {
      method: 'POST',
      headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
      body: new URLSearchParams({
        code,
        client_id: clientId,
        client_secret: clientSecret,
        redirect_uri: redirectUri,
        grant_type: 'authorization_code',
      }),
    });
    const data = await tokenRes.json();
    if (!tokenRes.ok || !data.refresh_token) {
      throw new Error(JSON.stringify(data));
    }
    res.writeHead(200, { 'Content-Type': 'text/plain' });
    res.end('Done — your refresh token is printed in the terminal. You can close this tab.');
    console.log('\nYour GOOGLE_REFRESH_TOKEN (put it in the Worker secret, do not store it in a file):\n');
    console.log(data.refresh_token);
    console.log('\nSet it with:\n  wrangler secret put GOOGLE_REFRESH_TOKEN');
  } catch (err) {
    res.writeHead(500, { 'Content-Type': 'text/plain' });
    res.end(`Token exchange failed: ${err.message}. You can close this tab.`);
    console.error(`Token exchange failed: ${err.message}`);
  } finally {
    server.close();
  }
});
server.listen(8080, '127.0.0.1');
