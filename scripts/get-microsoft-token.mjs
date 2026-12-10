#!/usr/bin/env node
/**
 * Get a Microsoft OAuth refresh token for JoySync (run once, on your computer).
 *
 * Prerequisites (README §2):
 *  - An Azure app registration (personal Microsoft accounts enabled) with
 *    the delegated Calendars.ReadWrite permission.
 *  - A client secret for that app.
 *  - http://localhost:8080 added as a redirect URI (Mobile and desktop
 *    applications platform) on that app.
 *
 * Usage:
 *   MS_CLIENT_ID=... MS_CLIENT_SECRET=... npm run tokens:microsoft
 *
 * The script starts a tiny server on localhost:8080, prints a Microsoft
 * sign-in link, and — after you sign in and approve — exchanges the code
 * for tokens and prints the REFRESH TOKEN. Put it in the Worker secret:
 *   wrangler secret put MS_REFRESH_TOKEN
 * Nothing is written to disk.
 */
import { createServer } from 'node:http';

const clientId = process.env.MS_CLIENT_ID;
const clientSecret = process.env.MS_CLIENT_SECRET;
if (!clientId || !clientSecret) {
  console.error('Set MS_CLIENT_ID and MS_CLIENT_SECRET first. See README §2.');
  process.exit(1);
}
const redirectUri = 'http://localhost:8080';
const scope = 'https://graph.microsoft.com/Calendars.ReadWrite offline_access';

const authUrl =
  'https://login.microsoftonline.com/common/oauth2/v2.0/authorize?' +
  new URLSearchParams({
    client_id: clientId,
    response_type: 'code',
    redirect_uri: redirectUri,
    scope,
    response_mode: 'query',
  });

console.log('1. Open this link in your browser and sign in with your Microsoft account:\n');
console.log(`   ${authUrl}\n`);
console.log('2. Microsoft will redirect to http://localhost:8080 — keep this script running.\n');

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
    const tokenRes = await fetch('https://login.microsoftonline.com/common/oauth2/v2.0/token', {
      method: 'POST',
      headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
      body: new URLSearchParams({
        client_id: clientId,
        client_secret: clientSecret,
        code,
        redirect_uri: redirectUri,
        grant_type: 'authorization_code',
        scope,
      }),
    });
    const data = await tokenRes.json();
    if (!tokenRes.ok || !data.refresh_token) {
      throw new Error(JSON.stringify(data));
    }
    res.writeHead(200, { 'Content-Type': 'text/plain' });
    res.end('Done — your refresh token is printed in the terminal. You can close this tab.');
    console.log('\nYour MS_REFRESH_TOKEN (put it in the Worker secret, do not store it in a file):\n');
    console.log(data.refresh_token);
    console.log('\nSet it with:\n  wrangler secret put MS_REFRESH_TOKEN');
  } catch (err) {
    res.writeHead(500, { 'Content-Type': 'text/plain' });
    res.end(`Token exchange failed: ${err.message}. You can close this tab.`);
    console.error(`Token exchange failed: ${err.message}`);
  } finally {
    server.close();
  }
});
server.listen(8080, '127.0.0.1');
