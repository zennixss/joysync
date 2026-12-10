#!/usr/bin/env node
/**
 * Generate the DASHBOARD_PASSWORD_HASH secret for JoySync.
 *
 * The dashboard never stores your password — only this PBKDF2 hash
 * (SHA-256, 600,000 iterations, random 16-byte salt). Run it, paste the
 * output into `wrangler secret put DASHBOARD_PASSWORD_HASH`, and delete
 * any copy of the output afterwards. Your password itself is never saved.
 *
 * Usage:  npm run password
 *         (prompts for the password; typing is hidden)
 */
import { pbkdf2Sync, randomBytes } from 'node:crypto';
import { createInterface } from 'node:readline';

function readHidden(prompt) {
  return new Promise((resolve) => {
    const rl = createInterface({ input: process.stdin, output: process.stdout });
    process.stdout.write(prompt);
    // Hide typed characters (works on macOS/Linux terminals).
    if (process.stdin.isTTY) process.stdin.setRawMode(true);
    let value = '';
    const onData = (chunk) => {
      const s = chunk.toString('utf8');
      for (const ch of s) {
        if (ch === '\n' || ch === '\r') {
          process.stdin.removeListener('data', onData);
          if (process.stdin.isTTY) process.stdin.setRawMode(false);
          process.stdout.write('\n');
          rl.close();
          resolve(value);
          return;
        }
        if (ch === '\u007f' || ch === '\b') value = value.slice(0, -1);
        else value += ch;
      }
    };
    process.stdin.on('data', onData);
  });
}

const password = await readHidden('Dashboard password (min 12 characters): ');
if (password.length < 12) {
  console.error('\nPassword must be at least 12 characters. Try again.');
  process.exit(1);
}
const confirm = await readHidden('Type it again to confirm: ');
if (confirm !== password) {
  console.error('\nPasswords do not match. Try again.');
  process.exit(1);
}

const salt = randomBytes(16);
const hash = pbkdf2Sync(password, salt, 600_000, 32, 'sha256');
const stored = `pbkdf2$600000$${salt.toString('base64url')}$${hash.toString('base64url')}`;

console.log('\nYour DASHBOARD_PASSWORD_HASH (paste it into the secret — do not store it in a file):\n');
console.log(stored);
console.log('\nSet it with:\n  wrangler secret put DASHBOARD_PASSWORD_HASH');
console.log('Also set a username and a random session secret:');
console.log('  wrangler secret put DASHBOARD_USERNAME');
console.log('  wrangler secret put SESSION_SECRET   # any long random string, e.g. from: openssl rand -hex 32');
