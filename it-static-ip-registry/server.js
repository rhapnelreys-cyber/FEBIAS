'use strict';

const express = require('express');
const crypto = require('crypto');
const path = require('path');

const {
  APPS_SCRIPT_URL = '',
  API_KEY = '',
  APP_PASSWORD = '',
  SESSION_SECRET = '',
  PORT = 3000
} = process.env;

const app = express();
const publicDir = path.join(__dirname, 'public');
const SESSION_HOURS = 12;
const allowedActions = new Set(['getInitialData', 'saveAssignment', 'deleteAssignment', 'getSpreadsheetUrl']);
const missing = ['APPS_SCRIPT_URL', 'API_KEY', 'APP_PASSWORD'].filter(key => !process.env[key]);
// SESSION_SECRET is optional. Without it, login cookies are signed with a value derived from the password and API key.
const sessionSecret = SESSION_SECRET || crypto.createHash('sha256').update('febias-it:' + APP_PASSWORD + ':' + API_KEY).digest('hex');
const loginAttempts = new Map();

app.disable('x-powered-by');
app.set('trust proxy', 1);
app.use(express.json({ limit: '30kb' }));
app.use(express.urlencoded({ extended: false, limit: '10kb' }));
app.use((req, res, next) => {
  res.set({
    'X-Content-Type-Options': 'nosniff',
    'X-Frame-Options': 'DENY',
    'Referrer-Policy': 'same-origin',
    'Cache-Control': 'no-store'
  });
  next();
});

function safeEqual(a, b) {
  const left = crypto.createHash('sha256').update(String(a)).digest();
  const right = crypto.createHash('sha256').update(String(b)).digest();
  return crypto.timingSafeEqual(left, right);
}
function sign(value) {
  return value + '.' + crypto.createHmac('sha256', sessionSecret).update(value).digest('base64url');
}
function verify(token) {
  if (!token || typeof token !== 'string') return null;
  const index = token.lastIndexOf('.');
  if (index < 1) return null;
  const value = token.slice(0, index);
  const expected = Buffer.from(sign(value));
  const actual = Buffer.from(token);
  if (expected.length !== actual.length || !crypto.timingSafeEqual(expected, actual)) return null;
  return Number(value) > Date.now() ? value : null;
}
function cookieValue(req, name) {
  const header = req.headers.cookie || '';
  for (const part of header.split(';')) {
    const bits = part.trim().split('=');
    if (bits.shift() === name) return decodeURIComponent(bits.join('='));
  }
  return null;
}
function loggedIn(req) { return !!verify(cookieValue(req, 'febias_it_session')); }
function setSession(res) {
  const maxAge = SESSION_HOURS * 60 * 60 * 1000;
  res.cookie('febias_it_session', sign(String(Date.now() + maxAge)), {
    httpOnly: true, secure: true, sameSite: 'strict', path: '/', maxAge
  });
}
function tooManyAttempts(ip) {
  const entry = loginAttempts.get(ip);
  return !!entry && entry.until > Date.now() && entry.count >= 5;
}
function failAttempt(ip) {
  const now = Date.now();
  let entry = loginAttempts.get(ip);
  if (!entry || entry.until <= now) entry = { count: 0, until: now + 15 * 60 * 1000 };
  entry.count++;
  loginAttempts.set(ip, entry);
}
function backendConfigured() { return !!APPS_SCRIPT_URL && !!API_KEY; }

app.get('/healthz', (req, res) => res.json({
  ok: true,
  service: 'FEBIAS IT Static IP Assignment Registry',
  configured: missing.length === 0,
  backendConfigured: backendConfigured()
}));

app.get('/login', (req, res) => {
  if (missing.length) return res.sendFile(path.join(publicDir, 'setup.html'));
  if (loggedIn(req)) return res.redirect('/');
  res.sendFile(path.join(publicDir, 'login.html'));
});
app.post('/login', (req, res) => {
  const ip = req.ip;
  if (missing.length) return res.redirect('/login?error=config');
  if (tooManyAttempts(ip)) return res.redirect('/login?error=locked');
  if (!safeEqual(req.body.password || '', APP_PASSWORD)) {
    failAttempt(ip);
    return res.redirect('/login?error=wrong');
  }
  loginAttempts.delete(ip);
  setSession(res);
  res.redirect('/');
});
app.get('/logout', (req, res) => {
  res.clearCookie('febias_it_session', { path: '/', httpOnly: true, secure: true, sameSite: 'strict' });
  res.redirect('/login');
});

app.get('/', (req, res) => {
  if (missing.length) return res.sendFile(path.join(publicDir, 'setup.html'));
  if (!loggedIn(req)) return res.redirect('/login');
  return res.sendFile(path.join(publicDir, 'index.html'));
});

app.post('/api/:action', async (req, res) => {
  if (!loggedIn(req)) return res.status(401).json({ ok: false, error: 'Not signed in.' });
  if (!backendConfigured()) return res.status(503).json({ ok: false, error: 'Google Apps Script backend is not configured in Render yet.' });
  const fn = req.params.action;
  if (!allowedActions.has(fn)) return res.status(404).json({ ok: false, error: 'Unknown registry action.' });
  const args = Array.isArray(req.body && req.body.args) ? req.body.args : [];
  if (args.length > 3) return res.status(400).json({ ok: false, error: 'Too many action arguments.' });

  try {
    const response = await fetch(APPS_SCRIPT_URL, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ key: API_KEY, fn, args }),
      redirect: 'follow',
      signal: AbortSignal.timeout(60000)
    });
    const raw = await response.text();
    let payload;
    try { payload = JSON.parse(raw); }
    catch (error) {
      console.error('[apps-script] Non-JSON reply:', response.status, raw.slice(0, 250));
      return res.status(502).json({ ok: false, error: 'Google Apps Script returned an invalid response. Check the deployment URL and access setting.' });
    }
    if (!payload.ok) {
      const message = String(payload.error || 'Google Apps Script rejected the request.');
      const status = /unauthorized|api key/i.test(message) ? 502 : 400;
      return res.status(status).json({ ok: false, error: message });
    }
    return res.json({ ok: true, result: payload.result });
  } catch (error) {
    console.error('[apps-script] Request failed:', fn, error);
    const message = error && error.name === 'TimeoutError'
      ? 'Google Sheets did not respond within 60 seconds.'
      : 'Could not reach Google Apps Script. Check the API deployment URL.';
    return res.status(504).json({ ok: false, error: message });
  }
});

app.use((error, req, res, next) => {
  console.error('[server]', error);
  if (res.headersSent) return next(error);
  return res.status(500).json({ ok: false, error: 'Unexpected server error.' });
});

app.listen(PORT, () => {
  console.log('FEBIAS IT Registry listening on port ' + PORT);
  if (missing.length) console.warn('[config] Missing environment variables: ' + missing.join(', '));
});
