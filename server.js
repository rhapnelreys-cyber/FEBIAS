'use strict';
/**
 * FEBIAS Asset Purchase Recorder — Render web service.
 *
 * Serves the web app behind a password login and forwards API calls to the
 * Google Apps Script backend (which reads/writes the Google Sheet).
 *
 * Environment variables (set in Render):
 *   APPS_SCRIPT_URL  Apps Script web app URL ending in /exec (API deployment)
 *   API_KEY          Key shown in the sheet: Purchase App → Show API key for Render
 *   APP_PASSWORD     Password staff use to log in to this site
 *   SESSION_SECRET   Random string used to sign login cookies (Render can generate it)
 */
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

const SESSION_HOURS = 12;
const ALLOWED_FNS = new Set(['getInitData', 'submitRecord', 'updateRecord', 'deleteRecord', 'closeYear']);
const secret = SESSION_SECRET || crypto.createHash('sha256').update('febias:' + APP_PASSWORD + ':' + API_KEY).digest('hex');

const missing = ['APPS_SCRIPT_URL', 'API_KEY', 'APP_PASSWORD'].filter(k => !process.env[k]);
if (missing.length) console.warn('[config] Missing environment variables: ' + missing.join(', '));

const app = express();
app.set('trust proxy', 1);
app.disable('x-powered-by');
app.use(express.json({ limit: '200kb' }));
app.use(express.urlencoded({ extended: false, limit: '10kb' }));
app.use((req, res, next) => {
  res.set({
    'X-Content-Type-Options': 'nosniff',
    'X-Frame-Options': 'DENY',
    'Referrer-Policy': 'same-origin'
  });
  next();
});

/* ───────────── sessions (signed cookie, no extra dependencies) ───────────── */

function sign(value) {
  return value + '.' + crypto.createHmac('sha256', secret).update(value).digest('base64url');
}
function verify(token) {
  if (!token || typeof token !== 'string') return null;
  const i = token.lastIndexOf('.');
  if (i < 1) return null;
  const value = token.slice(0, i);
  const expected = Buffer.from(sign(value));
  const given = Buffer.from(token);
  if (expected.length !== given.length || !crypto.timingSafeEqual(expected, given)) return null;
  return value;
}
function getCookie(req, name) {
  const header = req.headers.cookie || '';
  for (const part of header.split(';')) {
    const [k, ...v] = part.trim().split('=');
    if (k === name) return decodeURIComponent(v.join('='));
  }
  return null;
}
function isLoggedIn(req) {
  const value = verify(getCookie(req, 'far_session'));
  return !!value && Number(value) > Date.now();
}
function setSession(res) {
  const expires = Date.now() + SESSION_HOURS * 3600 * 1000;
  res.cookie('far_session', sign(String(expires)), {
    httpOnly: true, secure: true, sameSite: 'lax', maxAge: SESSION_HOURS * 3600 * 1000, path: '/'
  });
}
function safeEqual(a, b) {
  const ha = crypto.createHash('sha256').update(String(a)).digest();
  const hb = crypto.createHash('sha256').update(String(b)).digest();
  return crypto.timingSafeEqual(ha, hb);
}

/* ───────────── brute-force protection for the login form ───────────── */

const attempts = new Map(); // ip -> { count, until }
function tooManyAttempts(ip) {
  const a = attempts.get(ip);
  return a && a.until > Date.now() && a.count >= 5;
}
function recordFailure(ip) {
  const a = attempts.get(ip);
  if (!a || a.until < Date.now()) attempts.set(ip, { count: 1, until: Date.now() + 15 * 60 * 1000 });
  else a.count++;
}

/* ───────────── routes ───────────── */

app.get('/healthz', (req, res) => res.json({ ok: true, configured: missing.length === 0 }));

app.get('/login', (req, res) => {
  if (isLoggedIn(req)) return res.redirect('/');
  res.sendFile(path.join(__dirname, 'public', 'login.html'));
});

app.post('/login', (req, res) => {
  const ip = req.ip;
  if (tooManyAttempts(ip)) return res.redirect('/login?error=locked');
  if (!APP_PASSWORD) return res.redirect('/login?error=config');
  if (!safeEqual(req.body.password || '', APP_PASSWORD)) {
    recordFailure(ip);
    return res.redirect('/login?error=wrong');
  }
  attempts.delete(ip);
  setSession(res);
  res.redirect('/');
});

app.get('/logout', (req, res) => {
  res.clearCookie('far_session', { path: '/' });
  res.redirect('/login');
});

// Everything below requires a login
app.use((req, res, next) => {
  if (isLoggedIn(req)) return next();
  if (req.path.startsWith('/api/')) return res.status(401).json({ ok: false, error: 'Not logged in.' });
  return res.redirect('/login');
});

app.post('/api/:fn', async (req, res) => {
  const fn = req.params.fn;
  if (!ALLOWED_FNS.has(fn)) return res.status(404).json({ ok: false, error: 'Unknown action.' });
  if (!APPS_SCRIPT_URL || !API_KEY) {
    return res.status(500).json({ ok: false, error: 'Server is not configured yet (APPS_SCRIPT_URL / API_KEY).' });
  }
  const args = Array.isArray(req.body && req.body.args) ? req.body.args : [];
  try {
    const controller = new AbortController();
    const timer = setTimeout(() => controller.abort(), 60000);
    // Apps Script answers POST with a redirect; fetch follows it with GET, which returns the JSON result.
    const r = await fetch(APPS_SCRIPT_URL, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ key: API_KEY, fn, args }),
      redirect: 'follow',
      signal: controller.signal
    });
    clearTimeout(timer);
    const text = await r.text();
    let data;
    try { data = JSON.parse(text); } catch (e) {
      console.error('[api] Non-JSON reply from Apps Script', r.status, text.slice(0, 300));
      return res.status(502).json({ ok: false, error: 'The Google Sheet backend did not respond correctly. Check APPS_SCRIPT_URL and that the API deployment allows "Anyone".' });
    }
    if (!data.ok && data.error === 'Unauthorized') {
      return res.status(502).json({ ok: false, error: 'API key rejected by the Google Sheet. Update API_KEY in Render.' });
    }
    res.json(data);
  } catch (err) {
    console.error('[api]', fn, err);
    res.status(504).json({ ok: false, error: err.name === 'AbortError' ? 'The Google Sheet took too long to respond.' : 'Could not reach the Google Sheet backend.' });
  }
});

app.use(express.static(path.join(__dirname, 'public'), { index: 'index.html', extensions: ['html'] }));

app.listen(PORT, () => console.log('FEBIAS Asset Purchase Recorder listening on ' + PORT));
