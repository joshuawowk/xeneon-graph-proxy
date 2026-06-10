#!/usr/bin/env node
/**
 * xeneon-graph-proxy — Microsoft Graph companion service for iCUE Xeneon Edge widgets.
 *
 * Handles MS Graph device-code OAuth once, caches/refreshes tokens on disk,
 * and serves clean CORS-enabled JSON to the icue-widget-mstodo and
 * icue-widget-outlook-calendar widgets.
 *
 * Zero runtime dependencies — plain Node 18+ (global fetch).
 *
 * Endpoints:
 *   GET  /healthz                 → { ok }
 *   GET  /auth/status             → { authenticated, account }
 *   POST /auth/start              → { user_code, verification_uri, expires_in }
 *   GET  /api/todo/lists          → [{ id, name, wellknownListName }]
 *   GET  /api/todo/tasks?list=ID  → [{ id, title, importance, due, createdAt, listName }]
 *   GET  /api/calendar?days=N     → [{ id, subject, start, end, location, isAllDay, isOnline }]
 *
 * Env:
 *   PORT          default 8585
 *   MS_CLIENT_ID  default Microsoft Graph PowerShell well-known public client
 *   MS_TENANT     default "organizations"
 *   TZ_NAME       default "America/New_York" (Outlook timezone for calendar)
 *   DATA_DIR      default "./data" (token cache)
 */

import http from 'node:http';
import fs from 'node:fs';
import path from 'node:path';

const PORT = Number(process.env.PORT || 8585);
const CLIENT_ID = process.env.MS_CLIENT_ID || '14d82eec-204b-4c2f-b7e8-296a70dae67e';
const TENANT = process.env.MS_TENANT || 'organizations';
const TZ_NAME = process.env.TZ_NAME || 'America/New_York';
const DATA_DIR = process.env.DATA_DIR || './data';
const TOKEN_FILE = path.join(DATA_DIR, 'tokens.json');
const SCOPES = 'offline_access Tasks.Read Calendars.Read User.Read';

const LOGIN = `https://login.microsoftonline.com/${TENANT}/oauth2/v2.0`;
const GRAPH = 'https://graph.microsoft.com/v1.0';

fs.mkdirSync(DATA_DIR, { recursive: true });

/* ---------------- token store ---------------- */

let tokens = loadTokens(); // { refresh_token, account }
let accessToken = null;    // { token, expiresAt }
let pendingDeviceFlow = null;

function loadTokens() {
  try { return JSON.parse(fs.readFileSync(TOKEN_FILE, 'utf8')); }
  catch { return null; }
}

function saveTokens(t) {
  tokens = t;
  fs.writeFileSync(TOKEN_FILE, JSON.stringify(t, null, 2), { mode: 0o600 });
}

async function tokenRequest(body) {
  const res = await fetch(`${LOGIN}/token`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
    body: new URLSearchParams(body)
  });
  return { status: res.status, json: await res.json() };
}

async function getAccessToken() {
  if (accessToken && Date.now() < accessToken.expiresAt - 60000) return accessToken.token;
  if (!tokens?.refresh_token) return null;
  const { json } = await tokenRequest({
    client_id: CLIENT_ID,
    grant_type: 'refresh_token',
    refresh_token: tokens.refresh_token,
    scope: SCOPES
  });
  if (!json.access_token) {
    console.error('refresh failed:', json.error, json.error_description?.split('\n')[0]);
    if (json.error === 'invalid_grant') { tokens = null; try { fs.unlinkSync(TOKEN_FILE); } catch {} }
    return null;
  }
  accessToken = { token: json.access_token, expiresAt: Date.now() + json.expires_in * 1000 };
  if (json.refresh_token) saveTokens({ ...tokens, refresh_token: json.refresh_token });
  return accessToken.token;
}

/* ---------------- ingest cache (browser-scrape fallback) ----------------
   POST /ingest/todo and /ingest/calendar accept JSON pushed by an external
   scraper (e.g., a scheduled browser session reading Outlook Web). When Graph
   auth is unavailable, /api/* serves this cache instead of returning 401. */

const INGEST_FILE = path.join(DATA_DIR, 'ingest.json');
let ingest = (() => {
  try { return JSON.parse(fs.readFileSync(INGEST_FILE, 'utf8')); }
  catch { return {}; }
})();

function saveIngest(kind, payload) {
  ingest[kind] = { at: new Date().toISOString(), data: payload };
  fs.writeFileSync(INGEST_FILE, JSON.stringify(ingest), { mode: 0o600 });
}

function readBody(req) {
  return new Promise((resolve, reject) => {
    let buf = '';
    req.on('data', c => {
      buf += c;
      if (buf.length > 2_000_000) { reject(new Error('body too large')); req.destroy(); }
    });
    req.on('end', () => {
      try { resolve(JSON.parse(buf || '{}')); } catch (e) { reject(e); }
    });
    req.on('error', reject);
  });
}

/* ---------------- device code flow ---------------- */

async function startDeviceFlow() {
  const res = await fetch(`${LOGIN}/devicecode`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
    body: new URLSearchParams({ client_id: CLIENT_ID, scope: SCOPES })
  });
  const dc = await res.json();
  if (!dc.device_code) throw new Error(dc.error_description || dc.error || 'device code request failed');

  pendingDeviceFlow = {
    user_code: dc.user_code,
    verification_uri: dc.verification_uri,
    expires_at: Date.now() + dc.expires_in * 1000
  };

  // poll in background
  (async () => {
    const interval = (dc.interval || 5) * 1000;
    while (pendingDeviceFlow && Date.now() < pendingDeviceFlow.expires_at) {
      await new Promise(r => setTimeout(r, interval));
      const { json } = await tokenRequest({
        client_id: CLIENT_ID,
        grant_type: 'urn:ietf:params:oauth:grant-type:device_code',
        device_code: dc.device_code
      });
      if (json.access_token) {
        accessToken = { token: json.access_token, expiresAt: Date.now() + json.expires_in * 1000 };
        let account = null;
        try {
          const me = await graphGet('/me', json.access_token);
          account = me.userPrincipalName || me.mail || null;
        } catch {}
        saveTokens({ refresh_token: json.refresh_token, account });
        console.log('✔ authenticated as', account);
        pendingDeviceFlow = null;
        return;
      }
      if (json.error && json.error !== 'authorization_pending' && json.error !== 'slow_down') {
        console.error('device flow failed:', json.error);
        pendingDeviceFlow = null;
        return;
      }
    }
    pendingDeviceFlow = null;
  })().catch(e => { console.error(e); pendingDeviceFlow = null; });

  return { user_code: dc.user_code, verification_uri: dc.verification_uri, expires_in: dc.expires_in };
}

/* ---------------- graph helpers ---------------- */

async function graphGet(pathname, token, extraHeaders = {}) {
  const res = await fetch(GRAPH + pathname, {
    headers: { Authorization: `Bearer ${token}`, ...extraHeaders }
  });
  if (!res.ok) {
    const text = await res.text();
    const err = new Error(`graph ${res.status}: ${text.slice(0, 300)}`);
    err.status = res.status;
    throw err;
  }
  return res.json();
}

const listNameCache = new Map();

async function getTodoLists(token) {
  const data = await graphGet('/me/todo/lists?$top=50', token);
  const lists = (data.value || []).map(l => ({
    id: l.id, name: l.displayName, wellknownListName: l.wellknownListName
  }));
  lists.forEach(l => listNameCache.set(l.id, l.name));
  return lists;
}

async function getTodoTasks(token, listParam, top) {
  let listId = listParam;
  let listName = null;

  if (!listId || listId === 'default') {
    const lists = await getTodoLists(token);
    const def = lists.find(l => l.wellknownListName === 'defaultList') || lists[0];
    if (!def) return [];
    listId = def.id;
    listName = def.name;
  } else {
    if (!listNameCache.has(listId)) await getTodoLists(token).catch(() => {});
    listName = listNameCache.get(listId) || null;
  }

  const q = `/me/todo/lists/${encodeURIComponent(listId)}/tasks` +
            `?$top=${top}&$filter=status ne 'completed'&$orderby=createdDateTime desc`;
  const data = await graphGet(q, token);
  return (data.value || []).map(t => ({
    id: t.id,
    title: t.title,
    importance: t.importance,            // low | normal | high
    status: t.status,
    due: t.dueDateTime?.dateTime || null,
    dueTimeZone: t.dueDateTime?.timeZone || null,
    createdAt: t.createdDateTime,
    listId,
    listName
  }));
}

async function getCalendar(token, days) {
  const now = new Date();
  const start = new Date(now); start.setHours(0, 0, 0, 0);
  const end = new Date(start.getTime() + days * 86400000);
  const q = `/me/calendarview?startDateTime=${start.toISOString()}&endDateTime=${end.toISOString()}` +
            `&$orderby=start/dateTime&$top=100` +
            `&$select=subject,start,end,location,isAllDay,isOnlineMeeting,isCancelled,showAs,organizer,onlineMeetingProvider`;
  const data = await graphGet(q, token, { Prefer: `outlook.timezone="${TZ_NAME}"` });
  return (data.value || [])
    .filter(e => !e.isCancelled)
    .map(e => ({
      id: e.id,
      subject: e.subject || '(no subject)',
      start: e.start?.dateTime,
      end: e.end?.dateTime,
      timeZone: e.start?.timeZone || TZ_NAME,
      location: e.location?.displayName || (e.isOnlineMeeting ? 'Online meeting' : ''),
      isAllDay: !!e.isAllDay,
      isOnline: !!e.isOnlineMeeting,
      showAs: e.showAs,
      organizer: e.organizer?.emailAddress?.name || null
    }));
}

/* ---------------- http server ---------------- */

function send(res, status, body) {
  const data = JSON.stringify(body);
  res.writeHead(status, {
    'Content-Type': 'application/json',
    'Access-Control-Allow-Origin': '*',
    'Access-Control-Allow-Methods': 'GET, POST, OPTIONS',
    'Access-Control-Allow-Headers': 'Content-Type',
    'Cache-Control': 'no-store'
  });
  res.end(data);
}

const server = http.createServer(async (req, res) => {
  const url = new URL(req.url, `http://localhost:${PORT}`);
  const p = url.pathname;

  if (req.method === 'OPTIONS') return send(res, 204, {});

  try {
    if (p === '/healthz') return send(res, 200, { ok: true, service: 'xeneon-graph-proxy' });

    if (p === '/auth/status') {
      const token = await getAccessToken();
      return send(res, 200, {
        authenticated: !!token,
        account: tokens?.account || null,
        pending: pendingDeviceFlow ? {
          user_code: pendingDeviceFlow.user_code,
          verification_uri: pendingDeviceFlow.verification_uri
        } : null,
        ingest: Object.fromEntries(Object.entries(ingest).map(([k, v]) => [k, v.at]))
      });
    }

    if (p === '/auth/start' && req.method === 'POST') {
      if (await getAccessToken()) return send(res, 200, { already_authenticated: true });
      if (pendingDeviceFlow && Date.now() < pendingDeviceFlow.expires_at) {
        return send(res, 200, {
          user_code: pendingDeviceFlow.user_code,
          verification_uri: pendingDeviceFlow.verification_uri
        });
      }
      return send(res, 200, await startDeviceFlow());
    }

    if (p === '/ingest/todo' && req.method === 'POST') {
      const body = await readBody(req);
      const tasks = Array.isArray(body) ? body : body.tasks;
      if (!Array.isArray(tasks)) return send(res, 400, { error: 'expected array or {tasks:[]}' });
      saveIngest('todo', tasks);
      return send(res, 200, { ok: true, count: tasks.length });
    }

    if (p === '/ingest/calendar' && req.method === 'POST') {
      const body = await readBody(req);
      const events = Array.isArray(body) ? body : body.events;
      if (!Array.isArray(events)) return send(res, 400, { error: 'expected array or {events:[]}' });
      saveIngest('calendar', events);
      return send(res, 200, { ok: true, count: events.length });
    }

    if (p.startsWith('/api/')) {
      const token = await getAccessToken();
      if (!token) {
        // graph unavailable — fall back to ingested cache when present
        if (p === '/api/todo/tasks' && ingest.todo) return send(res, 200, ingest.todo.data);
        if (p === '/api/calendar' && ingest.calendar) return send(res, 200, ingest.calendar.data);
        return send(res, 401, { error: 'not_authenticated', hint: 'POST /auth/start, then enter the code at microsoft.com/devicelogin — or push data to /ingest/*' });
      }

      if (p === '/api/todo/lists') return send(res, 200, await getTodoLists(token));

      if (p === '/api/todo/tasks') {
        const top = Math.min(Number(url.searchParams.get('top') || 50), 100);
        return send(res, 200, await getTodoTasks(token, url.searchParams.get('list'), top));
      }

      if (p === '/api/calendar') {
        const days = Math.min(Math.max(Number(url.searchParams.get('days') || 7), 1), 31);
        return send(res, 200, await getCalendar(token, days));
      }
    }

    send(res, 404, { error: 'not_found' });
  } catch (e) {
    console.error(req.method, p, '→', e.message);
    send(res, e.status === 401 ? 401 : 502, { error: 'upstream_error', detail: e.message });
  }
});

server.listen(PORT, () => {
  console.log(`xeneon-graph-proxy listening on :${PORT}`);
  console.log(`client_id=${CLIENT_ID} tenant=${TENANT} tz=${TZ_NAME}`);
  console.log(tokens ? `token cache found (${tokens.account || 'unknown account'})` : 'no token cache — POST /auth/start to sign in');
});
